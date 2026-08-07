import importlib
import sys
from collections import Counter
from pathlib import Path
from types import SimpleNamespace

import pytest

import remove_fp


# Assumptions:
# 1. xlrd nrows changes by exactly the number of physical rows deleted by COM.
# 2. The data-row identity remains (source, target, check_type).
# 3. Duplicate data rows are significant, so validation uses Counter rather than set.
# 4. Validation failure removes the output copy and never reports success.


def test_load_com_modules_classifies_missing_pywintypes(monkeypatch):
    real_import = importlib.import_module

    def fake_import(name):
        if name == "pywintypes":
            raise ImportError("No module named pywintypes")
        return real_import(name)

    monkeypatch.setattr(importlib, "import_module", fake_import)

    with pytest.raises(remove_fp.ComDependencyError) as exc_info:
        remove_fp.load_com_modules()

    assert "pywintypes" in str(exc_info.value)


@pytest.mark.parametrize(
    ("pythoncom", "client", "missing"),
    [
        (SimpleNamespace(CoInitialize=lambda: None), SimpleNamespace(Dispatch=lambda x: x), "CoUninitialize"),
        (
            SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None),
            SimpleNamespace(),
            "Dispatch",
        ),
    ],
)
def test_load_com_modules_rejects_missing_required_symbols(
    monkeypatch,
    pythoncom,
    client,
    missing,
):
    modules = {
        "pywintypes": object(),
        "pythoncom": pythoncom,
        "win32com.client": client,
    }
    monkeypatch.setattr(importlib, "import_module", modules.__getitem__)

    with pytest.raises(remove_fp.ComDependencyError, match=missing):
        remove_fp.load_com_modules()


def test_create_com_application_falls_back_to_wps():
    app = SimpleNamespace(Version="12.1", Quit=lambda: None)

    class Client:
        @staticmethod
        def DispatchEx(progid):
            if progid == "Excel.Application":
                raise RuntimeError("class not registered")
            return app

    selected, attempt = remove_fp.create_com_application(Client())

    assert selected is app
    assert attempt.progid == "Ket.Application"
    assert attempt.version == "12.1"


def test_create_com_application_keeps_engine_when_version_read_fails():
    class App:
        @property
        def Version(self):
            raise RuntimeError("transient property failure")

        def Quit(self):
            raise AssertionError("usable application must not be quit")

    app = App()
    client = SimpleNamespace(DispatchEx=lambda progid: app)

    selected, attempt = remove_fp.create_com_application(client)

    assert selected is app
    assert attempt.success is True
    assert attempt.version == ""
    assert attempt.error_type == "RuntimeError"
    assert "transient property failure" in attempt.message


def test_create_com_application_keeps_all_failures():
    class Client:
        @staticmethod
        def DispatchEx(progid):
            raise RuntimeError(f"blocked: {progid}")

    with pytest.raises(remove_fp.ComEngineUnavailableError) as exc_info:
        remove_fp.create_com_application(Client())

    assert [attempt.progid for attempt in exc_info.value.attempts] == [
        "Excel.Application",
        "Ket.Application",
    ]
    assert all(not attempt.success for attempt in exc_info.value.attempts)


def test_diagnose_com_environment_checks_each_engine_and_closes_apps(monkeypatch):
    excel = SimpleNamespace(Version="16.0", quit_calls=0)

    def quit_excel():
        excel.quit_calls += 1

    excel.Quit = quit_excel

    class Client:
        @staticmethod
        def DispatchEx(progid):
            if progid == "Excel.Application":
                return excel
            raise RuntimeError("WPS class not registered")

    pythoncom = SimpleNamespace(initialized=0, uninitialized=0)

    def initialize():
        pythoncom.initialized += 1

    def uninitialize():
        pythoncom.uninitialized += 1

    pythoncom.CoInitialize = initialize
    pythoncom.CoUninitialize = uninitialize

    monkeypatch.setattr(
        remove_fp,
        "load_com_modules",
        lambda: (pythoncom, Client()),
    )
    monkeypatch.delenv("PYTHONHOME", raising=False)
    monkeypatch.setenv("PYTHONPATH", "do-not-print-this-value")

    report = remove_fp.diagnose_com_environment()

    assert report["dependency_ok"] is True
    assert report["environment"] == {
        "PYTHONHOME": "unset",
        "PYTHONPATH": "set",
    }
    assert [attempt["success"] for attempt in report["attempts"]] == [True, False]
    assert excel.quit_calls == 1
    assert pythoncom.initialized == 1
    assert pythoncom.uninitialized == 1

    text = remove_fp.format_com_diagnostic(report)
    assert "Excel.Application" in text
    assert "Ket.Application" in text
    assert "do-not-print-this-value" not in text


def test_diagnose_com_environment_reports_quit_failure(monkeypatch):
    app = SimpleNamespace(
        Version="16.0",
        Quit=lambda: (_ for _ in ()).throw(RuntimeError("quit blocked")),
    )

    class Client:
        @staticmethod
        def DispatchEx(progid):
            if progid == "Excel.Application":
                return app
            raise RuntimeError("not installed")

    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, Client()))

    report = remove_fp.diagnose_com_environment()

    excel = report["attempts"][0]
    assert excel["success"] is False
    assert excel["error_type"] == "RuntimeError"
    assert "quit blocked" in excel["message"]


def test_expected_data_counter_preserves_duplicates():
    rows = [
        (11, "data", "A", "B", "Numeric Mismatch"),
        (12, "data", "A", "B", "Numeric Mismatch"),
        (13, "data", "C", "D", "Numeric Mismatch"),
    ]

    result = remove_fp.expected_data_counter(rows, {13})

    assert result == Counter({("A", "B", "Numeric Mismatch"): 2})


def test_validate_xls_output_rejects_wrong_row_count(monkeypatch):
    sheet = SimpleNamespace(nrows=9)
    book = SimpleNamespace(
        sheet_by_index=lambda index: sheet,
        release_resources=lambda: None,
    )
    fake_xlrd = SimpleNamespace(open_workbook=lambda path: book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)
    monkeypatch.setattr(remove_fp, "classify_rows_xlrd", lambda ws: [])

    with pytest.raises(remove_fp.OutputValidationError, match="row count"):
        remove_fp.validate_xls_output("out.xls", 10, Counter())


def test_validate_xls_output_rejects_wrong_data_multiset(monkeypatch):
    sheet = SimpleNamespace(nrows=10)
    book = SimpleNamespace(
        sheet_by_index=lambda index: sheet,
        release_resources=lambda: None,
    )
    fake_xlrd = SimpleNamespace(open_workbook=lambda path: book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)
    monkeypatch.setattr(
        remove_fp,
        "classify_rows_xlrd",
        lambda ws: [(9, "data", "unexpected", "target", "Numeric Mismatch")],
    )
    expected = Counter({("expected", "target", "Numeric Mismatch"): 1})

    with pytest.raises(remove_fp.OutputValidationError, match="data mismatch"):
        remove_fp.validate_xls_output("out.xls", 10, expected)


def test_validate_xls_output_rejects_non_key_cell_changes(monkeypatch):
    class Cell:
        ctype = 1
        value = "changed metadata"

    sheet = SimpleNamespace(
        name="Xbench QA",
        nrows=1,
        ncols=1,
        cell=lambda row, column: Cell(),
    )
    book = SimpleNamespace(
        sheet_by_index=lambda index: sheet,
        sheets=lambda: [sheet],
        release_resources=lambda: None,
    )
    fake_xlrd = SimpleNamespace(open_workbook=lambda path: book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)
    monkeypatch.setattr(remove_fp, "classify_rows_xlrd", lambda ws: [])
    expected_content = (("Xbench QA", (((1, "original metadata"),),)),)

    with pytest.raises(remove_fp.OutputValidationError, match="cell content"):
        remove_fp.validate_xls_output(
            "out.xls",
            1,
            Counter(),
            expected_content,
        )


def test_validate_xls_output_wraps_reader_failure(monkeypatch):
    fake_xlrd = SimpleNamespace(
        open_workbook=lambda path: (_ for _ in ()).throw(OSError("corrupt BIFF"))
    )
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)

    with pytest.raises(remove_fp.OutputValidationError, match="cannot read"):
        remove_fp.validate_xls_output("out.xls", 1, Counter())


def test_delete_rows_xls_closes_resources_when_delete_fails(tmp_path, monkeypatch):
    state = {
        "workbook_closed": 0,
        "app_quit": 0,
        "initialized": 0,
        "uninitialized": 0,
    }

    class Row:
        @staticmethod
        def Delete():
            raise RuntimeError("delete failed")

    worksheet = SimpleNamespace(Rows=lambda index: Row())

    class Workbook:
        Worksheets = lambda self, index: worksheet

        def Close(self, SaveChanges=False):
            state["workbook_closed"] += 1

    workbook = Workbook()
    def make_app():
        return SimpleNamespace(
            Version="16.0",
            Workbooks=SimpleNamespace(Open=lambda path: workbook),
            Quit=lambda: state.__setitem__("app_quit", state["app_quit"] + 1),
        )

    apps = [make_app() for _ in range(4)]
    pythoncom = SimpleNamespace(
        CoInitialize=lambda: state.__setitem__(
            "initialized", state["initialized"] + 1
        ),
        CoUninitialize=lambda: state.__setitem__(
            "uninitialized", state["uninitialized"] + 1
        ),
    )
    client = SimpleNamespace(DispatchEx=lambda progid: apps.pop(0))
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))
    path = tmp_path / "out.xls"
    path.write_bytes(b"workbook")

    with pytest.raises(remove_fp.ComOperationError, match="delete failed"):
        remove_fp.delete_rows_xls(str(path), {11})

    assert state == {
        "workbook_closed": 4,
        "app_quit": 4,
        "initialized": 1,
        "uninitialized": 1,
    }


def test_delete_rows_xls_retries_wps_from_pristine_copy(tmp_path, monkeypatch):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")
    state = {"excel_quit": 0, "wps_quit": 0}
    opened_paths = []

    def make_workbook(engine, opened):
        opened_path = Path(opened)

        def delete():
            if engine == "excel":
                opened_path.write_bytes(b"partially changed")
                raise RuntimeError("Excel delete failed")

        worksheet = SimpleNamespace(
            Rows=lambda index: SimpleNamespace(Delete=delete),
        )

        class Workbook:
            Worksheets = lambda self, index: worksheet

            def Save(self):
                if engine == "wps":
                    assert opened_path.read_bytes() == b"pristine"
                    opened_path.write_bytes(b"saved by wps")

            def Close(self, SaveChanges=False):
                pass

        return Workbook()

    def make_app(engine):
        def open_workbook(opened):
            opened_paths.append(opened)
            return make_workbook(engine, opened)

        return SimpleNamespace(
            Version="1.0",
            Workbooks=SimpleNamespace(Open=open_workbook),
            Quit=lambda: state.__setitem__(
                f"{engine}_quit",
                state[f"{engine}_quit"] + 1,
            ),
        )

    apps = {
        "Excel.Application": make_app("excel"),
        "Ket.Application": make_app("wps"),
    }
    client = SimpleNamespace(DispatchEx=apps.__getitem__)
    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    attempt = remove_fp.delete_rows_xls(str(path), {11})

    assert attempt.progid == "Ket.Application"
    assert path.read_bytes() == b"saved by wps"
    assert state == {"excel_quit": 2, "wps_quit": 1}
    assert len(opened_paths) == len(set(opened_paths)) == 3
    assert not list(tmp_path.glob(".out.com-backup-*.xls"))


def test_delete_rows_xls_retries_transient_excel_operation(tmp_path, monkeypatch):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")
    state = {"dispatches": 0, "quits": 0}
    opened_paths = []

    def make_app(should_fail):
        def open_workbook(opened):
            opened_paths.append(opened)
            opened_path = Path(opened)

            def delete():
                if should_fail:
                    opened_path.write_bytes(b"partial")
                    raise RuntimeError("transient Excel failure")

            worksheet = SimpleNamespace(
                Rows=lambda index: SimpleNamespace(Delete=delete),
            )

            class Workbook:
                Worksheets = lambda self, index: worksheet

                def Save(self):
                    if not should_fail:
                        assert opened_path.read_bytes() == b"pristine"
                        opened_path.write_bytes(b"saved")

                def Close(self, SaveChanges=False):
                    pass

            return Workbook()

        return SimpleNamespace(
            Version="16.0",
            Workbooks=SimpleNamespace(Open=open_workbook),
            Quit=lambda: state.__setitem__("quits", state["quits"] + 1),
        )

    apps = [make_app(True), make_app(False)]

    def dispatch(progid):
        assert progid == "Excel.Application"
        state["dispatches"] += 1
        return apps.pop(0)

    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    client = SimpleNamespace(DispatchEx=dispatch)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    attempt = remove_fp.delete_rows_xls(str(path), {11})

    assert attempt.progid == "Excel.Application"
    assert path.read_bytes() == b"saved"
    assert state == {"dispatches": 2, "quits": 2}
    assert len(opened_paths) == len(set(opened_paths)) == 2


def test_delete_rows_xls_preserves_mixed_failure_details(tmp_path, monkeypatch):
    class DispatchFailure(RuntimeError):
        hresult = -2147221005

    wps = SimpleNamespace(
        Version="12.0",
        Workbooks=SimpleNamespace(
            Open=lambda path: (_ for _ in ()).throw(RuntimeError("WPS open failed"))
        ),
        Quit=lambda: None,
    )

    def dispatch(progid):
        if progid == "Excel.Application":
            raise DispatchFailure("Excel class not registered")
        return wps

    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    client = SimpleNamespace(DispatchEx=dispatch)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")

    with pytest.raises(remove_fp.ComOperationError) as exc_info:
        remove_fp.delete_rows_xls(str(path), {11})

    failures = exc_info.value.failures
    assert any(f.stage == "create" and f.hresult == -2147221005 for f in failures)
    assert any(f.stage == "open" and "WPS open failed" in f.message for f in failures)


def test_delete_rows_xls_rejects_quit_failure(tmp_path, monkeypatch):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")

    class Workbook:
        Worksheets = lambda self, index: SimpleNamespace(
            Rows=lambda row: SimpleNamespace(Delete=lambda: None)
        )

        def Save(self):
            pass

        def Close(self, SaveChanges=False):
            pass

    app = SimpleNamespace(
        Version="16.0",
        Workbooks=SimpleNamespace(Open=lambda opened: Workbook()),
        Quit=lambda: (_ for _ in ()).throw(RuntimeError("quit failed")),
    )
    client = SimpleNamespace(DispatchEx=lambda progid: app)
    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    with pytest.raises(remove_fp.ComOperationError) as exc_info:
        remove_fp.delete_rows_xls(str(path), {11})

    assert any(f.stage == "quit" and "quit failed" in f.message for f in exc_info.value.failures)
    assert path.read_bytes() == b"pristine"


def test_delete_rows_xls_reports_temp_cleanup_failure(tmp_path, monkeypatch):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")

    class Workbook:
        Worksheets = lambda self, index: SimpleNamespace(
            Rows=lambda row: SimpleNamespace(Delete=lambda: None)
        )

        def Save(self):
            pass

        def Close(self, SaveChanges=False):
            pass

    app = SimpleNamespace(
        Version="16.0",
        Workbooks=SimpleNamespace(Open=lambda opened: Workbook()),
        Quit=lambda: None,
    )
    client = SimpleNamespace(DispatchEx=lambda progid: app)
    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    real_mkdtemp = remove_fp.tempfile.mkdtemp
    real_rmtree = remove_fp.shutil.rmtree
    created = []

    def make_temp(prefix):
        directory = real_mkdtemp(prefix=prefix, dir=tmp_path)
        created.append(directory)
        return directory

    monkeypatch.setattr(remove_fp.tempfile, "mkdtemp", make_temp)
    monkeypatch.setattr(
        remove_fp.shutil,
        "rmtree",
        lambda path: (_ for _ in ()).throw(PermissionError("temp locked")),
    )

    with pytest.raises(remove_fp.ComOperationError) as exc_info:
        remove_fp.delete_rows_xls(str(path), {11})

    assert any(
        f.stage == "temp_cleanup" and "temp locked" in f.message
        for f in exc_info.value.failures
    )
    for directory in created:
        real_rmtree(directory, ignore_errors=True)


def test_delete_rows_xls_ignores_cleanup_failure_resolved_after_uninitialize(
    tmp_path,
    monkeypatch,
):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")
    client = SimpleNamespace(
        DispatchEx=lambda progid: (_ for _ in ()).throw(
            RuntimeError(f"not installed: {progid}")
        )
    )
    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    real_mkdtemp = remove_fp.tempfile.mkdtemp
    real_rmtree = remove_fp.shutil.rmtree
    cleanup_calls = {}

    def make_temp(prefix):
        return real_mkdtemp(prefix=prefix, dir=tmp_path)

    def flaky_rmtree(directory):
        cleanup_calls[directory] = cleanup_calls.get(directory, 0) + 1
        if cleanup_calls[directory] == 1:
            raise PermissionError("released after CoUninitialize")
        real_rmtree(directory)

    monkeypatch.setattr(remove_fp.tempfile, "mkdtemp", make_temp)
    monkeypatch.setattr(remove_fp.shutil, "rmtree", flaky_rmtree)

    with pytest.raises(remove_fp.ComEngineUnavailableError):
        remove_fp.delete_rows_xls(str(path), {11})

    assert cleanup_calls
    assert all(count == 2 for count in cleanup_calls.values())


def test_delete_rows_xls_reports_commit_candidate_cleanup_failure(
    tmp_path,
    monkeypatch,
):
    path = tmp_path / "out.xls"
    path.write_bytes(b"pristine")

    class Workbook:
        Worksheets = lambda self, index: SimpleNamespace(
            Rows=lambda row: SimpleNamespace(Delete=lambda: None)
        )

        def Save(self):
            pass

        def Close(self, SaveChanges=False):
            pass

    app = SimpleNamespace(
        Version="16.0",
        Workbooks=SimpleNamespace(Open=lambda opened: Workbook()),
        Quit=lambda: None,
    )
    client = SimpleNamespace(DispatchEx=lambda progid: app)
    pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    monkeypatch.setattr(remove_fp, "load_com_modules", lambda: (pythoncom, client))

    real_copy2 = remove_fp.shutil.copy2
    real_remove = remove_fp._remove_if_exists

    def fail_result_copy(source, destination):
        if ".com-result-" in str(destination):
            raise OSError("candidate copy failed")
        return real_copy2(source, destination)

    def fail_candidate_cleanup(candidate):
        if candidate and ".com-result-" in str(candidate):
            return PermissionError("candidate locked")
        return real_remove(candidate)

    monkeypatch.setattr(remove_fp.shutil, "copy2", fail_result_copy)
    monkeypatch.setattr(remove_fp, "_remove_if_exists", fail_candidate_cleanup)

    with pytest.raises(remove_fp.ComOperationError) as exc_info:
        remove_fp.delete_rows_xls(str(path), {11})

    assert any(f.stage == "commit_prepare" for f in exc_info.value.failures)
    assert any(
        f.stage == "temp_cleanup" and "candidate locked" in f.message
        for f in exc_info.value.failures
    )


def test_cli_diagnose_com_does_not_require_file_arguments(monkeypatch, capsys):
    report = {
        "interpreter": "python.exe",
        "frozen": True,
        "environment": {"PYTHONHOME": "unset", "PYTHONPATH": "unset"},
        "dependency_ok": True,
        "dependency_error": "",
        "attempts": [
            {
                "progid": "Excel.Application",
                "label": "Microsoft Excel",
                "success": True,
                "version": "16.0",
                "error_type": "",
                "message": "",
                "hresult": None,
            }
        ],
    }
    monkeypatch.setattr(remove_fp, "diagnose_com_environment", lambda: report)

    assert remove_fp.cli_main(["--diagnose-com"]) == 0
    assert "python.exe" in capsys.readouterr().out


@pytest.mark.parametrize(
    "report",
    [
        {
            "interpreter": "python.exe",
            "frozen": True,
            "environment": {"PYTHONHOME": "unset", "PYTHONPATH": "unset"},
            "dependency_ok": False,
            "dependency_error": "missing pywintypes",
            "attempts": [],
        },
        {
            "interpreter": "python.exe",
            "frozen": True,
            "environment": {"PYTHONHOME": "unset", "PYTHONPATH": "unset"},
            "dependency_ok": True,
            "dependency_error": "",
            "attempts": [
                {
                    "progid": "Excel.Application",
                    "label": "Microsoft Excel",
                    "success": False,
                    "version": "",
                    "error_type": "com_error",
                    "message": "class not registered",
                    "hresult": -1,
                }
            ],
        },
    ],
)
def test_cli_diagnose_com_returns_failure_when_runtime_is_unusable(
    monkeypatch,
    report,
):
    monkeypatch.setattr(remove_fp, "diagnose_com_environment", lambda: report)

    assert remove_fp.cli_main(["--diagnose-com"]) == 1


def test_cli_main_prints_friendly_error_instead_of_traceback(monkeypatch, capsys):
    monkeypatch.setattr(
        remove_fp,
        "process_files",
        lambda *args: (_ for _ in ()).throw(
            remove_fp.ComEngineUnavailableError([])
        ),
    )

    result = remove_fp.cli_main(["--ref", "ref.xls", "--input", "input.xls"])

    captured = capsys.readouterr()
    assert result == 1
    assert "Excel/WPS COM" in captured.err
    assert "Traceback" not in captured.err


@pytest.mark.parametrize(
    ("exc", "expected"),
    [
        (remove_fp.ComDependencyError("missing pywintypes"), "pywin32"),
        (remove_fp.ComEngineUnavailableError([]), "Excel/WPS COM"),
        (remove_fp.ComOperationError("open failed"), "打开或保存"),
        (remove_fp.OutputValidationError("mismatch"), "校验失败"),
    ],
)
def test_friendly_error_message_classifies_com_failures(exc, expected):
    assert expected in remove_fp.friendly_error_message(exc)
