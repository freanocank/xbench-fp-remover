from html.parser import HTMLParser
from pathlib import Path

from tools import build_exe, package_windows


ROOT = Path(__file__).resolve().parents[1]


class VisibleTextParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        self.parts.append(data)


def test_run_bat_clears_python_environment_and_uses_local_venv():
    text = (ROOT / "run.bat").read_text(encoding="utf-8")

    assert 'set "PYTHONHOME="' in text
    assert 'set "PYTHONPATH="' in text
    assert ".venv\\Scripts\\python.exe" in text
    assert 'python "%~dp0remove_fp.py"' not in text
    assert '"%EXE%" %*' in text
    assert '"%VENV_PYTHON%" "%~dp0remove_fp.py" %*' in text


def test_build_bat_uses_isolated_build_venv():
    text = (ROOT / "build_exe.bat").read_text(encoding="utf-8")

    assert 'set "PYTHONHOME="' in text
    assert 'set "PYTHONPATH="' in text
    assert ".build-venv\\Scripts\\python.exe" in text


def test_batch_files_use_only_crlf_line_endings():
    for name in ("run.bat", "build_exe.bat"):
        data = (ROOT / name).read_bytes()
        assert b"\n" not in data.replace(b"\r\n", b"")


def test_pyinstaller_collects_pywin32_components(tmp_path):
    cmd = build_exe.build_command(str(tmp_path), "python.exe")

    for module in (
        "win32com.client",
        "pythoncom",
        "pywintypes",
        "win32timezone",
    ):
        assert module in cmd


def test_pyinstaller_keeps_large_unused_modules_excluded(tmp_path):
    cmd = build_exe.build_command(str(tmp_path), "python.exe")

    for module in ("torch", "pandas", "numpy"):
        assert module in cmd


def test_windows_archive_preserves_utf8_bundle_paths(tmp_path):
    bundle = tmp_path / "Xbench误报清理工具"
    runtime = bundle / "_internal" / "pywin32_system32"
    runtime.mkdir(parents=True)
    (bundle / "Xbench误报清理工具.exe").write_bytes(b"exe")
    (runtime / "pythoncom311.dll").write_bytes(b"dll")
    output = tmp_path / "Xbench误报清理工具-Windows-x64.zip"

    package_windows.create_archive(bundle, output)

    from zipfile import ZipFile

    with ZipFile(output) as archive:
        names = archive.namelist()
        assert "Xbench误报清理工具/Xbench误报清理工具.exe" in names
        assert all(info.flag_bits & 0x800 for info in archive.infolist())
        archive.extractall(tmp_path / "extracted")

    assert (
        tmp_path
        / "extracted"
        / "Xbench误报清理工具"
        / "_internal"
        / "pywin32_system32"
        / "pythoncom311.dll"
    ).is_file()


def test_windows_workflow_uses_ascii_artifact_filename():
    workflow = (ROOT / ".github" / "workflows" / "windows-build.yml").read_text(
        encoding="utf-8"
    )

    assert "path: xbench-fp-remover-windows-x64.zip" in workflow


def test_requirements_pin_the_windows_verified_versions():
    runtime = (ROOT / "requirements.txt").read_text(encoding="utf-8")
    build = (ROOT / "requirements-build.txt").read_text(encoding="utf-8")
    test = (ROOT / "requirements-test.txt").read_text(encoding="utf-8")

    assert "xlrd==1.2.0" in runtime
    assert "openpyxl==3.1.5" in runtime
    assert 'pywin32==312; platform_system=="Windows"' in runtime
    assert "pyinstaller==6.21.0" in build
    assert "pytest" not in build.lower()
    assert "pytest==9.1.1" in test


def test_technical_docs_explain_clean_runtime_and_agent_contract():
    paths = [
        ROOT / "README.md",
        ROOT / "docs" / "操作指南.md",
    ]

    for path in paths:
        text = path.read_text(encoding="utf-8")
        assert "--diagnose-com" in text
        assert "PYTHONPATH" in text
        assert "正式工具" in text

    readme = paths[0].read_text(encoding="utf-8")
    guide = paths[1].read_text(encoding="utf-8")
    assert "格式保真" not in readme
    assert "run.bat --diagnose-com" in readme
    assert "run.bat --diagnose-com" in guide


def test_pm_doc_uses_plain_operational_language():
    path = ROOT / "docs" / "Xbench误报清理工具_PM使用文档.html"
    parser = VisibleTextParser()
    parser.feed(path.read_text(encoding="utf-8"))
    text = " ".join(parser.parts)

    for term in (
        "--diagnose-com",
        "PYTHONPATH",
        "pywin32",
        " COM ",
        "sandbox",
        "site-packages",
        "openpyxl",
        ".venv",
        "pytest",
        "LibreOffice",
        "Python",
        "agent",
    ):
        assert term not in text

    for phrase in (
        "双击",
        "报错截图",
        "技术人员",
        "原始文件不会被覆盖",
        "AI 助手",
    ):
        assert phrase in text
