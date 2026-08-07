"""run_mac.py - macOS runner for remove_fp (no win32com/COM needed).

Pipeline: LibreOffice converts input .xls -> .xlsx, remove_fp deletes FP rows
on the .xlsx (openpyxl path, format-preserving), LibreOffice converts the
cleaned .xlsx back to .xls. The reference file stays .xls (read via xlrd).

Usage:
    python3 tools/run_mac.py --ref REF.xls --input INPUT.xls --output OUT.xls
"""
import argparse, os, shutil, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

SOFFICE_CANDIDATES = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    shutil.which("soffice") or "",
]


def find_soffice():
    for c in SOFFICE_CANDIDATES:
        if c and os.path.exists(c):
            return c
    raise RuntimeError("soffice (LibreOffice) not found")


def convert(soffice, src, to_ext, outdir):
    """Convert src to to_ext via LibreOffice headless. Returns output path."""
    prof = "file://" + os.path.join(tempfile.gettempdir(), "lo_profile_xbench")
    subprocess.run(
        [soffice, "-env:UserInstallation=" + prof, "--headless",
         "--convert-to", to_ext, "--outdir", outdir, src],
        check=True, capture_output=True, text=True,
    )
    base = os.path.splitext(os.path.basename(src))[0]
    out = os.path.join(outdir, base + "." + to_ext)
    if not os.path.exists(out):
        raise RuntimeError(f"conversion produced no file: {out}")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ref", required=True)
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    sys.stdout.reconfigure(encoding="utf-8")
    soffice = find_soffice()
    work = tempfile.mkdtemp(prefix="xbench_")
    print(f"[soffice] {soffice}")
    print(f"[work]    {work}")

    print("[1/3] 输入 .xls -> .xlsx ...")
    in_xlsx = convert(soffice, args.input, "xlsx", work)

    print("[2/3] remove_fp 删行 (openpyxl) ...")
    cleaned_xlsx = os.path.join(work, "cleaned.xlsx")
    r = subprocess.run(
        [sys.executable, os.path.join(ROOT, "remove_fp.py"),
         "--ref", args.ref, "--input", in_xlsx, "--output", cleaned_xlsx],
        capture_output=True, text=True,
    )
    print(r.stdout.strip())
    if r.returncode != 0:
        print(r.stderr.strip()); sys.exit(1)
    if not os.path.exists(cleaned_xlsx):
        print("!! remove_fp 未产出文件（可能无匹配行）"); sys.exit(1)

    print("[3/3] cleaned .xlsx -> .xls ...")
    out_xls = convert(soffice, cleaned_xlsx, "xls", work)

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    shutil.move(out_xls, args.output)
    print(f"\n✅ 输出 -> {args.output}")


if __name__ == "__main__":
    main()
