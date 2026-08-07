import os
import shutil
import subprocess
import sys


APP_NAME = "Xbench误报清理工具"
HIDDEN_IMPORTS = (
    "win32com.client",
    "pythoncom",
    "pywintypes",
    "win32timezone",
)
EXCLUDES = [
    "torch",
    "pandas",
    "numpy",
    "scipy",
    "matplotlib",
    "sklearn",
    "tensorflow",
]


def build_command(root, python_executable=sys.executable):
    cmd = [
        python_executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--console",
        "--name",
        APP_NAME,
    ]
    for module in HIDDEN_IMPORTS:
        cmd.extend(["--hidden-import", module])
    for module in EXCLUDES:
        cmd.extend(["--exclude-module", module])
    cmd.append(os.path.join(root, "remove_fp.py"))
    return cmd


def main():
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    dist_dir = os.path.join(root, "dist")
    build_dir = os.path.join(root, "build")
    spec_path = os.path.join(root, f"{APP_NAME}.spec")

    for path in (dist_dir, build_dir):
        if os.path.exists(path):
            shutil.rmtree(path)
    if os.path.exists(spec_path):
        os.remove(spec_path)

    cmd = build_command(root)

    subprocess.run(cmd, cwd=root, check=True)

    exe_path = os.path.join(dist_dir, APP_NAME, f"{APP_NAME}.exe")
    if not os.path.exists(exe_path):
        raise FileNotFoundError(exe_path)
    print(f"已生成：{exe_path}")


if __name__ == "__main__":
    main()
