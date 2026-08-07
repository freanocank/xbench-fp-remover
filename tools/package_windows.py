import argparse
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


def create_archive(bundle_dir, output_path):
    bundle = Path(bundle_dir)
    output = Path(output_path)
    if not bundle.is_dir():
        raise FileNotFoundError(bundle)

    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, "w", compression=ZIP_DEFLATED, compresslevel=9) as archive:
        for path in sorted(bundle.rglob("*")):
            if path.is_file():
                archive.write(path, path.relative_to(bundle.parent).as_posix())
    return output


def main(argv=None):
    parser = argparse.ArgumentParser(description="Package the Windows onedir build")
    parser.add_argument("--bundle", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args(argv)
    output = create_archive(args.bundle, args.output)
    print(f"Created: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
