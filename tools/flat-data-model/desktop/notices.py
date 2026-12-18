"""Collect licenses for the runtime and packages included in the Windows build."""

from importlib.metadata import distribution
from pathlib import Path
import sys


def main(nsis_license, output):
    base = Path(sys.base_prefix)
    entries = [("Python runtime", base / "LICENSE.txt"), ("NSIS", Path(nsis_license))]
    entries.extend(
        (path.parent.name, path)
        for path in (base / "tcl").rglob("license.terms")
    )

    for package in ("openpyxl", "et_xmlfile", "pyinstaller"):
        installed = distribution(package)
        licenses = [
            path
            for path in installed.files or ()
            if path.name.lower().startswith(
                ("license", "licence", "copying", "notice", "authors")
            )
            and path.suffix.lower() not in (".py", ".pyc")
        ]
        if not licenses:
            raise ValueError(f"No license notice found for {package}")
        entries.extend(
            (f"{package} {installed.version} / {path.name}", installed.locate_file(path))
            for path in licenses
        )

    with Path(output).open("w", encoding="utf-8") as stream:
        for title, path in entries:
            if not path.is_file():
                raise FileNotFoundError(f"License file not found: {path}")
            stream.write(f"\n===== {title} =====\n")
            stream.write(path.read_text(encoding="utf-8-sig"))
            stream.write("\n")


if __name__ == "__main__":
    main(*sys.argv[1:])
