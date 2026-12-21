"""Report which libraries are available for the build-dashboard skill.

Usage:
    python check_deps.py --formats tabular[,parquet]

Prints a single JSON object to stdout. Stdlib only. Never installs anything.
"""

import argparse
import importlib.metadata
import json
import sys

BASE_PACKAGES = ["pandas", "xlsxwriter", "openpyxl"]
FORMAT_PACKAGES = {
    "tabular": [],          # covered by BASE_PACKAGES
    "parquet": ["pyarrow"],
}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--formats", default="tabular", help="comma-separated")
    args = parser.parse_args()

    formats = [f.strip().lower() for f in args.formats.split(",") if f.strip()]
    unknown = [f for f in formats if f not in FORMAT_PACKAGES]
    if unknown:
        print(json.dumps({"error": f"unknown formats: {unknown}; known: {list(FORMAT_PACKAGES)}"}))
        sys.exit(2)

    wanted = list(BASE_PACKAGES)
    for f in formats:
        for pkg in FORMAT_PACKAGES[f]:
            if pkg not in wanted:
                wanted.append(pkg)

    available: dict[str, str] = {}
    missing: list[str] = []
    for pkg in wanted:
        try:
            available[pkg] = importlib.metadata.version(pkg)
        except importlib.metadata.PackageNotFoundError:
            missing.append(pkg)

    import shutil
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    result = {
        "python": f"{sys.version.split()[0]} ({sys.executable})",
        "libreoffice": soffice or None,  # optional: preview render + filter verification
        "available": available,
        "missing": missing,
        "install_cmds": {pkg: f'"{sys.executable}" -m pip install {pkg}' for pkg in missing},
    }
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
