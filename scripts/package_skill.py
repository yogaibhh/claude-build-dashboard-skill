"""Package the skill as a zip ready to upload to claude.ai (Settings > Capabilities > Skills).

Usage:
    python scripts/package_skill.py [--out dist/build-dashboard.zip]

The zip holds one folder, `build-dashboard/`, with SKILL.md at its top, plus the scripts,
references, examples, requirements and license. Tests, CI files, docs images and caches
are left out. Stdlib only.
"""

import argparse
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INCLUDE = ["SKILL.md", "LICENSE", "README.md", "requirements.txt", "scripts", "references",
           "examples/make_sample_data.py", "examples/sample_spec.json",
           "examples/sample_sales.csv"]


def skill_name() -> str:
    front = (ROOT / "SKILL.md").read_text(encoding="utf-8").split("---")[1]
    m = re.search(r"^name:\s*(\S+)\s*$", front, re.M)
    if not m:
        raise SystemExit("SKILL.md frontmatter has no name")
    return m.group(1)


def files() -> list[Path]:
    out = []
    for item in INCLUDE:
        p = ROOT / item
        if p.is_dir():
            out += [f for f in sorted(p.rglob("*")) if f.is_file()
                    and "__pycache__" not in f.parts and f.suffix != ".pyc"]
        elif p.is_file():
            out.append(p)
        else:
            raise SystemExit(f"missing: {item}")
    return out


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=str(ROOT / "dist" / "build-dashboard.zip"))
    args = parser.parse_args()
    name = skill_name()
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files():
            z.write(f, f"{name}/{f.relative_to(ROOT).as_posix()}")
    print(f"Wrote {out.resolve()} ({out.stat().st_size / 1024:.0f} KB, folder {name}/)")


if __name__ == "__main__":
    main()
