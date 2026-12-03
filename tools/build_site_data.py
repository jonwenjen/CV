#!/usr/bin/env python3
"""Write data/resume.js (window.RESUME = ...) from data/resume.json.

The website can then load resume data via a plain <script> tag, which also
works when index.html is opened directly from disk (file://), where fetch()
of a local JSON file is usually blocked.
"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "resume.json"
OUT = ROOT / "data" / "resume.js"


def main() -> None:
    data = json.loads(SRC.read_text(encoding="utf-8"))
    body = json.dumps(data, indent=2, ensure_ascii=False)
    OUT.write_text(
        f"window.RESUME = {body};\n",
        encoding="utf-8",
    )
    print(f"Wrote {OUT.relative_to(ROOT)} ({OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
