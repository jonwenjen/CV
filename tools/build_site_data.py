#!/usr/bin/env python3
"""Write data/resume.js from data/resume.json and refresh index.html.

* data/resume.js holds window.RESUME, so the site also works from file://.
* The static hero text in index.html (elements with data-bind) is filled from
  the same JSON, so name, summary and contact show without JavaScript.
* Asset links get a ?v=<content hash>, so browsers never mix old and new files.

Run after build_linkedin.py (its output is hashed too).
"""
import hashlib
import html
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "resume.json"
OUT = ROOT / "data" / "resume.js"
SITE_KEYS = ("profile", "hero", "summary", "positioning", "impact", "leadership", "differentiators", "beforeAfter", "tools",
             "experience", "achievements", "competencies", "skills", "education", "glossary")


def fill_bindings(page: str, values: dict) -> str:
    for key, value in values.items():
        pattern = re.compile(r'(<(\w+)[^>]*\bdata-bind="%s"[^>]*>)(.*?)(</\2>)' % re.escape(key), re.S)
        page, n = pattern.subn(lambda m: m.group(1) + html.escape(value, quote=False) + m.group(4), page)
        assert n, f"no data-bind={key!r} element found"
    return page


def add_versions(page: str) -> str:
    def repl(m):
        path = ROOT / m.group(2)
        digest = hashlib.sha256(path.read_bytes()).hexdigest()[:10]
        return f'{m.group(1)}{m.group(2)}?v={digest}"'
    return re.sub(r'((?:href|src)=")((?:assets|data)/[\w.-]+\.(?:css|js))(?:\?v=\w+)?"', repl, page)


def main() -> None:
    data = json.loads(SRC.read_text(encoding="utf-8"))
    site = {k: data[k] for k in SITE_KEYS}
    site["resumes"] = {k: {f: v[f] for f in ("label", "focus", "results")} for k, v in data["resumes"].items()}
    OUT.write_text("window.RESUME = " + json.dumps(site, indent=2, ensure_ascii=False) + ";\n", encoding="utf-8")

    index = ROOT / "index.html"
    page = index.read_text(encoding="utf-8")
    hero = data["hero"]
    page = fill_bindings(page, {
        "name": data["profile"]["name"], "eyebrow": hero["eyebrow"], "headline": hero["headline"],
        "text": hero["text"], "employers": hero["employers"],
        "location": data["profile"]["location"], "email": data["profile"]["email"],
    })
    index.write_text(add_versions(page), encoding="utf-8")
    kit = ROOT / "linkedin.html"
    kit.write_text(add_versions(kit.read_text(encoding="utf-8")), encoding="utf-8")
    print(f"Wrote {OUT.relative_to(ROOT)}, refreshed index.html and linkedin.html")


if __name__ == "__main__":
    main()
