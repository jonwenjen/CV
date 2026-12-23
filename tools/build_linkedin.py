#!/usr/bin/env python3
"""Generate LinkedIn profile content from data/resume.json.

Outputs:
  downloads/Robin_Chung_LinkedIn_Profile.txt  - plain text, copy-paste ready
  data/linkedin.js                            - window.LINKEDIN = {...};

LinkedIn does not render markdown, so bullets use the "•" character.
Limits enforced (asserted below):
  headline <= 220 chars, about <= 2,600 chars,
  each experience description <= 2,000 chars, skills <= 50.

PUBLIC REPO: every number in the generated text must already appear in
resume.json (checked below) so nothing confidential or invented slips in.
"""
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "resume.json"
OUT_TXT = ROOT / "downloads" / "Robin_Chung_LinkedIn_Profile.txt"
OUT_JS = ROOT / "data" / "linkedin.js"

HEADLINE_MAX = 220
ABOUT_MAX = 2600
EXPERIENCE_DESC_MAX = 2000
SKILLS_MAX = 50
NXP_HIGHLIGHTS = 7

BULLET = "•"
DASH = "–"  # en dash for date ranges

# Skills to put first (best-first); everything else follows in resume.json order.
# Each entry must exist (case-insensitive) in resume.json "skills".
PRIORITY_SKILLS = [
    "yield improvement", "test-time reduction", "wafer test", "final test", "Power BI", "R",
    "Python", "SQL", "Excel VBA", "O+", "Safe Launch", "product qualification", "test coverage",
    "test program", "failure analysis", "automotive quality", "product ramp", "data visualization",
    "reporting automation", "GenAI", "RAG", "AI agents",
]

# Internal or overlapping terms that do not work as LinkedIn skills.
SKIP_SKILLS = {"cpkn", "dsa", "udi", "str", "cqc", "ocap", "mrb", "qualification matrix",
               "containment", "correlation", "dashboards"}

SMALL_WORDS = {"and", "or", "of", "the", "a", "an", "in", "on", "for", "to", "with"}


def title_case_skill(s: str) -> str:
    """Title-case a skill but leave acronyms / already-styled names alone."""
    words = []
    for i, word in enumerate(s.split(" ")):
        if any(c.isupper() for c in word) or not any(c.isalpha() for c in word):
            words.append(word)  # CPK, Power BI, O+, Excel VBA, GenAI, ...
        elif i > 0 and word in SMALL_WORDS:
            words.append(word)
        else:
            words.append("-".join(p[:1].upper() + p[1:] for p in word.split("-")))
    return " ".join(words)


def build_skills(data: dict) -> list:
    all_skills = [s for group in data["skills"].values() for s in group]
    by_key = {}
    for s in all_skills:
        by_key.setdefault(s.strip().lower(), s.strip())
    for p in PRIORITY_SKILLS:
        assert p.lower() in by_key, f"priority skill not in resume.json skills: {p!r}"
    ordered = [by_key[p.lower()] for p in PRIORITY_SKILLS]
    ordered += [s for s in all_skills if s.strip() and s.lower() not in SKIP_SKILLS]
    out, seen = [], set()
    for s in ordered:
        display = title_case_skill(s.strip())
        key = display.lower()
        if key not in seen:
            seen.add(key)
            out.append(display)
    return out[:SKILLS_MAX]


def dates(job: dict) -> str:
    return f"{job['start']} {DASH} {job['end']}"


def build_experience(data: dict) -> list:
    out = []
    for job in data["experience"]:
        highlights = job["highlights"]
        if job["company"].startswith("NXP"):
            highlights = highlights[:NXP_HIGHLIGHTS]
        desc = job["summary"] + "\n\n" + "\n".join(f"{BULLET} {h}" for h in highlights)
        out.append({
            "title": job["role"],
            "company": job["company"],
            "location": job["location"],
            "dates": dates(job),
            "description": desc,
        })
    return out


def build_featured(data: dict) -> list:
    featured = [
        "Resume website: https://jonwenjen.github.io/CV/",
        "Word resume and PowerPoint slides, from the Downloads section of the website.",
    ]
    for job in data["experience"]:
        for h in job["highlights"]:
            if h.startswith("Recognized as"):
                award = h.removeprefix("Recognized as ").rstrip(".")
                featured.append(f"Honors & Awards - {award} ({job['company']}).")
    return featured


def section(title: str) -> str:
    return f"{'=' * 72}\n{title}\n{'=' * 72}"


def build_txt(data: dict, li: dict) -> str:
    p = data["profile"]
    lines = [
        f"{p['name']} - LinkedIn profile content",
        "Copy each section into LinkedIn.",
        "",
        section("PROFILE BASICS"),
    ]
    basics = [("Name", p.get("name")), ("Location", p.get("location")),
              ("Industry", p.get("industry")), ("Email", p.get("email")),
              ("Phone", p.get("phone")), ("LinkedIn", p.get("linkedin"))]
    lines += [f"{k}: {v}" for k, v in basics if v]  # omit empty fields
    lines += ["", section(f"HEADLINE  ({len(li['headline'])}/{HEADLINE_MAX} chars)"), li["headline"], ""]
    lines += [section(f"ABOUT  ({len(li['about'])}/{ABOUT_MAX} chars)"), li["about"], ""]
    lines += [section("EXPERIENCE")]
    for i, job in enumerate(li["experience"], 1):
        lines += [
            f"--- Position {i} ---",
            f"Title:    {job['title']}",
            f"Company:  {job['company']}",
            f"Location: {job['location']}",
            f"Dates:    {job['dates']}",
            f"Description ({len(job['description'])}/{EXPERIENCE_DESC_MAX} chars):",
            job["description"],
            "",
        ]
    if data.get("education"):
        lines += [section("EDUCATION")]
        for ed in data["education"]:
            lines.append(f"{ed['school']} - {ed['program']} ({ed['start']} {DASH} {ed['end']})")
        lines.append("")
    lines += [section(f"SKILLS  ({len(li['skills'])}/{SKILLS_MAX}, best first; pin the top 3)")]
    lines += [f"{i:>2}. {s}" for i, s in enumerate(li["skills"], 1)]
    lines += ["", section("FEATURED AND HONORS")]
    lines += [f"{BULLET} {f}" for f in li["featured"]]
    lines.append("")
    return "\n".join(lines)


def check_numbers(text: str, source: str, where: str) -> None:
    """Every number in generated text must already appear in resume.json."""
    for tok in re.findall(r"\d[\d,.]*", text):
        tok = tok.rstrip(".,")
        assert tok in source, f"{where}: number {tok!r} is not present in resume.json"


def main() -> None:
    raw = SRC.read_text(encoding="utf-8")
    data = json.loads(raw)

    li = {
        "headline": data["linkedin"]["headline"],
        "about": "\n\n".join(data["linkedin"]["about"]),
        "experience": build_experience(data),
        "skills": build_skills(data),
        "featured": build_featured(data),
    }

    # LinkedIn limits
    assert len(li["headline"]) <= HEADLINE_MAX, f"headline {len(li['headline'])} > {HEADLINE_MAX}"
    assert len(li["about"]) <= ABOUT_MAX, f"about {len(li['about'])} > {ABOUT_MAX}"
    for job in li["experience"]:
        n = len(job["description"])
        assert n <= EXPERIENCE_DESC_MAX, f"{job['company']} description {n} > {EXPERIENCE_DESC_MAX}"
    assert 0 < len(li["skills"]) <= SKILLS_MAX, f"skills count {len(li['skills'])}"
    assert len({s.lower() for s in li["skills"]}) == len(li["skills"]), "duplicate skills"
    assert "**" not in li["about"] and "\n- " not in li["about"], "markdown in about"

    # No new numbers (public repo / no invented facts)
    check_numbers(json.dumps(li, ensure_ascii=False), raw, "linkedin data")

    OUT_JS.write_text(
        "window.LINKEDIN = " + json.dumps(li, indent=2, ensure_ascii=False) + ";\n",
        encoding="utf-8",
    )
    txt = build_txt(data, li)
    OUT_TXT.parent.mkdir(parents=True, exist_ok=True)
    OUT_TXT.write_text(txt, encoding="utf-8")

    print(f"Wrote {OUT_JS.relative_to(ROOT)} and {OUT_TXT.relative_to(ROOT)}")
    print(f"  headline: {len(li['headline']):>5} / {HEADLINE_MAX} chars")
    print(f"  about:    {len(li['about']):>5} / {ABOUT_MAX} chars")
    for job in li["experience"]:
        print(f"  exp {job['company'][:24]:<24} {len(job['description']):>5} / {EXPERIENCE_DESC_MAX} chars")
    print(f"  skills:   {len(li['skills']):>5} / {SKILLS_MAX}")
    print(f"  featured: {len(li['featured']):>5} items")


if __name__ == "__main__":
    main()
