"""Build a one-page CV for a made-up person with minidocx: python example_cv.py [out.docx]"""

import sys

from minidocx import TEXT_W, Para, Run, Table, write_docx

ACCENT = "1F6F8B"
GREY = "6B7785"

PERSON = {
    "name": "Alex Example",
    "role": "Platform Engineer",
    "contact": "Example City  |  alex@example.com  |  github.com/alex-example",
    "profile": "Platform engineer with ten years of Linux, networking and automation. Builds small, "
               "well-tested tools that keep self-hosted services running.",
    "experience": [
        ("2021 to today", "Platform Engineer, Example Logistics", ["Moved 40 services to containers with zero "
         "downtime", "Cut cloud costs by a third with right-sized instances"]),
        ("2016 to 2021", "Systems Administrator, Example Media", ["Ran the Linux fleet and the backup system",
         "Introduced configuration management and monitoring"]),
    ],
    "skills": ["Linux, systemd, networking", "Python, Bash, TypeScript", "Docker, Ray, AWS CDK"],
    "education": [("2012 to 2016", "B.Sc. Computer Science, Example University")],
}


def heading(text: str) -> Para:
    return Para([Run(text, bold=True, caps=True, color=ACCENT, spacing_pt=1)], before_pt=12, after_pt=4,
                border_bottom=(ACCENT, 6), keep_next=True)


def timeline(entries) -> Table:
    rows = []
    for when, what, *bullets in entries:
        cell = [Para([Run(what, bold=True)])]
        cell += [Para([Run(b)], bullet=True) for b in (bullets[0] if bullets else [])]
        rows.append([[Para([Run(when, color=GREY)])], cell])
    return Table(widths=[2000, TEXT_W - 2000], rows=rows)


def build(path: str) -> None:
    p = PERSON
    blocks = [
        Para([Run(p["name"], bold=True, size_pt=22)]),
        Para([Run(p["role"], color=ACCENT, size_pt=13)], after_pt=2),
        Para([Run(p["contact"], color=GREY, size_pt=9)], after_pt=6),
        heading("Profile"),
        Para([Run(p["profile"])]),
        heading("Experience"),
        timeline(p["experience"]),
        heading("Skills"),
        *[Para([Run(s)], bullet=True) for s in p["skills"]],
        heading("Education"),
        timeline(p["education"]),
    ]
    header = [Para([Run(p["name"], color=GREY, size_pt=8), Run("", tab=True), Run("CV", color=GREY, size_pt=8)],
                   right_tab=TEXT_W)]
    write_docx(path, blocks, title=f"CV {p['name']}", author=p["name"], header=header, lang="en-GB")


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "example-cv.docx")
