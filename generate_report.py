import openpyxl
import os
import re
from pathlib import Path

INPUT_FILE  = "events.xlsx"
OUTPUT_FILE = "report.tex"
PHOTOS_DIR  = "photos"

import unicodedata
import re

def safe_filename(name):
    name = unicodedata.normalize("NFKD", name)
    name = name.encode("ascii", "ignore").decode("ascii")
    name = re.sub(r'[^a-zA-Z0-9]+', "_", name)
    return name.strip("_") or "event"

# ── LATEX ESCAPE ─────────────────────────────────────────────
def latex_escape(text):
    if not text:
        return ""
    replacements = {
        "&": "\\&",
        "%": "\\%",
        "$": "\\$",
        "#": "\\#",
        "_": "\\_",
        "{": "\\{",
        "}": "\\}",
    }
    for k, v in replacements.items():
        text = str(text).replace(k, v)
    return text


# ── SAFE FOLDER NAME ─────────────────────────────────────────
def slugify(text):
    text = text.lower()
    text = re.sub(r'[^a-z0-9]+', '_', text)
    return text.strip("_")


# ── LOAD EXCEL ───────────────────────────────────────────────
wb = openpyxl.load_workbook(INPUT_FILE)
ws = wb.active

headers = [cell.value for cell in ws[1]]

data = []
for row in ws.iter_rows(min_row=2, values_only=True):
    entry = dict(zip(headers, row))
    data.append(entry)


# ── BUILD LATEX ──────────────────────────────────────────────
latex = []

latex.append(r"""
\documentclass[12pt,a4paper]{article}
\usepackage[margin=1in]{geometry}
\usepackage{graphicx}
\usepackage{longtable}
\usepackage{booktabs}
\usepackage{float}
\usepackage{hyperref}

\title{\textbf{TinkerHub GEC Palakkad}\\Academic Year Report (2024--2026)}
\date{}

\begin{document}
\maketitle
\tableofcontents
\newpage
""")


# ── EVENTS ───────────────────────────────────────────────────
for i, event in enumerate(data, start=1):

    name = latex_escape(event.get("Event Name", "Unnamed Event"))
    desc = latex_escape(event.get("Description", ""))
    start = latex_escape(event.get("Start", ""))
    end   = latex_escape(event.get("End", ""))
    loc   = latex_escape(event.get("Location", ""))
    rep   = latex_escape(event.get("Reported By", ""))

    hosts      = latex_escape(event.get("Hosts", ""))
    organizers = latex_escape(event.get("Organizers", ""))

    att_n    = latex_escape(event.get("Attendees (#)", "0"))
    missed_n = latex_escape(event.get("Missed (#)", "0"))

    # Folder path
    event_name = event.get("Event Name", f"event_{i}")
    folder_name = safe_filename(event_name)
    event_path = Path(PHOTOS_DIR) / folder_name

    banner = None
    photos = []

    if event_path.exists():
        for file in event_path.glob("banner.*"):
            banner = str(file)

        for file in sorted(event_path.glob("photo_*")):
            photos.append(str(file))

    # Fix path slashes
    if banner:
        banner = banner.replace("\\", "/")
    photos = [p.replace("\\", "/") for p in photos]

    # ── SECTION ─────────────────────────────────────────────
    latex.append(f"""
\\section{{{name}}}

\\subsection*{{Basic Information}}
\\begin{{tabular}}{{|p{{4cm}}|p{{10cm}}|}}
\\hline
\\textbf{{Date}} & {start} -- {end} \\\\
\\hline
\\textbf{{Location}} & {loc} \\\\
\\hline
\\textbf{{Reported By}} & {rep} \\\\
\\hline
\\textbf{{Hosts}} & {hosts} \\\\
\\hline
\\textbf{{Organizers}} & {organizers} \\\\
\\hline
\\end{{tabular}}
""")

    # ── DESCRIPTION ───────────────────────────────────────
    latex.append(f"""
\\subsection*{{Description}}
{desc}
""")

    # ── BANNER ─────────────────────────────────────────────
    if banner:
        latex.append(f"""
\\begin{{figure}}[H]
    \\centering
    \\includegraphics[width=0.9\\textwidth]{{{banner}}}
\\end{{figure}}
""")

    # ── PARTICIPATION SUMMARY ─────────────────────────────
    latex.append(f"""
\\subsection*{{Participation Summary}}
\\begin{{itemize}}
    \\item \\textbf{{Attendees:}} {att_n}
    \\item \\textbf{{Missed:}} {missed_n}
\\end{{itemize}}
""")


    # ── OTHER PHOTOS ──────────────────────────────────────
    if photos:
        latex.append(r"\subsection*{Event Photos}")

        for idx, img in enumerate(photos, start=1):
            latex.append(f"""
\\begin{{figure}}[H]
    \\centering
    \\includegraphics[width=0.75\\textwidth]{{{img}}}
    \\caption{{Event Photo {idx}}}
\\end{{figure}}
""")

    latex.append(r"\newpage")

latex.append(r"""
\section{Event Summary}

\begin{longtable}{p{6cm} p{3cm} p{3cm} p{2cm}}
\toprule
Event Name & Date & Location & Attendees \\
\midrule
\endhead
""")

for event in data:
    name = latex_escape(event.get("Event Name", ""))
    date = latex_escape(event.get("Start", ""))
    loc  = latex_escape(event.get("Location", ""))
    att  = latex_escape(event.get("Attendees (#)", ""))

    latex.append(f"{name} & {date} & {loc} & {att} \\\\")

latex.append(r"""
\bottomrule
\end{longtable}

\section*{Conclusion}
The events conducted under TinkerHub GEC Palakkad during the academic period demonstrate consistent engagement, technical growth, and community building.

\end{document}
""")


# ── WRITE FILE ───────────────────────────────────────────────
with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    f.write("\n".join(latex))

print(f"✅ Clean IEEE-style LaTeX report generated: {OUTPUT_FILE}")
