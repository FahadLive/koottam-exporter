from __future__ import annotations

import argparse
import re
import unicodedata
from pathlib import Path

import openpyxl


def safe_filename(name: str) -> str:
    name = unicodedata.normalize("NFKD", name)
    name = name.encode("ascii", "ignore").decode("ascii")
    name = re.sub(r"[^a-zA-Z0-9]+", "_", name)
    return name.strip("_") or "event"


def latex_escape(text: object) -> str:
    if text is None:
        return ""
    escaped = str(text)
    replacements = {
        "&": "\\&",
        "%": "\\%",
        "$": "\\$",
        "#": "\\#",
        "_": "\\_",
        "{": "\\{",
        "}": "\\}",
    }
    for old, new in replacements.items():
        escaped = escaped.replace(old, new)
    return escaped


def build_latex(events: list[dict[str, object]], photos_dir: Path) -> str:
    latex: list[str] = []

    latex.append(
        r"""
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
"""
    )

    for i, event in enumerate(events, start=1):
        name = latex_escape(event.get("Event Name", "Unnamed Event"))
        desc = latex_escape(event.get("Description", ""))
        start = latex_escape(event.get("Start", ""))
        end = latex_escape(event.get("End", ""))
        loc = latex_escape(event.get("Location", ""))
        rep = latex_escape(event.get("Reported By", ""))
        hosts = latex_escape(event.get("Hosts", ""))
        organizers = latex_escape(event.get("Organizers", ""))
        attendees_num = latex_escape(event.get("Attendees (#)", "0"))
        missed_num = latex_escape(event.get("Missed (#)", "0"))

        event_name = str(event.get("Event Name", f"event_{i}"))
        folder_name = safe_filename(event_name)
        event_path = photos_dir / folder_name

        banner = None
        photos: list[str] = []

        if event_path.exists():
            for file in event_path.glob("banner.*"):
                banner = str(file).replace("\\", "/")
                break

            for file in sorted(event_path.glob("photo_*")):
                photos.append(str(file).replace("\\", "/"))

        latex.append(
            f"""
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

\\subsection*{{Description}}
{desc}

\\subsection*{{Participation Summary}}
\\begin{{itemize}}
    \\item \\textbf{{Attendees:}} {attendees_num}
    \\item \\textbf{{Missed:}} {missed_num}
\\end{{itemize}}
"""
        )

        if banner:
            latex.append(
                f"""
\\begin{{figure}}[H]
    \\centering
    \\includegraphics[width=0.9\\textwidth]{{{banner}}}
\\end{{figure}}
"""
            )

        if photos:
            latex.append(r"\subsection*{Event Photos}")
            for idx, img in enumerate(photos, start=1):
                latex.append(
                    f"""
\\begin{{figure}}[H]
    \\centering
    \\includegraphics[width=0.75\\textwidth]{{{img}}}
    \\caption{{Event Photo {idx}}}
\\end{{figure}}
"""
                )

        latex.append(r"\newpage")

    latex.append(
        r"""
\section{Event Summary}

\begin{longtable}{p{6cm} p{3cm} p{3cm} p{2cm}}
\toprule
Event Name & Date & Location & Attendees \\
\midrule
\endhead
"""
    )

    for event in events:
        name = latex_escape(event.get("Event Name", ""))
        date = latex_escape(event.get("Start", ""))
        loc = latex_escape(event.get("Location", ""))
        att = latex_escape(event.get("Attendees (#)", ""))
        latex.append(f"{name} & {date} & {loc} & {att} \\")

    latex.append(
        r"""
\bottomrule
\end{longtable}

\section*{Conclusion}
The events conducted under TinkerHub GEC Palakkad during the academic period demonstrate consistent engagement, technical growth, and community building.

\end{document}
"""
    )

    return "\n".join(latex)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate LaTeX report from events Excel data")
    parser.add_argument("--section-id", default="", help="Section ID used for section-specific files")
    parser.add_argument("--input", default=None, help="Input events Excel file")
    parser.add_argument("--output", default=None, help="Output LaTeX file")
    parser.add_argument("--photos-dir", default=None, help="Photos directory")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    section = safe_filename(args.section_id) if args.section_id else ""

    default_input = f"events_{section}.xlsx" if section else "events.xlsx"
    default_output = f"report_{section}.tex" if section else "report.tex"
    default_photos = Path("photos") / section if section else Path("photos")

    input_file = Path(args.input) if args.input else Path(default_input)
    output_file = Path(args.output) if args.output else Path(default_output)
    photos_dir = Path(args.photos_dir) if args.photos_dir else default_photos

    if not input_file.exists():
        print(f"[x] Input file not found: {input_file}")
        return 1

    wb = openpyxl.load_workbook(input_file)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]
    events: list[dict[str, object]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        events.append(dict(zip(headers, row)))

    latex = build_latex(events, photos_dir=photos_dir)

    with open(output_file, "w", encoding="utf-8") as f:
        f.write(latex)

    print(f"[ok] LaTeX report generated: {output_file}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
