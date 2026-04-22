from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import unicodedata
import webbrowser
from pathlib import Path

try:
    import tomllib
except ModuleNotFoundError:  # pragma: no cover
    tomllib = None


def run(cmd: list[str], cwd: Path) -> None:
    print("\n$", " ".join(cmd))
    subprocess.run(cmd, cwd=cwd, check=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="One-command setup and run for koottam-exporter"
    )
    parser.add_argument(
        "--section-id",
        default=None,
        help="Section ID to pass to main.py (prompts if omitted)",
    )
    parser.add_argument(
        "--generate-report",
        action="store_true",
        help="Generate LaTeX report automatically after scraping",
    )
    parser.add_argument(
        "--no-open-dashboard",
        action="store_true",
        help="Do not open generated dashboard HTML in browser",
    )
    return parser.parse_args()


def read_dependencies(pyproject_path: Path) -> list[str]:
    if tomllib is None:
        return ["openpyxl>=3.1.5", "playwright>=1.58.0"]

    with open(pyproject_path, "rb") as f:
        data = tomllib.load(f)

    deps = data.get("project", {}).get("dependencies", [])
    if not deps:
        return ["openpyxl>=3.1.5", "playwright>=1.58.0"]
    return deps


def safe_filename(name: str) -> str:
    normalized = unicodedata.normalize("NFKD", name)
    ascii_name = normalized.encode("ascii", "ignore").decode("ascii")
    ascii_name = re.sub(r"[^a-zA-Z0-9]+", "_", ascii_name)
    return ascii_name.strip("_") or "event"


def read_skip_state(state_file: Path) -> int:
    if not state_file.exists():
        return 0
    try:
        with open(state_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        return int(data.get("dashboard_skip_count", 0))
    except Exception:
        return 0


def write_skip_state(state_file: Path, skip_count: int) -> None:
    with open(state_file, "w", encoding="utf-8") as f:
        json.dump({"dashboard_skip_count": skip_count}, f)


def main() -> int:
    args = parse_args()
    project_root = Path(__file__).resolve().parent
    venv_dir = project_root / ".venv"

    if not venv_dir.exists():
        print("Creating virtual environment...")
        run([sys.executable, "-m", "venv", str(venv_dir)], cwd=project_root)

    python_exe = venv_dir / "Scripts" / "python.exe"
    if not python_exe.exists():
        raise RuntimeError(f"Could not find venv Python: {python_exe}")

    print("Installing project dependencies...")
    deps = read_dependencies(project_root / "pyproject.toml")
    run([str(python_exe), "-m", "pip", "install", "--upgrade", "pip"], cwd=project_root)
    run([str(python_exe), "-m", "pip", "install", *deps], cwd=project_root)

    print("Installing Playwright Chromium...")
    run([str(python_exe), "-m", "playwright", "install", "chromium"], cwd=project_root)

    if args.section_id is None:
        section_id = input("Enter section ID (press Enter to skip): ").strip()
    else:
        section_id = args.section_id.strip()

    main_cmd = [str(python_exe), "main.py"]
    if section_id:
        main_cmd.extend(["--section-id", section_id])

    print("Running scraper...")
    run(main_cmd, cwd=project_root)

    section_safe = safe_filename(section_id) if section_id else ""

    dashboard_name = f"dashboard_{section_safe}.html" if section_safe else "dashboard.html"
    dashboard_path = project_root / dashboard_name
    state_file = project_root / ".run_all_state.json"

    skip_count = read_skip_state(state_file)
    force_open_on_second_skip = False

    if args.no_open_dashboard:
        skip_count += 1
        if skip_count == 1:
            print("Warning: If skipped for a second time, the browser will be opened automatically and continue the process.")
        if skip_count >= 2:
            force_open_on_second_skip = True
            print("Second skip detected. Opening dashboard automatically now.")
            skip_count = 0
        write_skip_state(state_file, skip_count)
    else:
        write_skip_state(state_file, 0)

    should_open_dashboard = (not args.no_open_dashboard) or force_open_on_second_skip

    if should_open_dashboard and dashboard_path.exists():
        print(f"Opening dashboard: {dashboard_path}")
        webbrowser.open(dashboard_path.resolve().as_uri())

    generate_report = args.generate_report
    if args.section_id is None and not args.generate_report:
        generate_report = (
            input("Generate LaTeX report now? (y/N): ").strip().lower() == "y"
        )

    if generate_report:
        report_cmd = [str(python_exe), "generate_report.py"]
        if section_id:
            report_cmd.extend(["--section-id", section_id])
        run(report_cmd, cwd=project_root)

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\nInterrupted by user.")
        raise SystemExit(130)
