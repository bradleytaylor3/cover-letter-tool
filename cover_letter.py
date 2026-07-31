"""
Cover letter creator.

`python cover_letter.py new` runs the whole pipeline in one shot:
  1. Interactive wizard -- paste a job description, enter company/role,
     pick relevant projects. Writes a brief JSON.
  2. Shells out to `claude -p` (scoped to Read/Write in this folder) to
     draft the letter body, using example_cover_letter.txt as a style
     reference and the brief for content. Claude writes the draft itself.
  3. Automatically builds the .docx, converts it to .pdf, and names both
     files "{year}-{month}-{company}-cover-letter[.N]" -- no manual steps.

`python cover_letter.py build --brief <brief.json> --text <draft.txt>` is
also available standalone, e.g. to rebuild after hand-editing a draft.
"""

import argparse
import json
import re
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx2pdf import convert
from rich.console import Console
from rich.panel import Panel

TOOL_DIR = Path(__file__).resolve().parent
DOC_ROOT = TOOL_DIR.parent
OUTPUT_DIR = DOC_ROOT / "cover-letters"
BRIEFS_DIR = OUTPUT_DIR / "_briefs"
PROFILE_PATH = TOOL_DIR / "profile.json"
PROJECTS_PATH = TOOL_DIR / "projects.json"
EXAMPLE_LETTER_PATH = TOOL_DIR / "example_cover_letter.txt"
VOICE_SAMPLE_PATH = TOOL_DIR / "voice_sample.txt"

# Stray "AI-ish" punctuation to normalize to plain ASCII, regardless of
# whether it came from a human paste or a drafted letter.
SANITIZE_MAP = {
    "—": "-",    # em dash
    "–": "-",    # en dash
    "‘": "'",    # left single quote
    "’": "'",    # right single quote / apostrophe
    "“": '"',    # left double quote
    "”": '"',    # right double quote
    "…": "...",  # ellipsis
    " ": " ",    # non-breaking space
}


def sanitize_text(text: str) -> str:
    for bad, good in SANITIZE_MAP.items():
        text = text.replace(bad, good)
    return text


def slugify(text: str) -> str:
    text = text.strip().lower()
    text = re.sub(r"[^a-z0-9]+", "-", text)
    return text.strip("-")


def load_json(path: Path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def score_project(job_description: str, project: dict) -> int:
    jd = job_description.lower()
    return sum(1 for tag in project.get("tags", []) if tag.lower() in jd)


def cmd_new(args):
    import questionary

    console = Console()
    console.print(Panel("New Cover Letter Brief", style="bold cyan"))

    console.print(
        "[bold]Paste the job description below.[/bold] "
        "When finished, type END on its own line and press Enter.\n"
    )
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    job_description = "\n".join(lines).strip()
    if not job_description:
        console.print("[red]No job description entered, aborting.[/red]")
        sys.exit(1)

    company = questionary.text("Company name:").ask()
    role = questionary.text("Role / job title:").ask()
    if not company or not role:
        console.print("[red]Company and role are required, aborting.[/red]")
        sys.exit(1)
    recipient_name = questionary.text(
        "Recipient name (leave blank for \"Hiring Team\"):"
    ).ask()

    projects = load_json(PROJECTS_PATH) if PROJECTS_PATH.exists() else []
    scored = sorted(
        ((p, score_project(job_description, p)) for p in projects),
        key=lambda pair: pair[1],
        reverse=True,
    )

    selected_projects = []
    if scored:
        choices = [
            questionary.Choice(
                title=p["name"] + (f"  (matched: {s})" if s else ""),
                value=p["name"],
                checked=s > 0,
            )
            for p, s in scored
        ]
        selected_names = questionary.checkbox(
            "Select projects to reference in this letter:", choices=choices
        ).ask() or []
        selected_projects = [p for p in projects if p["name"] in selected_names]

    slug = slugify(company)
    BRIEFS_DIR.mkdir(parents=True, exist_ok=True)
    brief_path = BRIEFS_DIR / f"{slug}-brief.json"
    brief = {
        "company": company,
        "role": role,
        "recipient_name": recipient_name or None,
        "collected_at": datetime.now().isoformat(timespec="seconds"),
        "job_description": job_description,
        "selected_projects": selected_projects,
        "profile_path": str(PROFILE_PATH),
        "example_letter_path": str(EXAMPLE_LETTER_PATH),
    }
    with open(brief_path, "w", encoding="utf-8") as f:
        json.dump(brief, f, indent=2)

    draft_path = BRIEFS_DIR / f"{slug}-draft.txt"
    console.print(f"[dim]Brief saved to {brief_path}[/dim]")

    with console.status("Drafting letter with Claude...", spinner="dots"):
        draft_with_claude(brief_path, draft_path)

    if not draft_path.exists() or not draft_path.read_text(encoding="utf-8").strip():
        console.print(f"[red]Claude did not produce a draft at: {draft_path}[/red]")
        sys.exit(1)

    with console.status("Building docx/pdf...", spinner="dots"):
        docx_path, pdf_path = run_build(brief_path, draft_path)

    console.print(
        Panel(
            f"Draft: {draft_path}\n\nCreated:\n  {docx_path}\n  {pdf_path}",
            title="Cover letter ready",
            style="bold green",
        )
    )


def draft_with_claude(brief_path: Path, draft_path: Path) -> None:
    claude_bin = shutil.which("claude") or "claude"
    voice_note = (
        f" and the voice sample at {VOICE_SAMPLE_PATH} (his own unedited "
        "words -- match his sentence rhythm, word choices, and how directly "
        "he talks about his work; do not lift phrases from it verbatim)"
        if VOICE_SAMPLE_PATH.exists()
        else ""
    )
    prompt = (
        f"Read the cover letter brief JSON at {brief_path}. It contains the "
        "job description, target company, target role, and any selected "
        f"projects. Also read the profile at {PROFILE_PATH}, the style "
        f"reference letter at {EXAMPLE_LETTER_PATH} (structure/formality "
        f"only, not its content or facts){voice_note}.\n\n"
        "Draft the BODY of a cover letter: 2-4 paragraphs, no header, date, "
        "salutation, or signature line (those are added separately by the "
        "build step). Tailor it to the job description, use the example "
        "letter for overall structure/formality but the voice sample for "
        "how it actually sounds -- natural and specific, not generic "
        "AI-cover-letter phrasing -- and naturally reference the selected "
        "projects where relevant. Use only plain ASCII punctuation -- a "
        "plain hyphen -, straight quotes, three periods for an ellipsis. Do "
        "not use em dashes, en dashes, or curly/smart quotes.\n\n"
        "Write the result as plain text, paragraphs separated by a blank "
        f"line, to {draft_path}. Do not modify any other file."
    )
    result = subprocess.run(
        [
            claude_bin,
            "-p", prompt,
            "--allowedTools", "Read Write",
            "--add-dir", str(DOC_ROOT),
        ],
        cwd=str(DOC_ROOT),
        capture_output=True,
        text=True,
    )
    if result.returncode != 0:
        console = Console()
        console.print("[red]Claude invocation failed:[/red]")
        console.print(result.stderr or result.stdout)
        sys.exit(1)


def next_available_paths(output_dir: Path, year: int, month: int, slug: str):
    n = 0
    while True:
        suffix = f".{n}" if n else ""
        base = f"{year:04d}-{month:02d}{suffix}-{slug}-cover-letter"
        docx_path = output_dir / f"{base}.docx"
        pdf_path = output_dir / f"{base}.pdf"
        if not docx_path.exists() and not pdf_path.exists():
            return docx_path, pdf_path
        n += 1


def build_document(
    profile: dict,
    company: str,
    role: str,
    paragraphs: list,
    now: datetime,
    recipient_name: str = None,
) -> Document:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    def add_para(text, size=11, bold=False, space_after=6):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        p.paragraph_format.space_after = Pt(space_after)
        return p

    add_para(profile["name"], size=16, bold=True, space_after=0)
    contact_line = "  |  ".join(
        part
        for part in [
            profile.get("location"),
            profile.get("phone"),
            profile.get("email"),
            profile.get("linkedin"),
        ]
        if part
    )
    add_para(contact_line, size=10.5, space_after=12)

    add_para(now.strftime("%B %d, %Y"), space_after=12)

    add_para(company, space_after=0)
    add_para(f"Re: {role}", space_after=12)

    salutation = f"Dear {recipient_name}," if recipient_name else f"Dear {company} Hiring Team,"
    add_para(salutation, space_after=12)

    for para_text in paragraphs:
        add_para(para_text, space_after=12)

    add_para("Sincerely,", space_after=24)
    add_para(profile["name"], space_after=0)

    return doc


def run_build(brief_path: Path, text_path: Path, output_dir: Path = None):
    if not brief_path.exists():
        raise FileNotFoundError(f"Brief not found: {brief_path}")
    if not text_path.exists():
        raise FileNotFoundError(f"Draft text not found: {text_path}")
    if not PROFILE_PATH.exists():
        raise FileNotFoundError(f"Profile not found: {PROFILE_PATH}")

    brief = load_json(brief_path)
    profile = load_json(PROFILE_PATH)

    raw_text = text_path.read_text(encoding="utf-8")
    clean_text = sanitize_text(raw_text)
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", clean_text) if p.strip()]
    if not paragraphs:
        raise ValueError(f"Draft text is empty: {text_path}")

    company = sanitize_text(brief["company"])
    role = sanitize_text(brief["role"])
    recipient_name = brief.get("recipient_name")
    if recipient_name:
        recipient_name = sanitize_text(recipient_name)

    output_dir = output_dir or OUTPUT_DIR
    output_dir.mkdir(parents=True, exist_ok=True)

    now = datetime.now()
    slug = slugify(company)
    docx_path, pdf_path = next_available_paths(output_dir, now.year, now.month, slug)

    doc = build_document(profile, company, role, paragraphs, now, recipient_name)
    doc.save(docx_path)

    convert(str(docx_path), str(pdf_path))

    return docx_path, pdf_path


def cmd_build(args):
    console = Console()
    try:
        docx_path, pdf_path = run_build(
            Path(args.brief),
            Path(args.text),
            Path(args.output_dir) if args.output_dir else None,
        )
    except (FileNotFoundError, ValueError) as e:
        console.print(f"[red]{e}[/red]")
        sys.exit(1)

    console.print(
        Panel(
            f"Created:\n  {docx_path}\n  {pdf_path}",
            title="Cover letter built",
            style="bold green",
        )
    )


def main():
    parser = argparse.ArgumentParser(description="Cover letter creator")
    sub = parser.add_subparsers(dest="command", required=True)

    new_p = sub.add_parser(
        "new", help="Collect job description, company/role, and project selection into a brief"
    )
    new_p.set_defaults(func=cmd_new)

    build_p = sub.add_parser("build", help="Build the docx/pdf from a brief and drafted text")
    build_p.add_argument("--brief", required=True, help="Path to brief JSON produced by `new`")
    build_p.add_argument("--text", required=True, help="Path to drafted letter body text")
    build_p.add_argument(
        "--output-dir", default=None, help="Override output directory (default: ../cover-letters)"
    )
    build_p.set_defaults(func=cmd_build)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
