# Cover Letter Creator

A small CLI that turns a job description into a finished cover letter: it
drafts the text with Claude, builds a `.docx`, and exports a `.pdf`, sanitizing
stray "AI-ish" punctuation (em dashes, curly quotes, ellipses) along the way
so the final file reads like plain, ordinary text regardless of who wrote it.

`python cover_letter.py new` runs the whole pipeline in one shot:

1. Interactive wizard -- paste a job description, enter company/role/
   recipient, pick which of your projects are relevant. Writes a brief JSON.
2. Shells out to `claude -p` (scoped to `Read`/`Write` in this folder only)
   to draft the letter body, using your example letter for structure/tone
   and your voice sample for how you actually talk. Claude writes the draft
   itself -- no copy-pasting.
3. Builds the `.docx`, converts it to `.pdf` via Word (`docx2pdf`), and names
   both files `{year}-{month}-{company}-cover-letter[.N]`.

`python cover_letter.py build --brief <brief.json> --text <draft.txt>` is
also available standalone, e.g. to rebuild after hand-editing a draft.

## Setup

```
pip install -r requirements.txt
```

Requires the `claude` CLI on PATH (for the auto-draft step) and Microsoft
Word installed (for `.docx` -> `.pdf` conversion via `docx2pdf`).

Copy the example config files and fill in your own information -- these are
gitignored so your personal data never gets committed:

```
cp profile.example.json profile.json
cp projects.example.json projects.json
cp example_cover_letter.example.txt example_cover_letter.txt
cp voice_sample.example.txt voice_sample.txt
```

- **`profile.json`** -- your contact info, used in the letter header/signature.
- **`projects.json`** -- projects you might reference, each with `name`,
  `description`, `tags`, and `repo_url`. The wizard scores these against the
  pasted job description by tag overlap and pre-checks the matches.
- **`example_cover_letter.txt`** -- a real letter of yours, used as a style
  reference (structure/formality), not parsed for content.
- **`voice_sample.txt`** -- a few paragraphs in your own unedited words
  (see the prompts in `voice_sample.example.txt`), used so drafts sound like
  you instead of generic AI phrasing.

## Output

Generated briefs, drafts, and final `.docx`/`.pdf` files are written to
`../cover-letters/` (a sibling of this folder), which keeps your actual
application materials out of this repo by default. Point `--output-dir` at
`build` if you want them somewhere else.
