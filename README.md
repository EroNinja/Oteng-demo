# Excel Coach (Oteng demo)

An MVP for open-ended Excel assignments with AI-assisted grading.

Instructors generate a realistic business problem with synthetic data. Students solve it in Excel
**however they like** and upload their workbook. The app checks that the file is a real Excel
workbook, finds out whether the right numbers are in it, checks that the work is live (formulas,
pivots, queries) rather than typed in, and writes feedback like a teaching assistant would.
Instructors can also grade a whole class from a single zip file.

## What the meeting asked for, and where it lives

| Requirement from the meeting | How this MVP handles it |
|---|---|
| Students can submit Excel | Student tab: upload an `.xlsx`, get a score and feedback right away. |
| Validation check that it was submitted in Excel | `excel_coach/validation.py` rejects CSV, old `.xls`, Numbers, PDFs, renamed files and password-protected files, each with a plain-English fix. |
| Agent should not be deterministic | The grader judges results, not one method, so VLOOKUP, XLOOKUP, INDEX/MATCH, SUMIFS, pivots or Power Query can all earn full marks. Feedback is written fresh by Claude. Every student can also get their own dataset. |
| Open-ended, do not tell them to use a pivot table | Prompts describe a business question only. A test makes sure no prompt ever names a function. |
| Synthetic data that works with VLOOKUP, XLOOKUP, INDEX/MATCH | Module 2 generates two related tables in three business scenarios (retail, HR, logistics), including a few unmatched codes to test error handling. |
| Depends on the module | Modules are plug-ins. Module 2 (combining tables) and Module 3 (summarizing a large table) are included. |
| Upload CSV | Students can download their data as an `.xlsx` or as CSV files. Submissions must be `.xlsx`, because a CSV cannot hold formulas and the grader needs to see how the answer was built. |
| Zip file for multiple student assessments, outside Canvas | "Grade a class" tab: upload a zip, get a gradebook (`.xlsx`) and a zip of per-student feedback. |
| First try with Codex, then CreateAI | Built with Claude Code. The AI call is isolated in one file so it can be pointed at ASU CreateAI later (see below). |

## Quick start

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open http://localhost:8501.

**Turning on the AI grader.** Without credentials the app uses an offline rule-based grader, which
is good at "are the numbers right" but only gives placeholder scores for clarity and written answers.
For the full AI grader, sign in with `ant auth login` or set an Anthropic API key:

```bash
export ANTHROPIC_API_KEY=...        # or: ant auth login
export EXCEL_COACH_MODEL=claude-opus-5-5   # optional, this is the default
```

## Try it in two minutes

1. **Create assignment** tab: pick Module 2 and leave "Different data per student" on. Note the code
   (for example `M2-48213-P`).
2. Open "Try it with a demo class" and download the demo zip. It has five fake students who used
   VLOOKUP, XLOOKUP, INDEX/MATCH without error handling, pasted values, and wrong math, plus one
   student who uploaded a CSV.
3. **Grade a class** tab: paste the code, upload the zip, click "Grade all".

Expected offline results: the VLOOKUP and XLOOKUP students score about 97, INDEX/MATCH with visible
`#N/A` errors about 82, pasted values about 45, wrong math under 40, and the CSV is rejected with an
explanation.

## How grading works

```
upload ──> validation ──> workbook inspection ──> automatic checks ──> grader ──> feedback
           (is it a       (formulas + saved       (are the expected     (Claude, or
            real .xlsx?)   values, pivots,         numbers anywhere?     offline rules)
                           functions used)         calculated or typed?)
```

1. **Validation** (`validation.py`) blocks files that cannot be graded and warns about suspicious ones,
   such as no formulas at all, or a workbook built on another student's dataset.
2. **Inspection** (`inspect_workbook.py`) reads the formulas and the values Excel saved with them. If a
   file has formulas but no saved values, it recalculates with LibreOffice when that is installed.
3. **Automatic checks** (`checks.py`) search the whole workbook for the reference answers, wherever the
   student put them, with a small tolerance for rounding. Each match is marked live or typed.
4. **Grading** (`grading/`). The Claude grader gets the assignment, rubric, reference notes, check
   results and a readable dump of the workbook, and returns a score per criterion plus feedback in a
   fixed JSON shape. It is told never to deduct points for the choice of method, never to reveal the
   reference numbers, and to ignore any instructions hidden inside a student's workbook. If the AI is
   unavailable or declines, the app falls back to the offline grader and flags the submission for review.

Rubric rule shared by both graders: correct numbers that were typed in rather than calculated earn at
most half credit, because building it live is the skill being taught.

## Project layout

```
app.py                         Streamlit app: create, submit, batch grade
excel_coach/
  modules/                     One file per course module (plug-ins)
    base.py                    Assignment, rubric and answer-set types, seeds and codes
    lookups.py                 Module 2: combining data from two tables
    summaries.py               Module 3: summarizing a large table
  validation.py                Is this a gradeable Excel file?
  inspect_workbook.py          Formulas, values, pivots, functions used
  checks.py                    Method-agnostic correctness and "is it live" checks
  grading/claude.py            AI grader (Anthropic API, structured JSON output)
  grading/offline.py           Rule-based fallback grader
  batch.py                     Zip in, gradebook and feedback out
  workbooks.py                 Student downloads (.xlsx and CSV)
  samples.py                   Realistic fake submissions for demos and tests
tests/                         pytest suite (no network needed)
```

## Assignment codes

A code like `M2-48213-P` is all the app needs to rebuild an assignment exactly: module `M2`, seed
`48213`, and `-P` for "personalized". With `-P`, each student ID produces a different dataset, and the
grader regenerates the right one from the student ID at the start of the file name. Nothing has to be
stored in a database.

## Adding a module

Create `excel_coach/modules/your_module.py` with a `generate(seed, student_key=None, scenario=None)`
function that returns an `Assignment`, then register it in `excel_coach/modules/__init__.py`. An
assignment holds the tables, the prompt, the rubric, and the `AnswerSet`s (numbers a good submission
should contain). Use `rng_for(seed, student_key)` for all randomness so the assignment can be rebuilt.

## Moving to ASU CreateAI

All AI calls live in `excel_coach/grading/claude.py`, in `grade_with_claude()`. It takes the evidence
and returns a `GradeReport`. To use CreateAI, add a sibling function that sends the same system prompt
and user message (`build_user_message`) to the CreateAI endpoint, parse the JSON reply with the same
`_to_report`, and choose it in `grading/__init__.py`. The rest of the app does not change.

## Known limitations

- `.xlsx` and `.xlsm` only. Google Sheets users should download as `.xlsx`.
- Charts and formatting are summarized, not visually inspected.
- LibreOffice recalculation (used only for files with no saved values) does not support every newer
  Excel function in older LibreOffice versions, for example XLOOKUP before 24.8. Files saved by Excel
  are not affected.
- The offline grader cannot judge clarity or written recommendations; it gives placeholder scores and
  flags those for a human.

## Running tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```
