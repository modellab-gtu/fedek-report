# fedek-report

A Claude skill that builds a **FEDEK accreditation course file (ders dosyası)** for one undergraduate course and one
semester, as a single bookmarked PDF:

1. Cover page
2. Syllabus (OBS course information package, English and Turkish)
3. Grade sheet, assessment statistics, letter-grade distribution
4. Başarı Değerlendirme Formu
5. For every homework and exam: questions, solutions, best paper, worst paper
6. Ders dönem raporu with survey results, question-wise analysis linked to the course learning outcomes, and a general
   evaluation

Claude reads your course folder, asks only for what you alone know (class hours, exam dates, the marked papers of the
best and worst student, your own remarks), builds a draft for you to check, and then the final PDF.

## Where it runs

Use it in **Claude Code** or in the **Code tab of Claude Desktop**. The report is built on your own computer from your
own files (grade workbook, student papers, Word templates); student names and grades are not uploaded anywhere by the
skill. The ordinary Chat tab cannot open local files or run Word, so the report cannot be built there.

## Requirements

- Microsoft Word (Word files are converted to PDF through Word)
- Python 3 with `python-docx`, `openpyxl`, `matplotlib`, `Pillow`, `pypdf`
- poppler (`pdftotext`, `pdfinfo`, `pdftoppm`, `pdfunite`) and Ghostscript
- The commission's templates (cover page, Başarı Değerlendirme Formu): blank copies are in [`templates/`](templates)

If something is missing, ask Claude to install what the skill needs.

## Install

**Claude Code, one step:**

```
/plugin install fedek-report --marketplace modellab-gtu/fedek-report
```

**Claude Desktop on Windows, Code tab (manual):** copy `plugin/skills/fedek-report` from this repository to
`%USERPROFILE%\.claude\skills\fedek-report\`, restart the app, and type `/` in the Code tab: `fedek-report` should be in
the list.

**Claude Code:** copy the same folder to `~/.claude/skills/fedek-report/`.

## Use

Put the material of one course and term in one folder (grade workbook with final letters, questions and solutions,
student papers, OBS survey PDF, OBS course information package in English and Turkish), start Claude in that folder and
write, for example:

> Prepare the FEDEK report for CHEM 3xx, 2025-2026 Spring. The final PDF goes to ...\FEDEK_ALL_CLASSES.

## Tutorial

[docs/tutorial.pdf](docs/tutorial.pdf): the whole workflow in seven slides.

## What is in the skill

- `plugin/skills/fedek-report/SKILL.md` — contents of the report, workflow, rules, technical notes
- `plugin/skills/fedek-report/reference_build_exam_course.md` — a complete build script of one exam-type course, with all
  personal names replaced by placeholders; Claude adapts it to your course
- `templates/` — the department's blank cover page and assessment form, and its list of required items

The skill was written for the Chemistry Department of Gebze Technical University. Other departments can use it if their
FEDEK commission asks for the same items; tell Claude what differs.
