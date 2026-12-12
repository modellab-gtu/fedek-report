---
name: fedek-report
description: Build a FEDEK accreditation course file (ders dosyası) for one undergraduate course and one semester at GTU Chemistry, as a single combined PDF. Use when a faculty member asks for a FEDEK report, FEDEK ders dosyası, ders sonu raporu, başarı değerlendirme formu, or names a course and term to prepare (for example "now CHEM430 2024 Fall").
---

# FEDEK course report

One combined PDF per undergraduate course per semester. The department only cares about that single PDF; everything else is
intermediate. The instructor decides which course and term to do. Work one course at a time.

## What the PDF contains, in order

1. **Cover** — from the commission template `Ders Dosyası Kapak Sayfası.docx`.
2. **Syllabus** — the OBS course information package (ECTS / AKTS Bilgi Paketi), English then Turkish, valid for that term.
3. **Grade sheet** — every student with ID, name, each assessment score, course grade and final letter; then assessment
   statistics; then a letter-grade page with the scale used, a letter bar chart and a grade histogram.
4. **Başarı Değerlendirme Formu** — commission template filled in: instructor, term, class hours, textbooks, 14 weekly
   topics with dates, exam weights and dates, letter scale with counts.
5. **Per assessment** (each homework, midterm, final, project part): questions, solutions, best paper, worst paper. Each
   student paper starts with a front sheet (assessment, role, student, score).
6. **Ders Dönem Raporu** (term report, Turkish): student counts, statistics table, letter bar chart, OBS survey results,
   question-wise evaluation linked to the course learning outcomes (ÖÇ), general evaluation.

The commission's list of required items and the blank templates (`Ders Dosyası Kapak Sayfası.docx`, `Başarı Değerlendirme Formu.docx`,
`FEDEK-Ders Dosyasi icerigi_kimya.docx`) come from the department's FEDEK commission. Ask the instructor where their copies are (for the first user:
`FEDEK_ALL_CLASSES/FEDEK_Komisyon_Request/`). If they have none, blank copies are in the `templates` folder of the repository
https://github.com/modellab-gtu/fedek-report : the instructor downloads them from there. Read the list of required items once before starting.

## Workflow

1. **Ask which course and term**, and where the course folder and the final-PDF folder are. If a tracking list exists
   (`Fedek_Takip_Listesi.xlsx`), the empty rows are the pending ones.
2. **Read what is in the course folder** before asking for anything. Typical inputs:
   - grade workbook with final letters (the instructor's own Excel);
   - student returns (a Teams download zip: `Submitted files/<STUDENT>/<Assignment>/Version N/<file>`; other faculty may
     have paper scans or another system, so do not assume Teams);
   - Teams grade export from the Grades tab ("Export to Excel"), if the instructor graded in Teams: it has points, due dates
     and the feedback text, where per-question scores are often written;
   - question and solution files per assessment;
   - OBS survey PDFs ("Değerlendirme Form Sonucu"), one per unit the students are registered in;
   - OBS course information package PDFs (EN and TR).
3. **Ask only for what the instructor alone can supply**: class days and hours, exam dates if not on the papers, which
   assessments were not graded, and the marked exam papers (step 5).
4. **Write `<course>/FEDEK/work/build.py`** — one script that produces every component PDF into `<course>/FEDEK/` and then
   the combined PDF. Start from the code block in `reference_build_exam_course.md` in this skill folder (a full working example for a course
   with homeworks, midterm and final) and change every constant, file name and text. Keep a list `OPEN` of items the
   instructor has not confirmed: while it is non-empty the output is `DRAFT_<name>.pdf` in the course's FEDEK folder and
   the general evaluation is highlighted yellow; when empty, the final PDF is written to the final-PDF folder.
5. **Best and worst papers.** Pick the highest and lowest score per assessment. A Teams download holds what students
   uploaded *before* grading, so exam papers from it show no marks. Tell the instructor which students' marked midterm and
   final papers are needed and ask for scans; homework may stay as uploaded. Check each scan for stray pages (blank pages,
   duplicate covers, accidental photos) and sideways pages, and confirm the total written on the paper equals the grade
   sheet.
6. **Build a draft, look at it, report.** Render pages to images and view them: grade sheet, letter page, form, term
   report, the first pages of every best and worst paper. Then tell the instructor what is in it, what you assumed, and
   what you did not check.
7. **On approval**: set `OPEN = []`, build the final PDF, update the tracking list (status and file name; if the
   instructor gives the file's share link, make the file name a hyperlink to it), then ask before deleting the large
   student-returns zip and the build folder. Keep component PDFs, Word files, the script and the marked scans.

## Rules

- **Trust the instructor's Excel.** Assert that it is internally consistent (weights reproduce the recorded grade) and stop
  if not; never silently recompute.
- **Typed final letters are authoritative.** Instructors raise letters for individual students. If two letter lists
  disagree, the higher one is the final one. Never "correct" a letter to the calculated score. State in the report how many
  letters were raised above the scale, without reasons.
- **A recorded score stays even if the per-question marks do not add up to it.** Use the per-question marks for question
  averages and do not mention the difference in the report; tell the instructor.
- **Undergraduate courses only.** Skip make-up "D sınavı" unless told otherwise.
- **Names and IDs**: the commission asks for masking on student papers; the first user chose not to mask. Ask each
  instructor once.
- **Signature**: the cover page needs the instructor's signature. Ask once which they prefer:
  (a) they sign the final PDF themselves afterwards (e.g. in Adobe Acrobat), or
  (b) they give an image of their signature (PNG with a transparent or white background) and the build places it in the
  signature cell of the cover page. Sign the cover only, unless told otherwise. A signature image is personal: keep it in
  the instructor's own folder, never copy it into a shared folder or this skill folder, and never send it anywhere.
  If a template from a previous year carries someone's signature image, remove it.
- **Rebuilding replaces the final PDF.** With option (a) a rebuild wipes the hand-added signature: say so before
  rebuilding a report that is already signed, and remind the instructor to sign again. Small edits that keep the pages
  (such as adding bookmarks) preserve it.
- **Keep the file name and overwrite in place.** Instructors share the final PDF by its OneDrive link and hyperlink the
  file name in the tracking list. Overwriting the existing file keeps that link; deleting and re-creating it, or renaming
  it, breaks the link.
- **Bookmarks**: the combined PDF must be navigable. Give it an outline with one entry per section (cover, syllabus, grade
  sheet, form, term report) and, per assessment, an entry with four children (questions, solutions, best paper, worst
  paper). Combine with `pypdf` (`add_outline_item`), which keeps pages unchanged; `pdfunite` produces no outline.
- **File name**: commission hyphen format, `CHEM 430-Quantum Chemistry-2025-2026-Spring-Name Surname.pdf`.
- **Ungraded assessments are left out** (questions, papers and statistics), with one sentence in the term report.
- **Zero scores**: for homework a 0 is a non-submission and is excluded from statistics; for exams ask or check whether the
  student sat the exam.
- **Question-wise evaluation**: for each exam question give topic, related learning outcome (ÖÇ, from the OBS package),
  full points, class average and success %. Add a table of success per learning outcome (points earned / points available
  over the questions mapped to it). Leave extra-credit questions out of success figures and say so. The topic and ÖÇ
  mapping is your proposal: ask the instructor to check it.
- **General evaluation** is the instructor's voice. Draft factual items (grade range and means, homework vs exams, weakest
  questions, survey score vs university mean) and add the instructor's own points; never finalise it unapproved.
- **Survey**: report the forms together, weighted by number of respondents; give the course score next to the university
  mean, and the highest and lowest items.
- **Private data**: student names, grades and e-mail addresses stay on the instructor's machine. Never send them to an
  outside service.

## Technical notes (Windows + WSL, as on the first user's machine)

- Python 3 with `python-docx`, `openpyxl`, `matplotlib`, `Pillow`, `pypdf`; poppler (`pdftotext -layout`, `pdfinfo`, `pdfunite`,
  `pdftoppm`); Ghostscript. No pandoc or LibreOffice.
- Word to PDF: Word COM through `powershell.exe` (`Documents.Open`, `SaveAs2(path, 17)`). PowerPoint: `SaveAs(path, 32)`.
- An interrupted build can leave a hidden `WINWORD` or `POWERPNT` process that locks `work/build` (`FileExistsError` on the
  next run). Find the windowless process started at build time and stop that one by Id.
- If a component PDF is open in a viewer the build fails with `PermissionError`; ask the instructor to close it.
- Teams zips: file names may be cp437-encoded UTF-8 (decode, then NFC-normalise); student folder names can be in mixed
  case, so match on an ASCII-folded lowercase key. Take the latest `Version N` plus loose files; drop identical uploads.
- Size: downsample large scans with Ghostscript `/ebook`; tablet handwriting stored as vector strokes does not shrink, so
  rasterise those pages at about 120 dpi. Aim for a combined PDF around 30 MB.
- Mathcad `.mcdx` cannot be converted here: ask the instructor to print those parts to PDF.
- Run long builds one at a time. A build piped through `grep` exits 0 even when Python fails: read the output.
- Check the result with asserts in the script (page count of the combined PDF equals the sum of the parts; survey enrolled
  count equals the class size; every best/worst file belongs to the named student).

## Course types met so far

- **Exam course** (homeworks + midterm + final): the reference script.
- **Homework with several parts** (hand solution PDF + Mathcad + Excel): a best/worst paper must reproduce every part
  handed in.
- **Project course without exams** (written report, poster, slides; team uploads; scores from evaluation forms): treat the
  evaluation criteria like exam questions and show every criterion score per student; one team member's upload stands for
  the team. Ask the instructor how evaluators are to be described.
