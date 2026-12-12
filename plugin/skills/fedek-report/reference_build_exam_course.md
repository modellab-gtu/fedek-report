# Reference build script (exam-type course)

A complete, working build script of one course with homeworks, a midterm and a final. Student and instructor names are
placeholders. Save the code block below as `build.py` in the course's `FEDEK/work` folder, then adapt every constant, file
name and text to the course at hand.

```python
# REFERENCE ONLY: a complete, working build script of one exam-type course (homeworks + midterm + final), with student and
# instructor names replaced by placeholders. Copy it to <course>/FEDEK/work/build.py and adapt every constant and file name.
# CHEM430 Spring 2026 FEDEK report: every component, then one combined PDF.  Usage: python3 build.py <course>/FEDEK
# Follows Chem430_Fall2024/FEDEK/work/build.py. Spring 2026 is the first term of the required, 4-hour course with the new syllabus.
import os, sys, re, glob, shutil, subprocess, zipfile, collections, statistics as st, warnings, unicodedata
import docx, openpyxl
from PIL import Image
from docx.shared import Pt, Cm
from docx.enum.text import WD_COLOR_INDEX
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
warnings.simplefilter("ignore")

FEDEK = sys.argv[1].rstrip("/"); COURSE = os.path.dirname(FEDEK)
ALL = os.path.join(COURSE, "..", "..", "FEDEK_ALL_CLASSES"); REQ = os.path.join(ALL, "FEDEK_Komisyon_Request")
B = os.path.join(FEDEK, "work", "build"); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
INSTR, TERM, TERM_TR = "<Unvan Ad SOYAD>", "2025-2026 Spring", "2025-2026/Bahar"
TITLE = "CHEM430 Quantum Chemistry, %s" % TERM
NAME = "CHEM 430-Quantum Chemistry-2025-2026-Spring-<Name Surname>.pdf"
CLASS_TIME = "Salı (13:30-15:20), Cuma (08:30-10:20)"                          # instructor
A = ["HW1", "HW2", "HW3", "HW4", "HW5", "HW6", "Midterm", "Final"]            # columns of the grade sheet; HW7-HW9 were not graded
HW = A[:6]; EXAMS = A[6:]
TEAMS = dict(zip(A, HW + ["Midterm Exam", "Final Exam"]))                     # folder / assignment names in Teams
LETTERS = ["AA", "BA", "BB", "CB", "CC", "DC", "DD", "FF"]
W = (0.2, 0.3, 0.5)                                                           # homework average, midterm, final
QM = {"Midterm": [20, 10, 10, 10, 10, 10, 16, 12, 12], "Final": [10, 20, 20, 15, 15, 8, 6, 6, 20]}   # as printed on the papers; final Q9 is extra credit
# items the instructor still has to confirm; a non-empty list keeps the output a DRAFT
OPEN = []
nfc = lambda s: unicodedata.normalize("NFC", s or "")
fold = lambda s: re.sub(r"[^a-z]", "", unicodedata.normalize("NFKD", (s or "").replace("ı", "i").replace("İ", "I")).encode("ascii", "ignore").decode().lower())
tr = lambda x, n=1: ("%.*f" % (n, x)).replace(".", ",")
f2 = lambda x: tr(x, 2)
def run(*a): subprocess.run(list(a), check=True)
def pages(f): return int(re.search(r"Pages:\s+(\d+)", subprocess.check_output(["pdfinfo", f]).decode()).group(1))
P = lambda n: os.path.join(B, n)
F = lambda n: os.path.join(FEDEK, n + ".pdf")
C = lambda *p: os.path.join(COURSE, *p)

# ---------- data: trust the Excel; the typed letters (Sheet1) are the final ones ----------
wb = openpyxl.load_workbook(C("Students_Grades_with_IDs_total_bellcurve_FIXED.xlsx"), data_only=True)
TYPED = {str(r[0]): r[1] for r in wb["Sheet1"].iter_rows(values_only=True) if r[0]}
# relative evaluation: (letter, minimum z-score, equivalent minimum total) from the Settings sheet
SCALE = [(r[0], r[1], r[2]) for r in wb["Settings"].iter_rows(values_only=True) if r[0] in LETTERS]; assert [x[0] for x in SCALE] == LETTERS
num0 = lambda v: float(v or 0)
g = lambda v: int(v) if float(v) == int(v) else round(v, 1)
S = []
for r in wb["Grades"].iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    sc = dict(zip(A, [g(num0(v)) for v in list(r[3:9]) + [r[12], r[13]]])); hwavg = sum(sc[k] for k in HW) / 6
    calc = W[0] * hwavg + W[1] * sc["Midterm"] + W[2] * sc["Final"]
    assert abs(num0(r[14]) - hwavg) < 0.01 and abs(num0(r[15]) - calc) < 0.01, (r[1], calc, r[15])
    S.append(dict(id=str(r[0]), name=nfc(r[1]), hwavg=hwavg, grade=calc, scale_letter=r[17], letter=TYPED[str(r[0])], **sc))
S.sort(key=lambda s: -s["grade"]); N = len(S)
counts = {L: sum(s["letter"] == L for s in S) for L in LETTERS}; assert sum(counts.values()) == N
RAISED = [s for s in S if s["letter"] != s["scale_letter"]]
assert all(LETTERS.index(s["letter"]) == LETTERS.index(s["scale_letter"]) - 1 for s in RAISED)       # typed letters: one step above, never below
def stats(k):
    v = [s[k] for s in S if s[k] or k in EXAMS]          # a homework score of 0 is a non-submission; exams count as taken
    return len(v), st.mean(v), (st.stdev(v) if len(v) > 1 else 0), min(v), max(v)
ST = {k: stats(k) for k in A}
G = [s["grade"] for s in S]
scaletxt = lambda i: ("z ≥ %s  (≥ %s)" % (f2(SCALE[i][1]), tr(SCALE[i][2]))) if i < 7 else "z < %s" % f2(SCALE[6][1])

# ---------- Teams grade export: due dates and the per-question scores written in the feedback column ----------
TE = [r for r in openpyxl.load_workbook(glob.glob(C("CHEM430_Quantum*grades*.xlsx"))[0], data_only=True).active.iter_rows(min_row=3, values_only=True) if r[3]]
DATES = {k: [r[8] for r in TE if r[7] == TEAMS[k]][0].strftime("%d.%m.%Y") for k in HW}        # homework: Teams due date
DATES.update(Midterm="07.04.2026", Final="11.06.2026")       # exam dates: midterm upload file names; date written on the final papers
FIXQ = {"STUDENT D": "0-12-12-3-13-0-2-1-0"}       # instructor, 12.12.2026: the last number was missing in the export
# instructor, 12.12.2026: the hand sum on this paper was wrong (questions add to 61, recorded 71). The recorded score stays;
# the question averages use the per-question scores as marked.
SUMOFF = {"STUDENT E"}
PQ, PQODD, MKN = {"Midterm": [], "Final": []}, [], []        # per-question scores; strings that do not add up; midterm make-up takers
for r in TE:
    name, fb, pts = nfc(r[3]), str(r[11] or ""), r[12]
    if r[7] in ("Midterm Exam", "Final Exam"):
        k = r[7].split()[0]; s, = [x for x in S if x["name"] == name]; assert s[k] == int(pts), (name, k, pts)
    if r[7] == "Midterm Exam":
        if fb.lower().startswith("make"): MKN.append(name); continue        # the make-up paper has other questions
        v = [int(b) for a, b in re.findall(r"Q(\d)\)? ?(\d+)", fb)]; assert len(v) == 9 and sum(v) == int(pts), (name, fb); PQ["Midterm"].append(v)
    if r[7] == "Final Exam":
        fb = FIXQ.get(name, fb); v = [int(x) for x in fb.split("-")]
        if len(v) == 10 and v[-1] == 0: v = v[:-1]
        if len(v) == 9 and (sum(v) == int(pts) or name in SUMOFF): PQ["Final"].append(v)
        else: PQODD.append((name, fb, pts))
assert len(MKN) == 2 and len(PQ["Midterm"]) == N - 2 and len(PQ["Final"]) + len(PQODD) == N
QAVG = {k: [st.mean(v[i] for v in PQ[k]) for i in range(9)] for k in PQ}

# ---------- survey: OBS "Değerlendirme Form Sonucu", one file per unit the students are registered in ----------
num = lambda x: float(x.replace(",", "."))
ROW = re.compile(r"\s(\d(?:,\d+)?)\s+(\d+)\s+(\d(?:,\d+)?)\s+\d+\s+(\d(?:,\d+)?)\s+\d+\s+(\d(?:,\d+)?)\s+\d+\s*$")
SURV = []                                  # (programme, enrolled, respondents, score, rows [no, question, n, course, programme, faculty, university])
for fn in sorted(glob.glob(C("FILE_*.pdf"))):
    t = subprocess.check_output(["pdftotext", "-layout", fn, "-"]).decode()
    assert "Değerlendirme Form Sonucu" in t and "CHEM430" in t and "2025-2026 Bahar" in t, fn
    enr, ns, sc = re.search(r"\s(\d+)/(\d+)/(\d(?:,\d+)?)\s*$", t, re.M).groups(); SV = []
    for line in t.split("II.Ders", 1)[1].splitlines():
        m = ROW.search(line)
        if m:
            no, q = re.match(r"\s*(\d*)\s*(.*?)\s*$", line[:m.start() + 1]).groups()
            SV.append([no, q, int(m.group(2))] + [num(m.group(i)) for i in (1, 3, 4, 5)])
        elif line.strip() and SV and not SV[-1][1].startswith("Toplam") and not re.match(r"\s*(No\s|III\.)", line): SV[-1][1] += " " + line.strip()
    assert sum(r[1].startswith("Toplam") for r in SV) >= 1, (fn, SV)
    SURV.append((re.search(r"Programı\s+(.+)", t).group(1).strip(), int(enr), int(ns), num(sc), SV))
SURV.sort(key=lambda x: -x[1]); NS = sum(x[2] for x in SURV); assert sum(x[1] for x in SURV) == N, [x[:3] for x in SURV]
assert all(x[4][i][1] == r[1] for x in SURV for i, r in enumerate(SURV[0][4]))
SVW = [[r[0], r[1], sum(x[2] * x[4][i][3] for x in SURV) / NS, r[6]] for i, r in enumerate(SURV[0][4])]      # weighted by respondents
TI = [r[1].startswith("Toplam") for r in SVW].index(True)                 # first total row: course / instructor items
ITEMS = [r for r in SVW if not r[1].startswith("Toplam")]

# ---------- docx helpers ----------
def settext(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]: r.text = ""
    else: p.add_run(text)
def distinct(row):
    out = []
    for c in row.cells:
        if all(c._tc is not o._tc for o in out): out.append(c)
    return out
def grid(d, head, body, widths=None, size=9):
    t = d.add_table(rows=1, cols=len(head)); t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, head):
        c.text = ""; r = c.paragraphs[0].add_run(str(h)); r.bold = True; r.font.size = Pt(size)
    for row in body:
        for c, v in zip(t.add_row().cells, row):
            c.text = ""; c.paragraphs[0].add_run(str(v)).font.size = Pt(size)
    if widths:
        t.autofit = False
        for row in t.rows:
            for c, w in zip(row.cells, widths): c.width = Cm(w)
    return t
def doc(title, sub=None):
    d = docx.Document(); d.styles["Normal"].font.size = Pt(11)
    d.add_heading(TITLE, level=1); d.add_heading(title, level=2)
    if sub: d.add_paragraph(sub)
    return d
def letterbars(ax, ylabel, title):
    bars = ax.bar(LETTERS, [counts[L] for L in LETTERS], color="#4472c4")
    for b in bars:
        if b.get_height(): ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.05, int(b.get_height()), ha="center")
    ax.set_ylabel(ylabel); ax.set_title(title, fontsize=10)
    ax.set_ylim(0, max(counts.values()) + 1); ax.spines[["top", "right"]].set_visible(False)

# ---------- 3: grade sheet ----------
with PdfPages(F("3_notlar_carsaf")) as pdf:
    fig = plt.figure(figsize=(11.69, 8.27)); ax = fig.add_axes([0.03, 0.06, 0.94, 0.85]); ax.axis("off")
    ax.set_title(TITLE + "\nGrade Sheet (Not Çizelgesi)", fontsize=13, weight="bold")
    head = ["#", "Student ID", "Name"] + HW + ["HW avg\n%20", "Midterm\n%30", "Final\n%50", "Grade", "Letter"]
    body = [[i + 1, s["id"], s["name"]] + [s[k] for k in HW] + ["%.1f" % s["hwavg"], "%s%s" % (s["Midterm"], "*" if s["name"] in MKN else ""), s["Final"],
             "%.1f" % s["grade"], s["letter"]] for i, s in enumerate(S)]
    t = ax.table(cellText=body, colLabels=head, cellLoc="center", bbox=[0, 0, 1, 0.98],
                 colWidths=[.03, .11, .22] + [.05] * 6 + [.07, .07, .06, .07, .06])
    t.auto_set_font_size(False); t.set_fontsize(8)
    for c in range(len(head)): t[0, c].set_facecolor("#dddddd")
    fig.text(0.03, 0.02, "Grade = 0.20·(average of homeworks 1-6) + 0.30·Midterm + 0.50·Final. A homework score of 0 means the homework was not submitted. "
             "* midterm make-up exam.\nLetters are the final letters entered by the instructor (relative evaluation, see the next pages).", fontsize=8)
    pdf.savefig(fig); plt.close(fig)

    fig = plt.figure(figsize=(11.69, 8.27)); ax = fig.add_axes([0.1, 0.35, 0.8, 0.5]); ax.axis("off")
    ax.set_title(TITLE + "\nAssessment statistics", fontsize=13, weight="bold")
    sb = [[k, DATES[k], ST[k][0], "%.1f" % ST[k][1], "%.1f" % ST[k][2], ST[k][3], ST[k][4]] for k in A]
    sb.append(["Course grade", "", N, "%.1f" % st.mean(G), "%.1f" % st.stdev(G), "%.1f" % min(G), "%.1f" % max(G)])
    t2 = ax.table(cellText=sb, colLabels=["Assessment", "Date (homework: due date)", "Submitted / taken", "Mean", "Std. dev.", "Min", "Max"],
                  cellLoc="center", bbox=[0, 0, 1, 0.95])
    t2.auto_set_font_size(False); t2.set_fontsize(9)
    for c in range(7): t2[0, c].set_facecolor("#dddddd")
    fig.text(0.1, 0.3, "Homework statistics are over submitted work only. Homeworks 7-9 were assigned but not graded and are not part of the course grade.", fontsize=9)
    pdf.savefig(fig); plt.close(fig)

    fig = plt.figure(figsize=(8.27, 11.69))
    fig.suptitle(TITLE + "\nDers Harf Notu Başarı Bilgisi (Letter Grade Information)", fontsize=13, weight="bold", y=0.96)
    ax = fig.add_axes([0.12, 0.70, 0.76, 0.19]); ax.axis("off")
    t = ax.table(cellText=[[L, scaletxt(i), counts[L], "%.0f%%" % (100 * counts[L] / N)] for i, L in enumerate(LETTERS)] + [["Total", "", N, "100%"]],
                 colLabels=["Letter", "Relative scale: z-score (course grade)", "Students", "Share"], cellLoc="center", loc="center",
                 colWidths=[.15, .45, .2, .2])
    t.auto_set_font_size(False); t.set_fontsize(9); t.scale(1, 1.3)
    for c in range(4): t[0, c].set_facecolor("#dddddd")
    if RAISED:
        fig.text(0.12, 0.665, "Final letters as entered in OBS. For %d students the instructor raised the letter one step above the scale:\n%s."
                 % (len(RAISED), "; ".join("%.1f → %s" % (s["grade"], s["letter"]) for s in RAISED)), fontsize=8)
    letterbars(fig.add_axes([0.12, 0.38, 0.76, 0.23]), "Number of students", "Letter grade distribution")
    ax = fig.add_axes([0.12, 0.07, 0.76, 0.22])
    ax.hist(G, bins=range(0, 101, 10), color="#4472c4", edgecolor="white")
    ax.set_xticks(range(0, 101, 10)); ax.set_xlabel("Course grade (0-100)"); ax.set_ylabel("Number of students")
    ax.set_title("Course grade histogram (mean %.1f, std. dev. %.1f, n = %d)" % (st.mean(G), st.stdev(G), N), fontsize=10)
    ax.spines[["top", "right"]].set_visible(False)
    pdf.savefig(fig); plt.close(fig)

# ---------- 1: cover ----------
d = docx.Document(os.path.join(REQ, "Ders Dosyası Kapak Sayfası.docx"))
for row, v in zip(d.tables[1].rows, ["QUANTUM CHEMISTRY", "CHEM 430", TERM.upper(), INSTR, None, "12/12/2026", None]):
    if v: settext(row.cells[2], v)
d.save(P("1_Kapak.docx"))

# ---------- 2: syllabus = OBS course information package of the new (required, 4-hour) course, English then Turkish ----------
run("pdfunite", C("Ders_Bilgi_Pakerti_OBS_EN.pdf"), C("Ders_Bilgi_Pakerti_OBS_TR.pdf"), F("2_syllabus_ECTS_EN_TR"))

# ---------- 4: Başarı Değerlendirme Formu (weekly topics of the OBS package) ----------
TOPICS = ["Klasik parçacık tanımı: hareket denklemi, klasik harmonik osilatör. Klasik dalga tanımı: dalga çeşitleri, elektromanyetik dalgalar, polarizasyon, girişim",
          "Kuantum mekaniğinin kökenleri: siyah cisim ışıması, ısı kapasitesi, fotoelektrik etki. Dalga-parçacık ikiliği: De Broglie dalgaları, çift yarık deneyi, Bohr atom modeli",
          "Dalga fonksiyonları: zamana bağlı/bağımsız Schrödinger denklemi, olasılık yoğunluğu, ortogonalite ve normallik",
          "Operatörler ve gözlemlenebilirler: Hermitian operatörler, süperpozisyon ve beklenen değerler, belirsizlik ilkesi, postulatlar",
          "Öteleme hareketi: serbest parçacık, 1B, 2B ve 3B kutuda parçacık, dejenerelik, kuantum tünelleme",
          "Titreşim hareketi: kuantum harmonik osilatörü, titreşim enerji düzeyleri ve dalga fonksiyonları",
          "Titreşim spektroskopisi ve normal modlar: anharmoniklik, temel, üst harmonik ve kombinasyon bantları",
          "Ara sınav (%s). Dönme hareketi: açısal momentum, halkadaki parçacık, dönme spektroskopisi" % DATES["Midterm"],
          "Atomik yapı ve spektrumlar: hidrojen benzeri sistemler, terim sembolleri, spin-yörünge etkileşimi, Hund kuralları, seçim kuralları",
          "Moleküler yapı: Born-Oppenheimer yaklaşımı, değerlik bağ teorisi, moleküler orbital teorisi",
          "Moleküler Hamilton: Hartree çarpımı, Slater ve Gauss tipi orbitaller, antisimetri ilkesi, SCF ve varyasyon ilkesi; elektronik spektrumlar",
          "İstatistiksel termodinamik: Boltzmann dağılımı, moleküler bölüşüm fonksiyonları",
          "İstatistiksel termodinamik: moleküler enerjiler, kanonik topluluk",
          "İstatistiksel termodinamik: iç enerji ve entropi, türev fonksiyonlar"]
# shortcut: Tuesday - Friday of each teaching week counted from 17.02.2026 (midterm 07.04.2026 = week 8 of the package); public holidays not marked
import datetime
WEEKS = ["%s - %s" % ((datetime.date(2026, 2, 17) + datetime.timedelta(7 * i)).strftime("%d.%m"),
                      (datetime.date(2026, 2, 20) + datetime.timedelta(7 * i)).strftime("%d.%m.%Y")) for i in range(14)]
assert WEEKS[7].startswith("07.04")
d = docx.Document(os.path.join(REQ, "Başarı Değerlendirme Formu.docx"))
t = d.tables[0]; aux_done = False
for row in t.rows:
    cs = distinct(row); lab = cs[0].text.strip()
    if lab.startswith("Unvanı"): settext(cs[-1], INSTR)
    elif lab.startswith("Bölümü"): settext(cs[-1], "Kimya Bölümü")
    elif "DÖNEM" in lab: settext(cs[-1], TERM)
    elif "KODU" in lab: settext(cs[-1], "CHEM 430 Quantum Chemistry")
    elif "SAATLERİ" in lab: settext(cs[1], CLASS_TIME)
    elif lab == "DERS KİTABI": settext(cs[-1], "Quantum Chemistry, 7th ed. by Ira N. Levine, Pearson, 2014")
    elif lab.startswith("YARDIMCI") and not aux_done:
        settext(cs[-1], "Atkins' Physical Chemistry, 11th ed.; Quantum Chemistry, 2nd ed. by Donald A. McQuarrie"); aux_done = True
t = d.tables[1]
for i in range(14): settext(t.rows[i + 1].cells[1], WEEKS[i]); settext(t.rows[i + 1].cells[2], TOPICS[i])
settext(t.rows[16].cells[1], DATES["Final"]); settext(t.rows[16].cells[2], "Final Sınavı")
grid(d, ["Examination", "Contribution", "Date"],
     [["Homework 1-6 (average)", "20%", "%s - %s" % (DATES["HW1"], DATES["HW6"])], ["Midterm", "30%", DATES["Midterm"]], ["Final", "50%", DATES["Final"]]], size=10)
d.add_paragraph()
d.add_paragraph("Harf notları bağıl değerlendirme ile aşağıdaki bareme göre verilmiştir.")
grid(d, ["Harf Notu", "z-puanı (başarı notu)", "Öğrenci sayısı"], [[L, scaletxt(i), counts[L]] for i, L in enumerate(LETTERS)], size=10)
d.save(P("4_basari_degerlendirme_formu.docx"))

# ---------- 5: assessments ----------
ZIPS = glob.glob(C("OneDrive_*.zip")); big = zipfile.ZipFile(ZIPS[0]) if ZIPS else None
def fix(i):
    n = i.filename
    if not i.flag_bits & 0x800:
        try: n = n.encode("cp437").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError): pass
    return nfc(n)
ENT = {fix(i): i for i in big.infolist() if not i.is_dir()} if big else {}
ZN = {fold(n.split("/")[1]): n.split("/")[1] for n in ENT}          # Teams writes some names in mixed case
assert not big or all(fold(s["name"]) in ZN for s in S), [s["name"] for s in S if fold(s["name"]) not in ZN]
SHOW = (".pdf", ".jpg", ".jpeg", ".png", ".docx")
def submission(student, folder):
    """Files of the latest version plus files lying directly in the assignment folder; {} when the download has none."""
    vers, loose = collections.defaultdict(dict), {}
    for n, i in ENT.items():
        p = n.split("/")
        if len(p) < 4 or p[1] != ZN[fold(student)] or p[2] != folder: continue
        if len(p) == 4: loose[p[3]] = i
        elif p[3].startswith("Version"): vers[p[3]]["/".join(p[4:])] = i
    out = dict(vers[max(vers, key=lambda v: int(v.split()[-1]))]) if vers else {}
    out.update(loose); return out
def picks(sub):                              # identical uploads once
    seen, out = set(), []
    for ext in SHOW:
        for n in sorted(sub):
            if n.lower().endswith(ext) and sub[n].CRC not in seen: seen.add(sub[n].CRC); out.append(n)
    return out
def shrink(src, dst):                       # scanned papers: downsample images so the report stays a sendable size
    if os.path.getsize(src) > 5e6: run("gs", "-q", "-sDEVICE=pdfwrite", "-dPDFSETTINGS=/ebook", "-dNOPAUSE", "-dBATCH", "-sOutputFile=" + dst, src)
    else: shutil.copyfile(src, dst)
SIDEWAYS = {}     # (student, assessment) -> degrees counter-clockwise
# exam papers scanned by the instructor after marking: tag -> (file in work/graded, student it must belong to, junk pages to drop)
GRADED = {"midterm_best": ("midterm_best.pdf", "STUDENT A", [9]),     # page 9 is blank
          "midterm_worst": ("midterm_worst.pdf", "STUDENT B", [1]),      # page 1 is the same cover scanned before marking
          "final_best": ("final_best.pdf", "STUDENT C", []),
          "final_worst": ("final_worst.pdf", "STUDENT B", [])}
NOFILE, JOBS = [], []        # papers with no file in the download; (output component, [parts in the build folder, as pdf names])
def paper(comp, tag, title, role, s, key, note0=""):
    """Front sheet + every part handed in."""
    sub = submission(s["name"], TEAMS[key]) if big else {}; parts = [tag + "_sheet.pdf"]
    if tag in GRADED:
        g, who, drop = GRADED[tag]; assert fold(who) == fold(s["name"]), (tag, who, s["name"])
        src = os.path.join(os.path.dirname(os.path.abspath(__file__)), "graded", g); keep = [str(p) for p in range(1, pages(src) + 1) if p not in drop]
        run("gs", "-q", "-sDEVICE=pdfwrite", "-dNOPAUSE", "-dBATCH", "-sPageList=" + ",".join(keep), "-sOutputFile=" + P(tag + "_paper0.pdf"), src)
        assert pages(P(tag + "_paper0.pdf")) == len(keep); parts.append(tag + "_paper0.pdf")
    for j, n in enumerate([] if tag in GRADED else picks(sub)):
        ext = os.path.splitext(n)[1].lower(); raw = P("%s_raw%d%s" % (tag, j, ext)); open(raw, "wb").write(big.read(sub[n]))
        out = P("%s_paper%d.pdf" % (tag, j))
        if ext == ".docx": os.rename(raw, out[:-4] + ".docx")      # converted with the other Word files below
        elif ext == ".pdf":
            shrink(raw, out); os.remove(raw)
            if (s["name"], key) in SIDEWAYS:                       # scan handed in sideways: turn the pages upright
                run("pdftoppm", "-r", "120", "-jpeg", out, P(tag + "_rot"))
                ims = [Image.open(x).rotate(SIDEWAYS[(s["name"], key)], expand=True) for x in sorted(glob.glob(P(tag + "_rot-*.jpg")))]
                assert len(ims) == pages(out); ims[0].save(out, save_all=True, append_images=ims[1:], resolution=120)
        else:
            im = Image.open(raw).convert("RGB"); im.thumbnail((2000, 2000)); im.save(out, resolution=200); os.remove(raw)
        parts.append("%s_paper%d.pdf" % (tag, j))
    if len(parts) == 1:
        NOFILE.append((key, role, s["name"]))
        note = "No file of this submission is in the Teams download of the class; only the recorded score is available."
    elif tag in GRADED: note = "The student's exam paper follows this page, as marked by the instructor."
    else: note = "The student's submitted work follows this page, as handed in on Teams."
    d = doc("%s: %s" % (title, role))
    t = d.add_table(rows=0, cols=2); t.style = "Table Grid"
    for k, v in [("Assessment", title), ("Paper", role), ("Student", s["name"]), ("Score", "%g / 100" % s[key])]:
        c = t.add_row().cells; c[0].text = k; c[1].text = str(v)
    d.add_paragraph(); d.add_paragraph(note + note0)
    d.save(P(tag + "_sheet.docx")); JOBS.append((comp, parts))
def choose(key, sign):                       # sign -1: highest score, +1: lowest; prefer a paper whose file is in the download
    o = sorted([s for s in S if s[key] or key in EXAMS], key=lambda s: (sign * s[key], sign * s["grade"]))
    w = [s for s in o if picks(submission(s["name"], TEAMS[key]))]
    return (w or o)[0], o[0]
HWT = dict({k: "Homework " + k[2:] for k in HW}, Midterm="Midterm", Final="Final exam")
LET = dict(zip(A, "abcdefgh"))
comp = lambda k, n, what: "5_%s%d_%s_%s" % (LET[k], n, k.lower(), what)
BW, SUBST = {}, []
for k in A:
    BW[k] = []
    for n, what, role, sign in ((3, "best", "highest score", -1), (4, "worst", "lowest score", 1)):
        tag = "%s_%s" % (k.lower(), what)
        s, ext = choose(k, sign); note0 = ""
        if k == "Midterm" and s["name"] in MKN: note0 = " This student sat the midterm make-up exam; its questions and solutions follow the regular paper in the two preceding parts."
        if s[k] != ext[k]:
            SUBST.append((k, what, s["name"], s[k], ext["name"], ext[k]))
            note0 = (" The %s of this assessment is %g (%s); no file of that submission is in the Teams download, so the paper with the "
                     "next score that is available is shown." % (role, ext[k], ext["name"]))
        BW[k].append((s["name"], s[k])); paper(comp(k, n, what), "%s_%s" % (k.lower(), what), HWT[k], role, s, k, note0)
# questions and solutions: (source file, name in the build folder); docx are converted, pdf copied
def stage(src, name):
    ext = os.path.splitext(src)[1].lower(); shutil.copyfile(src, P(name + ext)); return name + ".pdf"
QS_SRC = {
    "HW1": ([C("HW1", "HW1.docx")], [C("HW1", "HW1_solns.pdf")]),
    "HW2": ([C("HW2", "HW2.docx")], [C("HW2", "HW2_solns.pdf")]),
    "HW3": ([C("HW3", "HW3.docx")], [C("HW3", "HW3_questions_and_solns.docx")]),
    "HW4": ([C("HW4", "HW4.docx")], [C("HW4", "HW4_solns.pdf")]),
    "HW5": ([C("HW5", "HW5.docx")], [C("HW5", "HW5_solns.pdf")]),
    "HW6": ([C("HW6", "HW6.docx")], [C("HW6", "HW6_solns.docx")]),
    # the make-up paper (two students) follows the regular paper
    "Midterm": ([C("midterm", "Chem430_Midterm_Spring2026.docx"), C("midterm", "Chem430_Midterm_Spring2026_Makeup.docx")],
                [C("midterm", "Chem430_Midterm_Spring2026_solns.docx"), C("midterm", "Chem430_Midterm_Spring2026_Makeup_solns.docx")]),
    "Final": ([C("Final", "Chem430_Final_Spring2026_Exam_v2.pdf")], [C("Final", "Chem430_Final_Spring2026_Solutions_v2.pdf")])}
for k, (qs, ss) in QS_SRC.items():
    JOBS.append((comp(k, 1, "questions"), [stage(q, "%s_q%d" % (k.lower(), i)) for i, q in enumerate(qs)]))
    JOBS.append((comp(k, 2, "solutions"), [stage(s, "%s_s%d" % (k.lower(), i)) for i, s in enumerate(ss)]))

# ---------- 6: Ders Dönem Raporu ----------
d = docx.Document(); d.styles["Normal"].font.size = Pt(11)
for s in ["CHEM430-Quantum Chemistry", "(KİM430-Kuantum Kimyası)", TERM_TR, "Ders Sonu Raporu"]:
    p = d.add_paragraph(); p.alignment = 1; p.add_run(s).bold = True
d.add_paragraph("Gebze Teknik Üniversitesi Kimya Bölümü tarafından zorunlu ders olarak verilen bu derse ait ders sonu raporu aşağıda verilmiştir. "
                "Ders haftada 4 saat olarak Salı (13:30-15:20) ve Cuma (08:30-10:20) günleri işlenmiştir.")
d.add_heading("1. Öğrenci Sayıları", level=2)
grid(d, ["Öğrenci Sayıları", "Sayı"], [["Derse kayıtlı öğrenci", N], ["Ara sınava giren (mazeret sınavı dahil)", ST["Midterm"][0]],
                                         ["Ara sınav mazeret sınavına giren", len(MKN)], ["Final sınavına giren", ST["Final"][0]],
                                         ["Altı ödevin tamamını teslim eden", sum(all(s[k] for k in HW) for s in S)],
                                         ["OBS ders değerlendirme anketini dolduran", "%d (%d öğrenciden)" % (NS, N)]], size=10)
d.add_paragraph()
d.add_paragraph("Öğrencilere dönem başında ders içeriği, döneme yayılmış ders programı ve değerlendirme yöntemi hakkında bilgi verilmiştir. "
                "Başarı notu altı ödevin (Ödev 1-6) ortalamasının %20'si, ara sınavın %30'u ve final sınavının %50'si esas alınarak hesaplanmıştır. "
                "Ara sınava mazereti nedeniyle giremeyen iki öğrenci için mazeret sınavı yapılmıştır. Dönem içinde verilen Ödev 7-9 notlandırılmamış "
                "ve başarı notuna dahil edilmemiştir.")
d.add_heading("2. Ölçme ve Değerlendirme İstatistikleri", level=2)
nm = {"Midterm": "Ara sınav", "Final": "Final"}
grid(d, ["Ölçüt", "Tarih", "Katılan", "Ortalama", "Std. sapma", "En düşük", "En yüksek"],
     [[nm.get(k, k.replace("HW", "Ödev ")), DATES[k], ST[k][0], tr(ST[k][1]), tr(ST[k][2]), ST[k][3], ST[k][4]] for k in A] +
     [["Başarı notu", "", N, tr(st.mean(G)), tr(st.stdev(G)), tr(min(G)), tr(max(G))]], size=9)
d.add_paragraph()
d.add_paragraph("Ödev tarihleri teslim tarihleridir; ödev istatistikleri teslim edilen ödevler üzerinden hesaplanmıştır. Harf notu dağılımı: "
                + ", ".join("%d %s" % (counts[L], L) for L in LETTERS if counts[L]) + ". Harf notları bağıl değerlendirme ile not çizelgesinde verilen "
                "bareme göre belirlenmiş, %d öğrencinin harf notu öğretim üyesi tarafından baremin bir üst harfine yükseltilmiştir." % len(RAISED))
fig, ax = plt.subplots(figsize=(6.5, 2.8)); letterbars(ax, "Öğrenci sayısı", "Harf notu dağılımı")
fig.tight_layout(); fig.savefig(P("letters.png"), dpi=200); plt.close(fig)
d.add_picture(P("letters.png"), width=Cm(14)); d.paragraphs[-1].alignment = 1
d.add_heading("3. Ders Değerlendirme Anket Sonuçları", level=2)
d.add_paragraph("Dersi alan %d öğrencinin %d tanesi OBS ders değerlendirme anketini doldurmuştur." % (N, NS))
grid(d, ["No", "Soru", "Ders ort.", "Üniversite ort."], [[r[0], r[1], f2(r[2]), f2(r[3])] for r in SVW], widths=[1, 10.5, 2.8, 2.2], size=8)
d.add_paragraph()
hi = max(ITEMS, key=lambda r: r[2]); lo = min(ITEMS, key=lambda r: r[2])
d.add_paragraph("Ders ve öğretim elemanı değerlendirmesinin genel puanı 5 üzerinden %s'dir (üniversite ortalaması %s). En yüksek puanlı madde: "
                "\"%s\" (%s); en düşük puanlı madde: \"%s\" (%s)." % (f2(SVW[TI][2]), f2(SVW[TI][3]), hi[1], f2(hi[2]), lo[1], f2(lo[2])))
d.add_heading("4. Soru Bazlı Değerlendirme", level=2)
d.add_paragraph("Ölçme araçlarının ders öğrenim çıktıları (ÖÇ) ile ilişkisi aşağıda verilmiştir. ÖÇ1: Kuantum mekaniğinin çalışma prensipleri "
                "hakkında genel bilgileri açıklama; ÖÇ2: Klasik fiziğin başarısız olduğu mikroskobik düzeyde kuantum mekaniğinin başarısını anlama; "
                "ÖÇ3: İleri düzeyde matematiksel işlemleri kimyasal sistemlere uygulama. Bu öğrenim çıktılarının program çıktıları ile ilişkisi ders "
                "bilgi paketinde verilmiştir.")
HW6_TOPIC = "Siyah cisim ışıması, De Broglie dalga boyu, Schrödinger denklemi, karmaşık sayılar, operatörler ve özfonksiyonlar"
HWT_TR = [("Klasik harmonik hareket: diferansiyel denklemin sinüs, kosinüs ve üstel çözümleri", "ÖÇ3"),
          ("Harmonik hareket: hız, momentum, kinetik ve potansiyel enerji, Hamiltonyen", "ÖÇ1, ÖÇ3"),
          ("Operatörler, özfonksiyonlar ve dalga fonksiyonları üzerine problemler", "ÖÇ1, ÖÇ3"),
          ("Tek boyutlu kutudaki parçacık: olasılık, en olası konum, beklenen değerler", "ÖÇ1, ÖÇ3"),
          ("Kuantum harmonik osilatör: sıfır noktası enerjisi, izotop kayması, titreşim spektrumu", "ÖÇ1, ÖÇ2"),
          (HW6_TOPIC, "ÖÇ1, ÖÇ2, ÖÇ3")]
grid(d, ["Ölçme aracı", "Konu", "İlgili ÖÇ", "Ortalama"], [["Ödev %d" % (i + 1), t, o, tr(ST[HW[i]][1])] for i, (t, o) in enumerate(HWT_TR)],
     widths=[2.2, 9.8, 2.2, 2.2], size=9)
QT = {"Midterm": [("Kuantum mekaniğinin temel özellikleri (doğru/yanlış)", "ÖÇ1, ÖÇ2"), ("Operatör ve fonksiyon ayrımı", "ÖÇ3"),
                  ("Fotoelektrik olay: elektronun kinetik enerjisi ve hızı", "ÖÇ2"), ("Özfonksiyon ve özdeğer", "ÖÇ3"),
                  ("Operatörlerin komütatörü", "ÖÇ3"), ("Hidrojen atomunda elektronik geçişin dalga boyu", "ÖÇ2"),
                  ("H2O titreşim spektrumu: modlar, üst harmonik ve kombinasyon bantları, izotop etkisi", "ÖÇ1, ÖÇ2"),
                  ("Sonlu bariyerli kutu: dalga fonksiyonu çizimi, enerji düzeyleri, tünelleme", "ÖÇ1, ÖÇ2"),
                  ("Kutudaki parçacık: beklenen değer ve olasılık integrallerinin yazılması", "ÖÇ1, ÖÇ3")],
      "Final": [("Halka üzerindeki parçacık", "ÖÇ1, ÖÇ3"), ("Dönme-titreşim spektroskopisi", "ÖÇ1, ÖÇ2"),
                ("Terim sembolleri", "ÖÇ1"), ("İzotermal genleşmede entropi değişimi (istatistiksel termodinamik)", "ÖÇ1, ÖÇ3"),
                ("Moleküler bölüşüm fonksiyonu ve Boltzmann popülasyonları", "ÖÇ1, ÖÇ3"), ("LCAO moleküler orbitallerde ortonormallik", "ÖÇ3"),
                ("Kuantum kimyasında baz setleri", "ÖÇ1"), ("Elektron korelasyonu ve teori düzeyi", "ÖÇ1"),
                ("İstatistiksel mekanik toplulukları (ek puan)", "ÖÇ1")]}
for k in ("Midterm", "Final"):
    d.add_paragraph()
    grid(d, ["%s" % nm[k], "Konu", "İlgili ÖÇ", "Tam puan", "Ortalama", "Başarı %"],
         [["S%d" % (i + 1), QT[k][i][0], QT[k][i][1], QM[k][i], tr(QAVG[k][i]), "%.0f" % (100 * QAVG[k][i] / QM[k][i])] for i in range(9)],
         widths=[1.5, 7.3, 2.2, 1.7, 2.2, 2.0], size=9)
    extra = ("Soru tam puanlarının toplamı %d puandır; sınav notu 100 üzerinden kaydedilmiştir. " % sum(QM[k]) if k == "Midterm" else
             "İlk sekiz soru 100 puandır; 9. soru zorluk düzeyi bilinçli olarak yüksek tutulmuş bir ek puan sorusudur ve başarı değerlendirmesinde dikkate alınmamıştır. ")
    d.add_paragraph("%s sınavına giren %d öğrencinin ortalaması %s, en düşük not %d, en yüksek not %d olmuştur. %sSoru ortalamaları, soru bazlı "
                    "puanları kayıtlı %d öğrenci üzerinden hesaplanmıştır%s." % (nm[k], ST[k][0], tr(ST[k][1]), ST[k][3], ST[k][4], extra, len(PQ[k]),
                    " (mazeret sınavına giren iki öğrenci farklı sorular yanıtlamıştır)" if k == "Midterm" else ""))
# success per learning outcome: points earned / points available over the questions mapped to it (final Q9, extra credit, left out)
OC = collections.OrderedDict((o, [0.0, 0.0, []]) for o in ("ÖÇ1", "ÖÇ2", "ÖÇ3"))
for k in ("Midterm", "Final"):
    for i in range(8 if k == "Final" else 9):
        for o in QT[k][i][1].split(", "): OC[o][0] += QAVG[k][i]; OC[o][1] += QM[k][i]; OC[o][2].append("%s S%d" % (nm[k], i + 1))
d.add_paragraph()
grid(d, ["Öğrenim çıktısı", "İlgili sorular", "Toplam tam puan", "Başarı %"], [[o, ", ".join(v[2]), "%d" % v[1], "%.0f" % (100 * v[0] / v[1])] for o, v in OC.items()],
     widths=[2.6, 9.4, 2.6, 2.0], size=9)
d.add_paragraph("Öğrenim çıktısı başarı yüzdesi, ilgili sorularda alınan ortalama puanların toplamının soru tam puanlarının toplamına oranıdır "
                "(final 9. soru hariç). Ödevlerin öğrenim çıktıları ile ilişkisi yukarıdaki ilk tabloda verilmiştir.")
d.add_heading("5. Genel Değerlendirme", level=2)
hw = [ST[k][1] for k in HW]
low = {k: sorted(range(8 if k == "Final" else 9), key=lambda i: QAVG[k][i] / QM[k][i])[:3] for k in PQ}
lowtxt = lambda k: "; ".join("%s (%%%.0f)" % (QT[k][i][0], 100 * QAVG[k][i] / QM[k][i]) for i in low[k])
for t in [
    "1- Başarı: Dersi alan %d öğrencinin başarı notları %s ile %s arasındadır (ortalama %s). Ara sınav ortalaması %s, final ortalaması %s "
    "olarak gerçekleşmiştir." % (N, tr(min(G)), tr(max(G)), tr(st.mean(G)), tr(ST["Midterm"][1]), tr(ST["Final"][1])),
    "2- Ödevler ve sınavlar: Ödev ortalamaları (%s - %s) ara sınav ve final ortalamalarının belirgin şekilde üzerindedir. Öğrenciler süre "
    "kısıtı olmadan problemleri çözebilmekte, ancak sınav koşullarında aynı başarıyı gösterememektedir." % (tr(min(hw)), tr(max(hw))),
    "3- Soru bazlı sonuçlar: Ara sınavda başarının en düşük olduğu konular: %s. Final sınavında: %s. Bu konuların gelecek dönemlerde daha fazla "
    "örnek problem ile desteklenmesi planlanmaktadır. Öğrenim çıktısı bazında başarı: %s." % (lowtxt("Midterm"), lowtxt("Final"), ", ".join("%s %%%.0f" % (o, 100 * v[0] / v[1]) for o, v in OC.items())),
    "4- Anket: Dersi alan %d öğrencinin %d tanesi anketi doldurmuş, dersin genel puanı 5 üzerinden %s olarak gerçekleşmiştir (üniversite "
    "ortalaması %s). En düşük puanlı madde \"%s\" (%s) olmuştur." % (N, NS, f2(SVW[TI][2]), f2(SVW[TI][3]), lo[1], f2(lo[2])),
    "5- Dersin statüsü: Ders bu dönem ilk kez zorunlu ders olarak, yeni ders içeriği ile ve haftada iki gün ikişer saat olmak üzere toplam "
    "4 saat olarak verilmiştir. Dersin zorunlu hale gelmesiyle öğrenci sayısı önceki dönemdeki 13'ten %d'e yükselmiştir. Yeni içerikle "
    "eklenen istatistiksel termodinamik ve hesaplamalı kimya konuları dönemin son haftalarında işlenmiştir." % N,
    "6- Ders saati: Cuma günü dersinin sabah 08:30'da başlaması öğrencilerin derse katılımını düşürmüş ve odaklanma sorunu oluşturmuştur.",
    "7- Matematik altyapısı: Zorunlu olan bu ders, daha önce Mathematics for Chemists dersini almamış öğrenciler için oldukça güçlük yaratmıştır. "
    "Söz konusu ders ön koşul olmamakla birlikte bu dersin ve Fizikokimya dersinin temel matematik konularını kapsamaktadır.",
    "8- Dersin müfredattaki yeri: Dersin 3. sınıf dersi olması ve öğrencilerin Fizikokimya dersini ilk kez bu dersle aynı dönemde alıyor olması da "
    "öğrencileri zorlamıştır. Dersin Fizikokimya-1 dersini takip eden dönemde verilmesi daha elverişli olabilir.",
    "9- Derslik: Derslik (amfi) öğrenci sayısı için uygundur; ancak sınıf tahtasının yetersiz olduğu ve öğrencilerin görüşünü engelleyecek şekilde "
    "tasarlandığı değerlendirilmektedir. Bu derste çok sayıda matematiksel ifade türetilmekte, tahtanın tekrar tekrar silinip yeniden yazılması hem "
    "zaman kaybına yol açmakta hem de öğrencilerin konunun bağlamını kaçırmasına neden olabilmektedir. Derslik altyapısının buna göre elverişli hale "
    "getirilmesinin uygun olacağı değerlendirilmektedir.",
    "10- Soruların anlaşılması: Öğrencilerin özellikle sınavlarda soruları anlayamadığı ya da yanlış anladığı tespit edilmiştir. Bu durum öğrencilerin "
    "İngilizce altyapısı ile ilgili olabilir. Gelecek dönemlerde soruların Türkçeleriyle birlikte verilmesi ya da her bir sorunun sınıfta ayrıntılı "
    "şekilde açıklanması planlanmaktadır."]:
    p = d.add_paragraph(t); p.runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW if OPEN else None
d.save(P("6_Ders_donem_raporu.docx"))

# ---------- Word -> PDF for everything in the build folder ----------
win = subprocess.check_output(["wslpath", "-w", B]).decode().strip()
ps = ("$w=New-Object -ComObject Word.Application; $w.Visible=$false; try { Get-ChildItem -LiteralPath '%s' -Filter *.docx | "
      "ForEach-Object { $d=$w.Documents.Open($_.FullName,$false,$true); "
      "$d.SaveAs2([IO.Path]::ChangeExtension($_.FullName,'.pdf'),17); $d.Close($false) } } finally { $w.Quit() }" % win)
run("powershell.exe", "-NoProfile", "-Command", ps)
for n in ["1_Kapak", "4_basari_degerlendirme_formu", "6_Ders_donem_raporu"]:
    shutil.copyfile(P(n + ".pdf"), F(n)); shutil.copyfile(P(n + ".docx"), os.path.join(FEDEK, n + ".docx"))
for out, parts in JOBS:
    miss = [p for p in parts if not os.path.exists(P(p))]; assert not miss, (out, miss)
    run("pdfunite", *[P(p) for p in parts], F(out)) if len(parts) > 1 else shutil.copyfile(P(parts[0]), F(out))
    if os.path.getsize(F(out)) > 5e6:              # phone photos: downsample so the report stays a sendable size
        n = pages(F(out)); subprocess.run(["gs", "-q", "-sDEVICE=pdfwrite", "-dPDFSETTINGS=/ebook", "-dNOPAUSE", "-dBATCH", "-sOutputFile=" + P("small.pdf"), F(out)], check=True, stderr=subprocess.DEVNULL)
        if pages(P("small.pdf")) == n and os.path.getsize(P("small.pdf")) < os.path.getsize(F(out)): shutil.copyfile(P("small.pdf"), F(out))
    if os.path.getsize(F(out)) > 8e6:              # tablet handwriting kept as vector strokes: gs cannot shrink it, so make page images
        n = pages(F(out)); run("pdftoppm", "-r", "120", "-jpeg", F(out), P("ras"))
        ims = [Image.open(x) for x in sorted(glob.glob(P("ras-*.jpg")))]; assert len(ims) == n
        ims[0].save(F(out), save_all=True, append_images=ims[1:], resolution=120)
        for x in glob.glob(P("ras-*.jpg")): os.remove(x)

# ---------- 7: combine ----------
order = ["1_Kapak", "2_syllabus_ECTS_EN_TR", "3_notlar_carsaf", "4_basari_degerlendirme_formu"] + \
        [comp(k, n, w) for k in A for n, w in ((1, "questions"), (2, "solutions"), (3, "best"), (4, "worst"))] + ["6_Ders_donem_raporu"]
missing = [n for n in order if not os.path.exists(F(n))]; assert not missing, missing
draft = os.path.join(FEDEK, "DRAFT_" + NAME); final = not OPEN
out = os.path.join(ALL, NAME) if final else draft
if final and os.path.exists(draft): os.remove(draft)
# combine with bookmarks so the reader can jump to every section (pypdf copies pages unchanged; pdfunite gives no outline)
from pypdf import PdfReader, PdfWriter
SEC = {"1_Kapak": "1. Kapak", "2_syllabus_ECTS_EN_TR": "2. Ders bilgi paketi (EN, TR)", "3_notlar_carsaf": "3. Not çizelgesi",
       "4_basari_degerlendirme_formu": "4. Başarı değerlendirme formu", "6_Ders_donem_raporu": "6. Ders dönem raporu"}
PART = {"questions": "Sorular", "solutions": "Çözümler", "best": "En yüksek notlu kağıt", "worst": "En düşük notlu kağıt"}
w = PdfWriter(); at = 0; parent = {}
for n in order:
    r = PdfReader(F(n)); [w.add_page(pg) for pg in r.pages]
    if n in SEC: w.add_outline_item(SEC[n], at)
    else:                                               # 5_<letter><no>_<assessment>_<part>
        k = [k for k in A if n.startswith(comp(k, 0, "")[:3])][0]
        if k not in parent: parent[k] = w.add_outline_item("5. " + HWT[k], at)
        w.add_outline_item(PART[n.rsplit("_", 1)[1]], at, parent=parent[k])
    at += len(r.pages)
w.write(out); assert len(PdfReader(out).outline) == len(SEC) + 2 * len(A)       # each assessment: its item + the list of its four parts
tot = 0
for n in order: print("%-28s %3d p (starts p%d)" % (n, pages(F(n)), tot + 1)); tot += pages(F(n))
assert pages(out) == tot; print("FINAL" if final else "DRAFT", tot, "pages,", "%.1f MB" % (os.path.getsize(out) / 1e6), "->", out)
print("OPEN:", OPEN)
print("best/worst:", BW)
print("substituted (extreme score has no file):", SUBST)
print("no file at all:", NOFILE)
print("final per-question strings not used:", PQODD)
print("raised:", [(s["name"], round(s["grade"], 1), s["scale_letter"], s["letter"]) for s in RAISED])
print("students", N, "| letters", {k: v for k, v in counts.items() if v}, "| raised", [(s["name"], s["grade"], s["scale_letter"], s["letter"]) for s in RAISED])
print("survey", [x[:4] for x in SURV], "weighted %.2f" % SVW[TI][2], "| midterm make-up", MKN)
print("stats", {k: "%d %.1f" % v[:2] for k, v in ST.items()})
```
