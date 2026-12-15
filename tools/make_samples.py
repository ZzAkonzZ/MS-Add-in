"""Демо-база КСП в формате реальной базы (данные выдуманные) и шаблоны отчётов с метками.

База:
  PRG ECU, PRG PE-UIO — прогресс установки: строка блоков (Overall | Engineering | Procurement | Construction | Commissioning)
                        над строкой заголовков (Fridays | W/M | Am3 Internal Plan (Early) | Am3 External Plan (Late) |
                        Internal Plan (Early) | External Plan (Late) | Actual | Forecast). Am3 — текущий план, без Am3 — базовый Am2.
  PRG TOTAL           — то же, общий по двум установкам с весами.
  <установка> <KQ>    — физобъёмы, каждый KQ на своём листе: Fridays | W/M | Am2 Plan | Am3 Plan | Actual | Forecast.
  Index               — Sheet | Key | Name | UoM | Total | Parent: начало метки для каждого листа.
"""
import datetime as dt, math, pathlib
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pptx import Presentation
from pptx.util import Cm, Pt

ROOT = pathlib.Path(__file__).resolve().parent.parent
OUT = ROOT / "pilot" / "templates"

FRIDAYS = [dt.datetime(2025, 1, 3) + dt.timedelta(weeks=i) for i in range(209)]   # 03.01.2025 … 29.12.2028
REPORT = dt.datetime(2026, 12, 11)                                                # последняя пятница с фактом
RW = max(i for i, d in enumerate(FRIDAYS) if d <= REPORT)
LATE, AM2_SHIFT = 12, -14                                                         # поздний план позже, Am2 был раньше

UNITS = {"ECU": 0.45, "PE-UIO": 0.55}
LEVELS = [("Engineering", 0.15), ("Procurement", 0.25), ("Construction", 0.50), ("Commissioning", 0.10)]
CURVES = {  # уровень: (неделя начала, недель, факт / ранний план)
    "ECU": {"Engineering": (20, 120, 0.82), "Procurement": (40, 120, 0.76), "Construction": (80, 120, 0.66), "Commissioning": (170, 38, 0.0)},
    "PE-UIO": {"Engineering": (26, 118, 0.80), "Procurement": (46, 118, 0.74), "Construction": (86, 118, 0.64), "Commissioning": (172, 36, 0.0)},
}
KQ_LIST = [  # код, наименование, ед., всего (ECU), родитель
    ("KQ-03-00", "Монолитные ЖБ конструкции", "м3", 64173, None),
    ("KQ-03.1-00", "Сборные ЖБ конструкции", "м3", 5971, None),
    ("KQ-04-00", "Подземные трубопроводы", "м", 25983, None),
    ("KQ-05-00", "Металлоконструкции", "т", 29222, None),
    ("KQ-06-00", "Установка оборудования", "т", 22401, None),
    ("KQ-06-01", "в т.ч. КТГ", "т", 10050, "KQ-06-00"),
    ("KQ-06-02", "в т.ч. остальное оборудование", "т", 12351, "KQ-06-00"),
    ("KQ-07-00", "Монтаж печей пиролиза", "т", 10451, None),
    ("KQ-08-00", "Монтаж криогенных резервуаров", "т", 3306, None),
    ("KQ-09-00", "Монтаж резервуаров API", "т", 1893, None),
    ("KQ-10-00", "Префабрикация труб", "wdi", 748316, None),
    ("KQ-11-00", "Монтаж надземных трубопроводов", "wdi", 649424, None),
    ("KQ-12-00", "Монтаж кабельных лотков", "м", 360854, None),
    ("KQ-13-00", "Монтаж электрических кабелей", "м", 1916712, None),
]
MONTHS_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

bold = Font(bold=True, color="FFFFFF")
head = PatternFill("solid", fgColor="00B0F0")
blockfill = PatternFill("solid", fgColor="002060")


def curve(i, w0, n):
    n = max(1, n)
    x = min(1.0, max(0.0, (i - w0) / n))
    f = lambda t: 1 / (1 + math.exp(-9 * (t - 0.5)))
    return (f(x) - f(0)) / (f(1) - f(0))


def level_series(w0, n, k):
    """Am3 Early, Am3 Late, Am2 Early, Am2 Late, Actual, Forecast — доли 0..1 по неделям."""
    rng = range(len(FRIDAYS))
    am3e = [curve(i, w0, n) for i in rng]
    am3l = [curve(i, w0 + LATE, n) for i in rng]
    am2e = [curve(i, w0 + AM2_SHIFT, n) for i in rng]
    am2l = [curve(i, w0 + AM2_SHIFT + LATE, n) for i in rng]
    act = [am3e[i] * k if i <= RW else None for i in rng]
    a0, k0 = act[RW], curve(RW, w0, n + 10)
    fc = [None if i < RW else a0 + (1 - a0) * ((curve(i, w0, n + 10) - k0) / (1 - k0) if k0 < 1 else 1) for i in rng]
    return [am3e, am3l, am2e, am2l, act, fc]


def weighted(parts):
    out = []
    for j in range(6):
        col = []
        for i in range(len(FRIDAYS)):
            vals = [(w, p[j][i]) for w, p in parts]
            col.append(None if any(v is None for _, v in vals) else sum(w * v for w, v in vals))
        out.append(col)
    return out


def wm_label(i):
    d = FRIDAYS[i]
    last_friday = i + 1 >= len(FRIDAYS) or FRIDAYS[i + 1].month != d.month
    return f"{MONTHS_EN[d.month - 1]} {str(d.year)[2:]}" if last_friday else f"W{d.isocalendar()[1]}"


# Порядок колонок как в базе: Am3 ранний и поздний, Am2 ранний и поздний, факт, прогноз
PRG_HEAD = ["Am3 Internal Plan (Early)", "Am3 External Plan (Late)", "Internal Plan (Early)", "External Plan (Late)", "Actual", "Forecast"]


def progress_sheet(wb, name, levels):
    """levels: [(название блока, [6 рядов])]."""
    ws = wb.create_sheet(name)
    width = len(PRG_HEAD)
    for b, (label, _) in enumerate(levels):
        c0 = 3 + b * width
        ws.cell(1, c0, label)
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + width - 1)
        ws.cell(1, c0).font, ws.cell(1, c0).fill = bold, blockfill
        ws.cell(1, c0).alignment = Alignment(horizontal="center")
    ws.cell(2, 1, "Fridays")
    ws.cell(2, 2, "W/M")
    for b in range(len(levels)):
        for j, h in enumerate(PRG_HEAD):
            ws.cell(2, 3 + b * width + j, h)
    for c in ws[2]:
        c.font, c.fill = bold, head
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ws.row_dimensions[2].height = 42
    for i, d in enumerate(FRIDAYS):
        r = 3 + i
        ws.cell(r, 1, d).number_format = "DD.MM.YYYY"
        ws.cell(r, 2, wm_label(i))
        for b, (_, data) in enumerate(levels):
            for j, col in enumerate(data):
                if col[i] is not None:
                    ws.cell(r, 3 + b * width + j, round(col[i], 4)).number_format = "0.0%"
    ws.column_dimensions["A"].width = 11
    ws.freeze_panes = "C3"


wb = Workbook()
wb.remove(wb.active)
index = []
unit_overall = {}
for unit, curves in CURVES.items():
    parts = {lv: level_series(*curves[lv]) for lv, _ in LEVELS}
    overall = weighted([(w, parts[lv]) for lv, w in LEVELS])
    unit_overall[unit] = overall
    progress_sheet(wb, f"PRG {unit}", [("Overall", overall)] + [(lv, parts[lv]) for lv, _ in LEVELS])
    index.append((f"PRG {unit}", f"Progress.{unit}", f"Прогресс {unit}", "%", None, None))
progress_sheet(wb, "PRG TOTAL", [("Overall", weighted([(UNITS[u], unit_overall[u]) for u in UNITS]))])
index.append(("PRG TOTAL", "Progress.Total", "Прогресс общий (ECU 45% + PE-UIO 55%)", "%", None, None))

QTY_HEAD = ["Fridays", "W/M", "Am2 Plan", "Am3 Plan", "Actual", "Forecast"]
for unit, scale, start in (("ECU", 1.0, 80), ("PE-UIO", 0.82, 86)):
    for n, (kq, name, uom, tot, parent) in enumerate(KQ_LIST):
        tot = round(tot * scale)
        am3e, _, am2e, _, act, fc = level_series(start + (n % 7) * 5, 110, 0.72 + (n % 4) * 0.05)
        sheet = f"{unit} {kq}"
        ws = wb.create_sheet(sheet)
        ws.append(QTY_HEAD)
        for c in ws[1]:
            c.font, c.fill = bold, head
        for i, d in enumerate(FRIDAYS):
            ws.append([d, wm_label(i)] + [None if v is None else round(v * tot) for v in (am2e[i], am3e[i], act[i], fc[i])])
            ws.cell(ws.max_row, 1).number_format = "DD.MM.YYYY"
            for c in range(3, 7):
                ws.cell(ws.max_row, c).number_format = "#,##0"
        ws.column_dimensions["A"].width = 11
        index.append((sheet, f"Qty.{unit}.{kq}", name, uom, tot, f"Qty.{unit}.{parent}" if parent else None))

idx = wb.create_sheet("Index", 0)
idx.append(["Sheet", "Key", "Name", "UoM", "Total", "Parent"])
for c in idx[1]:
    c.font, c.fill = bold, head
for row in index:
    idx.append(list(row))
for col, w in zip("ABCDEF", (20, 26, 40, 8, 12, 24)):
    idx.column_dimensions[col].width = w
wb.save(OUT / "KSP_base_sample.xlsx")

# ---------- Шаблон Excel-отчёта ----------
PRG_ROWS = [("Progress.Total.Overall", "Общий"), ("Progress.ECU.Overall", "ECU"), ("Progress.ECU.E", "ECU · Engineering"),
            ("Progress.ECU.P", "ECU · Procurement"), ("Progress.ECU.C", "ECU · Construction"), ("Progress.PE-UIO.Overall", "PE-UIO")]
rep = Workbook()
ws = rep.active
ws.title = "Сводка"
ws.append(["Отчётная дата", "{{ReportDate}}", "{{ReportWeek}}"])
ws.append([])
ws.append(["Прогресс", "Ранний план", "Факт", "Отклонение", "Прогноз"])
for key, label in PRG_ROWS:
    ws.append([label, f"{{{{{key}.Plan Early}}}}", f"{{{{{key}.Actual}}}}", f"{{{{{key}.Variance}}}}", f"{{{{{key}.Forecast}}}}"])
ws.append([])
ws.append(["Физобъёмы ECU", "Всего", "Опер. план", "Факт", "Остаток", "Ед."])
for kq, *_ in KQ_LIST[:5]:
    k = f"Qty.ECU.{kq}"
    ws.append([f"{{{{{k}.Name}}}}", f"{{{{{k}.Total}}}}", f"{{{{{k}.Plan}}}}", f"{{{{{k}.Actual}}}}", f"{{{{{k}.Remaining}}}}", f"{{{{{k}.UoM}}}}"])
for col, w in zip("ABCDEF", (34, 16, 16, 16, 16, 10)):
    ws.column_dimensions[col].width = w
for r in (1, 3, 11):
    for c in ws[r]:
        c.font = Font(bold=True)
rep.save(OUT / "Report_template.xlsx")

# ---------- Шаблон PowerPoint-отчёта: метки в тексте и в таблицах ----------
prs = Presentation()
prs.slide_width, prs.slide_height = Cm(33.867), Cm(19.05)


def textbox(slide, x, y, w, h, lines, size=18, bold_first=False):
    tb = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
        p.font.bold = bold_first and i == 0
    return tb


def table(slide, x, y, w, rows, size=12):
    t = slide.shapes.add_table(len(rows), len(rows[0]), Cm(x), Cm(y), Cm(w), Cm(0.9 * len(rows))).table
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            cell = t.cell(r, c)
            cell.text = text
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(size)


s1 = prs.slides.add_slide(prs.slide_layouts[5])
s1.shapes.title.text = "ПРОГРЕСС на {{ReportDate}} ({{ReportWeek}})"
textbox(s1, 1.5, 4.3, 10, 2, ["{{Progress.Total.Overall.Actual}}"], 40, True)
textbox(s1, 1.5, 6.6, 31, 1.5, ["общий факт · ранний план {{Progress.Total.Overall.Plan Early}} · откл. {{Progress.Total.Overall.Variance}} · за неделю {{Progress.Total.Overall.Weekly}}"], 14)
rows = [["", "Ранний план", "Факт", "Откл.", "Прогноз"]]
for key, label in PRG_ROWS[1:]:
    rows.append([label, f"{{{{{key}.Plan Early}}}}", f"{{{{{key}.Actual}}}}", f"{{{{{key}.Variance}}}}", f"{{{{{key}.Forecast}}}}"])
table(s1, 1.5, 9, 30, rows, 14)

s2 = prs.slides.add_slide(prs.slide_layouts[5])
s2.shapes.title.text = "Физобъёмы ECU на {{ReportDate}}"
rows = [["Работа", "Всего", "Опер. план", "Факт", "Остаток"]]
for kq, *_ in KQ_LIST[:6]:
    k = f"Qty.ECU.{kq}"
    rows.append([f"{{{{{k}.Name}}}}, {{{{{k}.UoM}}}}", f"{{{{{k}.Total}}}}", f"{{{{{k}.Plan}}}}", f"{{{{{k}.Actual}}}}", f"{{{{{k}.Remaining}}}}"])
table(s2, 1.5, 4.3, 31, rows, 13)
textbox(s2, 1.5, 17, 30, 1.2, ["Монолит на 31.07.2026: {{Qty.ECU.KQ-03-00.Actual@31.07.2026}} м3 — значение на любую дату через @"], 11)
prs.save(OUT / "Report_template.pptx")
print("ok")
