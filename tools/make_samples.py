"""Генерирует пример базы КСП (Excel) и шаблоны отчёта с метками из pilot/data/*.csv. Данные выдуманные."""
import csv, datetime as dt, pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from pptx import Presentation
from pptx.util import Cm, Pt

ROOT = pathlib.Path(__file__).resolve().parent.parent
DATA = ROOT / "pilot" / "data"
OUT = ROOT / "pilot" / "templates"

def read(name):
    with open(DATA / name, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))

tasks, projects = read("KspTasks.csv"), read("Projects.csv")
D = lambda s: dt.datetime.strptime(s, "%Y-%m-%d") if s else None
DATE_COLS = {"PlanStart", "PlanFinish", "ForecastStart", "ForecastFinish", "ActualStart", "ActualFinish", "DataDate"}

wb = Workbook()
bold, head = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="0078D4")

def table_sheet(ws, rows):
    cols = list(rows[0].keys())
    ws.append(cols)
    for c in ws[1]:
        c.font, c.fill = bold, head
    for r in rows:
        vals = []
        for k in cols:
            v = r[k]
            if k in DATE_COLS: v = D(v)
            elif k == "PercentComplete": v = int(v) / 100
            vals.append(v)
        ws.append(vals)
    for col in ws.iter_cols(min_row=2):
        name = ws.cell(1, col[0].column).value
        for c in col:
            if name in DATE_COLS: c.number_format = "DD.MM.YYYY"
            if name == "PercentComplete": c.number_format = "0%"
    for i, k in enumerate(cols, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = max(12, len(k) + 4)

# Показатели — то, что КСП считает (в реальном файле здесь будут формулы Excel)
metrics = wb.active
metrics.title = "Показатели"
metrics.append(["Ключ", "Значение", "Описание"])
for c in metrics[1]:
    c.font, c.fill = bold, head

def add_metric(key, value, fmt, desc):
    metrics.append([key, value, desc])
    metrics.cell(metrics.max_row, 2).number_format = fmt

data_date = D(projects[0]["DataDate"])
for p in projects:
    code = p["Title"]
    pt = [t for t in tasks if t["ProjectCode"] == code]
    plan_finish = max(D(t["PlanFinish"]) for t in pt)
    fc_finish = max(D(t["ForecastFinish"]) for t in pt)
    late = [t for t in pt if D(t["ForecastFinish"]) > D(t["PlanFinish"])]
    add_metric(f"{code}.Прогресс", round(sum(int(t["PercentComplete"]) for t in pt) / len(pt) / 100, 3), "0%", "Средний % выполнения работ")
    add_metric(f"{code}.Окончание_план", plan_finish, "DD.MM.YYYY", "Окончание проекта по базовому плану")
    add_metric(f"{code}.Окончание_прогноз", fc_finish, "DD.MM.YYYY", "Прогноз окончания проекта")
    add_metric(f"{code}.Отклонение_дней", (fc_finish - plan_finish).days, "0", "Прогноз минус план, дней")
    add_metric(f"{code}.Работ_всего", len(pt), "0", "Количество работ")
    add_metric(f"{code}.Завершено", sum(t["Status"] == "Завершена" for t in pt), "0", "Завершённых работ")
    add_metric(f"{code}.В_работе", sum(t["Status"] == "В работе" for t in pt), "0", "Работ в процессе")
    add_metric(f"{code}.Отстают", len(late), "0", "Работ с прогнозом позже плана")
    add_metric(f"{code}.Критических", sum(t["IsCritical"] == "Да" for t in pt), "0", "Критических работ")
add_metric("Портфель.Проектов", len(projects), "0", "Проектов в портфеле")
add_metric("Портфель.Отстают", sum(D(t["ForecastFinish"]) > D(t["PlanFinish"]) for t in tasks), "0", "Отстающих работ по портфелю")
metrics.column_dimensions["A"].width, metrics.column_dimensions["B"].width, metrics.column_dimensions["C"].width = 28, 14, 40

table_sheet(wb.create_sheet("Projects"), projects)
table_sheet(wb.create_sheet("KspTasks"), tasks)

# Именованная ячейка — третий способ задать переменную
info = wb.create_sheet("Инфо")
info["A1"], info["B1"] = "Дата актуализации", data_date
info["B1"].number_format = "DD.MM.YYYY"
info["A2"], info["B2"] = "Источник", "Выгрузка КСП (тестовые данные)"
wb.defined_names["ДатаАктуализации"] = DefinedName("ДатаАктуализации", attr_text="'Инфо'!$B$1")

# ---------- Временные ряды в структуре базы КСП (накопительно, по пятницам) ----------
# Прогресс: по установке E, P, C и EPC (веса уже посчитаны в базе) + общий по двум установкам.
# Физобъёмы: каждый KQ — отдельный лист. Лист Index связывает листы с метками (Tag), именем, ед. и объёмом «всего».
import math

UNITS = {"ECU": 0.45, "PE-UIO": 0.55}                 # вес установки в общем прогрессе
DISC_W = {"E": 0.15, "P": 0.25, "C": 0.60}           # вес дисциплины в EPC
CURVES = {  # (неделя начала, недель) от 03.01.2025; доля факта от раннего плана
    "ECU": {"E": (0, 110, 0.86), "P": (20, 120, 0.74), "C": (60, 140, 0.62)},
    "PE-UIO": {"E": (10, 110, 0.84), "P": (30, 120, 0.72), "C": (70, 138, 0.60)},
}
KQ_LIST = {  # KQ, наименование, ед., всего, дисциплина-кривая
    "ECU": [("KQ-02-00", "Сваи", "шт", 2800, "C"), ("KQ-03-00", "Монолитный ж/бетон", "м3", 9800, "C"),
            ("KQ-03.1-00", "Сборный ж/бетон", "м3", 1600, "C"), ("KQ-05-00", "Металлоконструкции", "т", 2100, "C")],
    "PE-UIO": [("KQ-02-00", "Сваи", "шт", 3200, "C"), ("KQ-03-00", "Монолитный ж/бетон", "м3", 12500, "C"),
               ("KQ-03.1-00", "Сборный ж/бетон", "м3", 1900, "C"), ("KQ-05-00", "Металлоконструкции", "т", 2400, "C")],
}
FRIDAYS = [dt.datetime(2025, 1, 3) + dt.timedelta(weeks=i) for i in range(209)]   # 03.01.2025 … 29.12.2028
N = len(FRIDAYS) - 1
REPORT = dt.datetime(2026, 12, 4)
RW = max(i for i, d in enumerate(FRIDAYS) if d <= REPORT)
LATE = 10

def curve(i, w0, n):
    n = max(1, min(n, N - w0))
    x = min(1.0, max(0.0, (i - w0) / n))
    f = lambda t: 1 / (1 + math.exp(-9 * (t - 0.5)))
    return (f(x) - f(0)) / (f(1) - f(0))

def measures(w0, n, k):
    """Списки Plan Early, Plan Late, Actual, Forecast (доли 0..1) по неделям."""
    pe = [curve(i, w0, n) for i in range(len(FRIDAYS))]
    pl = [curve(i, w0 + LATE, n) for i in range(len(FRIDAYS))]
    act = [pe[i] * k if i <= RW else None for i in range(len(FRIDAYS))]
    a0, k0 = act[RW], curve(RW, w0, n + 8)
    fc = [None if i < RW else a0 + (1 - a0) * ((curve(i, w0, n + 8) - k0) / (1 - k0) if k0 < 1 else 1) for i in range(len(FRIDAYS))]
    return pe, pl, act, fc

def combine(parts):
    """Взвешенная сумма рядов [(вес, (pe, pl, act, fc))]."""
    out = []
    for j in range(4):
        col = []
        for i in range(len(FRIDAYS)):
            vals = [(w, m[j][i]) for w, m in parts]
            col.append(None if any(v is None for _, v in vals) else sum(w * v for w, v in vals))
        out.append(col)
    return out

index_rows = []
def series_sheet(name, tag, data, fmt, extra_cols=(), title_name="", uom="", total=None):
    ws = wb.create_sheet(name)
    ws.append(["Date", *[c for c, _ in extra_cols], "Plan Early", "Plan Late", "Actual", "Forecast"])
    for c in ws[1]:
        c.font, c.fill = bold, head
    for i, d in enumerate(FRIDAYS):
        vals = [None if v[i] is None else round(v[i], 4 if fmt.endswith("%") else 1) for v in data]
        ws.append([d, *[v for _, v in extra_cols], *vals])
        ws.cell(ws.max_row, 1).number_format = "DD.MM.YYYY"
        for col in range(2 + len(extra_cols), 6 + len(extra_cols)):
            ws.cell(ws.max_row, col).number_format = fmt
    for col in range(1, 6 + len(extra_cols)):
        ws.column_dimensions[ws.cell(1, col).column_letter].width = 12
    index_rows.append((name, tag, title_name, uom, total))

unit_epc = {}
for unit, discs in CURVES.items():
    parts = {}
    for disc, (w0, n, k) in discs.items():
        parts[disc] = measures(w0, n, k)
        series_sheet(f"PRG {unit} {disc}", f"Progress.{unit}.{disc}", parts[disc], "0.0%", title_name=f"Прогресс {unit} {disc}", uom="%")
    unit_epc[unit] = combine([(DISC_W[d], parts[d]) for d in DISC_W])
    series_sheet(f"PRG {unit} EPC", f"Progress.{unit}.EPC", unit_epc[unit], "0.0%", title_name=f"Прогресс {unit} EPC", uom="%")
series_sheet("PRG TOTAL", "Progress.Total", combine([(UNITS[u], unit_epc[u]) for u in UNITS]), "0.0%", title_name="Прогресс общий", uom="%")

for unit, kqs in KQ_LIST.items():
    for kq, name, uom, total, disc in kqs:
        w0, n, k = CURVES[unit][disc]
        w0 += kqs.index((kq, name, uom, total, disc)) * 6   # работы начинаются со сдвигом
        pe, pl, act, fc = measures(w0, n - 10, k)
        data = [[None if v is None else v * total for v in col] for col in (pe, pl, act, fc)]
        fmt = "#,##0" if uom == "шт" else "#,##0.0"
        series_sheet(f"{unit} {kq}", f"{unit}.{kq}", data, fmt, extra_cols=(("UoM", uom), ("KQ", kq)), title_name=name, uom=uom, total=total)

idx = wb.create_sheet("Index")
idx.append(["Sheet", "Tag", "Name", "UoM", "Total"])
for c in idx[1]:
    c.font, c.fill = bold, head
for row in index_rows:
    idx.append(list(row))
for col, w in zip("ABCDE", (18, 24, 26, 8, 10)):
    idx.column_dimensions[col].width = w

info["A3"], info["B3"] = "Отчётная дата", REPORT
info["B3"].number_format = "DD.MM.YYYY"
wb.defined_names["ОтчетнаяДата"] = DefinedName("ОтчетнаяДата", attr_text="'Инфо'!$B$3")

wb.save(OUT / "KSP_base_sample.xlsx")

# ---------- Шаблон Excel-отчёта с метками ----------
rep = Workbook()
ws = rep.active
ws.title = "Сводка"
rows = [
    ("Отчёт по проекту", "{{Projects[P101].ProjectName}}"),
    ("Данные на", "{{ДатаАктуализации}}"),
    ("Прогресс", "{{P101.Прогресс}}"),
    ("Окончание по плану", "{{P101.Окончание_план}}"),
    ("Окончание по прогнозу", "{{P101.Окончание_прогноз}}"),
    ("Отклонение, дней", "{{P101.Отклонение_дней}}"),
    ("Работ всего / завершено", "{{P101.Работ_всего}} / {{P101.Завершено}}"),
    ("Отстающих работ", "{{P101.Отстают}}"),
    ("Источник данных", "{{_source}}, обновлено {{_updated}} ({{_user}})"),
]
for r in rows:
    ws.append(r)
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 28, 45
for c in ws["A"]:
    c.font = Font(bold=True)
rep.save(OUT / "Report_template.xlsx")

# ---------- Шаблон PowerPoint-отчёта с метками ----------
milestones = [t for t in tasks if t["ProjectCode"] == "P101" and (t["IsMilestone"] == "Да" or t["Phase"] == "Пусконаладка")][:3]
late = sorted((t for t in tasks if t["ProjectCode"] == "P101"),
              key=lambda t: (D(t["ForecastFinish"]) - D(t["PlanFinish"])).days, reverse=True)[:3]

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

s1 = prs.slides.add_slide(prs.slide_layouts[5])
s1.shapes.title.text = "Отчёт: {{Projects[P101].ProjectName}}"
textbox(s1, 2, 6, 30, 3, ["Данные на {{ДатаАктуализации}} · руководитель {{Projects[P101].Manager}}"], 20)
textbox(s1, 2, 16.5, 30, 1.5, ["Источник: {{_source}} · обновлено {{_updated}} · {{_user}}"], 11)

s2 = prs.slides.add_slide(prs.slide_layouts[5])
s2.shapes.title.text = "Ключевые показатели P101"
kpis = [("Прогресс", "{{P101.Прогресс}}"), ("Окончание (план)", "{{P101.Окончание_план}}"),
        ("Окончание (прогноз)", "{{P101.Окончание_прогноз}}"), ("Отклонение, дней", "{{P101.Отклонение_дней}}")]
for i, (label, ph) in enumerate(kpis):
    textbox(s2, 1.5 + i * 8, 6, 7.5, 2, [ph], 32, True)
    textbox(s2, 1.5 + i * 8, 8.3, 7.5, 1.5, [label], 14)
textbox(s2, 1.5, 12, 30, 3, ["Работ: {{P101.Работ_всего}}, завершено {{P101.Завершено}}, в работе {{P101.В_работе}}, отстают {{P101.Отстают}}, критических {{P101.Критических}}"], 18)

s3 = prs.slides.add_slide(prs.slide_layouts[5])
s3.shapes.title.text = "Вехи и отклонения"
lines = ["Ключевые работы:"] + [
    f"• {{{{KspTasks[{t['Title']}].TaskName}}}}: план {{{{KspTasks[{t['Title']}].PlanFinish}}}}, прогноз {{{{KspTasks[{t['Title']}].ForecastFinish}}}}"
    for t in milestones]
textbox(s3, 1.5, 5, 30, 5, lines, 18)
lines = ["Наибольшие отклонения:"] + [
    f"• {t['Title']} {{{{KspTasks[{t['Title']}].TaskName}}}} — {{{{KspTasks[{t['Title']}].Responsible}}}}, прогноз {{{{KspTasks[{t['Title']}].ForecastFinish}}}}"
    for t in late]
textbox(s3, 1.5, 11, 30, 5, lines, 18)

s4 = prs.slides.add_slide(prs.slide_layouts[5])
s4.shapes.title.text = "ПРОГРЕСС на {{ReportDate}} ({{ReportWeek}})"
textbox(s4, 1.5, 4.3, 10, 2, ["{{Progress.Total.Actual}}"], 40, True)
textbox(s4, 1.5, 6.6, 10, 1.5, ["общий факт · ранний план {{Progress.Total.Plan Early}} · откл. {{Progress.Total.Variance}}"], 13)
for j, unit in enumerate(UNITS):
    textbox(s4, 12 + j * 10.5, 4.3, 10, 4, [f"{unit} EPC: {{{{Progress.{unit}.EPC.Actual}}}}",
        f"E {{{{Progress.{unit}.E.Actual}}}} · P {{{{Progress.{unit}.P.Actual}}}} · C {{{{Progress.{unit}.C.Actual}}}}",
        f"план {{{{Progress.{unit}.EPC.Plan Early}}}} · откл. {{{{Progress.{unit}.EPC.Variance}}}}"], 15, True)
phys_lines = ["Физобъёмы PE-UIO на {{ReportDate}}:"] + [
    f"• {{{{PE-UIO.{kq}.Name}}}}: {{{{PE-UIO.{kq}.Actual}}}} из {{{{PE-UIO.{kq}.Total}}}} {{{{PE-UIO.{kq}.UoM}}}} ({{{{PE-UIO.{kq}.Pct}}}}), за неделю +{{{{PE-UIO.{kq}.Weekly}}}}"
    for kq, *_ in KQ_LIST["PE-UIO"]]
textbox(s4, 1.5, 9.5, 31, 6, phys_lines, 16)
textbox(s4, 1.5, 16.8, 30, 1.2, ["Сваи PE-UIO на 31.07.2026: {{PE-UIO.KQ-02-00.Actual@31.07.2026}} шт · график — раздел «Вставить график»"], 11)
prs.save(OUT / "Report_template.pptx")
print("ok")
