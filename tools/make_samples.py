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

# ---------- Временные ряды: физобъёмы по KQ и общий прогресс (накопительно, по неделям) ----------
import math

OBJECT = "PE-UIO"
KQS = [  # дисциплина, KQ, наименование, ед., всего, неделя начала, недель
    ("ПИР", "KQ-01-00", "Рабочая документация", "компл.", 420, 0, 40),
    ("ПИР", "KQ-02-00", "Сметная документация", "шт", 180, 6, 38),
    ("Закупки", "KQ-03-00", "Поставка металлоконструкций", "т", 2400, 14, 40),
    ("Закупки", "KQ-05-00", "Поставка трубопроводов", "т", 850, 18, 36),
    ("СМР", "KQ-29-00", "Сваи", "шт", 3200, 16, 30),
    ("СМР", "KQ-07-00", "Монолитный ж/бетон", "м3", 12500, 24, 44),
    ("СМР", "KQ-03.1-00", "Монтаж металлоконструкций", "т", 2400, 34, 40),
]
start = dt.datetime(2026, 1, 5)
weeks = [start + dt.timedelta(weeks=i) for i in range(82)]
report = data_date  # 01.11.2026 — отчётная дата
LATE_SHIFT, ACT_FACTOR, FC_EXTRA = 6, 0.88, 8

def s_curve(i, w0, n):
    x = (i - w0) / n
    if x <= 0: return 0.0
    if x >= 1: return 1.0
    return 1 / (1 + math.exp(-10 * (x - 0.5)))

phys = wb.create_sheet("Физобъемы")
phys.append(["Объект", "Дисциплина", "KQ", "Наименование", "Ед", "Дата", "Plan Early", "Plan Late", "Actual", "Forecast"])
for c in phys[1]:
    c.font, c.fill = bold, head
last_actual_week = max(i for i, d in enumerate(weeks) if d <= report)
progress = {}  # неделя -> [доли]
for disc, kq, name, uom, total, w0, n in KQS:
    rnd = (lambda v: round(v)) if uom in ("шт", "компл.") else (lambda v: round(v, 1))
    act_at_report = total * s_curve(last_actual_week, w0, n) * ACT_FACTOR
    for i, d in enumerate(weeks):
        pe = total * s_curve(i, w0, n)
        pl = total * s_curve(i, w0 + LATE_SHIFT, n)
        act = total * s_curve(i, w0, n) * ACT_FACTOR if i <= last_actual_week else None
        if i < last_actual_week:
            fc = None
        else:  # прогноз: от факта на отчётную дату до 100% с задержкой
            k = s_curve(i, w0, n + FC_EXTRA)
            k0 = s_curve(last_actual_week, w0, n + FC_EXTRA)
            fc = act_at_report + (total - act_at_report) * ((k - k0) / (1 - k0) if k0 < 1 else 1)
        phys.append([OBJECT, disc, kq, name, uom, d, rnd(pe), rnd(pl), None if act is None else rnd(act), None if fc is None else rnd(fc)])
        row = phys.max_row
        phys.cell(row, 6).number_format = "DD.MM.YYYY"
        for col in range(7, 11):
            phys.cell(row, col).number_format = "#,##0" if uom in ("шт", "компл.") else "#,##0.0"
        p = progress.setdefault(i, [[], [], [], []])
        p[0].append(pe / total); p[1].append(pl / total)
        if act is not None: p[2].append(act / total)
        if fc is not None: p[3].append(fc / total)
for col, w in zip("ABCDEFGHIJ", (10, 11, 12, 30, 8, 12, 12, 12, 12, 12)):
    phys.column_dimensions[col].width = w

prog = wb.create_sheet("Прогресс")
prog.append(["Объект", "Дата", "Plan Early", "Plan Late", "Actual", "Forecast"])
for c in prog[1]:
    c.font, c.fill = bold, head
avg = lambda xs: round(sum(xs) / len(xs), 4) if xs else None
for i, d in enumerate(weeks):
    pe, pl, act, fc = progress[i]
    prog.append([OBJECT, d, avg(pe), avg(pl), avg(act) if len(act) == len(pe) else None, avg(fc) if len(fc) == len(pe) else None])
    prog.cell(prog.max_row, 2).number_format = "DD.MM.YYYY"
    for col in range(3, 7):
        prog.cell(prog.max_row, col).number_format = "0.0%"
for col, w in zip("ABCDEF", (10, 12, 12, 12, 12, 12)):
    prog.column_dimensions[col].width = w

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
s4.shapes.title.text = "PE-UIO: прогресс и физобъёмы на {{ОтчетнаяДата}}"
textbox(s4, 1.5, 4.5, 14, 2, ["{{PE-UIO.Actual|0.0%}}"], 40, True)
textbox(s4, 1.5, 6.8, 14, 1.5, ["факт · план {{PE-UIO.Plan Early|0.0%}} · отклонение {{PE-UIO.Отклонение|0.0%}}"], 14)
phys_lines = ["Физобъёмы (факт / всего по плану):"] + [
    f"• {name}: {{{{{OBJECT}.{disc}.{kq}.Actual}}}} из {{{{{OBJECT}.{disc}.{kq}.Plan Early.Итого}}}} {uom} ({{{{{OBJECT}.{disc}.{kq}.Прогресс}}}})"
    for disc, kq, name, uom, *_ in KQS[4:]]
textbox(s4, 1.5, 9.5, 30, 5, phys_lines, 18)
textbox(s4, 1.5, 16.5, 30, 1.5, ["Сваи на 31.07.2026: {{PE-UIO.СМР.KQ-29-00.Actual@31.07.2026}} шт · график — кнопкой «Вставить график»"], 12)
prs.save(OUT / "Report_template.pptx")
print("ok")
