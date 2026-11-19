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
prs.save(OUT / "Report_template.pptx")
print("ok")
