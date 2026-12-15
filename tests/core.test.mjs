// Запуск: node --test tests/core.test.mjs
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
for (const f of ["js/pc-xlsx.js", "js/pc-core.js"]) new Function(readFileSync(path.join(root, f), "utf8"))();
const { PC, PCXlsx } = globalThis;

const buf = readFileSync(path.join(root, "pilot/templates/KSP_base_sample.xlsx"));
const book = await PCXlsx.readFile("KSP_base_sample.xlsx", buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
const base = PC.buildVariables(book, "KSP_base_sample.xlsx");
const lookup = PC.makeLookup(base.vars, base.series);
const ctx = { lookup, builtins: { _source: "KSP_base_sample.xlsx" } };

test("читает листы и именованные ячейки", () => {
    const names = book.sheets.map((s) => s.name);
    for (const n of ["Показатели", "Projects", "KspTasks", "Инфо", "Index", "PRG TOTAL", "PRG ECU EPC", "PE-UIO KQ-02-00"]) assert.ok(names.includes(n), n);
    assert.ok(book.names.some((n) => n.name === "ОтчетнаяДата"));
    assert.ok(base.count > 500, `переменных: ${base.count}`);
});

test("лист Показатели: проценты, даты, числа", () => {
    assert.match(lookup("P101.Прогресс").text, /^\d+%$/);
    assert.match(lookup("p101.окончание_план").text, /^\d\d\.\d\d\.20\d\d$/);
    assert.equal(lookup("P101.Работ_всего").text, "18");
    assert.equal(lookup("ДатаАктуализации").text, "01.11.2026");
});

test("таблица: Лист[код].Колонка", () => {
    assert.equal(lookup("Projects[P101].ProjectName").text, "Реконструкция насосной станции №3");
    assert.equal(lookup("KspTasks[P101-ПИР-001].PlanStart").text, "12.01.2026");
    assert.equal(lookup("KspTasks[P101-ПИР-001].PercentComplete").text, "100%");
});

test("render: текст с несколькими метками, форматы, встроенные, отсутствующие", () => {
    const r = PC.render("Работ {{P101.Работ_всего}}, файл {{_source}}, нет {{X.Y}}", ctx);
    assert.equal(r.text, "Работ 18, файл KSP_base_sample.xlsx, нет {{X.Y}}");
    assert.deepEqual(r.missing, ["X.Y"]);
    assert.equal(r.single, null);
    assert.equal(PC.render("{{P101.Прогресс|0.0%}}", ctx).text.endsWith("%"), true);
    assert.equal(PC.render("{{ДатаАктуализации|дата}}", ctx).text, "01.11.2026");
    const s = PC.render(" {{P101.Отклонение_дней}} ", ctx);
    assert.equal(s.single.t, "n");
});

test("sameValue", () => {
    assert.ok(PC.sameValue(0.64, "0.64"));
    assert.ok(PC.sameValue("a  b", " a b "));
    assert.ok(!PC.sameValue(1, 2));
    assert.ok(!PC.sameValue(undefined, "x"));
});

test("CSV с ; и кавычками", () => {
    const b = PCXlsx.readCsv('Код;Значение\n"A;1";5\nB;"x ""y"""\n', "base");
    const v = PC.buildVariables(b, "base.csv");
    const l = PC.makeLookup(v.vars);
    assert.equal(l("base[A;1].Значение").v, 5);
    assert.equal(l("base[B].Значение").text, 'x "y"');
});

test("ряды: прогресс по уровням и установкам", () => {
    assert.equal(base.series.length, 17);
    assert.equal(base.reportDate, PC.toSerial("04.12.2026"));
    assert.equal(lookup("ReportDate").text, "04.12.2026");
    assert.equal(lookup("ReportWeek").text, "W 49");
    for (const k of ["Progress.Total", "Progress.ECU.EPC", "Progress.ECU.E", "Progress.PE-UIO.C"]) assert.ok(lookup(`${k}.Actual`), k);
    const t = base.series.find((s) => s.key === "Progress.Total");
    assert.deepEqual(t.measures, ["Plan Early", "Plan Late", "Actual", "Forecast"]);
    assert.ok(PC.isPercentSeries(t));
    assert.match(lookup("Progress.Total.Actual").text, /^\d+,\d%$/);
    const v = lookup("Progress.Total.Variance").v;
    assert.ok(Math.abs(v - (lookup("Progress.Total.Actual").v - lookup("Progress.Total.Plan Early").v)) < 1e-9);
    assert.equal(lookup("Progress.Total.Pct"), undefined); // для процентов Pct не нужен
});

test("ряды: физобъёмы KQ на отчётную дату", () => {
    const kq = base.series.find((s) => s.key === "PE-UIO.KQ-02-00");
    assert.equal(kq.points.length, 209);
    assert.equal(lookup("PE-UIO.KQ-02-00.UoM").text, "шт");
    assert.equal(lookup("PE-UIO.KQ-02-00.Name").text, "Сваи");
    assert.equal(lookup("PE-UIO.KQ-02-00.Total").v, 3200);
    const act = lookup("PE-UIO.KQ-02-00.Actual").v;
    assert.equal(act, PC.valueAt(kq, "Actual", base.reportDate));
    assert.equal(lookup("PE-UIO.KQ-02-00.Pct").v, act / 3200);
    assert.equal(lookup("PE-UIO.KQ-02-00.Remaining").v, 3200 - act);
    assert.ok(lookup("PE-UIO.KQ-02-00.Weekly").v >= 0);
});

test("ряды: значение на другую дату через @", () => {
    const early = lookup("PE-UIO.KQ-02-00.Actual@31.07.2026");
    assert.ok(early && early.v > 0 && early.v < lookup("PE-UIO.KQ-02-00.Actual").v);
    assert.equal(lookup("PE-UIO.KQ-02-00.Actual@2026-07-31").v, early.v);
    assert.equal(lookup("PE-UIO.KQ-02-00.Actual@01.01.2020"), undefined);
});

test("ряды: данные для графика по кварталам", () => {
    const t = base.series.find((s) => s.key === "Progress.Total");
    const d = PC.chartData(t, t.measures, { gran: "Q", reportDate: base.reportDate });
    assert.equal(d.labels.length, 16);
    assert.equal(d.labels[0], "1кв 25");
    assert.equal(d.labels[15], "4кв 28");
    assert.deepEqual(d.series.map((s) => s.role), ["plan", "planLate", "actual", "forecast"]);
    const actual = d.series[2].values, forecast = d.series[3].values;
    const last = actual.findLastIndex((v) => v !== null);
    assert.equal(forecast[last], actual[last]); // прогноз начинается от факта
    assert.equal(actual[last + 1], null);
    assert.ok(d.reportPos > 6 && d.reportPos < 8);
    assert.equal(d.callout.date, "04 Декабрь 2026");
    assert.ok(Math.abs(d.callout.variance - (d.callout.actual - d.callout.plan)) < 1e-9);
    const w = PC.chartData(t, ["Plan Early", "Actual"], { gran: "W", reportDate: base.reportDate });
    assert.equal(w.labels.length, 209);
});

test("ряд без колонки группы: ключ = имя листа; дата текстом", () => {
    const b = PCXlsx.readCsv("Дата;План;Факт\n05.01.2026;10;8\n12.01.2026;20;15\n19.01.2026;30;\n", "Сваи");
    const v = PC.buildVariables(b, "s.csv");
    const l = PC.makeLookup(v.vars, v.series);
    assert.equal(v.series[0].key, "Сваи");
    assert.equal(l("ОтчетнаяДата").text, "12.01.2026");
    assert.equal(l("Сваи.Факт").v, 15);
    assert.equal(l("Сваи.План").v, 20);
    assert.equal(l("Сваи.Variance").v, -5);
});
