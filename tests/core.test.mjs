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

test("демо-база: только прогресс и физобъёмы, лист Index", () => {
    const names = book.sheets.map((s) => s.name);
    assert.deepEqual(names.slice(0, 4), ["Index", "PRG ECU", "PRG PE-UIO", "PRG TOTAL"]);
    assert.ok(names.includes("ECU KQ-03-00") && names.includes("PE-UIO KQ-13-00"));
    assert.ok(!names.some((n) => /Показатели|Projects|KspTasks/.test(n)));
    assert.equal(base.series.length, 2 * 5 + 1 + 2 * 14);
});

test("render: текст с несколькими метками, формат, отсутствующая метка", () => {
    const r = PC.render("ECU C: {{Progress.ECU.C.Actual}}, файл {{_source}}, нет {{X.Y}}", ctx);
    assert.match(r.text, /^ECU C: \d+,\d%, файл KSP_base_sample\.xlsx, нет \{\{X\.Y\}\}$/);
    assert.deepEqual(r.missing, ["X.Y"]);
    assert.equal(PC.render("{{Progress.ECU.C.Actual|0%}}", ctx).text.endsWith("%"), true);
    assert.equal(PC.render("{{ReportDate|дата}}", ctx).text, "11.12.2026");
    assert.equal(PC.render(" {{Qty.ECU.KQ-03-00.Actual}} ", ctx).single.t, "n");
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

test("прогресс: широкий лист — блоки Overall/E/P/C/COM, Am3 и Am2", () => {
    assert.equal(base.reportDate, PC.toSerial("11.12.2026"));
    assert.equal(lookup("ReportWeek").text, "W 50");
    const c = base.series.find((s) => s.key === "Progress.ECU.C");
    assert.deepEqual(c.measures, ["Plan Early", "Plan Late", "Am2 Plan Early", "Am2 Plan Late", "Actual", "Forecast"]);
    assert.ok(PC.isPercentSeries(c));
    assert.deepEqual(PC.roles(c), { plan: "Plan Early", planLate: "Plan Late", actual: "Actual", forecast: "Forecast" });
    for (const k of ["Progress.Total.Overall", "Progress.ECU.Overall", "Progress.ECU.E", "Progress.ECU.P", "Progress.ECU.COM", "Progress.PE-UIO.C"]) {
        assert.ok(lookup(`${k}.Actual`), k);
    }
    assert.equal(lookup("progress.ecu.c.actual").v, lookup("Progress.ECU.C.Actual").v); // регистр не важен
    const v = lookup("Progress.Total.Overall.Variance").v;
    assert.ok(Math.abs(v - (lookup("Progress.Total.Overall.Actual").v - lookup("Progress.Total.Overall.Plan Early").v)) < 1e-9);
    assert.equal(lookup("Progress.Total.Overall.Pct"), undefined);
});

test("физобъёмы: лист на KQ, Index даёт имя, ед., всего, родителя", () => {
    const kq = base.series.find((s) => s.key === "Qty.ECU.KQ-03-00");
    assert.deepEqual(kq.measures, ["Am2 Plan", "Plan", "Actual", "Forecast"]);
    assert.equal(kq.points.length, 209);
    assert.equal(lookup("Qty.ECU.KQ-03-00.Name").text, "Монолитные ЖБ конструкции");
    assert.equal(lookup("Qty.ECU.KQ-03-00.UoM").text, "м3");
    assert.equal(lookup("Qty.ECU.KQ-03-00.Total").v, 64173);
    assert.equal(lookup("Qty.ECU.KQ-06-01.Parent").text, "Qty.ECU.KQ-06-00");
    const act = lookup("Qty.ECU.KQ-03-00.Actual").v;
    assert.equal(act, PC.valueAt(kq, "Actual", base.reportDate));
    assert.equal(lookup("Qty.ECU.KQ-03-00.Remaining").v, 64173 - act);
    assert.equal(lookup("Qty.ECU.KQ-03-00.Pct").v, act / 64173);
});

test("значение на другую дату через @", () => {
    const early = lookup("Qty.ECU.KQ-03-00.Actual@31.07.2026");
    assert.ok(early && early.v >= 0 && early.v < lookup("Qty.ECU.KQ-03-00.Actual").v);
    assert.equal(lookup("Qty.ECU.KQ-03-00.Actual@2026-07-31").v, early.v);
    assert.equal(lookup("Qty.ECU.KQ-03-00.Actual@01.01.2020"), undefined);
    assert.ok(lookup("Progress.ECU.C.Plan Early@31.12.2027").v > lookup("Progress.ECU.C.Plan Early").v);
});

test("график по кварталам: текущий план, факт до отчётной даты, выноска", () => {
    const t = base.series.find((s) => s.key === "Progress.Total.Overall");
    const d = PC.chartData(t, ["Plan Early", "Plan Late", "Actual", "Forecast"], { gran: "Q", reportDate: base.reportDate });
    assert.equal(d.labels.length, 16);
    assert.equal(d.labels[0], "1кв 25");
    assert.deepEqual(d.series.map((s) => s.role), ["plan", "planLate", "actual", "forecast"]);
    const actual = d.series[2].values, forecast = d.series[3].values;
    const last = actual.findLastIndex((v) => v !== null);
    assert.equal(forecast[last], actual[last]);
    assert.equal(actual[last + 1], null);
    assert.equal(d.callout.date, "11 Декабрь 2026");
    assert.ok(Math.abs(d.callout.variance - (d.callout.actual - d.callout.plan)) < 1e-9);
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

test("таблица физобъёмов: колонки от отчётной даты, Δ и остаток, строки «в т.ч.»", () => {
    const list = base.series.filter((s) => s.key.startsWith("Qty.ECU."));
    const t = PC.qtyTable(list, { date: base.reportDate, am2: true });
    const head = t.columns.map((c) => `${c.group}/${c.sub}`);
    assert.deepEqual(head.slice(0, 9), ["Всего/", "Ноябрь/Опер план", "Ноябрь/Факт", "04-Дек-26/Опер план", "04-Дек-26/Факт",
        "11-Дек-26/Опер план", "11-Дек-26/Факт", "11-Дек-26/Δ опер. план", "11-Дек-26/Остаток"]);
    assert.deepEqual(t.columns.slice(9).map((c) => c.group), ["Декабрь", "Январь", "Февраль", "Март", "2 кв", "3 кв", "4 кв", "2028"]);
    const mono = t.rows[0];
    assert.equal(mono.no, "1");
    assert.equal(mono.cells[0].v, 64173);
    const plan = mono.cells[5].v, fact = mono.cells[6].v;
    assert.equal(mono.cells[7].v, fact - plan);
    assert.equal(mono.cells[8].v, 64173 - fact);
    assert.equal(mono.cells[5].am2, PC.valueAt(list[0], "Am2 Plan", base.reportDate));
    const ktg = t.rows.find((r) => /КТГ/.test(r.name));
    assert.ok(ktg.child && ktg.no === "");
    assert.equal(t.rows.filter((r) => !r.child).length, 12);
});
