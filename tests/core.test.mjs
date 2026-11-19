// Запуск: node --test tests/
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
const lookup = PC.makeLookup(base.vars);
const ctx = { lookup, builtins: { _source: "KSP_base_sample.xlsx" } };

test("читает листы и именованные ячейки", () => {
    assert.deepEqual(book.sheets.map((s) => s.name), ["Показатели", "Projects", "KspTasks", "Инфо"]);
    assert.equal(book.names[0].name, "ДатаАктуализации");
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
