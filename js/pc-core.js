/*
 * PC — ядро: переменные из книги-базы, форматирование, подстановка {{меток}}.
 * Не зависит от Office.js — проверяется тестами в Node (tests/core.test.mjs).
 *
 * Как из Excel получаются переменные:
 *   1. Лист «Показатели» (колонки Ключ | Значение)      → {{P101.Прогресс}}
 *   2. Любой лист-таблица (строка 1 — заголовки,
 *      колонка A — уникальный код строки)                → {{KspTasks[P101-СМР-012].ForecastFinish}}
 *   3. Именованные ячейки Excel (Формулы → Диспетчер имён) → {{ИмяЯчейки}}
 *   Встроенные: {{_source}} файл базы, {{_loaded}} когда загружена, {{_updated}} дата обновления, {{_user}} кто обновил.
 *
 * Формат можно переопределить: {{ключ|0.0}}, {{ключ|0%}}, {{ключ|дата}}, {{ключ|#,##0}}.
 */
(function (root) {
    "use strict";

    const METRIC_KEY_HEADERS = /^(ключ|key|код показателя|показатель)$/i;
    const METRIC_VALUE_HEADERS = /^(значение|value)$/i;

    /* ---------- Форматирование ---------- */
    function stripFormat(code) {
        return String(code || "General").split(";")[0]
            .replace(/"[^"]*"/g, "")
            .replace(/\\./g, "")
            .replace(/[_*]./g, "")
            .replace(/\[(?![hms]\])[^\]]*\]/gi, "");
    }

    function isDateFormat(code) {
        const s = stripFormat(code);
        if (/^general$/i.test(s.trim())) return false;
        return /[dmyhs]/i.test(s.replace(/E[+-]/gi, ""));
    }

    function decimalsOf(code) {
        const m = /\.([0#?]+)/.exec(stripFormat(code));
        return m ? m[1].length : 0;
    }

    function serialToDate(serial) {
        return new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86400000));
    }

    function pad(n) { return String(n).padStart(2, "0"); }

    function formatDate(d, withTime) {
        const s = `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`;
        return withTime ? `${s} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}` : s;
    }

    function formatNumber(v, decimals, grouping) {
        return v.toLocaleString("ru-RU", {
            minimumFractionDigits: decimals,
            maximumFractionDigits: decimals,
            useGrouping: grouping,
        });
    }

    const DATE_OVERRIDES = /^(date|дата|дд\.мм\.гггг|dd\.mm\.yyyy)$/i;

    function normalizeOverride(fmt) {
        if (!fmt) return null;
        const f = fmt.trim();
        if (DATE_OVERRIDES.test(f)) return "dd.mm.yyyy";
        if (f === "%") return "0%";
        return f;
    }

    /** Текст значения так, как его показал бы Excel (упрощённо, русская локаль). */
    function formatValue(cell, override) {
        if (!cell) return "";
        if (cell.t === "s" || cell.t === "e") return String(cell.v);
        if (cell.t === "b") return cell.v ? "Да" : "Нет";
        const v = cell.v;
        const code = normalizeOverride(override) || cell.z || "General";
        if (isDateFormat(code)) return formatDate(serialToDate(v), /h/i.test(stripFormat(code)));
        if (stripFormat(code).includes("%")) return `${formatNumber(v * 100, decimalsOf(code), false)}%`;
        if (/^general$/i.test(stripFormat(code).trim())) {
            return Number(v.toFixed(10)).toLocaleString("ru-RU", { maximumFractionDigits: 10, useGrouping: false });
        }
        return formatNumber(v, decimalsOf(code), /#,##|0,0/.test(stripFormat(code)));
    }

    /** Формат для записи числа в ячейку Excel (коды форматов в Office.js — «английские»). */
    function excelNumberFormat(cell) {
        if (!cell || cell.t !== "n" || !cell.z || /^general$/i.test(cell.z)) return null;
        return cell.z;
    }

    /* ---------- Переменные ---------- */
    function cellText(cell) { return cell ? formatValue(cell).trim() : ""; }

    function buildVariables(book, fileName) {
        const vars = new Map(); // ключ в нижнем регистре → переменная
        const add = (key, cell, source) => {
            if (!key || !cell) return;
            const lower = key.toLowerCase();
            if (vars.has(lower)) return; // первый источник выигрывает
            vars.set(lower, { key, t: cell.t, v: cell.v, z: cell.z || null, text: formatValue(cell), source });
        };

        const sheetByName = new Map(book.sheets.map((s) => [s.name.toLowerCase(), s]));

        // 1. Именованные ячейки
        for (const n of book.names) {
            const sheet = sheetByName.get(n.sheet.toLowerCase());
            const pos = root.PCXlsx ? root.PCXlsx.parseRef(n.ref) : null;
            if (sheet && pos) add(n.name, (sheet.rows[pos.r] || [])[pos.c], `Имя: ${n.sheet}!${n.ref}`);
        }

        // 2–3. Листы
        const tables = [];
        for (const sheet of book.sheets) {
            const header = sheet.rows[0] || [];
            const h0 = cellText(header[0]);
            const h1 = cellText(header[1]);
            if (METRIC_KEY_HEADERS.test(h0) && METRIC_VALUE_HEADERS.test(h1)) {
                for (let r = 1; r < sheet.rows.length; r++) {
                    const row = sheet.rows[r] || [];
                    add(cellText(row[0]), row[1], `${sheet.name}, строка ${r + 1}`);
                }
                continue;
            }
            const cols = [];
            for (let c = 1; c < header.length; c++) {
                const h = cellText(header[c]);
                if (h) cols.push([c, h]);
            }
            if (!h0 || !cols.length) continue;
            let rowsCount = 0;
            for (let r = 1; r < sheet.rows.length; r++) {
                const row = sheet.rows[r] || [];
                const rowKey = cellText(row[0]);
                if (!rowKey) continue;
                rowsCount++;
                for (const [c, h] of cols) add(`${sheet.name}[${rowKey}].${h}`, row[c], `${sheet.name}!${r + 1}`);
            }
            tables.push({ sheet: sheet.name, rows: rowsCount, columns: cols.map(([, h]) => h) });
        }

        return { fileName, vars, tables, count: vars.size };
    }

    /* ---------- Метки ---------- */
    const PLACEHOLDER_RE = /\{\{\s*([^{}|]+?)\s*(?:\|\s*([^{}]*?)\s*)?\}\}/g;

    function hasPlaceholders(text) {
        return typeof text === "string" && /\{\{[^{}]+\}\}/.test(text);
    }

    function placeholders(template) {
        const out = [];
        String(template).replace(PLACEHOLDER_RE, (full, key, fmt) => { out.push({ full, key, fmt: fmt || null }); return full; });
        return out;
    }

    /**
     * Подставляет значения в шаблон.
     * ctx: { lookup(key) → переменная | undefined, builtins: { _source: "...", ... } }
     * Возвращает { text, missing[], single } — single: переменная, если шаблон состоит ровно из одной метки без формата.
     */
    function render(template, ctx) {
        const missing = [];
        const found = [];
        const text = String(template).replace(PLACEHOLDER_RE, (full, key, fmt) => {
            const builtin = ctx.builtins && Object.prototype.hasOwnProperty.call(ctx.builtins, key) ? ctx.builtins[key] : undefined;
            if (builtin !== undefined) return String(builtin);
            const v = ctx.lookup(key);
            if (!v) { missing.push(key); return full; }
            found.push({ v, fmt });
            return fmt ? formatValue(v, fmt) : v.text;
        });
        const ph = placeholders(template);
        const single = ph.length === 1 && String(template).trim() === ph[0].full && !ph[0].fmt && found.length === 1 ? found[0].v : null;
        return { text, missing, single };
    }

    /** Сравнение того, что сейчас в документе, с тем, что надстройка записала в прошлый раз. */
    function sameValue(a, b) {
        if (a === b) return true;
        if (a === null || a === undefined || b === null || b === undefined) return false;
        const na = typeof a === "number" ? a : Number(String(a).replace(",", "."));
        const nb = typeof b === "number" ? b : Number(String(b).replace(",", "."));
        if ((typeof a === "number" || typeof b === "number") && Number.isFinite(na) && Number.isFinite(nb)) {
            return Math.abs(na - nb) < 1e-9;
        }
        return String(a).trim().replace(/\s+/g, " ") === String(b).trim().replace(/\s+/g, " ");
    }

    function makeLookup(vars) {
        return (key) => vars.get(String(key).trim().toLowerCase());
    }

    root.PC = {
        buildVariables, render, placeholders, hasPlaceholders, formatValue, excelNumberFormat,
        sameValue, makeLookup, formatDate, isDateFormat,
    };
})(typeof globalThis !== "undefined" ? globalThis : this);
