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

    /* ---------- Временные ряды (прогресс, физобъёмы) ---------- */
    const DATE_HEADERS = /^(дата|date)$/i;
    const SERIES_GROUP_HEADERS = /^(kq|код|код kq|key|ключ|показатель|объект|проект|project|дисциплина|discipline)$/i;
    const REPORT_DATE_NAMES = /^(отч[её]тная[ _]?дата|report[ _]?date|дата[ _]?актуализации|data[ _]?date)$/i;
    const ACTUAL_RE = /actual|факт/i;
    const FORECAST_RE = /forecast|прогноз/i;
    const PLAN_RE = /plan|план/i;
    const EARLY_RE = /early|ранн/i;

    function dateSerial(y, m, d) { return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; }

    /** Дата из ячейки или текста: число Excel, «31.03.2026», «2026-03-31» → номер дня Excel. */
    function toSerial(x) {
        if (x === null || x === undefined || x === "") return null;
        if (typeof x === "object") {
            if (x.t === "n") return Math.floor(x.v);
            x = x.v;
        }
        if (typeof x === "number") return Math.floor(x);
        const s = String(x).trim();
        let m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(s);
        if (m) return dateSerial(+m[3], +m[2], +m[1]);
        m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
        if (m) return dateSerial(+m[1], +m[2], +m[3]);
        return null;
    }

    function isNumericColumn(rows, c) {
        let n = 0, total = 0;
        for (let r = 1; r < rows.length; r++) {
            const cell = (rows[r] || [])[c];
            if (!cell) continue;
            total++;
            if (cell.t === "n") n++;
        }
        return total > 0 && n / total >= 0.8;
    }

    /** Лист-ряд: есть колонка «Дата» и хотя бы одна числовая колонка (мера). */
    function detectSeriesSheet(sheet) {
        const header = (sheet.rows[0] || []).map((c) => cellText(c));
        const dateCol = header.findIndex((h) => DATE_HEADERS.test(h));
        if (dateCol < 0 || sheet.rows.length < 3) return null;
        const groups = [], measures = [], attrs = [];
        header.forEach((h, c) => {
            if (!h || c === dateCol) return;
            if (SERIES_GROUP_HEADERS.test(h)) groups.push([c, h]);
            else if (isNumericColumn(sheet.rows, c)) measures.push([c, h]);
            else attrs.push([c, h]);
        });
        return measures.length ? { dateCol, groups, measures, attrs } : null;
    }

    function readSeries(sheet, spec, out) {
        for (let r = 1; r < sheet.rows.length; r++) {
            const row = sheet.rows[r] || [];
            const d = toSerial(row[spec.dateCol]);
            if (d === null) continue;
            const key = spec.groups.map(([c]) => cellText(row[c])).filter(Boolean).join(".") || sheet.name;
            let s = out.get(key.toLowerCase());
            if (!s) {
                s = { key, sheet: sheet.name, measures: spec.measures.map(([, h]) => h), attrs: {}, z: {}, byDate: new Map() };
                out.set(key.toLowerCase(), s);
            }
            for (const [c, h] of spec.attrs) {
                const t = cellText(row[c]);
                if (t && !s.attrs[h]) s.attrs[h] = t;
            }
            const point = s.byDate.get(d) || {};
            for (const [c, h] of spec.measures) {
                const cell = row[c];
                if (!cell || cell.t !== "n") continue;
                point[h] = cell.v;
                if (!s.z[h] && cell.z && !/^general$/i.test(cell.z)) s.z[h] = cell.z;
            }
            s.byDate.set(d, point);
        }
    }

    function finishSeries(s) {
        const points = [...s.byDate.entries()].sort((a, b) => a[0] - b[0]).map(([d, v]) => ({ d, v }));
        return { key: s.key, sheet: s.sheet, measures: s.measures, attrs: s.attrs, z: s.z, points };
    }

    /** Значение меры на дату: последнее непустое значение на эту дату или раньше. */
    function valueAt(series, measure, date) {
        let out = null;
        for (const p of series.points) {
            if (date !== null && date !== undefined && p.d > date) break;
            if (typeof p.v[measure] === "number") out = p.v[measure];
        }
        return out;
    }

    function findMeasure(series, re, notRe) {
        return series.measures.find((m) => re.test(m) && !(notRe && notRe.test(m))) || null;
    }

    /** Какие меры ряда — план (ранний первым), факт, прогноз. */
    function roles(series) {
        const plans = series.measures.filter((m) => PLAN_RE.test(m) && !FORECAST_RE.test(m));
        plans.sort((a, b) => (EARLY_RE.test(b) ? 1 : 0) - (EARLY_RE.test(a) ? 1 : 0));
        return { plan: plans[0] || null, actual: findMeasure(series, ACTUAL_RE), forecast: findMeasure(series, FORECAST_RE) };
    }

    /** Производные переменные ряда на отчётную дату. */
    function seriesVariables(series, date) {
        const out = [];
        const num = (key, v, z) => { if (typeof v === "number" && Number.isFinite(v)) out.push([key, { t: "n", v, z: z || null }]); };
        for (const m of series.measures) {
            num(`${series.key}.${m}`, valueAt(series, m, date), series.z[m]);
            num(`${series.key}.${m}.Итого`, valueAt(series, m, null), series.z[m]);
        }
        const r = roles(series);
        const total = r.plan ? valueAt(series, r.plan, null) : null;
        const actual = r.actual ? valueAt(series, r.actual, date) : null;
        const plan = r.plan ? valueAt(series, r.plan, date) : null;
        if (actual !== null && total) num(`${series.key}.Прогресс`, actual / total, "0%");
        if (actual !== null && plan !== null) num(`${series.key}.Отклонение`, actual - plan, series.z[r.actual]);
        for (const [h, t] of Object.entries(series.attrs)) out.push([`${series.key}.${h}`, { t: "s", v: t }]);
        return out;
    }

    /** Данные для графика: подписи-даты и значения выбранных мер (null — нет значения). */
    function chartData(series, measures, opts) {
        const from = opts && opts.from != null ? opts.from : -Infinity;
        const to = opts && opts.to != null ? opts.to : Infinity;
        const pts = series.points.filter((p) => p.d >= from && p.d <= to && measures.some((m) => typeof p.v[m] === "number"));
        return {
            dates: pts.map((p) => p.d),
            labels: pts.map((p) => formatDate(serialToDate(p.d))),
            series: measures.map((m) => ({ name: m, values: pts.map((p) => (typeof p.v[m] === "number" ? p.v[m] : null)) })),
        };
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
        const rawSeries = new Map();
        for (const sheet of book.sheets) {
            const spec = detectSeriesSheet(sheet);
            if (spec) {
                const before = rawSeries.size;
                readSeries(sheet, spec, rawSeries);
                tables.push({ sheet: sheet.name, rows: rawSeries.size - before, columns: spec.measures.map(([, h]) => h), kind: "series" });
                continue;
            }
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

        // Ряды: отчётная дата — из именованной ячейки/показателя, иначе последняя дата с фактом
        const series = [...rawSeries.values()].map(finishSeries);
        let reportDate = null;
        for (const v of vars.values()) {
            if (REPORT_DATE_NAMES.test(v.key.replace(/\s+/g, " ")) && v.t === "n") { reportDate = Math.floor(v.v); break; }
        }
        if (reportDate === null && series.length) {
            for (const s of series) {
                const a = roles(s).actual;
                for (const p of s.points) if (a && typeof p.v[a] === "number" && (reportDate === null || p.d > reportDate)) reportDate = p.d;
            }
            if (reportDate !== null) add("ОтчетнаяДата", { t: "n", v: reportDate, z: "dd.mm.yyyy" }, "последняя дата с фактом");
        }
        for (const s of series) {
            for (const [key, cell] of seriesVariables(s, reportDate)) add(key, cell, `ряд ${s.sheet}: ${s.key}`);
        }

        return { fileName, vars, tables, series, reportDate, count: vars.size };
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

    /**
     * Поиск переменной. Для рядов можно указать дату: {{PE-UIO.ПИР.KQ-02-00.Actual@31.03.2026}}
     * (также Прогресс@дата, Отклонение@дата) — значение на эту дату вместо отчётной.
     */
    function makeLookup(vars, seriesList) {
        const byKey = new Map((seriesList || []).map((s) => [s.key.toLowerCase(), s]));
        return (rawKey) => {
            const key = String(rawKey).trim();
            const hit = vars.get(key.toLowerCase());
            if (hit || !key.includes("@")) return hit;
            const at = key.lastIndexOf("@");
            const date = toSerial(key.slice(at + 1).trim());
            const path = key.slice(0, at).trim();
            const dot = path.lastIndexOf(".");
            if (date === null || dot < 0) return undefined;
            const s = byKey.get(path.slice(0, dot).toLowerCase());
            if (!s) return undefined;
            const want = path.slice(dot + 1).toLowerCase();
            const found = seriesVariables(s, date).find(([k]) => k.slice(s.key.length + 1).toLowerCase() === want);
            if (!found) return undefined;
            const cell = found[1];
            return { key, t: cell.t, v: cell.v, z: cell.z || null, text: formatValue(cell), source: `ряд ${s.key} на ${formatDate(serialToDate(date))}` };
        };
    }

    root.PC = {
        buildVariables, render, placeholders, hasPlaceholders, formatValue, excelNumberFormat,
        sameValue, makeLookup, formatDate, isDateFormat, chartData, roles, valueAt, toSerial,
        serialToDate,
    };
})(typeof globalThis !== "undefined" ? globalThis : this);
