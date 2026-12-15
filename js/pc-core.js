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
    const DATE_HEADERS = /^(дата|date|fridays?|пятниц[аы])$/i;
    const SERIES_GROUP_HEADERS = /^(kq|код|код kq|key|ключ|показатель|объект|проект|project|дисциплина|discipline)$/i;
    const REPORT_DATE_NAMES = [/^(отч[её]тная[ _]?дата|report[ _]?date)$/i, /^(дата[ _]?актуализации|data[ _]?date)$/i];
    const ACTUAL_RE = /actual|факт/i;
    const FORECAST_RE = /forecast|прогноз/i;
    const PLAN_RE = /plan|план/i;
    const EARLY_RE = /early|ранн/i;
    const LATE_RE = /late|поздн/i;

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

    /* Лист-справочник (Index): Sheet | Key (или Tag) [| Name | UoM | Total | Parent].
     * Key — начало метки для листа: «Progress.ECU», «Qty.ECU.KQ-03-00». Метки не зависят от названий листов. */
    const INDEX_SHEET_HEADERS = /^(sheet|лист)$/i;
    const INDEX_TAG_HEADERS = /^(key|tag|метка|ключ)$/i;
    const INDEX_ATTRS = [[/^(name|наименование)$/i, "Name"], [/^(uom|ед|ед\.? ?изм\.?|unit)$/i, "UoM"], [/^(parent|в т\.? ?ч\.?|родитель)$/i, "Parent"]];
    const INDEX_TOTAL_HEADERS = /^(total|всего|итого)$/i;

    function readIndexSheet(sheet) {
        const header = (sheet.rows[0] || []).map((c) => cellText(c));
        const cs = header.findIndex((h) => INDEX_SHEET_HEADERS.test(h));
        const ct = header.findIndex((h) => INDEX_TAG_HEADERS.test(h));
        if (cs < 0 || ct < 0) return null;
        const ctot = header.findIndex((h) => INDEX_TOTAL_HEADERS.test(h));
        const attrCols = [];
        header.forEach((h, c) => { const hit = INDEX_ATTRS.find(([re]) => re.test(h)); if (hit) attrCols.push([c, hit[1]]); });
        const map = new Map();
        for (let r = 1; r < sheet.rows.length; r++) {
            const row = sheet.rows[r] || [];
            const sh = cellText(row[cs]), tag = cellText(row[ct]);
            if (!sh || !tag) continue;
            const attrs = {};
            for (const [c, name] of attrCols) { const t = cellText(row[c]); if (t) attrs[name] = t; }
            const tot = ctot >= 0 ? row[ctot] : null;
            map.set(sh.toLowerCase(), { tag, attrs, total: tot && tot.t === "n" ? tot.v : null, totalZ: tot && tot.z });
        }
        return map;
    }

    /* Широкий лист КСП: строка блоков (Overall | Engineering | … или KQ) над строкой заголовков (Fridays | W/M | меры…).
     * Каждый блок — отдельный ряд: <ключ листа>.<код блока>. */
    const LEVEL_CODES = [[/^overall|^epc$|^общ/i, "Overall"], [/^eng|^проект/i, "E"], [/^proc|^закуп|^постав/i, "P"],
        [/^constr|^стр|^смр/i, "C"], [/^comm|^пнр|^пуско/i, "COM"]];

    function blockCode(label) {
        const t = String(label).trim();
        const hit = LEVEL_CODES.find(([re]) => re.test(t));
        if (hit) return hit[1];
        const kq = /\bKQ-[\w.-]+/i.exec(t);
        return kq ? kq[0].toUpperCase() : t;
    }

    /** Название меры в метке: Am3 — текущий план (без приставки), без Am3 — базовый план Am2. */
    function measureCode(header) {
        const t = String(header).toLowerCase();
        const am3 = /\bam\s*3\b|amendment\s*3|опер/.test(t);
        if (FORECAST_RE.test(t)) return "Forecast";
        if (ACTUAL_RE.test(t)) return am3 ? "Am3 Actual" : "Actual";
        if (PLAN_RE.test(t)) {
            const kind = EARLY_RE.test(t) ? "Plan Early" : LATE_RE.test(t) ? "Plan Late" : "Plan";
            return am3 ? kind : `Am2 ${kind}`;
        }
        return String(header).trim();
    }

    /** Ключ листа без Index: «PRG ECU» → Progress.ECU, «PRG TOTAL» → Progress.Total, «ECU KQ-03-00» → Qty.ECU.KQ-03-00. */
    function sheetKey(name) {
        let m = /^(?:prg|progress|прогресс)\s+(.+)$/i.exec(name);
        if (m) return `Progress.${/^total|общ/i.test(m[1]) ? "Total" : m[1].trim()}`;
        m = /^(.+?)\s+(KQ-\S+)$/i.exec(name);
        if (m) return `Qty.${m[1].trim()}.${m[2].toUpperCase()}`;
        m = /^(?:qty|физ\S*)\s+(.+)$/i.exec(name);
        if (m) return `Qty.${m[1].trim()}`;
        return name;
    }

    function detectWideSheet(sheet) {
        for (let h = 0; h < Math.min(6, sheet.rows.length); h++) {
            const header = (sheet.rows[h] || []).map((c) => cellText(c));
            const dateCol = header.findIndex((x) => DATE_HEADERS.test(x));
            if (dateCol < 0) continue;
            // строка блоков — ближайшая сверху непустая; объединённые ячейки протягиваем вправо
            let blocks = null;
            for (let b = h - 1; b >= 0 && !blocks; b--) {
                const row = (sheet.rows[b] || []).map((c) => cellText(c));
                if (row.some((x, c) => x && c !== dateCol && !/^\d+([.,]\d+)?$/.test(x))) blocks = row;
            }
            const cols = [];
            let current = "";
            header.forEach((x, c) => {
                if (blocks && blocks[c] && !/^\d+([.,]\d+)?$/.test(blocks[c])) current = blocks[c];
                if (!x || c === dateCol) return;
                if (!isNumericColumn(sheet.rows.slice(h), c)) return;
                cols.push({ c, block: current, measure: measureCode(x) });
            });
            if (!cols.length) return null;
            // если есть только «Am3 Actual» — это и есть факт
            const byBlock = new Map();
            for (const col of cols) { if (!byBlock.has(col.block)) byBlock.set(col.block, []); byBlock.get(col.block).push(col); }
            for (const list of byBlock.values()) {
                if (!list.some((x) => x.measure === "Actual")) { const a = list.find((x) => x.measure === "Am3 Actual"); if (a) a.measure = "Actual"; }
            }
            return { headerRow: h, dateCol, cols };
        }
        return null;
    }

    function readWide(sheet, spec, out, index) {
        const map = index.get(sheet.name.toLowerCase());
        const base = map ? map.tag : sheetKey(sheet.name);
        const blocks = [...new Set(spec.cols.map((x) => x.block))];
        let made = 0;
        for (const block of blocks) {
            const k = block ? `${base}.${blockCode(block)}` : base;
            const cols = spec.cols.filter((x) => x.block === block);
            const attrs = { ...(map ? map.attrs : {}) };
            if (block) attrs.Name = `${attrs.Name ? `${attrs.Name} · ` : ""}${block}`;
            const s = { key: k, sheet: sheet.name, measures: [...new Set(cols.map((x) => x.measure))], attrs,
                total: !block && map ? map.total : null, z: {}, byDate: new Map() };
            for (let r = spec.headerRow + 1; r < sheet.rows.length; r++) {
                const row = sheet.rows[r] || [];
                const d = toSerial(row[spec.dateCol]);
                if (d === null) continue;
                const point = {};
                for (const col of cols) {
                    const cell = row[col.c];
                    if (!cell || cell.t !== "n") continue;
                    point[col.measure] = cell.v;
                    if (!s.z[col.measure] && cell.z && !/^general$/i.test(cell.z)) s.z[col.measure] = cell.z;
                }
                s.byDate.set(d, point);
            }
            out.set(k.toLowerCase(), s);
            made++;
        }
        return made;
    }

    function readSeries(sheet, spec, out, mapping) {
        for (let r = 1; r < sheet.rows.length; r++) {
            const row = sheet.rows[r] || [];
            const d = toSerial(row[spec.dateCol]);
            if (d === null) continue;
            const key = mapping ? mapping.tag : (spec.groups.map(([c]) => cellText(row[c])).filter(Boolean).join(".") || sheet.name);
            let s = out.get(key.toLowerCase());
            if (!s) {
                s = { key, sheet: sheet.name, measures: spec.measures.map(([, h]) => h), attrs: { ...(mapping ? mapping.attrs : {}) },
                    total: mapping ? mapping.total : null, z: {}, byDate: new Map() };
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
        return { key: s.key, sheet: s.sheet, measures: s.measures, attrs: s.attrs, total: s.total, z: s.z, points };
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

    /** Предыдущее непустое значение меры до точки, на которую приходится date (для «за неделю»). */
    function previousValue(series, measure, date) {
        let last = null, prev = null;
        for (const p of series.points) {
            if (date !== null && date !== undefined && p.d > date) break;
            if (typeof p.v[measure] === "number") { prev = last; last = p.v[measure]; }
        }
        return prev;
    }

    function findMeasure(series, re, notRe) {
        return series.measures.find((m) => re.test(m) && !(notRe && notRe.test(m))) || null;
    }

    /** Какие меры ряда — план ранний/поздний, факт, прогноз. */
    function roles(series) {
        let plans = series.measures.filter((m) => PLAN_RE.test(m) && !FORECAST_RE.test(m) && !/^am\s*2/i.test(m));
        if (!plans.length) plans = series.measures.filter((m) => PLAN_RE.test(m) && !FORECAST_RE.test(m));
        plans.sort((a, b) => (EARLY_RE.test(b) ? 1 : 0) - (EARLY_RE.test(a) ? 1 : 0));
        return {
            plan: plans[0] || null,
            planLate: plans.find((m) => LATE_RE.test(m)) || null,
            actual: series.measures.includes("Actual") ? "Actual" : findMeasure(series, ACTUAL_RE),
            forecast: findMeasure(series, FORECAST_RE),
        };
    }

    function roleOf(series, measure) {
        const r = roles(series);
        if (measure === r.actual) return "actual";
        if (measure === r.forecast) return "forecast";
        if (measure === r.planLate) return "planLate";
        if (measure === r.plan) return "plan";
        return "other";
    }

    function isPercentSeries(series) {
        return series.measures.some((m) => /%/.test(series.z[m] || ""));
    }

    function seriesTotal(series) {
        if (typeof series.total === "number") return series.total;
        const r = roles(series);
        return r.plan ? valueAt(series, r.plan, null) : null;
    }

    /**
     * Производные переменные ряда на дату (как в базе, по-английски):
     *   <ряд>.<Мера>  · Total (объём всего) · Variance (Actual − Plan Early) · Weekly (Actual за последнюю неделю)
     *   Pct (Actual / Total) и Remaining (Total − Actual) — для физобъёмов · Name, UoM — атрибуты.
     */
    function seriesVariables(series, date) {
        const out = [];
        const num = (key, v, z) => { if (typeof v === "number" && Number.isFinite(v)) out.push([key, { t: "n", v, z: z || null }]); };
        for (const m of series.measures) num(`${series.key}.${m}`, valueAt(series, m, date), series.z[m]);
        const r = roles(series);
        const zA = series.z[r.actual] || series.z[r.plan];
        const total = seriesTotal(series);
        const actual = r.actual ? valueAt(series, r.actual, date) : null;
        const plan = r.plan ? valueAt(series, r.plan, date) : null;
        num(`${series.key}.Total`, total, zA);
        if (actual !== null && plan !== null) num(`${series.key}.Variance`, actual - plan, zA);
        if (actual !== null) {
            const prev = previousValue(series, r.actual, date);
            if (prev !== null) num(`${series.key}.Weekly`, actual - prev, zA);
            if (!isPercentSeries(series) && total) {
                num(`${series.key}.Pct`, actual / total, "0.0%");
                num(`${series.key}.Remaining`, total - actual, zA);
            }
        }
        for (const [h, t] of Object.entries(series.attrs)) out.push([`${series.key}.${h}`, { t: "s", v: t }]);
        return out;
    }

    /* ---------- Данные для графика: недели, месяцы или кварталы ---------- */
    const MONTHS_SHORT = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"];
    const MONTHS_FULL = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"];

    function ymd(serial) {
        const d = serialToDate(serial);
        return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()];
    }

    function periodEnds(first, last, gran) {
        const [y0, m0] = ymd(first);
        const [y1, m1] = ymd(last);
        const step = gran === "Q" ? 3 : 1;
        let y = y0, m = gran === "Q" ? Math.ceil(m0 / 3) * 3 : m0;
        const out = [];
        while (y < y1 || (y === y1 && m <= (gran === "Q" ? Math.ceil(m1 / 3) * 3 : m1))) {
            out.push(dateSerial(y, m + 1, 0)); // последний день месяца m
            m += step;
            if (m > 12) { m -= 12; y++; }
        }
        return out;
    }

    function periodLabel(serial, gran) {
        const [y, m, d] = ymd(serial);
        const yy = String(y).slice(2);
        if (gran === "Q") return `${Math.ceil(m / 3)}кв ${yy}`;
        if (gran === "M") return `${MONTHS_SHORT[m - 1]} ${yy}`;
        return `${pad(d)}.${pad(m)}.${yy}`;
    }

    /** «04 Декабрь 2026» — как в выноске на графике КСП. */
    function longDate(serial) {
        const [y, m, d] = ymd(serial);
        return `${pad(d)} ${MONTHS_FULL[m - 1]} ${y}`;
    }

    /**
     * opts: { gran: "W"|"M"|"Q", reportDate }
     * Факт — только до отчётной даты, прогноз — после неё; прогноз начинается от последней точки факта.
     */
    function chartData(series, measures, opts) {
        const gran = (opts && opts.gran) || "W";
        const rd = opts && opts.reportDate != null ? opts.reportDate : null;
        const pts = series.points.filter((p) => measures.some((m) => typeof p.v[m] === "number"));
        if (!pts.length) return { gran, labels: [], ends: [], series: measures.map((m) => ({ name: m, role: roleOf(series, m), values: [] })), reportPos: null, callout: null };
        const ends = gran === "W" ? pts.map((p) => p.d) : periodEnds(pts[0].d, pts[pts.length - 1].d, gran);
        const out = measures.map((m) => {
            const role = roleOf(series, m);
            const values = ends.map((e) => {
                if (role === "actual" && rd !== null && e > rd) return null;
                if (role === "forecast" && rd !== null && e <= rd) return null;
                if (gran === "W") { const p = pts.find((q) => q.d === e); return p && typeof p.v[m] === "number" ? p.v[m] : null; }
                return valueAt(series, m, e);
            });
            return { name: m, role, values };
        });
        const act = out.find((s) => s.role === "actual");
        const fc = out.find((s) => s.role === "forecast");
        if (act && fc) { // прогноз продолжает факт без разрыва
            const i = act.values.reduce((acc, v, k) => (v !== null ? k : acc), -1);
            if (i >= 0) fc.values[i] = act.values[i];
        }
        let reportPos = null, callout = null;
        if (rd !== null) {
            const k = ends.findIndex((e) => e >= rd);
            if (k === 0) reportPos = 0;
            else if (k > 0) reportPos = k - 1 + (rd - ends[k - 1]) / (ends[k] - ends[k - 1]);
            const r = roles(series);
            const plan = r.plan ? valueAt(series, r.plan, rd) : null;
            const actual = r.actual ? valueAt(series, r.actual, rd) : null;
            callout = { date: longDate(rd), plan, actual, variance: plan !== null && actual !== null ? actual - plan : null, z: series.z[r.actual] || series.z[r.plan] || null };
        }
        return { gran, labels: ends.map((e) => periodLabel(e, gran)), ends, series: out, reportPos, callout };
    }

    /* ---------- Таблица физобъёмов (как в отчёте КСП) ----------
     * По отчётной дате (пятница) колонки строятся сами:
     *   Всего | прошлый месяц: план, факт | прошлая неделя: план, факт | текущая неделя: план, факт, Δ, остаток |
     *   текущий месяц и 3 следующих | кварталы до конца следующего года | годы до конца данных.
     * План — Am3 (опер.), мелко над ним — Am2. Значения накопительные. */
    const MONTHS_RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"];
    const MONTHS_GEN = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"];

    function monthEnd(y, m) { return dateSerial(y, m + 1, 0); } // m: 1..12

    /** Значение факта ровно за неделю, которая заканчивается датой (без «протягивания» прошлой недели). */
    function weekValue(series, measure, date) {
        for (const p of series.points) {
            if (p.d > date) break;
            if (p.d > date - 7 && typeof p.v[measure] === "number") return p.v[measure];
        }
        return null;
    }

    function qtyColumns(date, lastDate) {
        const [y, m, d] = ymd(date);
        const wk = (x) => { const [yy, mm, dd] = ymd(x); return `${pad(dd)}-${MONTHS_GEN[mm - 1]}-${String(yy).slice(2)}`; };
        const pm = m === 1 ? [y - 1, 12] : [y, m - 1];
        const cols = [{ kind: "total", group: "Всего", sub: "" }];
        const prevMonth = monthEnd(pm[0], pm[1]);
        cols.push({ kind: "plan", at: prevMonth, group: MONTHS_RU[pm[1] - 1], sub: "Опер план", span: "pm" });
        cols.push({ kind: "fact", at: prevMonth, group: MONTHS_RU[pm[1] - 1], sub: "Факт", span: "pm", cumulative: true });
        cols.push({ kind: "plan", at: date - 7, group: wk(date - 7), sub: "Опер план", span: "pw" });
        cols.push({ kind: "fact", at: date - 7, group: wk(date - 7), sub: "Факт", span: "pw" });
        cols.push({ kind: "plan", at: date, group: wk(date), sub: "Опер план", span: "cw", current: true });
        cols.push({ kind: "fact", at: date, group: wk(date), sub: "Факт", span: "cw", current: true });
        cols.push({ kind: "delta", at: date, group: wk(date), sub: "Δ опер. план", span: "cw", current: true });
        cols.push({ kind: "rest", at: date, group: wk(date), sub: "Остаток", span: "cw", current: true });
        // будущее: текущий месяц + 3 месяца, затем кварталы до конца следующего года, затем годы
        let yy = y, mm = m;
        for (let i = 0; i < 4; i++) {
            const e = monthEnd(yy, mm);
            if (e > lastDate && i) break;
            cols.push({ kind: "plan", at: e, group: `${MONTHS_RU[mm - 1]}`, year: yy, sub: i ? "План" : "Опер план", future: true });
            mm++; if (mm > 12) { mm = 1; yy++; }
        }
        let q = Math.ceil(mm / 3);
        if ((mm - 1) % 3 !== 0) q++; // начинаем с первого полного квартала
        let qy = yy;
        if (q > 4) { q = 1; qy++; }
        while (qy <= y + 1) {
            const e = monthEnd(qy, q * 3);
            if (e > lastDate) break;
            cols.push({ kind: "plan", at: e, group: `${q} кв`, year: qy, sub: "План", future: true });
            q++; if (q > 4) { q = 1; qy++; }
        }
        for (let yr = qy; ; yr++) {
            const e = monthEnd(yr, 12);
            const lastYear = ymd(lastDate)[0];
            if (yr > lastYear) break;
            cols.push({ kind: "plan", at: Math.min(e, lastDate), group: String(yr), year: yr, sub: "План", future: true, wholeYear: true });
        }
        return cols;
    }

    /**
     * seriesList — ряды физобъёмов одной установки (в порядке Index); opts: { date, am2 }.
     * Возвращает { date, columns, rows: [{ key, no, name, uom, child, cells: [{ v, am2 }] }] }.
     */
    function qtyTable(seriesList, opts) {
        const date = opts.date;
        const last = Math.max(...seriesList.map((s) => (s.points.length ? s.points[s.points.length - 1].d : date)));
        const columns = qtyColumns(date, last);
        let no = 0;
        const rows = seriesList.map((s) => {
            const r = roles(s);
            const am2 = s.measures.find((m) => /^am\s*2/i.test(m) && PLAN_RE.test(m)) || null;
            const child = !!s.attrs.Parent;
            if (!child) no++;
            const total = seriesTotal(s);
            const cells = columns.map((c) => {
                if (c.kind === "total") return { v: total, am2: am2 ? valueAt(s, am2, null) : null };
                const plan = r.plan ? valueAt(s, r.plan, c.at) : null;
                const planAm2 = am2 ? valueAt(s, am2, c.at) : null;
                if (c.kind === "plan") return { v: plan, am2: planAm2 };
                const fact = r.actual ? (c.cumulative ? valueAt(s, r.actual, c.at) : weekValue(s, r.actual, c.at)) : null;
                if (c.kind === "fact") return { v: fact };
                if (c.kind === "delta") return { v: fact !== null && plan !== null ? fact - plan : null };
                if (c.kind === "rest") {
                    const done = r.actual ? valueAt(s, r.actual, c.at) : null;
                    return { v: total !== null ? total - (done || 0) : null };
                }
                return { v: null };
            });
            return { key: s.key, no: child ? "" : String(no), name: s.attrs.Name || s.key, uom: s.attrs.UoM || "", child, cells };
        });
        return { date, columns, rows, am2: !!opts.am2 };
    }

    function isoWeek(serial) {
        const d = serialToDate(serial);
        const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
        t.setUTCDate(t.getUTCDate() + 4 - (t.getUTCDay() || 7));
        return Math.ceil(((t - Date.UTC(t.getUTCFullYear(), 0, 1)) / 86400000 + 1) / 7);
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
        const index = new Map();
        const indexSheets = new Set();
        for (const sheet of book.sheets) {
            const m = readIndexSheet(sheet);
            if (!m) continue;
            indexSheets.add(sheet);
            for (const [k, v] of m) index.set(k, v);
        }
        for (const sheet of book.sheets) {
            if (indexSheets.has(sheet)) continue;
            const wide = detectWideSheet(sheet);
            if (wide && (wide.headerRow > 0 || index.has(sheet.name.toLowerCase()) || sheetKey(sheet.name) !== sheet.name)) {
                const made = readWide(sheet, wide, rawSeries, index);
                tables.push({ sheet: sheet.name, rows: made, columns: [...new Set(wide.cols.map((x) => x.measure))], kind: "series" });
                continue;
            }
            const spec = detectSeriesSheet(sheet);
            if (spec) {
                const before = rawSeries.size;
                readSeries(sheet, spec, rawSeries, index.get(sheet.name.toLowerCase()));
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
        for (const re of REPORT_DATE_NAMES) {
            for (const v of vars.values()) {
                if (reportDate === null && re.test(v.key.replace(/\s+/g, " ")) && v.t === "n") reportDate = Math.floor(v.v);
            }
        }
        if (reportDate === null && series.length) {
            for (const s of series) {
                const a = roles(s).actual;
                for (const p of s.points) if (a && typeof p.v[a] === "number" && (reportDate === null || p.d > reportDate)) reportDate = p.d;
            }
            if (reportDate !== null) add("ОтчетнаяДата", { t: "n", v: reportDate, z: "dd.mm.yyyy" }, "последняя дата с фактом");
        }
        if (reportDate !== null) {
            add("ReportDate", { t: "n", v: reportDate, z: "dd.mm.yyyy" }, "отчётная дата");
            add("ReportWeek", { t: "s", v: `W ${isoWeek(reportDate)}` }, "отчётная неделя");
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
        serialToDate, isPercentSeries, longDate, seriesTotal, qtyTable,
    };
})(typeof globalThis !== "undefined" ? globalThis : this);
