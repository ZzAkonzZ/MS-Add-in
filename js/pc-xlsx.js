/*
 * PCXlsx — минимальный читатель .xlsx/.xlsm и .csv без внешних библиотек.
 * Распаковка zip — встроенным в браузер DecompressionStream("deflate-raw").
 * Читаются: листы (значения, в т.ч. закэшированные результаты формул), числовые форматы, именованные ячейки.
 * Файл никуда не отправляется — всё происходит локально.
 */
(function (root) {
    "use strict";

    /* ---------- ZIP ---------- */
    async function inflateRaw(bytes) {
        const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        return new Uint8Array(await new Response(stream).arrayBuffer());
    }

    function readZipDirectory(buf) {
        const bytes = new Uint8Array(buf);
        const view = new DataView(buf);
        let eocd = -1;
        for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
            if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
        }
        if (eocd < 0) throw new Error("Файл не похож на .xlsx (не найден каталог zip)");
        const count = view.getUint16(eocd + 10, true);
        let p = view.getUint32(eocd + 16, true);
        const utf8 = new TextDecoder("utf-8");
        const entries = {};
        for (let n = 0; n < count; n++) {
            if (view.getUint32(p, true) !== 0x02014b50) throw new Error("Повреждённый каталог zip");
            const method = view.getUint16(p + 10, true);
            const compSize = view.getUint32(p + 20, true);
            const nameLen = view.getUint16(p + 28, true);
            const extraLen = view.getUint16(p + 30, true);
            const commentLen = view.getUint16(p + 32, true);
            const localOffset = view.getUint32(p + 42, true);
            const name = utf8.decode(bytes.subarray(p + 46, p + 46 + nameLen));
            entries[name] = { method, compSize, localOffset };
            p += 46 + nameLen + extraLen + commentLen;
        }
        return {
            has: (name) => Object.prototype.hasOwnProperty.call(entries, name),
            async text(name) {
                const e = entries[name];
                if (!e) return null;
                const lh = e.localOffset;
                const start = lh + 30 + view.getUint16(lh + 26, true) + view.getUint16(lh + 28, true);
                const data = bytes.subarray(start, start + e.compSize);
                let raw;
                if (e.method === 0) raw = data;
                else if (e.method === 8) raw = await inflateRaw(data);
                else throw new Error(`Неподдерживаемый метод сжатия ${e.method} (${name})`);
                return utf8.decode(raw);
            },
        };
    }

    /* ---------- XML helpers (структура xlsx предсказуема, поэтому достаточно регулярных выражений) ---------- */
    function decodeXml(s) {
        return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (m, e) => {
            const k = e.toLowerCase();
            if (k === "amp") return "&";
            if (k === "lt") return "<";
            if (k === "gt") return ">";
            if (k === "quot") return '"';
            if (k === "apos") return "'";
            if (k[1] === "x") return String.fromCodePoint(parseInt(k.slice(2), 16));
            return String.fromCodePoint(parseInt(k.slice(1), 10));
        });
    }

    function attrs(tagText) {
        const o = {};
        tagText.replace(/([\w:]+)\s*=\s*"([^"]*)"/g, (m, k, v) => { o[k] = decodeXml(v); return m; });
        return o;
    }

    function allText(xml) {
        // Текст из всех <t>…</t>, без фонетических подсказок <rPh>
        const clean = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
        let out = "";
        clean.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (m, t) => { out += decodeXml(t); return m; });
        return out;
    }

    /* ---------- Форматы ---------- */
    const BUILTIN_FORMATS = {
        0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
        14: "dd.mm.yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
        20: "h:mm", 21: "h:mm:ss", 22: "dd.mm.yyyy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
        39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0",
        48: "##0.0E+0", 49: "@",
    };

    function parseStyles(xml) {
        if (!xml) return [];
        const custom = {};
        xml.replace(/<numFmt\b([^>]*)\/?>/g, (m, a) => {
            const at = attrs(a);
            custom[at.numFmtId] = at.formatCode;
            return m;
        });
        const block = (xml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || "";
        const list = [];
        block.replace(/<xf\b([^>]*?)\/?>/g, (m, a) => {
            const id = attrs(a).numFmtId || "0";
            list.push(custom[id] || BUILTIN_FORMATS[id] || "General");
            return m;
        });
        return list;
    }

    /* ---------- Адреса ---------- */
    function colIndex(letters) {
        let n = 0;
        for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
        return n - 1;
    }

    function parseRef(ref) {
        const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref);
        return m ? { c: colIndex(m[1]), r: parseInt(m[2], 10) - 1 } : null;
    }

    /* ---------- Лист ---------- */
    function parseSheet(xml, sst, styles) {
        const rows = [];
        const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
        let m;
        while ((m = re.exec(xml))) {
            const at = attrs(m[1]);
            const pos = parseRef(at.r || "");
            if (!pos) continue;
            const inner = m[2] || "";
            const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
            const raw = vMatch ? decodeXml(vMatch[1]) : null;
            const z = styles[parseInt(at.s || "0", 10)] || "General";
            let cell = null;
            switch (at.t) {
                case "s": if (raw !== null) cell = { t: "s", v: sst[parseInt(raw, 10)] ?? "" }; break;
                case "str": if (raw !== null) cell = { t: "s", v: raw }; break;
                case "inlineStr": cell = { t: "s", v: allText(inner) }; break;
                case "b": if (raw !== null) cell = { t: "b", v: raw === "1" }; break;
                case "e": if (raw !== null) cell = { t: "e", v: raw }; break;
                case "d": if (raw !== null) cell = { t: "s", v: raw }; break;
                default: if (raw !== null && raw !== "") cell = { t: "n", v: parseFloat(raw), z };
            }
            if (!cell || (cell.t === "s" && cell.v === "")) continue;
            (rows[pos.r] || (rows[pos.r] = []))[pos.c] = cell;
        }
        return rows;
    }

    /* ---------- Книга ---------- */
    async function readXlsx(buf) {
        const zip = readZipDirectory(buf);

        let wbPath = "xl/workbook.xml";
        const rootRels = await zip.text("_rels/.rels");
        if (rootRels) {
            const m = /<Relationship\b[^>]*Type="[^"]*\/officeDocument"[^>]*>/.exec(rootRels);
            if (m) wbPath = attrs(m[0]).Target.replace(/^\//, "");
        }
        const wbDir = wbPath.includes("/") ? wbPath.slice(0, wbPath.lastIndexOf("/") + 1) : "";
        const wbXml = await zip.text(wbPath);
        if (!wbXml) throw new Error("В файле нет книги Excel");
        const relsXml = (await zip.text(`${wbDir}_rels/${wbPath.slice(wbDir.length)}.rels`)) || "";

        const rels = {};
        relsXml.replace(/<Relationship\b([^>]*)\/?>/g, (m, a) => {
            const at = attrs(a);
            rels[at.Id] = at.Target.startsWith("/") ? at.Target.slice(1) : wbDir + at.Target;
            return m;
        });

        const findRel = (type) => {
            const mm = new RegExp(`<Relationship\\b[^>]*Type="[^"]*/${type}"[^>]*>`).exec(relsXml);
            if (!mm) return null;
            const t = attrs(mm[0]).Target;
            return t.startsWith("/") ? t.slice(1) : wbDir + t;
        };

        const sstXml = await zip.text(findRel("sharedStrings") || `${wbDir}sharedStrings.xml`);
        const sst = [];
        if (sstXml) sstXml.replace(/<si>([\s\S]*?)<\/si>/g, (m, si) => { sst.push(allText(si)); return m; });

        const styles = parseStyles(await zip.text(findRel("styles") || `${wbDir}styles.xml`));

        const sheets = [];
        const sheetRe = /<sheet\b([^>]*?)\/?>/g;
        let sm;
        while ((sm = sheetRe.exec(wbXml))) {
            const at = attrs(sm[1]);
            const path = rels[at["r:id"]];
            const xml = path ? await zip.text(path) : null;
            if (!xml) continue; // лист-диаграмма и т.п.
            sheets.push({ name: at.name, hidden: !!at.state && at.state !== "visible", rows: parseSheet(xml, sst, styles) });
        }

        const names = [];
        wbXml.replace(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g, (m, a, ref) => {
            const at = attrs(a);
            if (at.hidden === "1" || /^_xlnm\./i.test(at.name)) return m;
            const mm = /^'?(.+?)'?!(\$?[A-Z]+\$?\d+)$/i.exec(decodeXml(ref).trim());
            if (mm) names.push({ name: at.name, sheet: mm[1].replace(/''/g, "'"), ref: mm[2] });
            return m;
        });

        return { sheets, names };
    }

    /* ---------- CSV ---------- */
    function readCsv(text, sheetName) {
        text = text.replace(/^﻿/, "");
        const firstLine = text.split(/\r?\n/, 1)[0];
        const delim = [";", "\t", ","].map((d) => [d, firstLine.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
        const rows = [];
        let row = [], field = "", q = false;
        const push = () => {
            const v = field;
            field = "";
            if (v === "") { row.push(undefined); return; }
            if (/^-?\d+(?:[.,]\d+)?$/.test(v)) row.push({ t: "n", v: parseFloat(v.replace(",", ".")), z: "General" });
            else row.push({ t: "s", v });
        };
        for (let i = 0; i < text.length; i++) {
            const ch = text[i];
            if (q) {
                if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
                else field += ch;
            } else if (ch === '"') q = true;
            else if (ch === delim) push();
            else if (ch === "\n" || ch === "\r") {
                if (ch === "\r" && text[i + 1] === "\n") i++;
                push(); rows.push(row); row = [];
            } else field += ch;
        }
        if (field !== "" || row.length) { push(); rows.push(row); }
        return { sheets: [{ name: sheetName, hidden: false, rows }], names: [] };
    }

    async function readFile(fileName, arrayBuffer) {
        if (/\.csv$/i.test(fileName)) {
            const base = fileName.replace(/\.[^.]+$/, "");
            return readCsv(new TextDecoder("utf-8").decode(arrayBuffer), base);
        }
        return readXlsx(arrayBuffer);
    }

    root.PCXlsx = { readFile, readXlsx, readCsv, parseRef };
})(typeof globalThis !== "undefined" ? globalThis : this);
