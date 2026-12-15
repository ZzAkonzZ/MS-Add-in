/*
 * PC Data Bridge — пилот: база из Excel-файла → метки {{…}} в Excel и PowerPoint → одни и те же цифры везде.
 *
 * Где что хранится:
 *   • База (переменные) — в браузере этого компьютера (IndexedDB), загружается из файла пользователем.
 *   • Привязки меток — в самом документе (Office settings «pcBindings»): шаблон, что записано в прошлый раз, кто и когда.
 *   • Профиль — localStorage (см. раздел «Профиль»).
 */

// Оставьте пустым, пока нет регистрации приложения в Entra ID.
// Если зарегистрируете (SPA, redirect URI: brk-multihub://zzakonzz.github.io) — вставьте сюда Client ID.
const CLIENT_ID = "";

const PROFILE_KEY = "pcDataBridge.profile";
const SETTINGS_BINDINGS = "pcBindings";
const SETTINGS_SOURCE = "pcSource";
const SETTINGS_SNAPSHOT = "pcSnapshot";
const SETTINGS_CHARTS = "pcCharts";
const MAX_LIST = 150;
const DEMO_BASE_URL = "pilot/templates/KSP_base_sample.xlsx";

const S = {
    host: null,
    base: null,       // { fileName, loadedAt, vars: Map, tables, count }
    lookup: null,
    selectedKey: null,
    profile: null,
    pendingChanges: [], // события, которые попадут в журнал при следующей синхронизации реестра
};

/* =====================================================================
 * Запуск
 * ===================================================================== */
let markReady;
S.ready = new Promise((resolve) => { markReady = resolve; });

Office.onReady(async (info) => {
    S.host = info.host;
    registerRibbonActions();
    S.profile = readStoredProfile();
    renderProfileShort();

    $("baseFile").onchange = onBaseFileChosen;
    $("btnDemoBase").onclick = loadDemoBase;
    $("btnClearBase").onclick = onClearBase;
    $("chartSeries").onchange = onChartSeriesChange;
    $("btnChart").onclick = insertChart;
    $("chartGran").onchange = renderChartPreview;
    $("varSearch").oninput = renderVarList;
    $("btnInsert").onclick = insertSelectedKey;
    $("btnCopy").onclick = copySelectedKey;
    $("btnCheck").onclick = () => runDocument(false);
    $("btnUpdate").onclick = () => runDocument(true);
    $("btnFreeze").onclick = onFreezeClick;
    $("btnCheckProfile").onclick = checkProfile;
    $("btnSaveManual").onclick = saveManualProfile;
    $("regSearch").oninput = renderRegistry;
    $("btnRegCopy").onclick = copyRegistry;

    const supported = info.host === Office.HostType.Excel || info.host === Office.HostType.PowerPoint;
    if (!supported) {
        showStatus("Метки работают в Excel и PowerPoint. В этом приложении доступны только база и профиль.", "warn");
        ["btnCheck", "btnUpdate", "btnFreeze", "btnInsert"].forEach((id) => { $(id).disabled = true; });
    }

    try {
        const saved = await BaseStore.load();
        if (saved) applyBase(saved, false);
    } catch (e) {
        console.warn("Не удалось прочитать сохранённую базу", e);
    }
    renderBaseInfo();
    renderVarList();
    renderChartSeries();
    renderRegistry();
    markReady();
    // Автопроверка при открытии — только если в документе уже есть метки (без побочных изменений в пустых документах)
    if (supported && (readBindings().length || readCharts().length)) runDocument(false).catch(() => {});
});

/* =====================================================================
 * Кнопки на ленте (вкладка Project Controls → «Данные КСП»).
 * Работают в общей среде с панелью (shared runtime): показываем панель и выполняем действие в ней.
 * ===================================================================== */
function registerRibbonActions() {
    if (!Office.actions || !Office.actions.associate) return;
    const wrap = (fn) => async (event) => {
        try {
            await showPane();
            await S.ready;
            await fn();
        } catch (e) {
            console.error(e);
            showStatus(`Ошибка: ${e.message || e}`, "warn");
        } finally {
            if (event && event.completed) event.completed();
        }
    };
    Office.actions.associate("pcBase", wrap(() => focusCard("baseCard")));
    Office.actions.associate("pcUpdate", wrap(async () => { focusCard("docCard"); await runDocument(true); }));
    Office.actions.associate("pcCheck", wrap(async () => { focusCard("docCard"); await runDocument(false); }));
    Office.actions.associate("pcChart", wrap(() => {
        if ($("chartCard").classList.contains("hidden")) { focusCard("baseCard"); showStatus("Для графика сначала загрузите базу с рядами (например, «Демо-база»).", "warn"); }
        else focusCard("chartCard");
    }));
    Office.actions.associate("pcRegistry", wrap(async () => { await renderRegistry(); focusCard("registryCard"); }));
}

async function showPane() {
    try { if (Office.addin && Office.addin.showAsTaskpane) await Office.addin.showAsTaskpane(); } catch (e) { /* без общей среды панель открывается отдельно */ }
}

/** Прокрутить к разделу панели и коротко подсветить его. */
function focusCard(id) {
    const el = $(id);
    if (!el) return;
    if (el.tagName === "DETAILS") el.open = true;
    el.scrollIntoView({ behavior: "smooth", block: "start" });
    el.classList.remove("flash");
    void el.offsetWidth;
    el.classList.add("flash");
}

/* =====================================================================
 * 1. База
 * ===================================================================== */
const BaseStore = {
    _db() {
        return new Promise((resolve, reject) => {
            if (!window.indexedDB) { reject(new Error("IndexedDB недоступен")); return; }
            const req = indexedDB.open("pcDataBridge", 1);
            req.onupgradeneeded = () => req.result.createObjectStore("kv");
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => reject(req.error);
        });
    },
    async put(key, value) {
        const db = await this._db();
        return new Promise((resolve, reject) => {
            const tx = db.transaction("kv", "readwrite");
            tx.objectStore("kv").put(value, key);
            tx.oncomplete = resolve;
            tx.onerror = () => reject(tx.error);
        });
    },
    async remove(key) {
        const db = await this._db();
        return new Promise((resolve, reject) => {
            const tx = db.transaction("kv", "readwrite");
            tx.objectStore("kv").delete(key);
            tx.oncomplete = resolve;
            tx.onerror = () => reject(tx.error);
        });
    },
    async get(key) {
        const db = await this._db();
        return new Promise((resolve, reject) => {
            const req = db.transaction("kv").objectStore("kv").get(key);
            req.onsuccess = () => resolve(req.result || null);
            req.onerror = () => reject(req.error);
        });
    },
    save(record) { return this.put("base", record); },
    clear() { return this.remove("base"); },
    load() { return this.get("base"); },
};

async function onBaseFileChosen(ev) {
    const file = ev.target.files && ev.target.files[0];
    ev.target.value = "";
    if (!file) return;
    await loadBase(file.name, await file.arrayBuffer(), file.lastModified);
}

/** Демо-база: учебный файл с выдуманными данными, лежит рядом с надстройкой. */
async function loadDemoBase() {
    try {
        showStatus("Загружаю демо-базу…", "info");
        const res = await fetch(DEMO_BASE_URL, { cache: "no-cache" });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        await loadBase("KSP_base_sample.xlsx (демо)", await res.arrayBuffer(), null);
    } catch (e) {
        showStatus(`Демо-база недоступна: ${e.message || e}. Загрузите файл вручную.`, "warn");
    }
}

async function loadBase(fileName, buffer, modified) {
    showStatus(`Читаю ${fileName}…`, "info");
    try {
        const book = await PCXlsx.readFile(fileName.replace(/ \(демо\)$/, ""), buffer);
        const built = PC.buildVariables(book, fileName);
        if (!built.count) throw new Error("В файле не найдено переменных. Проверьте формат базы (см. docs/EXCEL_BASE.md).");
        const record = {
            fileName,
            fileModified: modified,
            loadedAt: new Date().toISOString(),
            loadedBy: profileName(),
            tables: built.tables,
            entries: Array.from(built.vars.entries()),
            series: built.series,
            reportDate: built.reportDate,
        };
        applyBase(record, true);
        let saved = true;
        try { await BaseStore.save(record); } catch (e) { saved = false; }
        renderBaseInfo();
        renderVarList();
        renderChartSeries();
        showStatus(saved
            ? `База загружена и сохранена в этом браузере: ${built.count} переменных, рядов: ${built.series.length}.`
            : "База загружена, но браузер не дал её сохранить — после перезапуска загрузите файл снова.", saved ? "ok" : "warn");
    } catch (e) {
        showStatus(`Не удалось прочитать файл: ${e.message || e}`, "warn");
    }
}

let clearArmed = null;
async function onClearBase() {
    const btn = $("btnClearBase");
    if (!clearArmed) {
        btn.textContent = "Точно удалить?";
        clearArmed = setTimeout(() => { clearArmed = null; btn.textContent = "Очистить"; }, 4000);
        return;
    }
    clearTimeout(clearArmed);
    clearArmed = null;
    btn.textContent = "Очистить";
    try { await BaseStore.clear(); } catch (e) { /* нечего удалять */ }
    S.base = null;
    S.lookup = null;
    S.selectedKey = null;
    renderBaseInfo();
    renderVarList();
    renderChartSeries();
    showStatus("База удалена из браузера. Метки и графики в документах остались как есть.", "ok");
}

function applyBase(record, fresh) {
    const vars = new Map(record.entries);
    S.base = { ...record, vars, count: vars.size };
    S.lookup = PC.makeLookup(vars, record.series || []);
    if (!fresh) S.selectedKey = null;
}

function renderBaseInfo() {
    const el = $("baseInfo");
    if (!S.base) { el.textContent = "База не загружена."; return; }
    const tables = (S.base.tables || []).map((t) => `${t.sheet} (${t.kind === "series" ? `рядов: ${t.rows}` : t.rows})`).join(", ");
    el.innerHTML = "";
    el.append(
        line(`📄 ${S.base.fileName}`),
        line(`Переменных: ${S.base.count}${tables ? ` · таблицы: ${tables}` : ""}`),
        line(`Загружена: ${fmtDateTime(S.base.loadedAt)}${S.base.loadedBy ? ` · ${S.base.loadedBy}` : ""}`),
    );
    if (S.base.reportDate) el.append(line(`Отчётная дата: ${fmtSerial(S.base.reportDate)} · рядов (прогресс, физобъёмы): ${(S.base.series || []).length}`));
}

/* =====================================================================
 * 2. Переменные и вставка меток
 * ===================================================================== */
function renderVarList() {
    const ul = $("varList");
    ul.innerHTML = "";
    if (!S.base) return;
    const q = $("varSearch").value.trim().toLowerCase();
    const terms = q.split(/\s+/).filter(Boolean);
    let shown = 0, total = 0;
    for (const v of S.base.vars.values()) {
        const hay = `${v.key} ${v.text}`.toLowerCase();
        if (terms.length && !terms.every((t) => hay.includes(t))) continue;
        total++;
        if (shown >= MAX_LIST) continue;
        shown++;
        const li = document.createElement("li");
        if (v.key === S.selectedKey) li.className = "selected";
        li.title = v.source || "";
        li.append(span("var-key", v.key), document.createTextNode(" = "), span("var-val", v.text));
        li.onclick = () => selectKey(v.key);
        li.ondblclick = () => { selectKey(v.key); insertSelectedKey(); };
        ul.append(li);
    }
    if (total > shown) {
        const li = document.createElement("li");
        li.className = "var-more";
        li.textContent = `…ещё ${total - shown}. Уточните поиск.`;
        ul.append(li);
    }
    if (!total) {
        const li = document.createElement("li");
        li.className = "var-more";
        li.textContent = "Ничего не найдено.";
        ul.append(li);
    }
}

function selectKey(key) {
    S.selectedKey = key;
    $("btnInsert").disabled = !(S.host === Office.HostType.Excel || S.host === Office.HostType.PowerPoint);
    $("btnCopy").disabled = false;
    renderVarList();
}

async function insertSelectedKey() {
    if (!S.selectedKey) return;
    const text = `{{${S.selectedKey}}}`;
    try {
        await new Promise((resolve, reject) => {
            Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, (r) =>
                r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error));
        });
        if (S.host === Office.HostType.Excel) {
            await runDocument(true);
        } else {
            showStatus(`Вставлено ${text}. Выйдите из редактирования текста и нажмите «Обновить всё».`, "ok");
        }
    } catch (e) {
        showStatus(`Не удалось вставить: ${e.message || e}. Скопируйте метку и вставьте вручную.`, "warn");
    }
}

async function copySelectedKey() {
    if (!S.selectedKey) return;
    const text = `{{${S.selectedKey}}}`;
    try {
        await navigator.clipboard.writeText(text);
    } catch (e) {
        const ta = document.createElement("textarea");
        ta.value = text;
        document.body.append(ta);
        ta.select();
        document.execCommand("copy");
        ta.remove();
    }
    showStatus(`Скопировано: ${text}`, "ok");
}

/* =====================================================================
 * 3. Метки в документе: проверка и обновление
 * ===================================================================== */
const STATUS = {
    ok: { icon: "✔", label: "совпадает" },
    new: { icon: "＋", label: "новая метка" },
    stale: { icon: "⏳", label: "устарела" },
    manual: { icon: "✖", label: "изменена вручную" },
    missing: { icon: "❓", label: "нет в базе" },
    nobase: { icon: "…", label: "база не загружена" },
    broken: { icon: "⚠", label: "место удалено" },
};

let busy = false;

async function runDocument(write) {
    if (busy) return;
    busy = true;
    try {
        const adapter = getAdapter();
        if (!adapter) return;
        let note = "";
        if (write && !S.base) { write = false; note = "Сначала загрузите файл базы. "; }
        showStatus(write ? "Обновляю метки…" : "Проверяю метки…", "info");

        const bindings = readBindings();
        const added = await adapter.scan(bindings);
        await adapter.read(bindings);

        const ctx = renderContext();
        const force = $("chkForce").checked;
        let written = 0;
        for (const b of bindings) {
            b.status = classify(b, ctx);
            if (write && S.base && (b.status === "new" || b.status === "stale" || (b.status === "manual" && force))) {
                b.pending = b.rendered;
            }
        }
        if (write) written = await adapter.write(bindings.filter((b) => b.pending));
        const now = new Date().toISOString();
        const changes = [];
        for (const b of bindings) {
            if (!b.pending) continue;
            changes.push({ action: b.last === undefined || b.last === null ? "вставлена" : "обновлена", group: b.group, where: b.where, template: b.template,
                from: b.last === undefined || b.last === null ? "" : String(b.current ?? ""), to: b.baseText });
            b.last = b.pending.compare;
            b.at = now;
            b.by = profileName();
            b.status = "ok";
            delete b.pending;
        }

        const alive = bindings.filter((b) => b.status !== "broken");
        let removed = bindings.length - alive.length;
        saveBindings(alive);
        const charts = await processCharts(adapter, write, changes);
        removed += charts.removed || 0;
        if (write && (written || charts.written) && S.base) {
            Office.context.document.settings.set(SETTINGS_SOURCE, {
                fileName: S.base.fileName, loadedAt: S.base.loadedAt, updatedAt: now, updatedBy: profileName(),
            });
        }
        await saveSettings();

        const all = alive.concat(charts.list);
        renderBindings(all);
        await registrySync(all, changes, now).catch((e) => console.warn("Реестр не сохранён", e));
        const counts = countBy(all, (b) => b.status);
        const parts = [];
        if (added) parts.push(`найдено новых меток: ${added}`);
        if (write) parts.push(`обновлено меток: ${written}`);
        if (write && charts.list.length) parts.push(`графиков: ${charts.written}`);
        if (removed) parts.push(`удалено связей с пропавшими местами: ${removed}`);
        if (counts.manual) parts.push(`ручных правок: ${counts.manual}${write && !force ? " (не тронуты)" : ""}`);
        if (counts.missing) parts.push(`нет в базе: ${counts.missing}`);
        if (counts.stale && !write) parts.push(`устарели: ${counts.stale} — нажмите «Обновить всё»`);
        const bad = (counts.manual || 0) + (counts.missing || 0) + (counts.stale || 0) + (counts.nobase || 0);
        const summary = parts.length ? capitalize(parts.join(" · ")) : (all.length ? "Все метки и графики совпадают с базой." : "В документе нет меток.");
        showStatus(note + summary, bad || note ? "warn" : "ok");
    } catch (e) {
        console.error(e);
        showStatus(`Ошибка: ${e.message || e}`, "warn");
    } finally {
        busy = false;
    }
}

function renderContext() {
    return {
        lookup: S.lookup || (() => undefined),
        builtins: {
            _source: S.base ? S.base.fileName : undefined,
            _loaded: S.base ? fmtDateTime(S.base.loadedAt) : undefined,
            _updated: fmtDateTime(new Date().toISOString()),
            _user: profileName() || "—",
        },
    };
}

/**
 * Статус привязки. Сравниваем три вещи: что сейчас в документе (current), что надстройка записала в прошлый раз (last),
 * и что получилось бы из базы сейчас (rendered).
 */
function classify(b, ctx) {
    if (b.exists === false) return "broken";
    const r = PC.render(b.template, ctx);
    b.rendered = adapterValue(r);
    b.missing = r.missing;
    b.baseText = r.text;
    if (b.last === undefined || b.last === null) return S.base ? (r.missing.length ? "missing" : "new") : "nobase";
    if (!PC.sameValue(b.current, b.last)) return "manual";
    if (!S.base) return "nobase";
    if (r.missing.length) return "missing";
    return PC.sameValue(b.rendered.compare, b.last) ? "ok" : "stale";
}

/** Значение для записи: для одной числовой метки в Excel пишем число с форматом (чтобы работали формулы и диаграммы). */
function adapterValue(r) {
    if (S.host === Office.HostType.Excel && r.single && r.single.t === "n") {
        return { value: r.single.v, numberFormat: PC.excelNumberFormat(r.single), compare: r.single.v };
    }
    // Текст в Excel пишем в текстовом формате «@», иначе Excel сам превратит «64%» или «01.11.2026» в число/дату
    return { value: r.text, numberFormat: S.host === Office.HostType.Excel ? "@" : null, compare: r.text };
}

function renderBindings(list) {
    const ul = $("bindingList");
    ul.innerHTML = "";
    const counts = countBy(list, (b) => b.status);
    const sum = $("docSummary");
    sum.innerHTML = "";
    if (list.length) sum.append(span("", `Меток: ${list.length}`));
    for (const [k, n] of Object.entries(counts)) sum.append(span("", `${STATUS[k].icon} ${STATUS[k].label}: ${n}`));
    const snap = Office.context.document.settings.get(SETTINGS_SNAPSHOT);
    if (snap) sum.append(span("", `🔒 срез ${fmtDateTime(snap.at)}`));

    const order = { manual: 0, missing: 1, stale: 2, nobase: 3, new: 4, ok: 5 };
    for (const b of [...list].sort((a, c) => (order[a.status] ?? 9) - (order[c.status] ?? 9))) {
        const st = STATUS[b.status] || { icon: "?", label: b.status };
        const li = document.createElement("li");
        const body = document.createElement("div");
        body.className = "b-body";
        body.append(span("var-key", b.template), document.createElement("br"), span("b-where", `${b.where || ""} · ${st.label}`));
        const detail = [];
        if (b.status === "manual") detail.push(`в документе: «${short(b.current)}», надстройка писала: «${short(b.last)}»`);
        if (b.status === "stale" && b.kind === "chart") detail.push(b.baseText);
        else if (b.status === "stale") detail.push(`в документе: «${short(b.current)}» → в базе: «${short(b.baseText)}»`);
        if (b.status === "missing") detail.push(`нет в базе: ${b.missing.join(", ")}`);
        if (b.by || b.at) detail.push(`обновил: ${b.by || "—"}, ${b.at ? fmtDateTime(b.at) : ""}`);
        if (detail.length) body.append(document.createElement("br"), span("b-detail", detail.join(" · ")));
        li.append(span("b-icon", st.icon), body);
        li.title = "Показать в документе";
        li.onclick = () => getAdapter().select(b).catch((e) => showStatus(`Не удалось перейти: ${e.message || e}`, "warn"));
        ul.append(li);
    }
}

/* ---------- Срез ---------- */
let freezeArmed = null;
async function onFreezeClick() {
    const btn = $("btnFreeze");
    if (!freezeArmed) {
        btn.textContent = "Точно? Нажмите ещё раз";
        btn.classList.add("confirm");
        freezeArmed = setTimeout(() => { freezeArmed = null; btn.textContent = "Зафиксировать срез"; btn.classList.remove("confirm"); }, 4000);
        return;
    }
    clearTimeout(freezeArmed);
    freezeArmed = null;
    btn.textContent = "Зафиксировать срез";
    btn.classList.remove("confirm");
    try {
        const bindings = readBindings();
        await getAdapter().unbind(bindings);
        const source = Office.context.document.settings.get(SETTINGS_SOURCE);
        Office.context.document.settings.set(SETTINGS_SNAPSHOT, {
            at: new Date().toISOString(), by: profileName(), source, frozenBindings: bindings.length,
        });
        const charts = readCharts();
        saveBindings([]);
        saveCharts([]);
        await saveSettings();
        renderBindings([]);
        showStatus(`Срез зафиксирован: ${bindings.length} меток и ${charts.length} графиков больше не обновляются.`, "ok");
    } catch (e) {
        showStatus(`Не удалось зафиксировать: ${e.message || e}`, "warn");
    }
}

/* ---------- Хранение привязок в документе ---------- */
function readBindings() {
    const raw = Office.context.document.settings.get(SETTINGS_BINDINGS);
    return Array.isArray(raw) ? raw.map((b) => ({ ...b })) : [];
}

function saveBindings(list) {
    const clean = list.map(({ id, kind, name, slideId, shapeId, template, last, by, at }) =>
        ({ id, kind, name, slideId, shapeId, template, last, by, at }));
    Office.context.document.settings.set(SETTINGS_BINDINGS, clean);
}

function saveSettings() {
    return new Promise((resolve, reject) => {
        Office.context.document.settings.saveAsync((r) =>
            r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error));
    });
}

function newId() {
    return `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
}

/* =====================================================================
 * Адаптеры документов
 * ===================================================================== */
function getAdapter() {
    if (S.host === Office.HostType.Excel) return ExcelAdapter;
    if (S.host === Office.HostType.PowerPoint) return PptAdapter;
    showStatus("Метки поддерживаются только в Excel и PowerPoint.", "warn");
    return null;
}

/*
 * Excel: каждая метка — ячейка, к которой надстройка создаёт скрытое имя PC_B_<id>.
 * Имя «едет» вместе с ячейкой при вставке строк/столбцов.
 */
const ExcelAdapter = {
    async scan(bindings) {
        if (!Office.context.requirements.isSetSupported("ExcelApi", "1.7")) throw new Error("Нужен Excel с ExcelApi 1.7+");
        return Excel.run(async (context) => {
            const names = context.workbook.names;
            names.load("items/name,items/formula");
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            await context.sync();

            const bound = new Set();
            for (const n of names.items) {
                if (n.name.startsWith("PC_B_")) bound.add(normAddr(n.formula));
            }

            const used = sheets.items.map((ws) => {
                const r = ws.getUsedRangeOrNullObject(true);
                r.load("values,formulas,rowIndex,columnIndex");
                return { ws, r };
            });
            await context.sync();

            let added = 0;
            for (const { ws, r } of used) {
                if (r.isNullObject) continue;
                r.values.forEach((row, i) => row.forEach((val, j) => {
                    if (!PC.hasPlaceholders(val)) return;
                    const f = r.formulas[i][j];
                    if (typeof f === "string" && f.startsWith("=")) return;
                    const cell = ws.getCell(r.rowIndex + i, r.columnIndex + j);
                    const addr = normAddr(`${ws.name}!${colLetter(r.columnIndex + j)}${r.rowIndex + i + 1}`);
                    if (bound.has(addr)) return;
                    const id = newId();
                    const name = `PC_B_${id}`;
                    const item = context.workbook.names.add(name, cell, "PC Data Bridge: метка");
                    try { item.visible = false; } catch (e) { /* старые версии API */ }
                    bindings.push({ id, kind: "excel", name, template: val, last: undefined });
                    bound.add(addr);
                    added++;
                }));
            }
            await context.sync();
            return added;
        });
    },

    async read(bindings) {
        await Excel.run(async (context) => {
            const ranges = bindings.map((b) => {
                const item = context.workbook.names.getItemOrNullObject(b.name);
                const rng = item.getRangeOrNullObject();
                rng.load("values,address");
                return { b, item, rng };
            });
            await context.sync();
            for (const { b, item, rng } of ranges) {
                if (item.isNullObject || rng.isNullObject) { b.exists = false; continue; }
                b.exists = true;
                b.where = rng.address;
                b.group = `Лист ${rng.address.split("!")[0].replace(/^'|'$/g, "")}`;
                b.current = rng.values[0][0];
                // Пользователь напечатал в связанную ячейку новую метку — это новый шаблон
                if (PC.hasPlaceholders(b.current) && b.current !== b.template) {
                    b.template = b.current;
                    b.last = undefined;
                }
            }
        });
    },

    async write(list) {
        if (!list.length) return 0;
        await Excel.run(async (context) => {
            for (const b of list) {
                const rng = context.workbook.names.getItem(b.name).getRange();
                if (b.pending.numberFormat) rng.numberFormat = [[b.pending.numberFormat]];
                rng.values = [[b.pending.value]];
            }
            await context.sync();
        });
        return list.length;
    },

    async chartsLocate(charts) {
        await Excel.run(async (context) => {
            const refs = charts.map((c) => {
                const ws = context.workbook.worksheets.getItemOrNullObject(c.sheet || "");
                ws.load("name");
                return { c, ws };
            });
            await context.sync();
            for (const { c, ws } of refs) {
                c.exists = !ws.isNullObject;
                c.where = `лист «${c.sheet}»`;
                c.group = `Лист ${c.sheet}`;
            }
        });
    },

    async insertChart(c, payload) {
        if (!Office.context.requirements.isSetSupported("ExcelApi", "1.7")) throw new Error("Нужен Excel с ExcelApi 1.7+");
        await Excel.run(async (context) => {
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            await context.sync();
            const short = c.seriesKey.split(".").slice(-1)[0];
            const name = excelSheetName(`График ${short}`, new Set(sheets.items.map((s) => s.name.toLowerCase())));
            const ws = sheets.add(name);
            const range = await excelWriteChartData(context, ws, payload);
            const chart = ws.charts.add(Excel.ChartType.line, range, Excel.ChartSeriesBy.columns);
            chart.name = `PC_C_${c.id}`;
            chart.title.text = payload.title;
            chart.legend.position = Excel.ChartLegendPosition.bottom;
            chart.setPosition("G2", "U26");
            excelStyleChart(chart, payload);
            ws.activate();
            await context.sync();
            c.sheet = name;
            c.chartName = chart.name;
        });
    },

    async updateChart(c, payload) {
        await Excel.run(async (context) => {
            const ws = context.workbook.worksheets.getItem(c.sheet);
            const range = await excelWriteChartData(context, ws, payload);
            const chart = ws.charts.getItemOrNullObject(c.chartName);
            await context.sync();
            if (!chart.isNullObject) {
                chart.setData(range, Excel.ChartSeriesBy.columns);
                chart.title.text = payload.title;
                excelStyleChart(chart, payload);
            }
            await context.sync();
        });
    },

    async select(b) {
        if (b.kind === "chart") {
            await Excel.run(async (context) => {
                context.workbook.worksheets.getItem(b.sheet).activate();
                await context.sync();
            });
            return;
        }
        await Excel.run(async (context) => {
            const rng = context.workbook.names.getItem(b.name).getRange();
            rng.worksheet.activate();
            rng.select();
            await context.sync();
        });
    },

    async unbind(bindings) {
        await Excel.run(async (context) => {
            for (const b of bindings) {
                const item = context.workbook.names.getItemOrNullObject(b.name);
                item.load("name");
                b._item = item;
            }
            await context.sync();
            for (const b of bindings) if (!b._item.isNullObject) b._item.delete();
            await context.sync();
        });
    },
};

/*
 * PowerPoint: каждая метка — фигура с текстом (надпись, заголовок, фигура).
 * Шаблон с {{метками}} хранится в настройках документа, на слайде — уже подставленные значения.
 */
const TEXT_SHAPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout", "Freeform", "Unsupported"]);

const PptAdapter = {
    _check() {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.4")) {
            throw new Error("Нужен PowerPoint с PowerPointApi 1.4+ (Microsoft 365, браузер или актуальная версия на компьютере)");
        }
    },

    async scan(bindings) {
        this._check();
        return PowerPoint.run(async (context) => {
            const slides = context.presentation.slides;
            slides.load("items/id");
            await context.sync();
            const shapeLists = slides.items.map((s) => {
                s.shapes.load("items/id,items/type,items/name");
                return s;
            });
            await context.sync();

            const bound = new Set(bindings.map((b) => `${b.slideId}|${b.shapeId}`));
            const candidates = [];
            for (const slide of shapeLists) {
                for (const sh of slide.shapes.items) {
                    if (!TEXT_SHAPES.has(sh.type) || bound.has(`${slide.id}|${sh.id}`)) continue;
                    candidates.push({ slide, sh });
                }
            }
            const texts = await loadTexts(context, candidates.map((c) => c.sh));
            let added = 0;
            candidates.forEach((c, i) => {
                const t = texts[i];
                if (!PC.hasPlaceholders(t)) return;
                bindings.push({ id: newId(), kind: "ppt", slideId: c.slide.id, shapeId: c.sh.id, template: t, last: undefined });
                added++;
            });
            return added;
        });
    },

    async read(bindings) {
        this._check();
        await PowerPoint.run(async (context) => {
            const slides = context.presentation.slides;
            slides.load("items/id");
            const refs = bindings.map((b) => {
                const shape = context.presentation.slides.getItemOrNullObject(b.slideId).shapes.getItemOrNullObject(b.shapeId);
                shape.load("id,name");
                return { b, shape };
            });
            await context.sync();
            const slideNo = new Map(slides.items.map((s, i) => [s.id, i + 1]));
            const alive = refs.filter(({ b, shape }) => {
                b.exists = !shape.isNullObject;
                if (b.exists) {
                    b.where = `слайд ${slideNo.get(b.slideId) || "?"}, «${shape.name}»`;
                    b.group = `Слайд ${slideNo.get(b.slideId) || "?"}`;
                }
                return b.exists;
            });
            const texts = await loadTexts(context, alive.map((r) => r.shape));
            alive.forEach(({ b }, i) => {
                b.current = texts[i];
                if (PC.hasPlaceholders(b.current) && b.current !== b.template && b.last !== undefined) {
                    b.template = b.current;
                    b.last = undefined;
                }
            });
        });
    },

    async write(list) {
        if (!list.length) return 0;
        await PowerPoint.run(async (context) => {
            for (const b of list) {
                const shape = context.presentation.slides.getItem(b.slideId).shapes.getItem(b.shapeId);
                shape.textFrame.textRange.text = String(b.pending.value);
            }
            await context.sync();
        });
        return list.length;
    },

    async chartsLocate(charts) {
        await PowerPoint.run(async (context) => {
            const slides = context.presentation.slides;
            slides.load("items/id");
            await context.sync();
            const no = new Map(slides.items.map((s, i) => [s.id, i + 1]));
            for (const c of charts) {
                c.exists = no.has(c.slideId);
                c.where = `слайд ${no.get(c.slideId) || "?"}`;
                c.group = `Слайд ${no.get(c.slideId) || "?"}`;
            }
        });
    },

    async insertChart(c, payload) {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.2")) throw new Error("Нужен PowerPoint с PowerPointApi 1.2+");
        c.slideId = await pptInsertSlide(await buildChartSlide(payload), null);
    },

    async updateChart(c, payload) {
        const fresh = await pptInsertSlide(await buildChartSlide(payload), c.slideId);
        await PowerPoint.run(async (context) => {
            context.presentation.slides.getItem(c.slideId).delete();
            await context.sync();
        });
        c.slideId = fresh;
    },

    async select(b) {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) throw new Error("переход к фигуре требует PowerPointApi 1.5");
        await PowerPoint.run(async (context) => {
            context.presentation.setSelectedSlides([b.slideId]);
            if (b.kind !== "chart") context.presentation.slides.getItem(b.slideId).setSelectedShapes([b.shapeId]);
            await context.sync();
        });
    },

    async unbind() { /* в PowerPoint связи хранятся только в настройках документа */ },
};

/** Читает текст фигур; фигуры без текстовой рамки (картинки и т.п.) дают null. */
async function loadTexts(context, shapes) {
    const ranges = shapes.map((sh) => {
        const tr = sh.textFrame.textRange;
        tr.load("text");
        return tr;
    });
    try {
        await context.sync();
        return ranges.map((r) => r.text);
    } catch (e) {
        // Пакетная загрузка упала на фигуре без текста — читаем по одной
        const out = [];
        for (const sh of shapes) {
            try {
                const tr = sh.textFrame.textRange;
                tr.load("text");
                await context.sync();
                out.push(tr.text);
            } catch (err) {
                out.push(null);
            }
        }
        return out;
    }
}

/* =====================================================================
 * 4. Графики по рядам (прогресс, физобъёмы)
 *   PowerPoint: отдельный слайд с «родной» диаграммой (PptxGenJS → insertSlidesFromBase64).
 *               При обновлении слайд заменяется новым на том же месте.
 *   Excel: лист с таблицей данных и диаграммой; при обновлении перезаписываются данные.
 * ===================================================================== */
/* Стиль графиков КСП (как на слайде «ПРОГРЕСС»): цвета и вид линий по роли меры. */
const KSP_STYLE = {
    plan: { color: "D0CECE", dash: "solid", label: "Ранний план" },
    planLate: { color: "A6A6A6", dash: "solid", label: "Поздний план" },
    actual: { color: "00B0F0", dash: "solid", label: "Факт" },
    forecast: { color: "00B0F0", dash: "dash", label: "Прогноз" },
    other: { color: "002060", dash: "solid", label: null },
    title: "00B0F0", navy: "002060", report: "C00000", calloutFill: "D9D9D9", calloutText: "7F7F7F",
};
const GRAN_LABEL = { Q: "Кварталы", M: "Месяцы", W: "Недели" };

function seriesByKey(key) {
    if (!S.base || !S.base.series) return null;
    return S.base.series.find((s) => s.key.toLowerCase() === String(key).toLowerCase()) || null;
}

function seriesLabel(s) {
    const name = s.attrs["Name"] || s.attrs["Наименование"] || "";
    const uom = s.attrs["UoM"] || s.attrs["Ед"] || "";
    return [s.key, name && `— ${name}`, uom && uom !== "%" && `(${uom})`].filter(Boolean).join(" ");
}

function styleOf(role) { return KSP_STYLE[role] || KSP_STYLE.other; }
function displayName(s) { return styleOf(s.role).label || s.name; }

function renderChartSeries() {
    const sel = $("chartSeries");
    const prev = sel.value;
    sel.innerHTML = "";
    const list = (S.base && S.base.series) || [];
    $("chartCard").classList.toggle("hidden", !list.length);
    for (const s of list) {
        const o = document.createElement("option");
        o.value = s.key;
        o.textContent = seriesLabel(s);
        sel.append(o);
    }
    if (list.some((s) => s.key === prev)) sel.value = prev;
    onChartSeriesChange();
}

function onChartSeriesChange() {
    const box = $("chartMeasures");
    box.innerHTML = "";
    const s = seriesByKey($("chartSeries").value);
    if (!s) { renderChartPreview(); return; }
    for (const m of s.measures) {
        const label = document.createElement("label");
        label.className = "check";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.value = m;
        cb.checked = true;
        cb.onchange = renderChartPreview;
        label.append(cb, document.createTextNode(` ${m}`));
        box.append(label);
    }
    const percent = PC.isPercentSeries(s);
    $("chartGran").value = percent ? "Q" : "M";
    const name = s.attrs["Name"] || s.attrs["Наименование"] || s.key;
    const uom = s.attrs["UoM"] || s.attrs["Ед"];
    $("chartTitle").value = percent ? progressTitle(s.key) : `${name}${uom ? `, ${uom}` : ""} (${s.key})`;
    renderChartPreview();
}

/** Progress.Total → «ПРОГРЕСС ОБЩИЙ (EPC)», Progress.ECU.EPC → «ПРОГРЕСС ECU EPC». */
function progressTitle(key) {
    const rest = key.replace(/^Progress\./i, "");
    return /^total$/i.test(rest) ? "ПРОГРЕСС ОБЩИЙ (EPC)" : `ПРОГРЕСС ${rest.replace(/\./g, " ")}`;
}

function chartFormFromPanel() {
    const series = seriesByKey($("chartSeries").value);
    const measures = [...$("chartMeasures").querySelectorAll("input:checked")].map((i) => i.value);
    return { series, measures, gran: $("chartGran").value || "Q", title: $("chartTitle").value.trim() };
}

/** Всё, что нужно для построения графика; hash — чтобы понять, изменились ли данные. */
function chartPayload(c, series) {
    const measures = c.measures.filter((m) => series.measures.includes(m));
    const data = PC.chartData(series, measures, { gran: c.gran || "W", reportDate: S.base.reportDate });
    const z = series.z[measures[0]] || "General";
    const hash = hashText(JSON.stringify([c.title, c.gran, data.labels, data.series, data.callout]));
    return { title: c.title, data, z, percent: /%/.test(z), hash, reportDate: S.base.reportDate };
}

function hashText(s) {
    let h = 5381;
    for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
    return (h >>> 0).toString(36);
}

function fmtChartValue(v, payload, signed) {
    if (v === null || v === undefined) return "—";
    const text = PC.formatValue({ t: "n", v, z: payload.percent ? "0.0%" : payload.z });
    return signed && v > 0 ? `+${text}` : text;
}

/* ---------- Превью в панели (SVG, те же цвета и правила) ---------- */
function renderChartPreview() {
    const host = $("chartPreview");
    host.innerHTML = "";
    const f = chartFormFromPanel();
    if (!f.series || !f.measures.length || !S.base) return;
    const payload = chartPayload({ title: f.title, gran: f.gran, measures: f.measures }, f.series);
    const { labels, series, reportPos, callout } = payload.data;
    const n = labels.length;
    if (!n) return;
    const W = 300, H = 170, L = 34, R = 6, T = 8, B = 22;
    const all = series.flatMap((s) => s.values).filter((v) => v !== null);
    const max = Math.max(...all, 0) || 1;
    const x = (i) => L + (i + 0.5) * (W - L - R) / n;
    const y = (v) => T + (1 - v / max) * (H - T - B);
    const ns = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(ns, "svg");
    svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
    svg.setAttribute("class", "preview-svg");
    const el = (tag, attrs, text) => {
        const e = document.createElementNS(ns, tag);
        for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
        if (text !== undefined) e.textContent = text;
        svg.append(e);
        return e;
    };
    for (let k = 0; k <= 4; k++) {
        const v = (max * k) / 4;
        el("line", { x1: L, x2: W - R, y1: y(v), y2: y(v), stroke: "#EDEBE9", "stroke-width": 0.6 });
        el("text", { x: L - 3, y: y(v) + 3, "font-size": 7, "text-anchor": "end", fill: "#605E5C" }, fmtChartValue(v, payload).replace(/,0%$/, "%"));
    }
    const every = Math.max(1, Math.ceil(n / 8));
    labels.forEach((l, i) => { if (i % every === 0) el("text", { x: x(i), y: H - 8, "font-size": 6.5, "text-anchor": "middle", fill: "#605E5C" }, l); });
    for (const s of series) {
        const st = styleOf(s.role);
        let d = "";
        s.values.forEach((v, i) => { if (v === null) return; d += `${d && s.values[i - 1] !== null ? "L" : "M"}${x(i).toFixed(1)} ${y(v).toFixed(1)}`; });
        if (d) el("path", { d, fill: "none", stroke: `#${st.color}`, "stroke-width": 2, "stroke-dasharray": st.dash === "dash" ? "5 3" : "none" });
    }
    if (reportPos !== null) {
        const rx = L + (reportPos + 0.5) * (W - L - R) / n;
        el("line", { x1: rx, x2: rx, y1: T, y2: H - B, stroke: `#${KSP_STYLE.report}`, "stroke-width": 1.2, "stroke-dasharray": "4 3" });
    }
    host.append(svg);
    const legend = document.createElement("div");
    legend.className = "preview-legend";
    for (const s of series) {
        const st = styleOf(s.role);
        const item = document.createElement("span");
        const sw = document.createElement("i");
        sw.style.borderTop = `3px ${st.dash === "dash" ? "dashed" : "solid"} #${st.color}`;
        item.append(sw, document.createTextNode(displayName(s)));
        legend.append(item);
    }
    host.append(legend);
    if (callout) {
        host.append(line(`${callout.date}: ранний план ${fmtChartValue(callout.plan, payload)}, факт ${fmtChartValue(callout.actual, payload)}, откл. ${fmtChartValue(callout.variance, payload, true)}`));
    }
}

async function insertChart() {
    const adapter = getAdapter();
    if (!adapter) return;
    const f = chartFormFromPanel();
    if (!f.series) { showStatus("Сначала загрузите базу с рядами (лист с колонкой Date).", "warn"); return; }
    if (!f.measures.length) { showStatus("Отметьте хотя бы одну меру.", "warn"); return; }
    const c = { id: newId(), kind: "chart", seriesKey: f.series.key, measures: f.measures, gran: f.gran, title: f.title || f.series.key };
    showStatus("Строю график…", "info");
    try {
        const payload = chartPayload(c, f.series);
        await adapter.insertChart(c, payload);
        c.last = payload.hash;
        c.at = new Date().toISOString();
        c.by = profileName();
        S.pendingChanges.push({ action: "график вставлен", template: `📈 ${c.title}`, from: "", to: c.seriesKey });
        saveCharts([...readCharts(), c]);
        await saveSettings();
        await runDocument(false);
        showStatus(`График «${c.title}» вставлен. «Обновить всё» перестроит его по новой базе.`, "ok");
    } catch (e) {
        console.error(e);
        showStatus(`Не удалось вставить график: ${e.message || e}`, "warn");
    }
}

/** Проверка/обновление графиков документа (вызывается из runDocument). */
async function processCharts(adapter, write, changes) {
    const charts = readCharts();
    if (!charts.length) return { list: [], written: 0 };
    await adapter.chartsLocate(charts);
    let written = 0;
    for (const c of charts) {
        c.template = `📈 ${c.title}`;
        if (c.exists === false) { c.status = "broken"; continue; }
        if (!S.base) { c.status = "nobase"; continue; }
        const series = seriesByKey(c.seriesKey);
        if (!series) { c.status = "missing"; c.missing = [c.seriesKey]; continue; }
        const payload = chartPayload(c, series);
        c.status = payload.hash === c.last ? "ok" : "stale";
        if (c.status === "stale") c.baseText = "данные в базе изменились";
        if (write && c.status === "stale") {
            if (changes) changes.push({ action: "график перестроен", group: c.group, where: c.where, template: c.template, from: "", to: "по новой базе" });
            await adapter.updateChart(c, payload);
            c.last = payload.hash;
            c.at = new Date().toISOString();
            c.by = profileName();
            c.status = "ok";
            written++;
        }
    }
    const alive = charts.filter((c) => c.status !== "broken");
    saveCharts(alive);
    return { list: alive, written, removed: charts.length - alive.length };
}

function readCharts() {
    const raw = Office.context.document.settings.get(SETTINGS_CHARTS);
    return Array.isArray(raw) ? raw.map((c) => ({ ...c })) : [];
}

function saveCharts(list) {
    const clean = list.map(({ id, kind, seriesKey, measures, gran, title, slideId, sheet, chartName, last, by, at }) =>
        ({ id, kind, seriesKey, measures, gran, title, slideId, sheet, chartName, last, by, at }));
    Office.context.document.settings.set(SETTINGS_CHARTS, clean);
}

/* ---------- PowerPoint: слайд с диаграммой ---------- */
function loadScript(src) {
    return new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = src;
        s.onload = resolve;
        s.onerror = () => reject(new Error(`не удалось загрузить ${src}`));
        document.head.append(s);
    });
}

/**
 * Слайд в стиле КСП: заголовок, линии планов/факта/прогноза, таблица значений под графиком (если точек ≤ 24),
 * красная пунктирная линия отчётной даты с выноской «дата / ранний план / факт / отклонение».
 */
async function buildChartSlide(payload) {
    if (!window.PptxGenJS) await loadScript("lib/pptxgen.bundle.js");
    const pptx = new window.PptxGenJS();
    pptx.layout = "LAYOUT_WIDE"; // 13,33 × 7,5 дюйма — стандартный 16:9
    const slide = pptx.addSlide();
    slide.addText(payload.title, { x: 0.4, y: 0.2, w: 12.5, h: 0.6, fontSize: 24, bold: true, color: KSP_STYLE.title, fontFace: "Arial" });

    const { labels, series, reportPos, callout } = payload.data;
    const n = labels.length;
    const table = n <= 24;
    const fmt = payload.percent ? "0.0%" : (PC.excelNumberFormat({ t: "n", z: payload.z }) || "#,##0");
    const frame = { x: 0.4, y: 0.9, w: 12.5, h: 6.1 };
    const plot = table ? { x: 0.12, y: 0.04, w: 0.86, h: 0.62 } : { x: 0.07, y: 0.04, w: 0.91, h: 0.80 };
    const solid = series.filter((s) => styleOf(s.role).dash !== "dash");
    const dashed = series.filter((s) => styleOf(s.role).dash === "dash");
    const toData = (list) => list.map((s) => ({ name: displayName(s), labels, values: s.values }));
    const axis = payload.percent ? { valAxisLabelFormatCode: "0%", valAxisMaxVal: 1, valAxisMajorUnit: 0.2 } : { valAxisLabelFormatCode: fmt };
    const layer = (list, dash) => ({
        type: pptx.ChartType.line,
        data: toData(list),
        options: { chartColors: list.map((s) => styleOf(s.role).color), lineSize: 3, lineDataSymbol: "none", lineDash: dash, dataTableFormatCode: fmt, dataLabelFormatCode: fmt, ...axis },
    });
    const layers = [];
    if (solid.length) layers.push(layer(solid, "solid"));
    if (dashed.length) layers.push(layer(dashed, "dash"));
    const common = {
        ...frame,
        layout: plot,
        catAxisLabelFontSize: 10, valAxisLabelFontSize: 10, catAxisLabelColor: "404040", valAxisLabelColor: "404040",
        ...axis, valAxisMinVal: 0,
        valGridLine: { color: "D9D9D9", size: 0.5 },
        catAxisLabelFrequency: table ? 1 : Math.max(1, Math.ceil(n / 12)),
        showLegend: !table, legendPos: "b", legendFontSize: 11,
        showDataTable: table, showDataTableKeys: true, showDataTableHorzBorder: true, showDataTableVertBorder: true,
        showDataTableOutline: true, dataTableFontSize: 10, dataTableFormatCode: fmt,
    };
    if (layers.length === 1) slide.addChart(layers[0].type, layers[0].data, { ...common, ...layers[0].options });
    else slide.addChart(layers, common);

    if (reportPos !== null && callout) {
        const px = frame.x + plot.x * frame.w, pw = plot.w * frame.w;
        const py = frame.y + plot.y * frame.h, ph = plot.h * frame.h;
        const lx = px + (reportPos + 0.5) * pw / n;
        slide.addShape(pptx.ShapeType.line, { x: lx, y: py, w: 0, h: ph, line: { color: KSP_STYLE.report, width: 2.25, dashType: "dash" } });
        const bw = 3.6, bh = 1.3;
        const left = lx - bw - 0.6 > px;
        const bx = left ? lx - bw - 0.6 : lx + 0.6;
        const by = py + 0.35;
        slide.addShape(pptx.ShapeType.line, { x: left ? bx + bw : lx, y: by + bh / 2, w: 0.6, h: 0, line: { color: KSP_STYLE.report, width: 2.25 } });
        slide.addText([
            { text: callout.date, options: { bold: true, fontSize: 16, color: KSP_STYLE.navy, breakLine: true } },
            { text: `Ранний план: ${fmtChartValue(callout.plan, payload)}`, options: { fontSize: 12, color: KSP_STYLE.calloutText, breakLine: true } },
            { text: `Факт: ${fmtChartValue(callout.actual, payload)}`, options: { fontSize: 12, color: KSP_STYLE.actual.color, breakLine: true } },
            { text: `Откл. (факт-ран.план): ${fmtChartValue(callout.variance, payload, true)}`, options: { fontSize: 12, color: KSP_STYLE.calloutText } },
        ], { x: bx, y: by, w: bw, h: bh, fill: { color: KSP_STYLE.calloutFill }, margin: 6, valign: "top", fontFace: "Arial" });
    }

    const parts = [`Источник: ${S.base.fileName}`];
    if (payload.reportDate) parts.push(`данные на ${fmtSerial(payload.reportDate)}`);
    parts.push(GRAN_LABEL[payload.data.gran] || "");
    parts.push(`обновлено ${fmtDateTime(new Date().toISOString())}`);
    slide.addText(parts.filter(Boolean).join(" · "), { x: 0.4, y: 7.05, w: 12.5, h: 0.35, fontSize: 9, color: "7F7F7F" });
    return dropEmptyPoints(await pptx.write({ outputType: "base64" }));
}

/** Пустые значения PptxGenJS пишет как <c:v></c:v>; убираем такие точки, чтобы была «дыра», а не ноль. */
async function dropEmptyPoints(b64) {
    const zip = await window.JSZip.loadAsync(b64, { base64: true });
    for (const name of Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))) {
        const xml = await zip.file(name).async("string");
        zip.file(name, xml.replace(/<c:pt idx="\d+"><c:v><\/c:v><\/c:pt>/g, ""));
    }
    return zip.generateAsync({ type: "base64" });
}

/** Вставляет слайд(ы) из base64 после afterSlideId и возвращает id нового слайда. */
async function pptInsertSlide(b64, afterSlideId) {
    return PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items/id");
        await context.sync();
        const before = new Set(slides.items.map((s) => s.id));
        let target = afterSlideId || null;
        if (!target && Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) {
            const sel = context.presentation.getSelectedSlides();
            sel.load("items/id");
            await context.sync();
            if (sel.items.length) target = sel.items[sel.items.length - 1].id;
        }
        if (!target && slides.items.length) target = slides.items[slides.items.length - 1].id;
        const options = { formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme };
        if (target) options.targetSlideId = target;
        context.presentation.insertSlidesFromBase64(b64, options);
        await context.sync();
        const after = context.presentation.slides;
        after.load("items/id");
        await context.sync();
        const fresh = after.items.find((s) => !before.has(s.id));
        if (!fresh) throw new Error("слайд не появился");
        return fresh.id;
    });
}

/* ---------- Excel: лист с данными и диаграммой ---------- */
function chartTableValues(payload) {
    const { labels, series } = payload.data;
    const rows = [["", ...series.map((s) => displayName(s))]];
    labels.forEach((l, i) => rows.push([l, ...series.map((s) => (s.values[i] === null ? "" : s.values[i]))]));
    return rows;
}

async function excelWriteChartData(context, ws, payload) {
    ws.getRange().clear();
    const rows = chartTableValues(payload);
    const range = ws.getRangeByIndexes(0, 0, rows.length, rows[0].length);
    ws.getRangeByIndexes(0, 0, rows.length, 1).numberFormat = rows.map(() => ["@"]);
    if (rows.length > 1 && rows[0].length > 1) {
        const z = PC.excelNumberFormat({ t: "n", z: payload.z }) || "General";
        ws.getRangeByIndexes(1, 1, rows.length - 1, rows[0].length - 1).numberFormat = rows.slice(1).map((r) => r.slice(1).map(() => z));
    }
    range.values = rows;
    ws.getRangeByIndexes(0, 0, 1, rows[0].length).format.font.bold = true;
    return range;
}

/** Цвета и пунктир как на слайде КСП; отчётная дата — во второй строке заголовка. */
function excelStyleChart(chart, payload) {
    payload.data.series.forEach((s, i) => {
        const st = styleOf(s.role);
        const line = chart.series.getItemAt(i).format.line;
        line.color = `#${st.color}`;
        try { line.lineStyle = st.dash === "dash" ? Excel.ChartLineStyle.dash : Excel.ChartLineStyle.continuous; } catch (e) { /* старые версии */ }
    });
    const c = payload.data.callout;
    if (c) chart.title.text = `${payload.title}\n${c.date}: ранний план ${fmtChartValue(c.plan, payload)}, факт ${fmtChartValue(c.actual, payload)}, откл. ${fmtChartValue(c.variance, payload, true)}`;
}

function excelSheetName(base, existing) {
    const clean = base.replace(/[\[\]:*?/\\]/g, " ").slice(0, 28).trim();
    let name = clean, n = 2;
    while (existing.has(name.toLowerCase())) name = `${clean.slice(0, 26)} ${n++}`;
    return name;
}

/* =====================================================================
 * 5. Реестр отчётов: Отчёт (файл) → Слайд/лист → Метки, плюс журнал изменений.
 * Хранится в этом браузере (IndexedDB), общий для Excel и PowerPoint.
 * ===================================================================== */
const SETTINGS_DOC_ID = "pcDocId";
const HISTORY_MAX = 500;

function docInfo() {
    const settings = Office.context.document.settings;
    let id = settings.get(SETTINGS_DOC_ID);
    if (!id) { id = `D${newId()}`; settings.set(SETTINGS_DOC_ID, id); }
    const url = Office.context.document.url || "";
    const file = decodeURIComponent(url.split(/[\\/]/).pop().split("?")[0] || "");
    const kind = S.host === Office.HostType.Excel ? "Excel" : "PowerPoint";
    return { id, name: file || `${kind}: документ без имени`, kind };
}

async function registryLoad() {
    try { return (await BaseStore.get("registry")) || { reports: {}, history: [] }; } catch (e) { return { reports: {}, history: [] }; }
}

async function registrySync(all, changes, now) {
    const doc = docInfo();
    await saveSettings();
    const reg = await registryLoad();
    reg.reports[doc.id] = {
        id: doc.id, name: doc.name, kind: doc.kind, checkedAt: now, base: S.base ? S.base.fileName : null,
        items: all.map((b) => ({
            kind: b.kind, group: b.group || "—", where: b.where || "", template: b.template, status: b.status,
            value: b.kind === "chart" ? "" : String(b.status === "ok" ? (b.baseText ?? b.current ?? "") : (b.current ?? "")),
            at: b.at || null, by: b.by || null,
        })),
    };
    const events = S.pendingChanges.splice(0).concat(changes || []);
    for (const c of events) reg.history.unshift({ at: now, doc: doc.name, docId: doc.id, by: profileName() || null, base: S.base ? S.base.fileName : null, ...c });
    reg.history = reg.history.slice(0, HISTORY_MAX);
    await BaseStore.put("registry", reg);
    renderRegistry(reg);
}

function slideOrder(g) { const m = /(\d+)/.exec(g || ""); return m ? Number(m[1]) : 1e9; }

async function renderRegistry(regArg) {
    const reg = regArg && regArg.reports ? regArg : await registryLoad();
    const q = $("regSearch").value.trim().toLowerCase();
    const hit = (t) => !q || String(t || "").toLowerCase().includes(q);
    const box = $("registryList");
    box.innerHTML = "";
    let current = null;
    try { current = Office.context.document.settings.get(SETTINGS_DOC_ID); } catch (e) { /* вне Office */ }
    const reports = Object.values(reg.reports).sort((a, b) => (a.id === current ? -1 : b.id === current ? 1 : String(b.checkedAt).localeCompare(String(a.checkedAt))));
    $("regSummary").textContent = `отчётов: ${reports.length}, меток: ${reports.reduce((n, r) => n + r.items.length, 0)}`;
    for (const r of reports) {
        const items = r.items.filter((x) => hit(x.template) || hit(r.name) || hit(x.group));
        if (!items.length) continue;
        const det = document.createElement("details");
        det.className = "reg-report";
        det.open = r.id === current || !!q;
        const sum = document.createElement("summary");
        sum.append(span("reg-doc", `${r.kind === "Excel" ? "📗" : "📙"} ${r.name}`), span("b-detail", ` ${r.id === current ? "· этот документ " : ""}· проверено ${fmtDateTime(r.checkedAt)}${r.base ? ` · база ${r.base}` : ""}`));
        det.append(sum);
        const groups = new Map();
        for (const x of items) { if (!groups.has(x.group)) groups.set(x.group, []); groups.get(x.group).push(x); }
        for (const g of [...groups.keys()].sort((a, b) => slideOrder(a) - slideOrder(b) || a.localeCompare(b))) {
            det.append(span("reg-group", g));
            const ul = document.createElement("ul");
            ul.className = "reg-items";
            for (const x of groups.get(g)) {
                const li = document.createElement("li");
                const st = STATUS[x.status] || { icon: "?" };
                li.append(span("b-icon", st.icon), span("var-key", x.template), x.value ? span("reg-val", ` = ${short(x.value)}`) : "");
                li.title = [x.where, x.by && `обновил: ${x.by}`, x.at && fmtDateTime(x.at)].filter(Boolean).join(" · ");
                ul.append(li);
            }
            det.append(ul);
        }
        box.append(det);
    }
    if (!box.childElementCount) box.append(line(q ? "Ничего не найдено." : "Пока пусто: откройте отчёт и нажмите «Проверить» или «Обновить всё»."));

    const hist = $("historyList");
    hist.innerHTML = "";
    for (const h of reg.history.filter((h) => hit(h.template) || hit(h.doc)).slice(0, 40)) {
        const li = document.createElement("li");
        const change = h.from ? `${short(h.from)} → ${short(h.to)}` : short(h.to);
        li.append(span("b-detail", `${fmtDateTime(h.at)} · ${h.doc}${h.group ? ` · ${h.group}` : ""}`), document.createElement("br"),
            span("var-key", h.template), span("", ` ${h.action}: ${change}`), h.by ? span("b-detail", ` · ${h.by}`) : "");
        hist.append(li);
    }
    if (!hist.childElementCount) hist.append(line("Изменений пока нет."));
}

/** Реестр как таблица (через табуляцию) — вставляется в Excel одной командой «Вставить». */
async function copyRegistry() {
    const reg = await registryLoad();
    const rows = [["Отчёт", "Тип", "Слайд/лист", "Где", "Метка", "Значение", "Статус", "Обновил", "Когда", "База"]];
    for (const r of Object.values(reg.reports)) {
        for (const x of r.items) {
            rows.push([r.name, r.kind, x.group, x.where, x.template, x.value, (STATUS[x.status] || {}).label || x.status, x.by || "", x.at ? fmtDateTime(x.at) : "", r.base || ""]);
        }
    }
    rows.push([], ["Журнал изменений"], ["Когда", "Отчёт", "Слайд/лист", "Метка", "Действие", "Было", "Стало", "Кто", "База"]);
    for (const h of reg.history) rows.push([fmtDateTime(h.at), h.doc, h.group || "", h.template, h.action, h.from || "", h.to || "", h.by || "", h.base || ""]);
    const text = rows.map((r) => r.map((v) => String(v ?? "").replace(/[\t\r\n]+/g, " ")).join("\t")).join("\n");
    try {
        await navigator.clipboard.writeText(text);
    } catch (e) {
        const ta = document.createElement("textarea");
        ta.value = text;
        document.body.append(ta);
        ta.select();
        document.execCommand("copy");
        ta.remove();
    }
    showStatus("Реестр скопирован: откройте Excel и вставьте (Ctrl+V) в ячейку A1.", "ok");
}

/* =====================================================================
 * 5. Профиль (кто вставил / обновил)
 * ===================================================================== */
function readStoredProfile() {
    try {
        const raw = localStorage.getItem(PROFILE_KEY);
        return raw ? JSON.parse(raw) : null;
    } catch (e) {
        return null;
    }
}

function storeProfile(profile) {
    S.profile = profile;
    try { localStorage.setItem(PROFILE_KEY, JSON.stringify(profile)); } catch (e) { /* хранилище недоступно */ }
    renderProfileShort();
}

function profileName() {
    return S.profile ? (S.profile.name || S.profile.email || "") : "";
}

function renderProfileShort() {
    $("profileShort").textContent = S.profile ? `${S.profile.name || ""} ${S.profile.email ? `(${S.profile.email})` : ""}`.trim() : "не определён";
}

async function checkProfile() {
    $("outputCard").classList.remove("hidden");
    $("manualForm").classList.add("hidden");
    setText("userPlatform", `${S.host || "—"} / ${Office.context.platform || "—"} (${(Office.context.diagnostics && Office.context.diagnostics.version) || "—"})`);

    const log = [];
    const attempts = [
        ["NAA (Entra ID)", tryNaa],
        ["Комментарий Excel", tryExcelComment],
        ["Сохранено ранее", async () => readStoredProfile()],
    ];
    for (const [label, fn] of attempts) {
        try {
            const profile = await fn();
            if (profile && (profile.name || profile.email)) {
                showProfile(profile, label);
                storeProfile({ name: profile.name, email: profile.email });
                log.push(`✔ ${label}`);
                setText("diagLog", log.join("\n"));
                showStatus("Профиль определён.", "ok");
                return;
            }
            log.push(`– ${label}: пропущено`);
        } catch (e) {
            log.push(`✖ ${label}: ${(e && (e.code || e.errorCode)) || ""} ${(e && e.message) || e}`);
        }
    }
    setText("diagLog", log.join("\n"));
    $("manualForm").classList.remove("hidden");
    showStatus("Автоматически определить не удалось — введите ФИО и почту.", "warn");
}

async function tryNaa() {
    if (!CLIENT_ID) return null;
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) throw new Error("NestedAppAuth 1.1 не поддерживается");
    const pca = await msal.createNestablePublicClientApplication({
        auth: { clientId: CLIENT_ID, authority: "https://login.microsoftonline.com/common" },
    });
    const request = { scopes: ["User.Read"] };
    let result;
    try { result = await pca.acquireTokenSilent(request); } catch (e) { result = await pca.acquireTokenPopup(request); }
    return { name: result.account.name, email: result.account.username };
}

async function tryExcelComment() {
    if (S.host !== Office.HostType.Excel) return null;
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.10")) throw new Error("ExcelApi 1.10 не поддерживается");
    return Excel.run(async (context) => {
        const cell = context.workbook.worksheets.getActiveWorksheet().getRange("XFD1048576");
        const comment = context.workbook.comments.add(cell, "PC Data Bridge: проверка профиля (удаляется автоматически)");
        comment.load("authorName,authorEmail");
        try {
            await context.sync();
            return { name: comment.authorName, email: comment.authorEmail };
        } finally {
            comment.delete();
            await context.sync();
        }
    });
}

function saveManualProfile() {
    const profile = { name: $("manualName").value.trim(), email: $("manualEmail").value.trim() };
    if (!profile.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(profile.email)) {
        showStatus("Укажите ФИО и корректную почту.", "warn");
        return;
    }
    storeProfile(profile);
    $("manualForm").classList.add("hidden");
    showProfile(profile, "Ручной ввод");
    showStatus("Профиль сохранён.", "ok");
}

function showProfile(profile, source) {
    setText("userName", profile.name || "—");
    setText("userEmail", profile.email || "—");
    setText("userSource", source);
}

/* =====================================================================
 * Мелочи
 * ===================================================================== */
function $(id) { return document.getElementById(id); }
function setText(id, text) { $(id).textContent = text; }
function span(cls, text) { const s = document.createElement("span"); if (cls) s.className = cls; s.textContent = text; return s; }
function line(text) { const d = document.createElement("div"); d.textContent = text; return d; }
function short(v) { const s = v === undefined || v === null ? "" : String(v); return s.length > 60 ? `${s.slice(0, 57)}…` : s; }
function capitalize(s) { return s ? s[0].toUpperCase() + s.slice(1) : s; }
function countBy(list, fn) { const o = {}; for (const x of list) { const k = fn(x); o[k] = (o[k] || 0) + 1; } return o; }

function fmtDateTime(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    const p = (n) => String(n).padStart(2, "0");
    return `${p(d.getDate())}.${p(d.getMonth() + 1)}.${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

function fmtSerial(serial) {
    return serial === null || serial === undefined ? "" : PC.formatDate(PC.serialToDate(serial));
}

function colLetter(index) {
    let s = "";
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
}

function normAddr(a) {
    return String(a || "").replace(/^=/, "").replace(/\$/g, "").replace(/'/g, "").toLowerCase();
}

function showStatus(text, kind) {
    const el = $("statusMessage");
    el.textContent = text;
    el.className = `status ${kind || ""}`;
}
