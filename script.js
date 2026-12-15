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
    $("qtyUnit").onchange = onQtyUnitChange;
    $("qtyDate").onchange = renderQtyPreview;
    $("qtyAm2").onchange = renderQtyPreview;
    $("btnQty").onclick = insertQtyTable;
    $("varSearch").oninput = renderVarList;
    $("btnInsert").onclick = insertSelectedKey;
    setupTabs();
    $("btnCheck").onclick = () => runDocument(false);
    $("btnUpdate").onclick = () => runDocument(true);
    $("btnFreeze").onclick = onFreezeClick;
    $("btnCheckProfile").onclick = checkProfile;
    $("btnSaveManual").onclick = saveManualProfile;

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
    renderQtyCard();
    renderRegistry();
    registerSelectionWatch();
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
        focusCard("chartCard");
        if (!(S.base && S.base.series && S.base.series.length)) showStatus("Для графика сначала загрузите базу с рядами (например, «Демо-база»).", "warn");
    }));
    const qty = wrap(() => {
        focusCard("qtyCard");
        if (!qtyUnits().length) showStatus("Для таблицы сначала загрузите базу с физобъёмами (например, «Демо-база»).", "warn");
    });
    Office.actions.associate("pcQty", qty);
    Office.actions.associate("pcRegistry", qty); // старый манифест 1.0.0.4
}

async function showPane() {
    try { if (Office.addin && Office.addin.showAsTaskpane) await Office.addin.showAsTaskpane(); } catch (e) { /* без общей среды панель открывается отдельно */ }
}

/** Прокрутить к разделу панели и коротко подсветить его. */
function focusCard(id) {
    const el = $(id);
    if (!el) return;
    const pane = el.closest(".tab-pane");
    if (pane) showTab(pane.id.replace(/^tab-/, ""));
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
    renderQtyCard();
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
    renderQtyCard();
    showStatus("База удалена из браузера. Метки и графики в документах остались как есть.", "ok");
}

function applyBase(record, fresh) {
    const vars = new Map(record.entries);
    S.base = { ...record, vars, count: vars.size };
    S.lookup = PC.makeLookup(vars, record.series || []);
    if (!fresh) S.selectedKey = null;
}

function renderBaseInfo() {
    const top = $("baseInfo");
    const det = $("baseDetails");
    top.innerHTML = "";
    det.innerHTML = "";
    if (!S.base) {
        top.append(span("base-none", "База не загружена"));
        det.textContent = "База не загружена.";
        renderStorageNow();
        return;
    }
    top.append(span("base-name", `📄 ${S.base.fileName}`));
    const facts = [];
    if (S.base.reportDate) facts.push(`данные на ${fmtSerial(S.base.reportDate)}`);
    facts.push(`меток: ${S.base.count}`);
    top.append(span("base-facts", facts.join(" · ")));
    const tables = (S.base.tables || []).map((t) => `${t.sheet} (${t.kind === "series" ? `рядов: ${t.rows}` : t.rows})`).join(", ");
    det.append(
        line(`Файл: ${S.base.fileName}`),
        line(`Загружена: ${fmtDateTime(S.base.loadedAt)}${S.base.loadedBy ? ` · ${S.base.loadedBy}` : ""}`),
        line(`Переменных: ${S.base.count} · рядов (прогресс, физобъёмы): ${(S.base.series || []).length}`),
    );
    if (S.base.reportDate) det.append(line(`Отчётная дата: ${fmtSerial(S.base.reportDate)} (последняя пятница с фактом)`));
    if (tables) det.append(line(`Листы: ${tables}`));
    renderStorageNow();
}

/* ---------- Вкладки ---------- */
function setupTabs() {
    document.querySelectorAll(".tab").forEach((t) => { t.onclick = () => showTab(t.dataset.tab); });
    let start = "sel";
    try { start = localStorage.getItem("pcDataBridge.tab") || start; } catch (e) { /* нет хранилища */ }
    showTab(start);
}

function showTab(name) {
    if (!$(`tab-${name}`)) name = "sel";
    document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === name));
    document.querySelectorAll(".tab-pane").forEach((p) => p.classList.toggle("hidden", p.id !== `tab-${name}`));
    try { localStorage.setItem("pcDataBridge.tab", name); } catch (e) { /* нет хранилища */ }
    if (name === "settings") renderStorageNow();
    if (name === "reg") renderRegistry();
}

async function renderStorageNow() {
    const el = $("storageNow");
    if (!el) return;
    const parts = [];
    parts.push(S.base ? `Сейчас в браузере: база «${S.base.fileName}» (${S.base.count} меток)` : "Сейчас в браузере базы нет");
    try {
        parts.push(`в этом документе: меток ${readBindings().length}, графиков ${readCharts().length}`);
    } catch (e) { /* вне Office */ }
    const reg = await registryLoad();
    parts.push(`записей в истории: ${reg.history.length}`);
    el.textContent = `${parts.join("; ")}.`;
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
        const changes = [];
        for (const b of bindings) {
            b.status = classify(b, ctx);
            // Ручная правка поверх метки — один раз пишем в журнал «в базе → в документе»
            if (b.status === "manual" && b.seen !== String(b.current)) {
                changes.push({ action: "изменена вручную", group: b.group, where: b.where, template: b.template, from: b.baseText, to: String(b.current ?? "") });
                b.seen = String(b.current);
            }
            if (write && S.base && (b.status === "new" || b.status === "stale" || (b.status === "manual" && force))) {
                b.pending = b.rendered;
            }
        }
        if (write) written = await adapter.write(bindings.filter((b) => b.pending));
        const now = new Date().toISOString();
        for (const b of bindings) {
            if (!b.pending) continue;
            changes.push({ action: b.last === undefined || b.last === null ? "вставлена" : "обновлена", group: b.group, where: b.where, template: b.template,
                from: b.last === undefined || b.last === null ? "" : String(b.current ?? ""), to: b.baseText });
            b.last = b.pending.compare;
            b.at = now;
            b.by = profileName();
            b.status = "ok";
            delete b.seen;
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
        const attention = all.filter((b) => ["manual", "stale", "missing", "new"].includes(b.status)).length;
        $("docDot").classList.toggle("hidden", !attention);
        await registrySync(all, changes, now).catch((e) => console.warn("Реестр не сохранён", e));
        const counts = countBy(all, (b) => b.status);
        const parts = [];
        if (added) parts.push(`найдено новых меток: ${added}`);
        if (S.skippedTables) parts.push(`таблиц пропущено: ${S.skippedTables} (метки в таблицах требуют PowerPoint с PowerPointApi 1.8)`);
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
    const clean = list.map(({ id, kind, name, slideId, shapeId, cell, template, last, by, at, seen }) =>
        ({ id, kind, name, slideId, shapeId, cell, template, last, by, at, seen }));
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
        if (payload.type === "qty") {
            await Excel.run(async (context) => {
                const sheets = context.workbook.worksheets;
                sheets.load("items/name");
                await context.sync();
                const name = excelSheetName(`Физобъёмы ${c.unit}`, new Set(sheets.items.map((s) => s.name.toLowerCase())));
                const ws = sheets.add(name);
                await excelWriteQty(context, ws, payload);
                ws.activate();
                await context.sync();
                c.sheet = name;
            });
            return;
        }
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
        if (payload.type === "qty") {
            await Excel.run(async (context) => {
                await excelWriteQty(context, context.workbook.worksheets.getItem(c.sheet), payload);
                await context.sync();
            });
            return;
        }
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

    /** Что выделено: лист и адрес диапазона. */
    async selection() {
        return Excel.run(async (context) => {
            const r = context.workbook.getSelectedRange();
            r.load("address");
            const ws = context.workbook.worksheets.getActiveWorksheet();
            ws.load("name");
            await context.sync();
            return { address: r.address, sheet: ws.name };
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
/** Ключ привязки PowerPoint: фигура, а для таблицы — ещё и ячейка. */
function bindKey(b) { return `${b.slideId}|${b.shapeId}${b.cell ? `|${b.cell[0]}|${b.cell[1]}` : ""}`; }

const TEXT_SHAPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout", "Freeform", "Unsupported"]);

const PptAdapter = {
    _check() {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.4")) {
            throw new Error("Нужен PowerPoint с PowerPointApi 1.4+ (Microsoft 365, браузер или актуальная версия на компьютере)");
        }
    },

    async scan(bindings) {
        this._check();
        const tablesOk = Office.context.requirements.isSetSupported("PowerPointApi", "1.8");
        return PowerPoint.run(async (context) => {
            const slides = context.presentation.slides;
            slides.load("items/id");
            await context.sync();
            const shapeLists = slides.items.map((s) => {
                s.shapes.load("items/id,items/type,items/name");
                return s;
            });
            await context.sync();

            const bound = new Set(bindings.map(bindKey));
            const candidates = [];
            const tables = [];
            let skippedTables = 0;
            for (const slide of shapeLists) {
                for (const sh of slide.shapes.items) {
                    if (sh.type === "Table") {
                        if (!tablesOk) { skippedTables++; continue; }
                        const t = sh.getTable();
                        t.load("values");
                        tables.push({ slide, sh, t });
                        continue;
                    }
                    if (!TEXT_SHAPES.has(sh.type) || bound.has(`${slide.id}|${sh.id}`)) continue;
                    candidates.push({ slide, sh });
                }
            }
            const texts = await loadTexts(context, candidates.map((c) => c.sh));
            if (tables.length) await context.sync();
            let added = 0;
            candidates.forEach((c, i) => {
                const t = texts[i];
                if (!PC.hasPlaceholders(t)) return;
                bindings.push({ id: newId(), kind: "ppt", slideId: c.slide.id, shapeId: c.sh.id, template: t, last: undefined });
                added++;
            });
            // Ячейки таблиц PowerPoint (PowerPointApi 1.8): каждая ячейка с меткой — своя привязка
            for (const { slide, sh, t } of tables) {
                (t.values || []).forEach((row, r) => row.forEach((text, c) => {
                    if (!PC.hasPlaceholders(text)) return;
                    const b = { id: newId(), kind: "ppt", slideId: slide.id, shapeId: sh.id, cell: [r, c], template: text, last: undefined };
                    if (bound.has(bindKey(b))) return;
                    bindings.push(b);
                    bound.add(bindKey(b));
                    added++;
                }));
            }
            S.skippedTables = skippedTables;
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
                    const n = slideNo.get(b.slideId) || "?";
                    b.where = `слайд ${n}, «${shape.name}»${b.cell ? ` [строка ${b.cell[0] + 1}, кол. ${b.cell[1] + 1}]` : ""}`;
                    b.group = `Слайд ${n}`;
                }
                return b.exists;
            });
            const plain = alive.filter(({ b }) => !b.cell);
            const texts = await loadTexts(context, plain.map((r) => r.shape));
            plain.forEach(({ b }, i) => { b.current = texts[i]; });
            const cells = alive.filter(({ b }) => b.cell).map(({ b, shape }) => {
                const cell = shape.getTable().getCellOrNullObject(b.cell[0], b.cell[1]);
                cell.load("text");
                return { b, cell };
            });
            if (cells.length) {
                await context.sync();
                for (const { b, cell } of cells) {
                    if (cell.isNullObject) { b.exists = false; continue; }
                    b.current = cell.text;
                }
            }
            for (const { b } of alive) {
                if (PC.hasPlaceholders(b.current) && b.current !== b.template && b.last !== undefined) {
                    b.template = b.current;
                    b.last = undefined;
                }
            }
        });
    },

    async write(list) {
        if (!list.length) return 0;
        await PowerPoint.run(async (context) => {
            for (const b of list) {
                const shape = context.presentation.slides.getItem(b.slideId).shapes.getItem(b.shapeId);
                if (b.cell) shape.getTable().getCellOrNullObject(b.cell[0], b.cell[1]).text = String(b.pending.value);
                else shape.textFrame.textRange.text = String(b.pending.value);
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
        c.slideId = await pptInsertSlide(await buildSlide(payload), null);
    },

    async updateChart(c, payload) {
        const fresh = await pptInsertSlide(await buildSlide(payload), c.slideId);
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

    /** Что выделено: слайд и фигуры (PowerPointApi 1.5); для фигур без связи — их текст. */
    async selection() {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) return { unsupported: true };
        return PowerPoint.run(async (context) => {
            const shapes = context.presentation.getSelectedShapes();
            shapes.load("items/id,items/name,items/type");
            const slides = context.presentation.getSelectedSlides();
            slides.load("items/id");
            await context.sync();
            const texts = await loadTexts(context, shapes.items.filter((x) => TEXT_SHAPES.has(x.type)));
            const textShapes = shapes.items.filter((x) => TEXT_SHAPES.has(x.type));
            return {
                slideId: slides.items.length ? slides.items[0].id : null,
                shapes: shapes.items.map((x) => ({ id: x.id, name: x.name, text: texts[textShapes.indexOf(x)] ?? null })),
            };
        });
    },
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
    $("chartNoSeries").classList.toggle("hidden", !!list.length);
    $("chartForm").classList.toggle("hidden", !list.length);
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
        cb.checked = !/^am\s*2/i.test(m);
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

const LEVEL_TITLE = { OVERALL: "", E: "ENGINEERING", P: "PROCUREMENT", C: "CONSTRUCTION", COM: "COMMISSIONING" };
/** Progress.Total.Overall → «ПРОГРЕСС ОБЩИЙ», Progress.ECU.C → «ПРОГРЕСС ECU · CONSTRUCTION». */
function progressTitle(key) {
    const [unit, level = "Overall"] = key.replace(/^Progress\./i, "").split(".");
    const who = /^total$/i.test(unit) ? "ОБЩИЙ" : unit.toUpperCase();
    const lv = LEVEL_TITLE[level.toUpperCase()] ?? level.toUpperCase();
    return `ПРОГРЕСС ${who}${lv ? ` · ${lv}` : ""}`;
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
        c.template = itemTitle(c);
        if (c.exists === false) { c.status = "broken"; continue; }
        if (!S.base) { c.status = "nobase"; continue; }
        const payload = payloadFor(c);
        if (!payload) { c.status = "missing"; c.missing = [c.seriesKey || `Qty.${c.unit}`]; continue; }
        c.status = payload.hash === c.last ? "ok" : "stale";
        if (c.status === "stale") c.baseText = "данные в базе изменились";
        if (write && c.status === "stale") {
            if (changes) changes.push({ action: c.type === "qty" ? "таблица перестроена" : "график перестроен", group: c.group, where: c.where, template: c.template, from: "", to: "по новой базе" });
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
    const clean = list.map(({ id, kind, type, seriesKey, measures, gran, unit, keys, date, am2, title, slideId, sheet, chartName, last, by, at }) =>
        ({ id, kind, type, seriesKey, measures, gran, unit, keys, date, am2, title, slideId, sheet, chartName, last, by, at }));
    Office.context.document.settings.set(SETTINGS_CHARTS, clean);
}

/* =====================================================================
 * Таблица физобъёмов (как в отчёте КСП): установка + отчётная дата → колонки строятся сами.
 * Хранится рядом с графиками (pcCharts, type "qty"), обновляется и проверяется так же.
 * ===================================================================== */
function itemTitle(c) { return `${c.type === "qty" ? "📋" : "📈"} ${c.title}`; }

function payloadFor(c) {
    if (c.type === "qty") return qtySeries(c.unit, c.keys).length ? qtyPayload(c) : null;
    const series = seriesByKey(c.seriesKey);
    return series ? chartPayload(c, series) : null;
}

function qtyUnits() {
    const out = [];
    for (const s of (S.base && S.base.series) || []) {
        const m = /^Qty\.([^.]+)\./i.exec(s.key);
        if (m && !out.includes(m[1])) out.push(m[1]);
    }
    return out;
}

/** Ряды физобъёмов установки в порядке базы (как в Index); keys — выбранные работы (null — все). */
function qtySeries(unit, keys) {
    const prefix = `qty.${String(unit).toLowerCase()}.`;
    return ((S.base && S.base.series) || []).filter((s) => s.key.toLowerCase().startsWith(prefix) && (!keys || keys.includes(s.key)));
}

/** Пятницы, на которые есть факт (последние — первыми). */
function qtyDates(unit) {
    const set = new Set();
    for (const s of qtySeries(unit, null)) for (const p of s.points) if (typeof p.v.Actual === "number") set.add(p.d);
    return [...set].sort((a, b) => b - a);
}

function qtyPayload(c) {
    const table = PC.qtyTable(qtySeries(c.unit, c.keys), { date: c.date, am2: c.am2 });
    const hash = hashText(JSON.stringify([c.title, c.am2, table.columns.map((x) => x.group + x.sub), table.rows.map((r) => [r.name, r.cells])]));
    return { type: "qty", title: c.title, table, hash, unit: c.unit, date: c.date };
}

function fmtQty(v) {
    if (v === null || v === undefined) return "";
    return PC.formatValue({ t: "n", v: Math.round(v), z: "#,##0" });
}

/** Шапка таблицы: три строки (год / период / подзаголовок) с объединениями, как в отчёте КСП. */
function qtyHeader(table) {
    const cols = table.columns;
    const groups = [];
    cols.forEach((c, i) => {
        const g = groups[groups.length - 1];
        const id = c.future ? `f${c.at}` : `${c.span || c.kind}`;
        if (g && g.id === id) g.n++;
        else groups.push({ id, label: c.group, n: 1, col: c, start: i });
    });
    const years = [];
    cols.forEach((c, i) => {
        if (!c.future) return;
        const y = years[years.length - 1];
        if (y && y.year === c.year && !c.wholeYear && !y.whole) y.n++;
        else years.push({ year: c.year, n: 1, start: i, whole: !!c.wholeYear });
    });
    return { groups, years };
}

function buildSlide(payload) { return payload.type === "qty" ? buildQtySlide(payload) : buildChartSlide(payload); }

async function buildQtySlide(payload) {
    if (!window.PptxGenJS) await loadScript("lib/pptxgen.bundle.js");
    const pptx = new window.PptxGenJS();
    pptx.layout = "LAYOUT_WIDE";
    const slide = pptx.addSlide();
    const t = payload.table;
    slide.addText(payload.title, { x: 0.3, y: 0.15, w: 12.7, h: 0.5, fontSize: 22, bold: true, color: KSP_STYLE.title, fontFace: "Arial" });

    const thin = { type: "solid", pt: 0.5, color: "BFBFBF" };
    const red = { type: "solid", pt: 2, color: KSP_STYLE.report };
    const firstCur = t.columns.findIndex((c) => c.current);
    const lastCur = t.columns.map((c) => !!c.current).lastIndexOf(true);
    const border = (i) => [thin, i === lastCur ? red : thin, thin, i === firstCur ? red : thin];
    const H = { fill: { color: "00B0F0" }, color: "FFFFFF", bold: true, fontSize: 8, align: "center", valign: "middle" };
    const { groups, years } = qtyHeader(t);

    // Строка 1: №, название, всего (на 3 строки); прошлые периоды (на 2 строки); годы будущего
    const r1 = [{ text: "№", options: { ...H, rowspan: 3, border: border(-1) } }, { text: "Название работы", options: { ...H, rowspan: 3, border: border(-1) } }];
    const r2 = [];
    const r3 = [];
    for (const g of groups) {
        if (g.col.future) continue;
        if (g.col.kind === "total") { r1.push({ text: "Всего", options: { ...H, rowspan: 3, border: border(g.start) } }); continue; }
        r1.push({ text: g.label, options: { ...H, colspan: g.n, rowspan: 2, border: border(g.start) } });
    }
    for (const y of years) r1.push({ text: String(y.year), options: { ...H, colspan: y.n, rowspan: y.whole ? 2 : 1, border: border(-1) } });
    for (const g of groups) if (g.col.future && !g.col.wholeYear) r2.push({ text: g.label, options: { ...H, border: border(-1) } });
    t.columns.forEach((c, i) => { if (c.kind !== "total") r3.push({ text: c.sub, options: { ...H, fontSize: 7, border: border(i) } }); });
    const rows = [r1, r2, r3].filter((r) => r.length);

    const showAm2 = t.am2;
    for (const r of t.rows) {
        const base = { fontSize: 8, valign: "bottom", color: "262626" };
        const row = [
            { text: r.no, options: { ...base, align: "center", border: border(-1) } },
            { text: `${r.child ? "   " : ""}${r.name}${r.uom ? `, ${r.uom}` : ""}`, options: { ...base, italic: r.child, border: border(-1) } },
        ];
        r.cells.forEach((cell, i) => {
            const col = t.columns[i];
            const main = fmtQty(cell.v);
            const color = col.kind === "delta" && cell.v < 0 ? KSP_STYLE.report : "262626";
            const opts = { ...base, align: "right", border: border(i), italic: r.child };
            if (showAm2 && cell.am2 !== undefined && cell.am2 !== null) {
                row.push({ text: [{ text: fmtQty(cell.am2), options: { fontSize: 6, color: "8C8C8C", breakLine: true } },
                    { text: main, options: { fontSize: r.child ? 7 : 8, color, bold: col.kind === "total" } }], options: opts });
            } else {
                row.push({ text: main, options: { ...opts, color, bold: col.kind === "total" } });
            }
        });
        rows.push(row);
    }
    const W = 12.9, wNo = 0.3, wName = 2.5;
    const wCol = (W - wNo - wName) / t.columns.length;
    const rowH = Math.min(0.38, 5.9 / (t.rows.length + 3));
    slide.addTable(rows, { x: 0.2, y: 0.75, w: W, colW: [wNo, wName, ...t.columns.map(() => wCol)], rowH, fontFace: "Arial", margin: 0.03, autoPage: false });
    const note = [`Источник: ${S.base.fileName}`, `данные на ${fmtSerial(payload.date)}`];
    if (showAm2) note.push("мелко — ранний план (Am2), крупно — опер. план (Am3)");
    note.push(`обновлено ${fmtDateTime(new Date().toISOString())}`);
    slide.addText(note.join(" · "), { x: 0.3, y: 7.1, w: 12.7, h: 0.3, fontSize: 8, color: "7F7F7F" });
    return dropEmptyPoints(await pptx.write({ outputType: "base64" }));
}

/** Excel: тот же вид — шапка в 2 строки, на работу строка Am2 (серым) и строка опер. плана. */
async function excelWriteQty(context, ws, payload) {
    const t = payload.table;
    const used = ws.getUsedRangeOrNullObject();
    await context.sync();
    if (!used.isNullObject) { used.clear(); await context.sync(); }
    const n = t.columns.length + 3;
    const head1 = ["№", "Название работы", ""], head2 = ["", "", ""];
    t.columns.forEach((c) => { head1.push(c.future && !c.wholeYear ? `${c.group} ${String(c.year).slice(2)}` : c.group); head2.push(c.sub); });
    const values = [[payload.title, ...Array(n - 1).fill("")], [`данные на ${fmtSerial(payload.date)}`, ...Array(n - 1).fill("")], head1, head2];
    const am2Rows = [];
    for (const r of t.rows) {
        if (t.am2) {
            am2Rows.push(values.length);
            values.push(["", "", "Ранний план / Am2", ...r.cells.map((c) => (c.am2 === undefined || c.am2 === null ? "" : Math.round(c.am2)))]);
        }
        values.push([r.no, `${r.child ? "   " : ""}${r.name}${r.uom ? `, ${r.uom}` : ""}`, t.am2 ? "Опер. план / Am3" : "", ...r.cells.map((c) => (c.v === null ? "" : Math.round(c.v)))]);
    }
    const rng = ws.getRangeByIndexes(0, 0, values.length, n);
    rng.values = values;
    ws.getRangeByIndexes(4, 3, values.length - 4, n - 3).numberFormat = Array.from({ length: values.length - 4 }, () => Array(n - 3).fill("#,##0;[Red]-#,##0"));
    const head = ws.getRangeByIndexes(2, 0, 2, n);
    head.format.fill.color = "#00B0F0";
    head.format.font.color = "#FFFFFF";
    head.format.font.bold = true;
    head.format.wrapText = true;
    head.format.horizontalAlignment = "Center";
    ws.getRangeByIndexes(0, 0, 1, 1).format.font.bold = true;
    ws.getRangeByIndexes(0, 0, 1, 1).format.font.size = 14;
    ws.getRangeByIndexes(0, 0, 1, 1).format.font.color = "#00B0F0";
    for (const r of am2Rows) {
        const g = ws.getRangeByIndexes(r, 2, 1, n - 2).format.font;
        g.color = "#8C8C8C";
        g.size = 8;
    }
    const cur = t.columns.map((c, i) => (c.current ? i + 3 : -1)).filter((i) => i >= 0);
    if (cur.length) {
        const box = ws.getRangeByIndexes(2, cur[0], values.length - 2, cur.length).format.borders;
        for (const edge of ["EdgeLeft", "EdgeRight", "EdgeTop", "EdgeBottom"]) { const b = box.getItem(edge); b.color = "#C00000"; b.weight = "Thick"; }
    }
    ws.getRangeByIndexes(0, 1, 1, 1).format.columnWidth = 220;
    ws.getRangeByIndexes(0, 3, 1, n - 3).format.columnWidth = 62;
    ws.freezePanes.freezeRows(4);
}

/* ---------- Панель: форма таблицы ---------- */
function renderQtyCard() {
    const units = qtyUnits();
    $("qtyNoData").classList.toggle("hidden", !!units.length);
    $("qtyForm").classList.toggle("hidden", !units.length);
    if (!units.length) return;
    const sel = $("qtyUnit");
    const prev = sel.value;
    sel.innerHTML = "";
    for (const u of units) { const o = document.createElement("option"); o.value = u; o.textContent = `Установка ${u}`; sel.append(o); }
    if (units.includes(prev)) sel.value = prev;
    onQtyUnitChange();
}

function onQtyUnitChange() {
    const unit = $("qtyUnit").value;
    const dates = qtyDates(unit);
    const ds = $("qtyDate");
    ds.innerHTML = "";
    dates.slice(0, 52).forEach((d, i) => { const o = document.createElement("option"); o.value = d; o.textContent = `на ${fmtSerial(d)}${i ? "" : " (последняя)"}`; ds.append(o); });
    const works = $("qtyWorks");
    works.innerHTML = "";
    for (const s of qtySeries(unit, null)) {
        const label = document.createElement("label");
        label.className = `check${s.attrs.Parent ? " child" : ""}`;
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.value = s.key;
        cb.checked = true;
        cb.onchange = renderQtyPreview;
        label.append(cb, document.createTextNode(` ${s.attrs.Name || s.key}`));
        works.append(label);
    }
    $("qtyTitle").value = `ФИЗОБЪЁМЫ ${unit}`;
    renderQtyPreview();
}

function qtyFormFromPanel() {
    const all = [...$("qtyWorks").querySelectorAll("input")];
    const picked = all.filter((i) => i.checked).map((i) => i.value);
    return { unit: $("qtyUnit").value, date: Number($("qtyDate").value), am2: $("qtyAm2").checked,
        keys: picked.length === all.length ? null : picked, title: $("qtyTitle").value.trim() || `ФИЗОБЪЁМЫ ${$("qtyUnit").value}` };
}

/** Мини-таблица в панели — та же раскладка колонок, что попадёт на слайд/лист. */
function qtyHtmlTable(payload, limit) {
    const t = payload.table;
    const table = document.createElement("table");
    table.className = "qty-table";
    const h1 = document.createElement("tr"), h2 = document.createElement("tr");
    const th = (text, cls) => { const e = document.createElement("th"); e.textContent = text; if (cls) e.className = cls; return e; };
    h1.append(th(""), th("Работа"));
    h2.append(th(""), th(""));
    t.columns.forEach((c, i) => {
        const prev = t.columns[i - 1];
        const same = prev && !c.future && prev.group === c.group;
        h1.append(th(same ? "" : c.future && !c.wholeYear ? `${c.group.slice(0, 3)} ${String(c.year).slice(2)}` : c.group, c.current ? "cur" : ""));
        h2.append(th(c.sub, c.current ? "cur" : ""));
    });
    table.append(h1, h2);
    for (const r of t.rows.slice(0, limit || t.rows.length)) {
        const tr = document.createElement("tr");
        if (r.child) tr.className = "child";
        const td = (text, cls) => { const e = document.createElement("td"); e.textContent = text; if (cls) e.className = cls; return e; };
        tr.append(td(r.no), td(`${r.name}${r.uom ? `, ${r.uom}` : ""}`, "name"));
        r.cells.forEach((c, i) => {
            const col = t.columns[i];
            const cell = td("", `${col.current ? "cur" : ""}${col.kind === "delta" && c.v < 0 ? " neg" : ""}`);
            if (t.am2 && c.am2 !== undefined && c.am2 !== null) { const sm = document.createElement("small"); sm.textContent = fmtQty(c.am2); cell.append(sm, document.createElement("br")); }
            cell.append(document.createTextNode(fmtQty(c.v)));
            tr.append(cell);
        });
        table.append(tr);
    }
    const wrap = div("qty-wrap");
    wrap.append(table);
    return wrap;
}

function renderQtyPreview() {
    const host = $("qtyPreview");
    host.innerHTML = "";
    const f = qtyFormFromPanel();
    $("qtyCount").textContent = f.keys ? `${f.keys.length}` : "все";
    if (!f.unit || !f.date || (f.keys && !f.keys.length)) return;
    host.append(qtyHtmlTable(qtyPayload({ ...f, type: "qty" })));
}

async function insertQtyTable() {
    const adapter = getAdapter();
    if (!adapter) return;
    const f = qtyFormFromPanel();
    if (f.keys && !f.keys.length) { showStatus("Отметьте хотя бы одну работу.", "warn"); return; }
    const c = { id: newId(), kind: "chart", type: "qty", ...f };
    showStatus("Строю таблицу…", "info");
    try {
        const payload = qtyPayload(c);
        await adapter.insertChart(c, payload);
        c.last = payload.hash;
        c.at = new Date().toISOString();
        c.by = profileName();
        S.pendingChanges.push({ action: "таблица вставлена", template: itemTitle(c), from: "", to: `${c.unit} на ${fmtSerial(c.date)}` });
        saveCharts([...readCharts(), c]);
        await saveSettings();
        await runDocument(false);
        showStatus(`Таблица «${c.title}» на ${fmtSerial(c.date)} вставлена. Это слепок на эту дату: «Обновить всё» перестроит её, только если в базе изменятся цифры за эти периоды.`, "ok");
    } catch (e) {
        console.error(e);
        showStatus(`Не удалось вставить таблицу: ${e.message || e}`, "warn");
    }
}

function inspectQty(c, reg, docId) {
    const card = div("card insp");
    card.append(h4(`📋 ${c.title}`));
    const payload = payloadFor(c);
    if (!payload) { card.append(div("insp-note missing", `Физобъёмов установки ${c.unit} нет в загруженной базе.`)); return card; }
    const stale = payload.hash !== c.last;
    card.append(div(`insp-note ${stale ? "stale" : "ok"}`, stale ? "Цифры в базе за эти периоды изменились — «Перестроить» или «Обновить всё»." : "Таблица совпадает с базой."));
    card.append(keyRow({ key: `Qty.${c.unit}.*`, plain: true, value: `Установка ${c.unit} на ${fmtSerial(c.date)}`,
        meaning: `Работ: ${payload.table.rows.length}; колонки от прошлого месяца до ${payload.table.columns[payload.table.columns.length - 1].group}`, source: "листы KQ базы" }));
    card.append(div("insp-label", "Цифры таблицы (из базы)"), qtyHtmlTable(payload));
    const ds = document.createElement("select");
    for (const d of qtyDates(c.unit).slice(0, 52)) { const o = document.createElement("option"); o.value = d; o.textContent = `на ${fmtSerial(d)}`; ds.append(o); }
    ds.value = c.date;
    const am2 = document.createElement("label");
    am2.className = "check";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.checked = !!c.am2;
    am2.append(cb, document.createTextNode(" показывать ранний план (Am2)"));
    card.append(div("insp-label", "Отчётная дата таблицы (слепок)"), ds, am2,
        btn("btn-primary", "Перестроить таблицу", () => rebuildChart(c.id, { date: Number(ds.value), am2: cb.checked })));
    card.append(historyBlock(historyFor(reg, docId, itemTitle(c))));
    return card;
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
 * Инспектор: выделили надпись/ячейку/слайд с графиком → откуда цифра, что в базе, история, правка.
 * ===================================================================== */
const MEASURE_RU = {
    "plan early": "ранний план (Am3)", "plan late": "поздний план (Am3)", plan: "опер. план (Am3)",
    "am2 plan early": "базовый ранний план (Am2)", "am2 plan late": "базовый поздний план (Am2)", "am2 plan": "ранний план (Am2)",
    actual: "факт", forecast: "прогноз", parent: "входит в",
    total: "всего (объём по проекту)", variance: "отклонение: факт − ранний план", weekly: "прирост факта за неделю",
    pct: "% выполнения от всего", remaining: "остаток до конца", name: "наименование", uom: "единица измерения",
};

function registerSelectionWatch() {
    try {
        Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => scheduleInspect());
    } catch (e) { console.warn("Нет события выделения", e); }
}

let inspectTimer = null;
function scheduleInspect() {
    clearTimeout(inspectTimer);
    inspectTimer = setTimeout(() => inspectSelection().catch((e) => console.warn("Инспектор", e)), 250);
}

/** Разбирает ключ метки: ряд, мера, дата — для человеческого описания. */
function describeKey(key) {
    const out = { key, value: null, source: null, meaning: null };
    const v = S.lookup ? S.lookup(key) : undefined;
    if (v) { out.value = v.text; out.source = v.source || null; }
    const at = key.lastIndexOf("@");
    const path = at >= 0 ? key.slice(0, at) : key;
    const date = at >= 0 ? key.slice(at + 1) : (S.base && S.base.reportDate ? fmtSerial(S.base.reportDate) : null);
    const parts = path.split(".");
    for (let i = parts.length - 1; i > 0; i--) {
        const s = seriesByKey(parts.slice(0, i).join("."));
        if (!s) continue;
        const measure = parts.slice(i).join(".");
        const name = s.attrs["Name"] || s.attrs["Наименование"] || s.key;
        const uom = s.attrs["UoM"] || s.attrs["Ед"] || "";
        out.meaning = `${name}${uom && uom !== "%" ? `, ${uom}` : ""} → ${MEASURE_RU[measure.toLowerCase()] || measure}${date && !/^(name|uom|total)$/i.test(measure) ? ` на ${date}` : ""}`;
        out.source = `лист «${s.sheet}» базы${at >= 0 ? "" : " (на отчётную дату)"}`;
        break;
    }
    return out;
}

function inRange(cellAddr, rangeAddr) {
    const parse = (a) => {
        const [sheet, ref] = normAddr(a).split("!");
        const [p1, p2] = (ref || "").split(":");
        const cell = (x) => { const m = /^([a-z]+)(\d+)$/.exec(x || ""); if (!m) return null; let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 96; return { c, r: Number(m[2]) }; };
        return { sheet, a: cell(p1), b: cell(p2 || p1) };
    };
    const x = parse(cellAddr), r = parse(rangeAddr);
    if (!x.a || !r.a || x.sheet !== r.sheet) return false;
    return x.a.c >= Math.min(r.a.c, r.b.c) && x.a.c <= Math.max(r.a.c, r.b.c) && x.a.r >= Math.min(r.a.r, r.b.r) && x.a.r <= Math.max(r.a.r, r.b.r);
}

async function inspectSelection() {
    const adapter = getAdapter();
    if (!adapter || !adapter.selection) return;
    const sel = await adapter.selection();
    const box = $("inspector");
    box.innerHTML = "";
    if (sel.unsupported) { box.append(div("empty", "Инспектор требует PowerPoint с PowerPointApi 1.5 (браузер или Microsoft 365).")); return; }

    const bindings = readBindings();
    if (bindings.length) await adapter.read(bindings);
    const ctx = renderContext();
    let found = [];
    let loose = [];
    if (S.host === Office.HostType.PowerPoint) {
        const ids = new Set(sel.shapes.map((x) => x.id));
        found = bindings.filter((b) => b.slideId === sel.slideId && ids.has(b.shapeId));
        const bound = new Set(found.map((b) => b.shapeId));
        loose = sel.shapes.filter((x) => !bound.has(x.id));
    } else {
        found = bindings.filter((b) => b.where && inRange(b.where, sel.address));
    }
    found.forEach((b) => { b.status = classify(b, ctx); });
    const charts = readCharts().filter((c) => (S.host === Office.HostType.PowerPoint ? c.slideId === sel.slideId : c.sheet === sel.sheet));
    const reg = await registryLoad();
    const docId = Office.context.document.settings.get(SETTINGS_DOC_ID);

    for (const b of found) box.append(inspectBinding(b, reg, docId));
    for (const c of charts) box.append(inspectChart(c, reg, docId));
    for (const x of loose) {
        if (x.text && PC.hasPlaceholders(x.text)) {
            const card = div("card insp");
            card.append(h4(`Новая метка: «${x.name}»`), div("muted", "Метка напечатана, но ещё не обработана. Нажмите «Обновить всё», чтобы подставить цифру."));
            for (const ph of PC.placeholders(x.text)) card.append(keyRow(describeKey(ph.key)));
            box.append(card);
        }
    }
    const any = found.length || charts.length || box.childElementCount;
    $("selDot").classList.toggle("hidden", !any);
    if (!any) {
        const where = S.host === Office.HostType.PowerPoint ? (sel.shapes.length ? `«${sel.shapes.map((x) => x.name).join("», «")}»` : "слайд") : sel.address;
        box.append(div("empty", `Выделено: ${where}. Это не связано с базой — обычный текст.`),
            div("hint", "Чтобы цифра шла из базы, вставьте метку на вкладке «Вставить» или напечатайте {{ключ}}."));
    }
}

function div(cls, text) { const d = document.createElement("div"); if (cls) d.className = cls; if (text !== undefined) d.textContent = text; return d; }
function h4(text) { const h = document.createElement("h4"); h.textContent = text; return h; }
function btn(cls, text, onclick) { const b = document.createElement("button"); b.className = cls; b.textContent = text; b.onclick = onclick; return b; }

function keyRow(d) {
    const row = div("key-row");
    row.append(div("key-val", d.value ?? "нет в базе"), div("key-code", d.plain ? d.key : `{{${d.key}}}`));
    if (d.meaning) row.append(div("key-meaning", d.meaning));
    if (d.source) row.append(div("hint", `Источник: ${d.source}`));
    return row;
}

function historyFor(reg, docId, template, limit) {
    return reg.history.filter((h) => h.docId === docId && h.template === template).slice(0, limit || 6);
}

function historyBlock(items) {
    const wrap = div("insp-hist");
    if (!items.length) { wrap.append(div("hint", "Изменений этой метки пока нет.")); return wrap; }
    wrap.append(div("insp-label", "История"));
    for (const h of items) {
        wrap.append(div("hint", `${fmtDateTime(h.at)} · ${h.action}${h.from ? `: ${short(h.from)} → ${short(h.to)}` : h.to ? `: ${short(h.to)}` : ""}${h.by ? ` · ${h.by}` : ""}`));
    }
    return wrap;
}

function inspectBinding(b, reg, docId) {
    const st = STATUS[b.status] || { icon: "?", label: b.status };
    const card = div(`card insp st-${b.status}`);
    card.append(h4(`${st.icon} ${b.where || ""}`));
    const cmp = div("compare");
    cmp.append(div("insp-label", "В документе"), div("cmp-val", short(b.current)), div("insp-label", "В базе сейчас"), div("cmp-val", short(b.baseText)));
    card.append(cmp);
    const notes = {
        ok: "Совпадает с базой.",
        stale: "В базе цифра изменилась — нажмите «Обновить» ниже.",
        manual: `Изменено вручную. Надстройка записывала «${short(b.last)}». «Обновить всё» эту цифру не тронет.`,
        missing: `Нет в базе: ${(b.missing || []).join(", ")}.`,
        new: "Метка ещё не обработана.",
        nobase: "База не загружена — сравнить не с чем.",
    };
    card.append(div(`insp-note ${b.status}`, notes[b.status] || st.label));
    for (const ph of PC.placeholders(b.template)) card.append(keyRow(describeKey(ph.key)));
    if (b.at) card.append(div("hint", `Записано надстройкой: ${fmtDateTime(b.at)}${b.by ? ` · ${b.by}` : ""}`));

    const edit = document.createElement("textarea");
    edit.className = "tpl-edit";
    edit.value = b.template;
    edit.rows = 2;
    const actions = div("row");
    actions.append(btn("btn-primary", "Применить метку", () => applyTemplate(b.id, edit.value.trim())));
    if (b.status === "manual" || b.status === "stale" || b.status === "new") {
        actions.append(btn("btn-secondary", b.status === "manual" ? "Вернуть из базы" : "Обновить", () => applyTemplate(b.id, b.template)));
    }
    card.append(div("insp-label", "Метка (можно исправить ключ, меру или дату)"), edit, actions);
    card.append(historyBlock(historyFor(reg, docId, b.template)));
    return card;
}

/** Записывает в одну привязку новый шаблон (или тот же — «вернуть из базы»). */
async function applyTemplate(id, template) {
    if (!S.base) { showStatus("Сначала загрузите базу.", "warn"); return; }
    if (!PC.hasPlaceholders(template)) { showStatus("В метке нет {{…}}. Пример: {{Progress.Total.Actual}}", "warn"); return; }
    const r = PC.render(template, renderContext());
    if (r.missing.length) { showStatus(`Нет в базе: ${r.missing.join(", ")}. Проверьте ключ.`, "warn"); return; }
    const adapter = getAdapter();
    const all = readBindings();
    const b = all.find((x) => x.id === id);
    if (!b) return;
    await adapter.read([b]);
    const before = String(b.current ?? "");
    const oldTemplate = b.template;
    b.template = template;
    b.pending = adapterValue(r);
    await adapter.write([b]);
    b.last = b.pending.compare;
    b.at = new Date().toISOString();
    b.by = profileName();
    delete b.pending;
    delete b.seen;
    saveBindings(all);
    await saveSettings();
    S.pendingChanges.push(oldTemplate !== template
        ? { action: "метка изменена", group: b.group, where: b.where, template, from: oldTemplate, to: template }
        : { action: "возвращено из базы", group: b.group, where: b.where, template, from: before, to: r.text });
    await runDocument(false);
    await inspectSelection();
    showStatus(oldTemplate !== template ? `Метка изменена: ${r.text}` : `Значение из базы: ${r.text}`, "ok");
}

function inspectChart(c, reg, docId) {
    if (c.type === "qty") return inspectQty(c, reg, docId);
    const series = seriesByKey(c.seriesKey);
    const card = div("card insp");
    card.append(h4(`📈 ${c.title}`));
    if (!series) { card.append(div("insp-note missing", `Ряда ${c.seriesKey} нет в загруженной базе.`)); return card; }
    const payload = chartPayload(c, series);
    const stale = payload.hash !== c.last;
    card.append(div(`insp-note ${stale ? "stale" : "ok"}`, stale ? "Данные в базе изменились — «Перестроить» или «Обновить всё»." : "График совпадает с базой."));
    card.append(keyRow({ key: `ряд ${c.seriesKey}`, plain: true, value: series.attrs["Name"] || series.attrs["Наименование"] || series.key, meaning: `Линии: ${payload.data.series.map(displayName).join(", ")}`, source: `лист «${series.sheet}» базы` }));
    if (payload.data.callout) {
        const co = payload.data.callout;
        card.append(div("hint", `${co.date}: ранний план ${fmtChartValue(co.plan, payload)}, факт ${fmtChartValue(co.actual, payload)}, откл. ${fmtChartValue(co.variance, payload, true)}`));
    }
    // Таблица значений графика
    const table = document.createElement("table");
    table.className = "data-table";
    const head = document.createElement("tr");
    const shortName = { plan: "Ран. план", planLate: "Позд. план", actual: "Факт", forecast: "Прогноз" };
    head.append(...["", ...payload.data.series.map((x) => shortName[x.role] || x.name)].map((t) => { const th = document.createElement("th"); th.textContent = t; return th; }));
    table.append(head);
    payload.data.labels.forEach((l, i) => {
        const tr = document.createElement("tr");
        const td0 = document.createElement("td");
        td0.textContent = l;
        tr.append(td0);
        for (const s of payload.data.series) { const td = document.createElement("td"); td.textContent = s.values[i] === null ? "" : fmtChartValue(s.values[i], payload); tr.append(td); }
        table.append(tr);
    });
    const tw = div("table-wrap");
    tw.append(table);
    card.append(div("insp-label", "Цифры графика (из базы)"), tw, div("hint", "Цифры меняются в файле базы → загрузить → «Обновить всё». Править внутри диаграммы не нужно — при обновлении слайд перестраивается."));

    const gran = document.createElement("select");
    for (const [v, t] of [["Q", "По кварталам"], ["M", "По месяцам"], ["W", "По неделям"]]) { const o = document.createElement("option"); o.value = v; o.textContent = t; gran.append(o); }
    gran.value = c.gran || "W";
    const title = document.createElement("input");
    title.type = "text";
    title.className = "text-input";
    title.value = c.title;
    card.append(div("insp-label", "Параметры"), gran, title, btn("btn-primary", "Перестроить график", () => rebuildChart(c.id, { gran: gran.value, title: title.value.trim() || c.title })));
    card.append(historyBlock(historyFor(reg, docId, `📈 ${c.title}`)));
    return card;
}

async function rebuildChart(id, patch) {
    const charts = readCharts();
    const c = charts.find((x) => x.id === id);
    if (!c) return;
    Object.assign(c, patch);
    const payload = payloadFor(c);
    if (!payload) { showStatus("Данных для перестройки нет в базе.", "warn"); return; }
    showStatus("Перестраиваю…", "info");
    try {
        await getAdapter().updateChart(c, payload);
        c.last = payload.hash;
        c.at = new Date().toISOString();
        c.by = profileName();
        saveCharts(charts);
        await saveSettings();
        S.pendingChanges.push({ action: c.type === "qty" ? "таблица перестроена" : "график перестроен", template: itemTitle(c), from: "",
            to: c.type === "qty" ? `на ${fmtSerial(c.date)}` : `${GRAN_LABEL[c.gran]}` });
        await runDocument(false);
        await inspectSelection();
        showStatus(`«${c.title}» перестроен(а).`, "ok");
    } catch (e) {
        showStatus(`Не удалось перестроить: ${e.message || e}`, "warn");
    }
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
    if (!$("registryList")) return; // реестр в интерфейсе пока скрыт, история хранится для инспектора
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
