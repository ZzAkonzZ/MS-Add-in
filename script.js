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
const MAX_LIST = 150;

const S = {
    host: null,
    base: null,       // { fileName, loadedAt, vars: Map, tables, count }
    lookup: null,
    selectedKey: null,
    profile: null,
};

/* =====================================================================
 * Запуск
 * ===================================================================== */
Office.onReady(async (info) => {
    S.host = info.host;
    S.profile = readStoredProfile();
    renderProfileShort();

    $("baseFile").onchange = onBaseFileChosen;
    $("varSearch").oninput = renderVarList;
    $("btnInsert").onclick = insertSelectedKey;
    $("btnCopy").onclick = copySelectedKey;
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
    // Автопроверка при открытии — только если в документе уже есть метки (без побочных изменений в пустых документах)
    if (supported && readBindings().length) runDocument(false).catch(() => {});
});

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
    async save(record) {
        const db = await this._db();
        return new Promise((resolve, reject) => {
            const tx = db.transaction("kv", "readwrite");
            tx.objectStore("kv").put(record, "base");
            tx.oncomplete = resolve;
            tx.onerror = () => reject(tx.error);
        });
    },
    async load() {
        const db = await this._db();
        return new Promise((resolve, reject) => {
            const req = db.transaction("kv").objectStore("kv").get("base");
            req.onsuccess = () => resolve(req.result || null);
            req.onerror = () => reject(req.error);
        });
    },
};

async function onBaseFileChosen(ev) {
    const file = ev.target.files && ev.target.files[0];
    ev.target.value = "";
    if (!file) return;
    showStatus(`Читаю ${file.name}…`, "info");
    try {
        const book = await PCXlsx.readFile(file.name, await file.arrayBuffer());
        const built = PC.buildVariables(book, file.name);
        if (!built.count) throw new Error("В файле не найдено переменных. Проверьте формат базы (см. docs/EXCEL_BASE.md).");
        const record = {
            fileName: file.name,
            fileModified: file.lastModified,
            loadedAt: new Date().toISOString(),
            loadedBy: profileName(),
            tables: built.tables,
            entries: Array.from(built.vars.entries()),
        };
        applyBase(record, true);
        try {
            await BaseStore.save(record);
        } catch (e) {
            showStatus("База загружена, но не сохранена в браузере — после перезапуска загрузите файл снова.", "warn");
        }
        renderBaseInfo();
        renderVarList();
        showStatus(`База загружена: ${built.count} переменных. Нажмите «Проверить», чтобы увидеть расхождения.`, "ok");
    } catch (e) {
        showStatus(`Не удалось прочитать файл: ${e.message || e}`, "warn");
    }
}

function applyBase(record, fresh) {
    const vars = new Map(record.entries);
    S.base = { ...record, vars, count: vars.size };
    S.lookup = PC.makeLookup(vars);
    if (!fresh) S.selectedKey = null;
}

function renderBaseInfo() {
    const el = $("baseInfo");
    if (!S.base) { el.textContent = "База не загружена."; return; }
    const tables = (S.base.tables || []).map((t) => `${t.sheet} (${t.rows})`).join(", ");
    el.innerHTML = "";
    el.append(
        line(`📄 ${S.base.fileName}`),
        line(`Переменных: ${S.base.count}${tables ? ` · таблицы: ${tables}` : ""}`),
        line(`Загружена: ${fmtDateTime(S.base.loadedAt)}${S.base.loadedBy ? ` · ${S.base.loadedBy}` : ""}`),
    );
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
        for (const b of bindings) {
            if (!b.pending) continue;
            b.last = b.pending.compare;
            b.at = now;
            b.by = profileName();
            b.status = "ok";
            delete b.pending;
        }

        const alive = bindings.filter((b) => b.status !== "broken");
        const removed = bindings.length - alive.length;
        saveBindings(alive);
        if (write && written && S.base) {
            Office.context.document.settings.set(SETTINGS_SOURCE, {
                fileName: S.base.fileName, loadedAt: S.base.loadedAt, updatedAt: now, updatedBy: profileName(),
            });
        }
        await saveSettings();

        renderBindings(alive);
        const counts = countBy(alive, (b) => b.status);
        const parts = [];
        if (added) parts.push(`найдено новых меток: ${added}`);
        if (write) parts.push(`обновлено: ${written}`);
        if (removed) parts.push(`удалено связей с пропавшими местами: ${removed}`);
        if (counts.manual) parts.push(`ручных правок: ${counts.manual}${write && !force ? " (не тронуты)" : ""}`);
        if (counts.missing) parts.push(`нет в базе: ${counts.missing}`);
        if (counts.stale && !write) parts.push(`устарели: ${counts.stale} — нажмите «Обновить всё»`);
        const bad = (counts.manual || 0) + (counts.missing || 0) + (counts.stale || 0) + (counts.nobase || 0);
        const summary = parts.length ? capitalize(parts.join(" · ")) : (alive.length ? "Все метки совпадают с базой." : "В документе нет меток.");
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
        if (b.status === "stale") detail.push(`в документе: «${short(b.current)}» → в базе: «${short(b.baseText)}»`);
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
        saveBindings([]);
        await saveSettings();
        renderBindings([]);
        showStatus(`Срез зафиксирован: ${bindings.length} меток превращены в обычные значения.`, "ok");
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

    async select(b) {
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
                if (b.exists) b.where = `слайд ${slideNo.get(b.slideId) || "?"}, «${shape.name}»`;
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

    async select(b) {
        if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) throw new Error("переход к фигуре требует PowerPointApi 1.5");
        await PowerPoint.run(async (context) => {
            context.presentation.setSelectedSlides([b.slideId]);
            context.presentation.slides.getItem(b.slideId).setSelectedShapes([b.shapeId]);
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
 * 4. Профиль (кто вставил / обновил)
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
