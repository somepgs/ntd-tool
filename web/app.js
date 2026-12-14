/* Поиск по НТД — логика окна программы.
   Без внешних библиотек и без интернета: всё общается только с программой на этом компьютере. */
"use strict";
(() => {
  const TOKEN = document.querySelector('meta[name="ntd-token"]').content;
  const view = document.getElementById("view");
  const barStatus = document.getElementById("barStatus");
  const jobline = document.getElementById("jobline");
  const S = {
    state: null, docs: null, hits: [], sel: -1, ndocs: 0, limited: false, errors: [], searched: false,
    mode: "words", kind: "", docId: "", clause: "", q: "", lastQ: { q: "", mode: "words" },
    sections: null,   // выбранные разделы библиотеки (ключи); null — все
    lastSec: "null",  // в каких разделах искал последний поиск (JSON) — чтобы заметить, что выбор поменяли
    searchSeq: 0,     // номер последнего поиска: ответ на более ранний, пришедший позже, не показываем
    duringJob: false, // последний поиск шёл, пока обновлялся индекс (часть разделов могла быть ещё не прочитана)
    stale: false,     // индекс обновился после такого поиска — при возврате на «Поиск» искать заново
    note: "",         // пояснение сервера к результатам (например, в каких разделах не искали)
    logLines: [], logSeq: 0, jobPoll: null, closed: false,
  };

  // ---------- мелочи ----------
  const $ = (sel, el = document) => el.querySelector(sel);
  const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const plural = (n, one, few, many) => {
    const a = Math.abs(n) % 100, b = a % 10;
    if (a > 10 && a < 20) return many;
    if (b === 1) return one;
    if (b >= 2 && b <= 4) return few;
    return many;
  };
  const withToken = (url) => {
    const [base, hash] = url.split("#");
    return base + (base.includes("?") ? "&" : "?") + "t=" + encodeURIComponent(TOKEN) + (hash ? "#" + hash : "");
  };

  async function api(path, body) {
    const opt = { headers: { "X-NTD-Token": TOKEN }, cache: "no-store" };
    if (body !== undefined) {
      opt.method = "POST";
      opt.headers["Content-Type"] = "application/json";
      opt.body = JSON.stringify(body);
    }
    let r;
    try {
      r = await fetch(path, opt);
    } catch (e) {
      return { error: "Программа не отвечает. Если окно оставалось открытым долго, запустите программу снова ярлыком." };
    }
    let data = {};
    try { data = await r.json(); } catch (e) { data = {}; }
    if (!r.ok && !data.error) data.error = `Ошибка программы (код ${r.status}).`;
    return data;
  }

  let toastTimer = null;
  function toast(msg, isError = false) {
    const t = $("#toast");
    t.textContent = msg;
    t.className = "toast show" + (isError ? " err" : "");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { t.className = "toast"; }, isError ? 7000 : 2800);
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (e) { /* запасной способ ниже */ }
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    let ok = false;
    try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
    ta.remove();
    return ok;
  }

  function busy(btn, on, label) {
    if (!btn) return;
    if (on) {
      btn.dataset.label = btn.textContent;
      btn.textContent = label;
      btn.disabled = true;
    } else {
      btn.textContent = btn.dataset.label || btn.textContent;
      btn.disabled = false;
    }
  }

  // ---------- связь с программой: окно открыто / закрыто ----------
  const ping = () => { if (!S.closed) fetch(withToken("/api/ping"), { cache: "no-store" }).catch(() => {}); };
  ping();
  setInterval(ping, 20000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) ping(); });
  window.addEventListener("pagehide", () => {
    try { navigator.sendBeacon(withToken("/api/bye")); } catch (e) { /* окно закрывается */ }
  });

  // ---------- состояние и шапка ----------
  async function loadState() {
    const s = await api("/api/state");
    if (!s.error) {
      S.state = s;
      normalizeSections();
      renderBar();
    }
    return s;
  }

  // ---------- разделы библиотеки: где искать ----------
  // Раздел — папка первого уровня в папке библиотеки. Выбор общий для «Поиска» и «Документов»
  // и запоминается между запусками (в памяти окна).
  const allSections = () => (S.state && S.state.sections) || [];
  const sectionByKey = (key) => allSections().find((s) => s.key === key);

  function loadSectionChoice() {
    try {
      const v = JSON.parse(localStorage.getItem("ntd.sections") || "null");
      return Array.isArray(v) && v.length ? v.map(String) : null;
    } catch (e) { return null; }
  }
  function saveSectionChoice() {
    try { localStorage.setItem("ntd.sections", JSON.stringify(S.sections)); } catch (e) { /* не страшно */ }
  }

  const jobRunning = () => !!(S.state && S.state.job && S.state.job.running);

  // Убрать из выбора разделы, которых больше нет; если отмечены все — это «Все».
  // Пока индекс обновляется, список разделов в нём неполный: ещё не прочитанные разделы остаются в выборе,
  // и «все прочитанные» не превращаются во «Все».
  function setSections(keys) {
    const all = allSections().map((s) => s.key);
    if (keys === null || !all.length) { S.sections = keys; return; }
    const sel = all.filter((k) => keys.includes(k));
    if (jobRunning()) { S.sections = sel.concat(keys.filter((k) => !all.includes(k))); return; }
    S.sections = (sel.length === all.length || (keys.length && !sel.length)) ? null : sel;
  }
  function normalizeSections() {
    // Пока индекс обновляется, список разделов в нём неполный — выбор не трогаем, иначе он потеряется.
    if (S.state && S.state.job && S.state.job.running) return;
    const before = JSON.stringify(S.sections);
    setSections(S.sections);
    if (JSON.stringify(S.sections) !== before) saveSectionChoice();
  }

  // Ключи выбранных разделов для поиска; null — искать во всей библиотеке.
  function activeSections() {
    return allSections().length < 2 || S.sections === null ? null : S.sections;
  }

  function sectionsRowHTML(label) {
    const secs = allSections();
    if (secs.length < 2) return "";
    const all = S.sections === null;
    const chips = secs.map((s) => {
      const tip = `${s.path} — ${s.docs} ${plural(s.docs, "документ", "документа", "документов")}, ` +
        `${s.chunks} ${plural(s.chunks, "фрагмент", "фрагмента", "фрагментов")}`;
      return `<button type="button" class="secchip" data-key="${esc(s.key)}" aria-pressed="${all || S.sections.includes(s.key)}" title="${esc(tip)}">` +
        `<span class="box" aria-hidden="true"></span><span class="nm">${esc(s.name)}</span><span class="cnt">${s.docs}</span></button>`;
    }).join("");
    return `<div class="where" role="group" aria-label="${esc(label)}"><span class="where-h">${esc(label)}:</span>` +
      `<button type="button" class="secall" data-all="1" aria-pressed="${all}" title="Искать во всей библиотеке">Все</button>${chips}</div>`;
  }

  function paintSections(root) {
    const all = S.sections === null;
    $$(".secchip", root).forEach((b) => b.setAttribute("aria-pressed", String(all || S.sections.includes(b.dataset.key))));
    $$(".secall", root).forEach((b) => b.setAttribute("aria-pressed", String(all)));
  }

  // Нажатие на «Все» или на раздел. Возвращает true, если выбор изменился.
  function onSectionClick(e) {
    const b = e.target.closest("button[data-key], button[data-all]");
    if (!b) return false;
    const all = allSections().map((s) => s.key);
    if (b.dataset.all) {
      if (S.sections === null) return false;
      S.sections = null;
    } else {
      const k = b.dataset.key;
      const cur = S.sections === null ? all.slice() : S.sections.slice();
      const next = cur.includes(k) ? cur.filter((x) => x !== k) : cur.concat(k);
      // Отмечены все видимые разделы и нет ещё не прочитанных — это «Все».
      if (all.every((x) => next.includes(x)) && next.every((x) => all.includes(x))) S.sections = null;
      else setSections(next);
    }
    saveSectionChoice();
    return true;
  }

  // Документ выбран явно («Искать в нём») — его раздел должен быть среди выбранных.
  function includeSectionOf(docId) {
    const d = (S.docs || []).find((x) => String(x.id) === String(docId));
    if (!d || !d.section || S.sections === null || S.sections.includes(d.section)) return;
    setSections(S.sections.concat(d.section));
    saveSectionChoice();
  }

  // В адресе страницы разделы записываются названиями через запятую: sec=general,oil
  function sectionsForHash() {
    const act = activeSections();
    if (!act || !act.length) return "";
    return act.map((k) => sectionByKey(k)).filter(Boolean).map((s) => encodeURIComponent(s.name)).join(",");
  }
  // Выбор разделов поменяли после последнего поиска (на «Документах», по ссылке «Искать в нём»…).
  const sectionsChanged = () => S.searched && JSON.stringify(activeSections()) !== S.lastSec;

  // Названия разделов, в которых искал последний поиск; "" — искал во всей библиотеке.
  function searchedSectionNames() {
    let keys = null;
    try { keys = JSON.parse(S.lastSec); } catch (e) { keys = null; }
    if (!Array.isArray(keys) || !keys.length) return "";
    const names = keys.map((k) => (sectionByKey(k) || {}).name).filter(Boolean);
    return names.length > 3 ? `выбрано ${names.length}` : names.join(", ");
  }

  function sectionsFromHash(raw) {
    const m = /(?:^|&)sec=([^&]*)/.exec(raw || "");
    if (!m) return null;
    const names = m[1].split(",").map((x) => { try { return decodeURIComponent(x).toLowerCase(); } catch (e) { return ""; } });
    const keys = allSections().filter((s) => names.includes(s.name.toLowerCase())).map((s) => s.key);
    return keys.length ? keys : null;
  }

  function renderBar() {
    const s = S.state;
    if (!s) return;
    const job = s.job || {};
    let text;
    if (job.running) {
      text = job.doc_n ? `${job.kind}: ${job.doc_i} из ${job.doc_n}` : `${job.kind}…`;
    } else if (s.index_exists) {
      text = `В индексе ${s.docs} ${plural(s.docs, "документ", "документа", "документов")}`;
    } else {
      text = "Индекс ещё не создан";
    }
    barStatus.textContent = text;
    jobline.classList.toggle("on", !!job.running);
    if (job.running) startJobPoll();
  }

  async function loadDocs(force = false) {
    if (S.docs && !force) return S.docs;
    const r = await api("/api/docs");
    S.docs = r.error ? [] : r.docs;
    return S.docs;
  }

  // ---------- переходы между разделами ----------
  const TABS = ["search", "docs", "index", "tools", "settings"];
  function parseHash() {
    const h = location.hash.replace(/^#\/?/, "");
    const i = h.indexOf("?");
    const name = (i >= 0 ? h.slice(0, i) : h) || "search";
    const raw = i >= 0 ? h.slice(i + 1) : "";
    return { name: TABS.includes(name) ? name : "search", params: new URLSearchParams(raw), raw };
  }

  async function route() {
    if (S.closed) return;
    const { name, params, raw } = parseHash();
    $$(".tabs a").forEach((a) => {
      if (a.dataset.tab === name) a.setAttribute("aria-current", "page");
      else a.removeAttribute("aria-current");
    });
    if (name === "search") await renderSearch(params, raw);
    else if (name === "docs") await renderDocs();
    else if (name === "index") await renderIndex();
    else if (name === "tools") renderTools();
    else if (name === "settings") renderSettings();
  }
  window.addEventListener("hashchange", route);

  // ======================================================================
  // ПОИСК
  // ======================================================================
  const EXAMPLES = [
    { q: "противопожарное расстояние резервуар", mode: "words" },
    { q: "\"категория помещения\"", mode: "words" },
    { q: "молниезащит* заземлени*", mode: "words" },
    { q: "склад ИЛИ хранилище -жилой", mode: "words" },
    { q: "не менее\\s+\\d+(,\\d+)?\\s*м\\b", mode: "re" },
  ];

  function recent() {
    try { return JSON.parse(localStorage.getItem("ntd.recent") || "[]"); } catch (e) { return []; }
  }
  function remember(q, mode) {
    try {
      const list = recent().filter((x) => !(x.q === q && x.mode === mode));
      list.unshift({ q, mode });
      localStorage.setItem("ntd.recent", JSON.stringify(list.slice(0, 12)));
    } catch (e) { /* память браузера недоступна — не страшно */ }
  }

  function searchHTML() {
    return `
<section class="search">
  <div class="search-head">
    <form class="qline" id="qform" role="search" autocomplete="off">
      <input id="q" type="search" spellcheck="false" placeholder="Что найти, например: противопожарное расстояние резервуар" aria-label="Что найти">
      <div class="seg" role="radiogroup" aria-label="Режим поиска" id="mode">
        <button type="button" role="radio" data-v="words" aria-checked="true" title="Слова с учётом окончаний">Слова</button>
        <button type="button" role="radio" data-v="re" aria-checked="false" title="Регулярное выражение: числа, размеры, шаблоны">Шаблон</button>
      </div>
      <button class="primary" type="submit">Найти</button>
      <button type="button" id="helpBtn" aria-expanded="false" aria-controls="help">Как искать</button>
    </form>
    <div id="where"></div>
    <div class="filters">
      <label>Документ <select id="fdoc"><option value="">Все документы</option></select></label>
      <div class="seg small" role="radiogroup" aria-label="Что показывать" id="kind">
        <button type="button" role="radio" data-v="" aria-checked="true">Всё</button>
        <button type="button" role="radio" data-v="text" aria-checked="false">Текст</button>
        <button type="button" role="radio" data-v="table" aria-checked="false">Таблицы</button>
        <button type="button" role="radio" data-v="ocr" aria-checked="false">Распознанное со сканов</button>
      </div>
      <label>Пункт <input id="fclause" size="9" placeholder="4.2.3"></label>
      <button type="button" class="link" id="fclear">Сбросить фильтры</button>
    </div>
    <div class="help" id="help" hidden>
      <table>
        <tr><td><code>склад резервуар</code></td><td>все слова в одном пункте; окончания не важны</td></tr>
        <tr><td><code>"категория помещения"</code></td><td>точная фраза</td></tr>
        <tr><td><code>склад ИЛИ хранилище</code></td><td>любое из слов</td></tr>
        <tr><td><code>молниезащита -здание</code></td><td>без пунктов со словом «здание»</td></tr>
        <tr><td><code>молниезащит*</code></td><td>слова, которые так начинаются</td></tr>
        <tr><td><code>п:4.2.3</code></td><td>пункт с этим номером и его подпункты (или поле «Пункт»)</td></tr>
      </table>
      <p>Режим «Шаблон» — регулярное выражение для чисел и размеров: <code>не менее\\s+\\d+(,\\d+)?\\s*м\\b</code> найдёт «не менее 50 м» и «не менее 1,5 м». <code>\\d</code> — цифра, <code>\\s</code> — пробел, <code>+</code> — один раз или больше, <code>?</code> — может не быть, <code>(а|б)</code> — или.</p>
      <p>«Где искать» — разделы библиотеки (папки первого уровня в папке с нормативами): отметьте нужные, «Все» — вся библиотека. Выбор запоминается и действует на все виды поиска.</p>
      <p>Клавиши: <kbd>/</kbd> — к строке поиска, <kbd>↑</kbd> <kbd>↓</kbd> — по найденному.</p>
    </div>
  </div>
  <div class="work">
    <div class="results">
      <div class="rsum" id="rsum" hidden></div>
      <ul class="hits" id="hits" aria-label="Найденные фрагменты"></ul>
    </div>
    <aside class="preview" id="preview" aria-label="Оригинал и цитата"></aside>
  </div>
</section>`;
  }

  function setSeg(id, value) {
    $$(`#${id} button`).forEach((b) => b.setAttribute("aria-checked", String(b.dataset.v === value)));
  }

  // Список «Документ» — только документы выбранных разделов, по разделам.
  async function fillDocSelect() {
    const docs = await loadDocs();
    const sel = $("#fdoc");
    if (!sel) return;
    const act = activeSections();
    const shown = docs.filter((d) => !act || act.includes(d.section));
    if (S.docId && !shown.some((d) => String(d.id) === String(S.docId))) S.docId = "";
    const opt = (d) => `<option value="${d.id}">${esc(d.label)}</option>`;
    const secs = allSections();
    let opts;
    if (secs.length > 1) {
      const known = new Set(secs.map((s) => s.key));
      opts = secs.filter((s) => !act || act.includes(s.key)).map((s) => {
        const ds = shown.filter((d) => d.section === s.key);
        return ds.length ? `<optgroup label="${esc(s.name)}">${ds.map(opt).join("")}</optgroup>` : "";
      }).join("") + shown.filter((d) => !known.has(d.section)).map(opt).join("");
    } else {
      opts = shown.map(opt).join("");
    }
    sel.innerHTML = `<option value="">${act ? "Все документы выбранных разделов" : "Все документы"}</option>` + opts;
    sel.value = S.docId || "";
  }

  function drawWhere() {
    const w = $("#where");
    if (w) w.innerHTML = sectionsRowHTML("Где искать");
  }

  function bindSearch() {
    $("#qform").addEventListener("submit", (e) => { e.preventDefault(); doSearch(); });
    $("#where").addEventListener("click", async (e) => {
      if (!onSectionClick(e)) return;
      paintSections($("#where"));
      await fillDocSelect();
      if (S.searched && ($("#q").value.trim() || $("#fclause").value.trim())) doSearch();
      else if (S.searched) clearResults();
      else updateHash();
    });
    $("#mode").addEventListener("click", (e) => {
      const b = e.target.closest("button[data-v]");
      if (!b) return;
      S.mode = b.dataset.v;
      setSeg("mode", S.mode);
      $("#q").focus();
    });
    $("#kind").addEventListener("click", (e) => {
      const b = e.target.closest("button[data-v]");
      if (!b) return;
      S.kind = b.dataset.v;
      setSeg("kind", S.kind);
      if (S.searched) doSearch();
    });
    $("#fdoc").addEventListener("change", (e) => { S.docId = e.target.value; if (S.searched) doSearch(); });
    $("#fclear").addEventListener("click", () => {
      S.docId = ""; S.kind = ""; S.clause = "";
      $("#fdoc").value = ""; $("#fclause").value = ""; setSeg("kind", "");
      if (S.searched && $("#q").value.trim()) doSearch();
    });
    $("#helpBtn").addEventListener("click", (e) => {
      const h = $("#help");
      h.hidden = !h.hidden;
      e.currentTarget.setAttribute("aria-expanded", String(!h.hidden));
    });
    const hits = $("#hits");
    hits.addEventListener("click", (e) => {
      if (e.target.closest('button[data-act="search-all"]')) { searchEverywhere(); return; }
      const b = e.target.closest(".hit");
      if (b) select(Number(b.dataset.i));
    });
    hits.addEventListener("keydown", (e) => {
      const n = S.hits.length;
      if (!n) return;
      let i = null;
      if (e.key === "ArrowDown") i = Math.min(S.sel + 1, n - 1);
      else if (e.key === "ArrowUp") i = Math.max(S.sel - 1, 0);
      else if (e.key === "Home") i = 0;
      else if (e.key === "End") i = n - 1;
      if (i !== null) { e.preventDefault(); select(i, true); }
    });
    $("#preview").addEventListener("click", onPreviewAction);
  }

  async function renderSearch(params, raw) {
    if (!$(".search")) {
      view.innerHTML = searchHTML();
      bindSearch();
    }
    const q = params.get("q");
    const mode = params.get("mode") === "re" ? "re" : "words";
    if (q !== null) {
      S.kind = params.get("kind") || "";
      S.docId = params.get("doc") || "";
      S.clause = params.get("clause") || "";
      const fromHash = sectionsFromHash(raw);
      // В адресе — только разделы, которые уже есть в индексе. Пока индекс обновляется, ещё не прочитанные
      // разделы из выбора не выбрасываем: сравниваем с «прочитанной» частью выбора.
      const cur = activeSections();
      const curKnown = cur === null ? null : cur.filter((k) => sectionByKey(k));
      const same = JSON.stringify(fromHash) === JSON.stringify(cur && cur.length && !curKnown.length ? null : curKnown);
      if (!same) {
        setSections(fromHash);
        saveSectionChoice();
      }
    }
    drawWhere();
    $("#q").value = q !== null ? q : S.q;
    $("#fclause").value = S.clause;
    S.mode = q !== null ? mode : S.mode;
    setSeg("mode", S.mode);
    setSeg("kind", S.kind);
    await fillDocSelect();
    const changed = q !== null && (q !== S.lastQ.q || mode !== S.lastQ.mode || !S.searched);
    if (changed && (q || S.clause)) {
      await doSearch(Number(params.get("sel") || 0));
    } else if (S.searched && (S.stale || sectionsChanged())) {
      // Разделы поменяли на другой странице или индекс обновился после поиска — старые результаты устарели.
      await repeatSearch(q !== null && params.get("sel") ? Number(params.get("sel")) : S.sel);
    } else {
      renderHits();
      if (S.hits.length) select(Math.max(0, S.sel), false, false);
      else renderPreviewEmpty();
    }
    if (!S.searched) $("#q").focus();
  }

  // again — повтор уже сделанного поиска { q, mode, prev: выбранный фрагмент, record: записать в «Недавние» }:
  // ищется то же, что искали, а не то, что сейчас набрано в форме.
  async function doSearch(selIndex = 0, again = null) {
    if (!$("#q")) return;              // страницу «Поиск» уже закрыли
    const q = again ? again.q : $("#q").value.trim();
    const mode = again ? again.mode : S.mode;
    if (!again) {
      S.clause = $("#fclause").value.trim();
      S.docId = $("#fdoc").value;
    }
    if (!q && !S.clause) {
      $("#q").focus();
      toast("Введите, что найти");
      return;
    }
    if (!again) S.q = q;
    S.lastQ = { q, mode };
    const my = ++S.searchSeq;
    S.duringJob = jobRunning();
    S.stale = false;
    const rsum = $("#rsum");
    rsum.hidden = false;
    const sections = activeSections();
    S.lastSec = JSON.stringify(sections);
    if (sections && !sections.length) {
      S.searched = true;
      S.errors = ["Не выбран ни один раздел. Отметьте нужные разделы в строке «Где искать» или нажмите «Все»."];
      S.hits = []; S.sel = -1;
      renderHits();
      renderPreviewEmpty();
      updateHash();
      return;
    }
    rsum.textContent = "Ищу…";
    const res = await api("/api/search", {
      q, mode, kind: S.kind, clause: S.clause, doc_ids: S.docId ? [Number(S.docId)] : null,
      sections: sections || [],
    });
    if (my !== S.searchSeq) return;   // пока ждали ответ, начат новый поиск — этот ответ уже не нужен
    const shown = !!$("#hits");       // пока ждали, могли открыть другую страницу
    if (shown && JSON.stringify(activeSections()) !== S.lastSec) {      // сменили разделы — тот же поиск заново
      return doSearch(selIndex, { q, mode, prev: again && again.prev, record: !again || again.record });
    }
    S.searched = true;
    if (res.error) {
      S.errors = [res.error];
      S.note = "";
      S.hits = [];
    } else {
      S.errors = res.errors || [];
      S.note = res.note || "";
      S.hits = res.hits || [];
      S.ndocs = res.docs || 0;
      S.limited = !!res.limited;
    }
    S.sel = -1;
    if (q && !S.errors.length && (!again || again.record)) remember(q, mode);
    if (!shown) return;               // покажем, когда вернутся на «Поиск» (адрес страницы не трогаем)
    renderHits();
    if (S.hits.length) select(again && again.prev ? sameHit(again.prev) : Math.min(selIndex, S.hits.length - 1));
    else renderPreviewEmpty();
    updateHash();
  }

  // Повторить последний поиск (индекс обновился, разделы поменяли на другой странице): то же, что искали,
  // не трогая набранное в форме; выбранный фрагмент остаётся выбранным; в «Недавние запросы» не пишется.
  async function repeatSearch(selIndex = S.sel) {
    if (!$("#q")) return;
    if (!S.lastQ.q && !S.clause) return clearResults();
    await doSearch(0, { q: S.lastQ.q, mode: S.lastQ.mode, prev: S.hits[selIndex] || null, record: false });
  }

  // Тот же фрагмент в новых результатах: по номеру, а если индекс пересоздан — по документу, странице и пункту.
  function sameHit(prev) {
    let i = S.hits.findIndex((h) => h.id === prev.id);
    if (i < 0) i = S.hits.findIndex((h) => h.relpath === prev.relpath && h.page === prev.page && h.clause === prev.clause);
    return Math.max(0, i);
  }

  // Убрать результаты, которые больше не соответствуют условиям поиска.
  function clearResults() {
    S.searchSeq++;                     // ответ уже отправленного поиска тоже не нужен
    S.searched = false; S.hits = []; S.sel = -1; S.errors = []; S.note = ""; S.stale = false;
    S.lastQ = { q: "", mode: S.mode };
    renderHits();
    renderPreviewEmpty();
    updateHash();
  }

  // «Искать во всей библиотеке» — когда в выбранных разделах ничего не нашлось.
  async function searchEverywhere() {
    S.sections = null;
    S.docId = "";                      // и не только в одном документе
    $("#fdoc").value = "";
    saveSectionChoice();
    paintSections($("#where"));
    await fillDocSelect();
    doSearch();
  }

  function updateHash() {
    const p = new URLSearchParams();
    if (S.lastQ.q) p.set("q", S.lastQ.q);
    if (S.lastQ.mode === "re") p.set("mode", "re");
    if (S.kind) p.set("kind", S.kind);
    if (S.docId) p.set("doc", S.docId);
    if (S.clause) p.set("clause", S.clause);
    if (S.sel > 0) p.set("sel", String(S.sel));
    let qs = p.toString();
    const sec = S.lastQ.q || S.clause ? sectionsForHash() : "";
    if (sec) qs += (qs ? "&" : "") + "sec=" + sec;
    history.replaceState(null, "", "#/search" + (qs ? "?" + qs : ""));
  }

  function statusShort(s) { return s.level === "unknown" ? "статус не проверен" : s.text; }

  function renderHits() {
    const ul = $("#hits"), rsum = $("#rsum");
    if (!ul) return;
    if (!S.searched) {
      rsum.hidden = true;
      ul.innerHTML = "";
      return;
    }
    rsum.hidden = false;
    if (S.errors.length) {
      rsum.innerHTML = `<span class="err">${esc(S.errors.join(" "))}</span>`;
      ul.innerHTML = "";
      return;
    }
    const n = S.hits.length;
    const scoped = searchedSectionNames();
    if (!n) {
      rsum.textContent = (scoped ? `Ничего не найдено в выбранных разделах (${scoped}).` : "Ничего не найдено.") +
        (S.note ? " " + S.note : "");
      ul.innerHTML = `<li class="nohits">Попробуйте меньше слов, начало слова со звёздочкой (<code>молниезащит*</code>) или сбросьте фильтры.` +
        (scoped ? `<span class="nohits-all">Искали только в выбранных разделах. <button type="button" data-act="search-all">Искать во всей библиотеке</button></span>` : "") +
        `</li>`;
      return;
    }
    const found = `Найдено ${n} ${plural(n, "фрагмент", "фрагмента", "фрагментов")} в ${S.ndocs} ` +
      `${plural(S.ndocs, "документе", "документах", "документах")}` +
      (scoped ? ` — в разделах: ${scoped}` : "") +
      (S.limited ? ". Показаны лучшие — уточните запрос, чтобы увидеть остальные." : "");
    rsum.textContent = found + (S.note ? (/[.!?]$/.test(found) ? " " : ". ") + S.note : "");
    const manySections = allSections().length > 1;
    ul.innerHTML = S.hits.map((h, i) => {
      const tags = [];
      if (manySections && h.section && h.section.name) {
        tags.push(`<span class="tag sec" title="Раздел библиотеки">раздел ${esc(h.section.name)}</span>`);
      }
      if (h.kind === "ocr") tags.push(`<span class="tag ocr">распознано со скана</span>`);
      if (h.kind === "table") tags.push(`<span class="tag table">таблица</span>`);
      tags.push(`<span class="tag st-${h.status.level}">${esc(statusShort(h.status))}</span>`);
      return `<li><button type="button" class="hit" data-i="${i}" aria-selected="${i === S.sel}">` +
        `<span class="hit-top"><span class="hit-doc" title="${esc(h.relpath)}">${esc(h.label)}</span>` +
        `<span class="hit-loc">${esc(h.loc)}</span></span>` +
        `<span class="hit-snip">${h.snippet}</span>` +
        `<span class="hit-tags">${tags.join("")}</span></button></li>`;
    }).join("");
  }

  function select(i, focus = false, setHash = true) {
    if (i < 0 || i >= S.hits.length) return;
    S.sel = i;
    $$("#hits .hit").forEach((b) => b.setAttribute("aria-selected", String(Number(b.dataset.i) === i)));
    const btn = $(`#hits .hit[data-i="${i}"]`);
    if (btn) {
      if (focus) btn.focus();
      btn.scrollIntoView({ block: "nearest" });
    }
    renderPreview(S.hits[i]);
    if (setHash) updateHash();
  }

  function renderPreviewEmpty() {
    const p = $("#preview");
    if (!p) return;
    const st = S.state || {};
    if (st.index_exists === false) {
      p.innerHTML = `<div class="empty">
        <h2>Индекс ещё не создан</h2>
        <p>Программа ищет по индексу — заранее прочитанному тексту ваших нормативов. Его нужно создать один раз, дальше он обновляется за секунды.</p>
        <ol>
          <li>Укажите папку с нормативами. <a href="#/settings">Открыть настройки</a></li>
          <li>Обновите индекс. <a href="#/index">Перейти к индексу</a></li>
        </ol></div>`;
      return;
    }
    if (S.searched) {
      p.innerHTML = `<p class="pempty">Здесь будет участок страницы оригинала и пункт целиком.</p>`;
      return;
    }
    const chip = (x) => `<button type="button" class="chip" data-q="${esc(x.q)}" data-mode="${x.mode}">${esc(x.q)}</button>`;
    const rec = recent();
    p.innerHTML = `<div class="empty">
      <h2>Найдите пункт нормы</h2>
      <p>Ищутся все формы слова: «склад» найдёт и «склада», и «складов». Выберите результат слева — здесь появится участок страницы оригинала с выделенными словами. По нему сверяйте цитату.</p>
      <div class="chips-h">Например</div><div class="chips">${EXAMPLES.map(chip).join("")}</div>
      ${rec.length ? `<div class="chips-h">Недавние запросы</div><div class="chips">${rec.map(chip).join("")}</div>` : ""}
    </div>`;
    $$(".chip", p).forEach((b) => b.addEventListener("click", () => {
      $("#q").value = b.dataset.q;
      S.mode = b.dataset.mode === "re" ? "re" : "words";
      setSeg("mode", S.mode);
      doSearch();
    }));
  }

  function renderPreview(h) {
    const p = $("#preview");
    if (!p || !h) return;
    const pages = h.page ? (h.page_end && h.page_end !== h.page ? `${h.page}–${h.page_end}` : String(h.page)) : "—";
    const st = h.status;
    const stSub = [st.date, st.from].filter(Boolean).join(", ") || (st.level === "unknown" ? "впишите в реестр" : "");
    const imgs = (h.images || []).map((pg, k) => {
      const src = withToken(`/api/snapshot?chunk=${h.id}&i=${k}&q=${encodeURIComponent(S.lastQ.q)}&mode=${S.lastQ.mode}`);
      const cap = h.kind === "ocr"
        ? `Оригинал, стр. ${pg}. Здесь текст на картинке: он распознан программой — сверьте цитату с изображением.`
        : `Оригинал, стр. ${pg}. Найденные слова выделены маркером.`;
      return `<figure class="sheet"><img alt="Участок страницы ${pg} оригинала" src="${esc(src)}">` +
        `<figcaption>${cap}</figcaption></figure>`;
    }).join("");
    const openHref = withToken(`/file/${h.doc_id}` + (h.page ? `#page=${h.page}` : ""));
    const openBtn = h.ext === ".pdf"
      ? `<a class="btn primary" target="_blank" rel="noopener" href="${esc(openHref)}">Открыть PDF на стр. ${h.page || 1}</a>`
      : `<button type="button" class="primary" data-act="open-doc">Открыть файл</button>`;
    const secLine = allSections().length > 1 && h.section && h.section.name
      ? `<span class="s">раздел ${esc(h.section.name)}</span>` : "";
    const noImg = h.ext === ".pdf" ? "" :
      `<p class="note">Для файлов ${esc(h.ext.slice(1).toUpperCase())} картинки страницы нет — сверяйте цитату с самим файлом.</p>`;
    p.innerHTML = `
      <div class="stamp">
        <div class="c c-doc"><span class="k">Документ</span><span class="v">${esc(h.label)}</span>${h.sub ? `<span class="s">${esc(h.sub)}</span>` : ""}</div>
        <div class="c c-cl"><span class="k">Пункт</span><span class="v">${esc(h.clause || "—")}</span></div>
        <div class="c c-pg"><span class="k">Стр.</span><span class="v">${esc(pages)}</span></div>
        <div class="c c-file"><span class="k">Файл</span><span class="v v-small">${esc(h.relpath)}</span>${secLine}</div>
        <div class="c c-st st-${st.level}"><span class="k">Статус в РК</span><span class="v">${esc(st.text)}</span>${stSub ? `<span class="s">${esc(stSub)}</span>` : ""}</div>
        <div class="c c-src"><span class="k">Источник текста</span><span class="v v-small">${esc(h.source)}</span></div>
      </div>
      <div class="pactions">
        ${openBtn}
        <button type="button" data-act="copy">Копировать цитату</button>
        <button type="button" data-act="report">Отчёт по документу</button>
        <button type="button" class="link" data-act="in-doc">Искать только в этом документе</button>
      </div>
      ${imgs}${noImg}
      <h3 class="quote-h">${h.cut ? "Фрагмент целиком" : "Текст фрагмента"} — дословно, как в файле</h3>
      <div class="quote">${h.full}</div>`;
    $$(".sheet img", p).forEach((img) => img.addEventListener("error", () => {
      const f = img.closest(".sheet");
      if (f) f.outerHTML = `<p class="note">Картинку страницы показать не удалось — откройте PDF.</p>`;
    }));
  }

  async function onPreviewAction(e) {
    const b = e.target.closest("[data-act]");
    if (!b || S.sel < 0) return;
    const h = S.hits[S.sel];
    const act = b.dataset.act;
    if (act === "copy") {
      toast((await copyText(h.cite)) ? "Цитата скопирована" : "Не удалось скопировать — выделите текст вручную", false);
    } else if (act === "report") {
      await openReport(h.doc_id, b);
    } else if (act === "in-doc") {
      S.docId = String(h.doc_id);
      $("#fdoc").value = S.docId;
      doSearch();
    } else if (act === "open-doc") {
      const r = await api("/api/open", { what: "doc", doc_id: h.doc_id });
      if (r.error) toast(r.error, true);
    }
  }

  async function openReport(docId, btn) {
    busy(btn, true, "Готовлю отчёт…");
    const r = await api("/api/report", { doc_id: docId });
    busy(btn, false);
    if (r.error) toast(r.error, true);
    else window.open(withToken(r.url), "_blank", "noopener");
  }

  // ======================================================================
  // ДОКУМЕНТЫ
  // ======================================================================
  async function renderDocs(keepFilter = "") {
    await loadState();
    if (parseHash().name !== "docs") return;   // пока ждали, открыли другую страницу
    view.innerHTML = `<section class="page">
      <div class="page-head"><h1>Документы</h1>
        <div class="tools">
          <input id="dfilter" type="search" placeholder="Найти документ" aria-label="Найти документ">
          <button type="button" data-act="registry">Открыть реестр в Excel</button>
          <button type="button" data-act="tables">Папка с таблицами</button>
        </div>
      </div>
      <div id="dsecs">${sectionsRowHTML("Разделы")}</div>
      <div id="dlist" class="loading">Загружаю список…</div>
      <p class="note">Статус и обозначение заполняются в реестре Excel: «Статус в РК», «Дата проверки», «Чем подтверждён статус». Сохраните реестр — здесь он обновится сам. Пометку «(авто)» у обозначения уберите, когда проверите его.</p>
    </section>`;
    const page = $(".page", view);
    const docs = await loadDocs(true);
    if (!page.isConnected) return;             // пока ждали список, страницу открыли заново — там свои кнопки
    const filter = $("#dfilter", page);
    filter.value = keepFilter;
    filter.addEventListener("input", (e) => drawDocTable(e.target.value));
    $("#dsecs", page).addEventListener("click", (e) => {
      if (!onSectionClick(e)) return;
      paintSections($("#dsecs", page));
      drawDocTable(filter.value);
    });
    page.addEventListener("click", onDocsAction);
    drawDocTable(keepFilter);
    if (!docs.length) {
      $("#dlist").innerHTML = (S.state && S.state.index_exists === false)
        ? `<div class="empty"><h2>Документов пока нет</h2><p>Укажите папку с нормативами в <a href="#/settings">настройках</a> и обновите <a href="#/index">индекс</a>.</p></div>`
        : `<p class="note">В индексе нет документов.</p>`;
    }
  }

  function drawDocTable(filter) {
    const f = filter.trim().toLowerCase();
    const act = activeSections();
    const inSec = (S.docs || []).filter((d) => !act || act.includes(d.section));
    const docs = inSec.filter((d) => !f || `${d.label} ${d.sub} ${d.relpath}`.toLowerCase().includes(f));
    const list = $("#dlist");
    if ((S.docs || []).length && act && !act.length) {
      list.className = "";
      list.innerHTML = `<p class="note">Не выбран ни один раздел — отметьте нужные или нажмите «Все».</p>`;
      return;
    }
    if ((S.docs || []).length && act && !inSec.length) {
      list.className = "";
      list.innerHTML = `<p class="note">${jobRunning()
        ? "Выбранные разделы ещё читаются — дождитесь окончания обновления индекса или нажмите «Все»."
        : "В выбранных разделах нет документов — отметьте другие или нажмите «Все»."}</p>`;
      return;
    }
    if (!docs.length && inSec.length) {
      list.className = "";
      list.innerHTML = `<p class="note">Нет документов с «${esc(filter)}» в названии${act ? " в выбранных разделах" : ""}.</p>`;
      return;
    }
    if (!docs.length) return;
    const row = (d) => {
      const warn = d.warnings ? `<span class="d-warn" title="${esc(d.warnings)}">${esc(d.warnings.split("\n")[0])}</span>` : "";
      const open = d.ext === ".pdf"
        ? `<a class="btn" target="_blank" rel="noopener" href="${esc(withToken(`/file/${d.id}`))}">Открыть</a>`
        : `<button type="button" data-act="open" data-id="${d.id}">Открыть</button>`;
      return `<tr>
        <td><span class="d-name">${esc(d.label)}</span>${d.sub ? `<span class="d-sub">${esc(d.sub)}</span>` : ""}<span class="d-path">${esc(d.relpath)}</span>${warn}</td>
        <td><span class="tag st-${d.status.level}">${esc(d.status.label)}</span></td>
        <td class="num">${d.pages || "—"}</td><td class="num">${d.chunks}</td><td class="num">${d.tables || "—"}</td>
        <td class="num">${d.ocr_pages || "—"}</td><td class="num">${d.images || "—"}</td>
        <td class="acts">${open}<button type="button" data-act="report" data-id="${d.id}">Отчёт</button><button type="button" data-act="find" data-id="${d.id}">Искать в нём</button></td>
      </tr>`;
    };
    // Несколько разделов — документы сгруппированы по разделам, у каждого — число документов.
    const secs = allSections();
    let body;
    if (secs.length > 1) {
      const known = new Set(secs.map((s) => s.key));
      const group = (name, path, ds, total) => `<tbody class="grp"><tr class="grp-h"><th colspan="8">` +
        `<span class="g-name">${esc(name)}</span><span class="g-cnt">${f ? `${ds.length} из ${total} ` +
        plural(total, "документа", "документов", "документов") : `${total} ` + plural(total, "документ", "документа", "документов")}</span>${path ? `<span class="g-path">${esc(path)}</span>` : ""}</th></tr>` +
        ds.map(row).join("") + `</tbody>`;
      body = secs.map((s) => {
        const ds = docs.filter((d) => d.section === s.key);
        return ds.length ? group(s.name, s.path, ds, s.docs) : "";
      }).join("");
      const rest = docs.filter((d) => !known.has(d.section));
      if (rest.length) body += group("Без раздела", "", rest, rest.length);
    } else {
      body = `<tbody>${docs.map(row).join("")}</tbody>`;
    }
    list.className = "";
    list.innerHTML = `<table class="reg"><thead><tr>
      <th>Документ</th><th>Статус в РК</th><th class="num">Стр.</th><th class="num">Фрагменты</th><th class="num">Таблицы</th>
      <th class="num">Распознано, стр.</th><th class="num">Картинки без текста</th><th></th></tr></thead>${body}</table>`;
  }

  async function onDocsAction(e) {
    const b = e.target.closest("button[data-act]");
    if (!b) return;
    const act = b.dataset.act, id = Number(b.dataset.id);
    if (act === "report") await openReport(id, b);
    else if (act === "find") {
      includeSectionOf(id);
      S.docId = String(id);
      S.searched = false; S.hits = []; S.sel = -1; S.searchSeq++;
      location.hash = "#/search";
      setTimeout(() => { const q = $("#q"); if (q) q.focus(); }, 50);
    } else if (act === "open") {
      const r = await api("/api/open", { what: "doc", doc_id: id });
      if (r.error) toast(r.error, true);
    } else if (act === "registry" || act === "tables") {
      const r = await api("/api/open", { what: act });
      if (r.error) toast(r.error, true);
    }
  }

  // ======================================================================
  // ИНДЕКС
  // ======================================================================
  async function renderIndex() {
    const s = await loadState();
    if (s.error) { view.innerHTML = `<section class="page"><p class="note">${esc(s.error)}</p></section>`; return; }
    const libs = s.library.length
      ? s.library.map((p, i) => `<span class="${s.library_ok[i] ? "" : "bad"}">${esc(p)}${s.library_ok[i] ? "" : " — папка не найдена"}</span>`).join("<br>")
      : `<span class="bad">не указана</span> — <a href="#/settings">указать в настройках</a>`;
    const secs = s.sections || [];
    const secFact = secs.length > 1
      ? `<dt>Разделы</dt><dd>${secs.map((x) => `${esc(x.name)} (${x.docs})`).join(", ")}</dd>` : "";
    view.innerHTML = `<section class="page">
      <h1>Индекс</h1>
      <dl class="facts">
        <dt>${s.library.length > 1 ? "Папки библиотеки" : "Папка с нормативами"}</dt><dd>${libs}</dd>
        <dt>В индексе</dt><dd>${s.index_exists ? `${s.docs} ${plural(s.docs, "документ", "документа", "документов")}, ${s.chunks} ${plural(s.chunks, "фрагмент", "фрагмента", "фрагментов")}` : "индекс ещё не создан"}</dd>
        ${secFact}
        <dt>Последнее обновление</dt><dd>${esc(s.last_indexed || "—")}</dd>
        <dt>Распознавание сканов</dt><dd>${esc(s.ocr.note)}</dd>
      </dl>
      <div class="row-actions">
        <button type="button" class="primary" data-act="index">Обновить индекс</button>
        <button type="button" data-act="reindex">Пересоздать индекс</button>
        <button type="button" data-act="check">Проверить установку</button>
      </div>
      <p class="note">«Обновить» читает только новые и изменённые файлы. «Пересоздать» читает все документы заново — это дольше. Искать можно и во время обновления.</p>
      <div class="jobbox" id="jobbox" hidden>
        <div class="job-head"><span id="jobTitle"></span><span id="jobCount"></span></div>
        <div class="progress"><i id="jobBar"></i></div>
        <div class="job-prog" id="jobProg"></div>
        <pre class="log" id="jobLog"></pre>
      </div>
      <pre class="log" id="checkLog" hidden></pre>
      <div class="block">
        <h2>Качество поиска</h2>
        <p class="lead">Ищет каждый вопрос из вашего эталона (Excel: вопрос и правильные файл и пункт) и считает, как часто правильное место попадает в первую десятку (recall@10) и насколько высоко (MRR@10). Нужно, чтобы доработки поиска проверялись цифрами на ваших документах. Если эталона ещё нет, программа создаст шаблон.</p>
        <div class="row-actions">
          <button type="button" class="primary" data-act="eval">Проверить качество поиска</button>
          <button type="button" data-act="etalon">Открыть эталон в Excel</button>
        </div>
        <div class="out" id="evalOut"></div>
      </div>
    </section>`;
    view.querySelector(".page").addEventListener("click", onIndexAction);
    drawJob(s.job || {}, true);
  }

  function logLineHTML(t) {
    const cls = /ОШИБКА|не удалось/i.test(t) ? "e" : /^\s*!/.test(t) ? "w" : "";
    return cls ? `<span class="${cls}">${esc(t)}</span>` : esc(t);
  }

  function drawJob(job, full = false) {
    const box = $("#jobbox");
    if (!box) return;
    if (!job.running && !S.logLines.length) { box.hidden = true; return; }
    box.hidden = false;
    $("#jobTitle").textContent = job.running ? `${job.kind || "Индексация"}…`
      : (job.exit_code === 0 ? "Индекс обновлён" : job.exit_code === 2 ? "Индекс обновлён, часть файлов не открылась" : "Индексация завершена");
    $("#jobCount").textContent = job.doc_n ? `документ ${job.doc_i} из ${job.doc_n}` : "";
    $("#jobBar").style.width = job.doc_n ? `${Math.round((100 * job.doc_i) / job.doc_n)}%` : (job.running ? "3%" : "100%");
    $("#jobProg").textContent = job.progress || "";
    const log = $("#jobLog");
    if (full) log.innerHTML = S.logLines.map(logLineHTML).join("\n");
    log.scrollTop = log.scrollHeight;
  }

  function startJobPoll() {
    if (!S.jobPoll) S.jobPoll = setInterval(pollJob, 1200);
  }

  async function pollJob() {
    const d = await api(`/api/index/status?from=${S.logSeq}`);
    if (d.error) return;
    const log = $("#jobLog");
    for (const l of d.lines) {
      S.logLines.push(l.t);
      S.logSeq = l.n;
      if (log) log.insertAdjacentHTML("beforeend", (log.innerHTML ? "\n" : "") + logLineHTML(l.t));
    }
    if (S.logLines.length > 4000) S.logLines = S.logLines.slice(-4000);
    if (S.state) S.state.job = d;
    renderBar();
    drawJob(d);
    if (!d.running) {
      clearInterval(S.jobPoll);
      S.jobPoll = null;
      S.docs = null;
      await loadState();
      const msg = d.exit_code === 0 ? "Индекс обновлён"
        : d.exit_code === 2 ? "Индекс обновлён, но часть файлов не открылась — смотрите журнал"
        : "Индексация завершилась с ошибкой — смотрите журнал";
      toast(msg, d.exit_code !== 0 && d.exit_code !== 2);
      // Поиск, сделанный во время индексации или закончившийся ошибкой, устарел — повторить на «Поиске».
      if (S.searched && (S.duringJob || S.errors.length)) S.stale = true;
      // Разделы и документы могли поменяться — обновить открытую страницу.
      const page = parseHash().name;
      if (page === "index") renderIndex();
      else if (page === "search") {
        drawWhere();
        await fillDocSelect();
        // Пока ждали список документов, могли уйти на другую страницу — тогда повторим поиск при возврате.
        if (S.searched && (S.stale || sectionsChanged()) && parseHash().name === "search") repeatSearch();
      }
      else if (page === "docs") renderDocs($("#dfilter") ? $("#dfilter").value : "");
    }
  }

  async function onIndexAction(e) {
    const ob = e.target.closest("button[data-open]");
    if (ob) {
      const r = await api("/api/open", { what: "result", name: ob.dataset.open });
      if (r.error) toast(r.error, true);
      return;
    }
    const b = e.target.closest("button[data-act]");
    if (!b) return;
    const act = b.dataset.act;
    if (act === "etalon") {
      const r = await api("/api/open", { what: "etalon" });
      if (r.error) toast(r.error, true);
      return;
    }
    if (act === "eval") {
      const out = $("#evalOut");
      busy(b, true, "Проверяю…");
      out.textContent = "";
      const r = await api("/api/eval", {});
      busy(b, false);
      if (r.error) { out.innerHTML = `<p class="note err">${esc(r.error)}</p>`; return; }
      if (r.created) {
        out.innerHTML = `<p>Эталона ещё не было — создан шаблон: <b>${esc(r.etalon)}</b>. Впишите свои вопросы и правильные места (подсказки — на листе «Как заполнять»), сохраните файл и нажмите «Проверить качество поиска» снова.</p>`;
        return;
      }
      out.innerHTML = (r.warnings || []).map((w) => `<p class="note">${esc(w)}</p>`).join("") +
        `<div class="row-actions"><button type="button" class="primary" data-open="${esc(r.name)}">Открыть отчёт в Excel</button>` +
        `<a class="btn" href="${esc(withToken(r.url))}">Скачать</a></div>` +
        `<pre class="log mt">${esc(r.lines.join("\n"))}</pre>`;
      return;
    }
    if (act === "index" || act === "reindex") {
      if (act === "reindex" && !confirm("Пересоздать индекс? Все документы будут прочитаны заново — это может занять несколько минут.")) return;
      S.logLines = [];
      S.logSeq = 0;
      const r = await api("/api/index/start", { force: act === "reindex" });
      if (r.error) { toast(r.error, true); return; }
      const log = $("#jobLog");
      if (log) log.innerHTML = "";
      if (S.state) S.state.job = { running: true, kind: act === "reindex" ? "Пересоздание индекса" : "Обновление индекса" };
      renderBar();
      drawJob(S.state.job, true);
      startJobPoll();
    } else if (act === "check") {
      busy(b, true, "Проверяю…");
      const r = await api("/api/check", {});
      busy(b, false);
      const out = $("#checkLog");
      out.hidden = false;
      out.innerHTML = r.error ? `<span class="e">${esc(r.error)}</span>` : (r.output || "").split("\n").map((t) =>
        /\[НЕТ \]/.test(t) ? `<span class="e">${esc(t)}</span>` : /\[ !! \]/.test(t) ? `<span class="w">${esc(t)}</span>` : esc(t)).join("\n");
    }
  }

  // ======================================================================
  // СРАВНЕНИЕ И ССЫЛКИ
  // ======================================================================
  function renderTools() {
    const win = !!(S.state && S.state.windows);
    const pick = (id) => win ? `<button type="button" data-pick="${id}">Выбрать файл…</button>` : "";
    view.innerHTML = `<section class="page">
      <h1>Сравнение и ссылки</h1>
      <div class="block">
        <h2>Сравнить две редакции документа</h2>
        <p class="lead">Покажет изменённые, новые, исключённые и перенумерованные пункты: удалённое будет зачёркнуто, добавленное — выделено. Старую редакцию не обязательно класть в папку с нормативами.</p>
        <div class="filepick"><label for="fold">Старая редакция</label><div class="pickrow"><input id="fold" placeholder="Путь к файлу PDF, DOCX или TXT">${pick("fold")}</div></div>
        <div class="filepick"><label for="fnew">Новая редакция</label><div class="pickrow"><input id="fnew" placeholder="Путь к файлу PDF, DOCX или TXT">${pick("fnew")}</div></div>
        <button type="button" class="primary" data-act="diff">Сравнить</button>
        <div class="out" id="diffOut"></div>
      </div>
      <div class="block">
        <h2>Перечень ссылок на другие документы</h2>
        <p class="lead">Найдёт в ваших документах обозначения СП РК, СН РК, СТ РК, ГОСТ, СНиП, ПУЭ, ТР ТС, законов и приказов и составит таблицу Excel: где упомянуты, есть ли файл в библиотеке, какой статус в реестре. Документы, применимость которых в РК надо проверить, будут отмечены.</p>
        <button type="button" class="primary" data-act="refs">Составить перечень</button>
        <div class="out" id="refsOut"></div>
      </div>
    </section>`;
    view.querySelector(".page").addEventListener("click", onToolsAction);
  }

  async function onToolsAction(e) {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.pick) {
      busy(b, true, "Выбор файла…");
      const r = await api("/api/pick", { kind: "file", title: b.dataset.pick === "fold" ? "Старая редакция" : "Новая редакция" });
      busy(b, false);
      if (r.error) toast(r.error, true);
      else if (r.path) $("#" + b.dataset.pick).value = r.path;
      return;
    }
    if (b.dataset.act === "diff") {
      const out = $("#diffOut");
      busy(b, true, "Сравниваю… (со сканами — до нескольких минут)");
      out.textContent = "";
      const r = await api("/api/diff", { old: $("#fold").value, new: $("#fnew").value });
      busy(b, false);
      if (r.error) { out.innerHTML = `<p class="note err">${esc(r.error)}</p>`; return; }
      out.innerHTML = `<p>${esc(r.summary)}</p><a class="btn" target="_blank" rel="noopener" href="${esc(withToken(r.url))}">Открыть отчёт о сравнении</a>`;
      window.open(withToken(r.url), "_blank", "noopener");
    } else if (b.dataset.act === "refs") {
      const out = $("#refsOut");
      busy(b, true, "Составляю перечень…");
      out.textContent = "";
      const r = await api("/api/refs", {});
      busy(b, false);
      if (r.error) { out.innerHTML = `<p class="note">${esc(r.error)}</p>`; return; }
      out.innerHTML = `<div class="row-actions"><button type="button" class="primary" data-open="${esc(r.name)}">Открыть в Excel</button>` +
        `<a class="btn" href="${esc(withToken(r.url))}">Скачать</a></div>` +
        `<pre class="log mt">${esc(r.summary.join("\n"))}</pre>`;
    } else if (b.dataset.open) {
      const r = await api("/api/open", { what: "result", name: b.dataset.open });
      if (r.error) toast(r.error, true);
    }
  }

  // ======================================================================
  // НАСТРОЙКИ
  // ======================================================================
  // Папки библиотеки: у каждой — разделы, которые уже есть в индексе, и кнопка «Убрать».
  function libraryHTML(s) {
    const win = !!s.windows;
    const lib = s.library || [];
    const secs = s.sections || [];
    const rows = lib.map((p, i) => {
      const own = secs.filter((x) => x.root === p);
      const info = !s.library_ok[i] ? `<span class="bad">Папка не найдена — проверьте, не переименована ли она, или уберите её из списка.</span>`
        : own.length ? `Разделы в индексе: ${own.map((x) => `${esc(x.name)} (${x.docs})`).join(", ")}`
        : `В индексе её документов пока нет — <a href="#/index">обновите индекс</a>.`;
      return `<li><div class="lib-main"><span class="lib-path">${esc(p)}</span><span class="lib-secs">${info}</span></div>` +
        `<button type="button" data-act="lib-remove" data-path="${esc(p)}">Убрать</button></li>`;
    }).join("");
    const stale = [...new Set(secs.filter((x) => !lib.includes(x.root)).map((x) => x.root))];
    return `
        <ul class="libs">${rows || `<li class="lib-none">Папка с нормативами не указана — добавьте её.</li>`}</ul>
        <div class="lib-add">
          ${win ? `<button type="button" class="primary" data-act="lib-pick">Добавить папку…</button>
          <button type="button" class="link" data-act="lib-manual" aria-expanded="false" aria-controls="libManual">Вписать путь вручную</button>` : ""}
          <div class="pickrow" id="libManual"${win ? " hidden" : ""}>
            <input id="slib" aria-label="Путь к папке с нормативами" placeholder="Путь к папке, например: ${win ? "D:\\НТД" : "/home/user/НТД"}">
            <button type="button"${win ? "" : ` class="primary"`} data-act="lib-add">Добавить папку</button>
          </div>
        </div>
        <p class="note">Подпапки первого уровня станут разделами (например, <code>general</code>, <code>oil</code>): в поиске можно будет выбрать, где искать. Документы, лежащие прямо в папке, — раздел с именем самой папки. После изменения <a href="#/index">обновите индекс</a>. Сами файлы программа не переносит и не удаляет.</p>
        ${stale.length ? `<p class="note warn">В индексе остались документы из папок, которых нет в списке: ${stale.map(esc).join("; ")}. Обновите индекс — они уберутся.</p>` : ""}`;
  }

  function renderSettings() {
    const s = S.state || { library: [], windows: false };
    const win = !!s.windows;
    view.innerHTML = `<section class="page">
      <h1>Настройки</h1>
      <div class="block">
        <h2>Папки библиотеки</h2>
        <div id="libBlock">${libraryHTML(s)}</div>
      </div>
      <div class="block">
        <h2>Ярлык программы</h2>
        <p class="lead">Ярлык «Поиск по НТД» появится на рабочем столе и в меню «Пуск». Программа будет открываться двойным щелчком, без VS Code.</p>
        <button type="button" data-act="shortcut" ${win ? "" : "disabled"}>Создать ярлыки</button>
        <div class="out" id="scOut"></div>
      </div>
      <div class="block">
        <h2>Файлы программы</h2>
        <div class="row-actions">
          <button type="button" data-act="registry">Открыть реестр в Excel</button>
          <button type="button" data-act="tables">Папка с таблицами</button>
          <button type="button" data-act="folder">Папка программы</button>
        </div>
      </div>
      <div class="block">
        <h2>Работа программы</h2>
        <p class="lead">Программа работает только на этом компьютере, по сети её не видно, интернет ей не нужен. Когда окно закрыто, она завершается сама.</p>
        <button type="button" data-act="quit">Завершить работу</button>
        <p class="meta">Адрес 127.0.0.1:${esc(s.port || "")}. Python ${esc(s.python || "")}. Папка программы: ${esc(s.tool_dir || "")}.</p>
      </div>
    </section>`;
    view.querySelector(".page").addEventListener("click", onSettingsAction);
    view.querySelector(".page").addEventListener("keydown", (e) => {
      if (e.key === "Enter" && e.target.id === "slib") { e.preventDefault(); $('[data-act="lib-add"]').click(); }
    });
  }

  async function changeLibrary(body, btn, doneMsg) {
    busy(btn, true, "Сохраняю…");
    const r = await api("/api/settings", body);
    busy(btn, false);
    if (r.error) { toast(r.error, true); return false; }
    S.docs = null;
    await loadState();
    const block = $("#libBlock");
    if (block) block.innerHTML = libraryHTML(S.state);
    if (r.missing) toast(doneMsg + (r.note ? " " + r.note + "." : ""), true);   // индекс пока не обновится
    else toast(doneMsg + (r.note ? " " + r.note + "." : "") + " Обновите индекс, чтобы изменения учлись.");
    return true;
  }

  async function onSettingsAction(e) {
    const b = e.target.closest("button[data-act]");
    if (!b) return;
    const act = b.dataset.act;
    if (act === "lib-pick") {
      busy(b, true, "Выбор папки…");
      const lib = (S.state && S.state.library) || [];
      const r = await api("/api/pick", { kind: "folder", initial: lib[lib.length - 1] || "" });
      busy(b, false);
      if (r.error) toast(r.error, true);
      else if (r.path) await changeLibrary({ add: r.path }, b, "Папка добавлена.");
    } else if (act === "lib-manual") {
      const box = $("#libManual");
      box.hidden = !box.hidden;
      b.setAttribute("aria-expanded", String(!box.hidden));
      if (!box.hidden) $("#slib").focus();
    } else if (act === "lib-add") {
      const path = $("#slib").value.trim();
      if (!path) { toast("Впишите путь к папке", true); $("#slib").focus(); return; }
      await changeLibrary({ add: path }, b, "Папка добавлена.");
    } else if (act === "lib-remove") {
      const path = b.dataset.path;
      if (!confirm(`Убрать папку из списка?\n${path}\n\nСами файлы останутся на месте. Её документы уйдут из поиска после обновления индекса.`)) return;
      await changeLibrary({ remove: path }, b, "Папка убрана из списка.");
    } else if (act === "shortcut") {
      busy(b, true, "Создаю…");
      const r = await api("/api/shortcut", {});
      busy(b, false);
      $("#scOut").innerHTML = r.error ? `<p class="note">${esc(r.error)}</p>`
        : `<p>Ярлыки созданы:</p><ul>${r.created.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>`;
    } else if (["registry", "tables", "folder"].includes(act)) {
      const r = await api("/api/open", { what: act });
      if (r.error) toast(r.error, true);
    } else if (act === "quit") {
      if (!confirm("Завершить работу программы?")) return;
      const r = await api("/api/quit", {});
      if (r.error) { toast(r.error, true); return; }
      S.closed = true;
      view.innerHTML = `<div class="closed"><h2>Программа завершена</h2><p>Это окно можно закрыть. Чтобы снова начать работу, запустите ярлык «Поиск по НТД».</p></div>`;
      barStatus.textContent = "";
    }
  }

  // ---------- клавиша «/» — к строке поиска ----------
  document.addEventListener("keydown", (e) => {
    if (e.key !== "/" || e.ctrlKey || e.altKey || e.metaKey) return;
    const tag = (document.activeElement && document.activeElement.tagName) || "";
    if (/INPUT|TEXTAREA|SELECT/.test(tag)) return;
    const q = $("#q");
    if (q) { e.preventDefault(); q.focus(); q.select(); }
  });

  // ---------- старт ----------
  (async () => {
    S.sections = loadSectionChoice();
    await loadState();
    if (!location.hash) history.replaceState(null, "", "#/search");
    await route();
  })();
})();
