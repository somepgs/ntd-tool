/* Поиск по НТД — окно программы.
   Вкладка «Поиск»: форма, поиск, повтор поиска, «Недавние», адрес страницы. */
import { $, $$, api, esc, S, toast, view } from "./core.js";
import { onPreviewAction, renderHits, renderPreviewEmpty, select } from "./results.js";
import {
  activeSections, allSections, jobRunning, onSectionClick, paintSections, saveSectionChoice, sectionByKey,
  sectionsChanged, sectionsForHash, sectionsFromHash, sectionsRowHTML, setSections
} from "./sections.js";
import { loadDocs } from "./state.js";

// ======================================================================
// ПОИСК
// ======================================================================
export const EXAMPLES = [
  { q: "противопожарное расстояние резервуар", mode: "words" },
  { q: "\"категория помещения\"", mode: "words" },
  { q: "молниезащит* заземлени*", mode: "words" },
  { q: "склад ИЛИ хранилище -жилой", mode: "words" },
  { q: "не менее\\s+\\d+(,\\d+)?\\s*м\\b", mode: "re" },
];

export function recent() {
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

export function setSeg(id, value) {
  $$(`#${id} button`).forEach((b) => b.setAttribute("aria-checked", String(b.dataset.v === value)));
}

// Список «Документ» — только документы выбранных разделов, по разделам.
export async function fillDocSelect() {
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

export function drawWhere() {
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

export async function renderSearch(params, raw) {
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
export async function doSearch(selIndex = 0, again = null) {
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
export async function repeatSearch(selIndex = S.sel) {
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

export function updateHash() {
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
