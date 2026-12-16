/* Поиск по НТД — окно программы.
   Вкладка «Поиск»: список найденного, просмотр фрагмента и действия с ним. */
import { $, $$, api, busy, copyText, esc, plural, S, toast, withToken } from "./core.js";
import { doSearch, lastSearchBody, updateHash } from "./search.js";
import { EXAMPLES, fillDocSelect, moreOf, paintMore, queryLabel, recent, setSeg } from "./search-form.js";
import { allSections, paintSections, saveSectionChoice, searchedSectionNames, setSections } from "./sections.js";

// Метка языка фрагмента (спецификация 02, 02.7): в списке — только у казахских, в карточке — у всех
const LANG_TAG = `<span class="tag lang" title="Фрагмент на казахском языке (определено автоматически, по казахским буквам)">каз</span>`;
const LANG_NAME = { kk: "каз", ru: "рус" };

function statusShort(s) { return s.level === "unknown" ? "статус не проверен" : s.text; }

// Черта перед ярусом (спецификация 11: 11.2 — слово в заголовке над пунктом, 11.3 — по связанному слову
// из словаря поиска, 11.4 — не все слова)
const TIER_LINES = {
  2: "Ниже — пункты, где часть слов запроса — в заголовке над пунктом",
  3: "Ниже — пункты, найденные по связанному слову из словаря — проверить применимость",
  4: "Ниже — пункты, где есть не все слова запроса",
};
const TIER_NAMES = ["со всеми словами", "часть слов в заголовке", "по связанному слову", "с частью слов"];
// Уровни мест «Все места по документам» (спецификация 11, 11.5) — как GRADE_NAMES в ntd_search.py
const LEVELS = ["упоминается", "в заголовке", "по связанному слову", "не все слова или не рядом", "по смыслу"];

// «Также искал по словарю поиска: «ГСМ» — то же: горюче-смазочные материалы. …»
function expansionsText(items) {
  const by = new Map();
  for (const x of items) {
    if (!by.has(x.word)) by.set(x.word, new Map());
    const k = by.get(x.word);
    if (!k.has(x.kind)) k.set(x.kind, []);
    k.get(x.kind).push(x.text);
  }
  const parts = [...by].map(([w, k]) => `«${w}» — ` + [...k].map(([kind, v]) => `${kind}: ${v.join(", ")}`).join("; "));
  return parts.length ? "Также искал по словарю поиска: " + parts.join(". ") + "." : "";
}

// «Понял так: ищу «склад нефтепродуктов»; …» — как программа поняла фразу (спецификация 11, 11.1);
// тот же текст, что understood_text в ntd_query.py (терминал, HTML-отчёт); пусто, если разбор ничего не поменял
function understoodText(p) {
  if (!p || p.old) return "";
  if (!p.parsed) return p.why ? `Фразу не разбирал: ${p.why}.` : "";
  const changed = (p.removed && p.removed.length) || p.doc || p.section || p.clause || (p.notes && p.notes.length) ||
    p.required !== p.subject;
  if (!changed) return "";                 // обычный запрос из слов — разбор ничего не поменял
  const parts = [];
  if (p.required) parts.push(`ищу «${p.required}»`);
  if (p.weak && p.weak.length && p.required !== p.subject) parts.push("желательно: " + p.weak.join(", "));
  if (p.doc) parts.push(`только в документе «${p.doc}»`);
  if (p.section_name) parts.push(`в разделе «${p.section_name}»`);
  if (p.clause) parts.push(`пункт ${p.clause}`);
  let out = parts.length ? "Понял так: " + parts.join("; ") + "." : "Понял так.";
  if (p.removed && p.removed.length) out += " Не искал служебные слова: " + p.removed.map((x) => x.word).join(", ") + ".";
  if (p.notes && p.notes.length) {
    const n = p.notes.join("; ");
    out += " " + n.charAt(0).toUpperCase() + n.slice(1) + ".";
  }
  return out;
}

function planHTML() {
  const p = S.phrase, t = understoodText(p);
  if (!t) return "";
  const keep = p.parsed && p.removed && p.removed.length
    ? ` <button type="button" class="link" data-act="keep-words" title="Искать и эти слова">Вернуть слова</button>` : "";
  const edit = p.parsed
    ? ` <button type="button" class="link" data-act="edit-plan" title="Перенести разбор в строку поиска и поля, дальше — без разбора фразы">Изменить</button>` : "";
  return `<span class="rplan">${esc(t)}${keep}${edit}</span>`;
}

// «Искал: все слова: склад; без слов: жилой.» — запрос со знаками или «Ещё условиями» словами (спецификация 02, 02.0)
function searchedHTML() {
  return S.searchedLine ? `<span class="rplan rsearched">${esc(S.searchedLine)}</span>` : "";
}

// «Возможно, вы имели в виду: противопожарные» — подсказки к словам запроса, которых нет ни в одном документе
// (спецификация 02, 02.6). Слово в запросе меняется только нажатием.
function suggestHTML() {
  const items = Object.entries(S.suggest || {});
  if (!items.length) return "";
  const parts = items.map(([w, list]) => list.map((s) =>
    `<button type="button" class="link" data-act="suggest" data-w="${esc(w)}" data-s="${esc(s)}" ` +
    `title="Заменить в запросе «${esc(w)}» на «${esc(s)}» и искать">${esc(s)}</button>`).join(", ") +
    (items.length > 1 ? ` (вместо «${esc(w)}»)` : ""));
  return `<span class="rsuggest">Возможно, вы имели в виду: ${parts.join("; ")}</span>`;
}

// Подсказка нажата: слово заменяется в строке поиска и в полях «Точная фраза», «Любое из слов» того поиска,
// к которому подсказка, — и поиск повторяется.
function useSuggestion(word, sug) {
  const w = word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`(?<![\\p{L}\\p{N}_])${w}(?![\\p{L}\\p{N}_])`, "giu");    // слово целиком
  $("#q").value = S.lastQ.q.replace(re, sug);
  S.more = { ...S.more, ph: S.more.ph.replace(re, sug), any: S.more.any.replace(re, sug) };
  paintMore();
  doSearch();
}

// Таблица со страницы-скана (спецификация 03, 03.3): «ocr» — распознана программой, «layer» — из текстового слоя скана
function scanTable(h) {
  if (h.kind !== "table" || !h.source) return "";
  if (h.source.includes("распознана с картинки")) return "ocr";
  return h.source.includes("из текстового слоя скана") ? "layer" : "";
}

// Кнопки над результатами: «Понял так» (вернуть убранные слова; перенести разбор в поля и искать без разбора),
// подсказки при опечатках, вид ответа, уровни мест, выгрузка.
export function onSummaryAction(e) {
  const b = e.target.closest("button[data-act]");
  if (!b) return;
  if (b.dataset.act === "suggest") {         // подсказка при опечатке (02.6)
    useSuggestion(b.dataset.w, b.dataset.s);
    return;
  }
  if (b.dataset.act === "answer") {          // «Все места по документам» / «Лучшие совпадения»
    if (S.answer === b.dataset.v) return;
    S.answer = b.dataset.v === "best" ? "best" : "list";
    doSearch(null, { q: S.lastQ.q, mode: S.lastQ.mode, prev: S.hits[S.sel] || null, record: false });
    return;
  }
  if (b.dataset.act === "levels") {          // все уровни / только упоминания
    S.levels = b.dataset.v === "top" ? "top" : "all";
    const keep = S.sel;
    renderHits();
    const shown = $(`#hits .hit[data-i="${keep}"]`);
    if (S.hits.length) select(shown ? keep : firstShown(), false);
    return;
  }
  if (b.dataset.act.startsWith("places-")) {   // выгрузка всех мест (спецификация 11, 11.5)
    exportPlaces(b);
    return;
  }
  if (!S.phrase) return;
  const p = S.phrase;
  if (b.dataset.act === "keep-words") {
    S.keep = (p.removed || []).map((x) => x.word);
    doSearch();
  } else if (b.dataset.act === "edit-plan") {
    const one = (p.doc_ids || []).length === 1;
    $("#q").value = p.subject + (p.doc && !one ? ` док:"${p.doc}"` : "");
    if (p.clause) $("#fclause").value = p.clause;
    if (one) { S.docId = String(p.doc_ids[0]); }
    if (p.section) {
      setSections([p.section]);
      saveSectionChoice();
      paintSections($("#where"));
    }
    S.smart = false;
    $("#fsmart").checked = false;
    fillDocSelect().then(() => { if (one) $("#fdoc").value = S.docId; doSearch(); });
  }
}

export function renderHits() {
  const ul = $("#hits"), rsum = $("#rsum");
  if (!ul) return;
  if (!S.searched) {
    rsum.hidden = true;
    ul.innerHTML = "";
    return;
  }
  rsum.hidden = false;
  rsum.classList.toggle("flow", S.answer === "list");     // длинный список по документам — шапка уходит вверх
  if (S.errors.length) {
    rsum.innerHTML = planHTML() + `<span class="err">${esc(S.errors.join(" "))}</span>`;
    ul.innerHTML = "";
    return;
  }
  const n = S.hits.length;
  const scoped = searchedSectionNames();
  const absent = S.absent.length
    ? (S.absent.length === 1 ? "Этого слова нет ни в одном документе: " : "Этих слов нет ни в одном документе: ") +
      S.absent.join(", ") + "."
    : "";
  if (!n) {
    rsum.innerHTML = planHTML() + searchedHTML() +
      esc((scoped ? `Ничего не найдено в выбранных разделах (${scoped}).` : "Ничего не найдено.") +
      (S.note ? " " + S.note : "") + (absent ? " " + absent : "")) + suggestHTML();
    ul.innerHTML = `<li class="nohits">Попробуйте меньше слов, «Слова по началу» в «Ещё условиях» или сбросьте фильтры.` +
      (scoped ? `<span class="nohits-all">Искали только в выбранных разделах. <button type="button" data-act="search-all">Искать во всей библиотеке</button></span>` : "") +
      `</li>`;
    return;
  }
  if (S.answer === "list") {
    renderGroups(ul, rsum, scoped, absent);
    return;
  }
  const tiers = [1, 2, 3, 4].map((t) => S.hits.filter((h) => h.tier === t).length);
  const counts = TIER_NAMES.map((name, i) => (i === 0 || tiers[i] ? `${name} — ${tiers[i]}` : ""))
    .filter(Boolean).join(", ");
  const found = `Найдено ${n} ${plural(n, "фрагмент", "фрагмента", "фрагментов")} в ${S.ndocs} ` +
    `${plural(S.ndocs, "документе", "документах", "документах")}` +
    (S.soft ? `: ${counts}` : "") +
    (scoped ? ` — в разделах: ${scoped}` : "") +
    (S.limited ? ". Показаны лучшие — уточните запрос, чтобы увидеть остальные." : "");
  const more = [S.note, absent].filter(Boolean).join(" ");
  const exp = expansionsText(S.expansions || []);
  rsum.innerHTML = planHTML() + searchedHTML() + esc(found + (more ? (/[.!?]$/.test(found) ? " " : ". ") + more : "")) +
    suggestHTML() + (exp ? `<span class="rexp">${esc(exp)}</span>` : "") + viewHTML();
  const manySections = allSections().length > 1;
  ul.innerHTML = S.hits.map((h, i) => {
    const tags = [];
    if (manySections && h.section && h.section.name) {
      tags.push(`<span class="tag sec" title="Раздел библиотеки">раздел ${esc(h.section.name)}</span>`);
    }
    if (h.kind === "ocr" || scanTable(h) === "ocr") tags.push(`<span class="tag ocr">распознано со скана</span>`);
    if (h.kind === "layer" || scanTable(h) === "layer") tags.push(`<span class="tag ocr" title="Текстовый слой скана: распознан не программой, качество неизвестно">слой скана</span>`);
    if (h.kind === "table") tags.push(`<span class="tag table">таблица</span>`);
    if (h.lang === "kk") tags.push(LANG_TAG);
    tags.push(`<span class="tag st-${h.status.level}">${esc(statusShort(h.status))}</span>`);
    const line = h.tier > 1 && (i === 0 || S.hits[i - 1].tier !== h.tier)
      ? `<li class="tier-line" role="presentation">${TIER_LINES[h.tier]}</li>` : "";
    const head = (h.in_head || []).map((x) => `«${esc(x.word)}» — в заголовке: ${esc(x.head)}`).join("; ");
    const rel = (h.related || []).map((x) => `«${esc(x.word)}» найдено как «${esc(x.text)}» (${esc(x.kind)}: ` +
      `${esc(x.of || x.word)}) — проверить применимость`).join("; ");
    const miss = (head ? `<span class="hit-miss">${head}</span>` : "") +
      (rel ? `<span class="hit-miss">${rel}</span>` : "") + (h.missing && h.missing.length
      ? `<span class="hit-miss">Нет в пункте: ${esc(h.missing.join(", "))}</span>` : "");
    return line + `<li><button type="button" class="hit" data-i="${i}" aria-selected="${i === S.sel}">` +
      `<span class="hit-top"><span class="hit-doc" title="${esc(h.relpath)}">${esc(h.label)}</span>` +
      `<span class="hit-loc">${esc(h.loc)}</span></span>` + miss +
      `<span class="hit-snip">${h.snippet}</span>` +
      `<span class="hit-tags">${tags.join("")}</span></button></li>`;
  }).join("");
}

// «Копировать список», «Сохранить в Excel», «Отчёт HTML»: программа ищет то же и выгружает все места.
async function exportPlaces(b) {
  const format = { "places-copy": "text", "places-xlsx": "xlsx", "places-html": "html" }[b.dataset.act];
  busy(b, true, format === "html" ? "Готовлю отчёт…" : format === "xlsx" ? "Сохраняю…" : "Копирую…");
  const r = await api("/api/places", { ...lastSearchBody(), format });
  busy(b, false);
  if (r.error) { toast(r.error, true); return; }
  if (format === "text") {
    toast((await copyText(r.text)) ? "Список мест скопирован" : "Не удалось скопировать — сохраните в Excel", false);
  } else if (format === "xlsx") {
    const o = await api("/api/open", { what: "result", name: r.name });
    toast(o.error ? `Сохранено в папку результатов: ${r.name}. ${o.error}` : `Сохранено: ${r.name} — открываю в Excel`, !!o.error);
  } else {
    window.open(withToken(r.url), "_blank", "noopener");
  }
}

// Переключатель «Все места по документам / Лучшие совпадения» и фильтр уровней (спецификация 11, 11.5)
function viewHTML() {
  const seg = (act, v, cur, text, title) =>
    `<button type="button" role="radio" data-act="${act}" data-v="${v}" aria-checked="${v === cur}" title="${title}">${text}</button>`;
  const levels = S.answer === "list" && S.graded
    ? `<span class="seg small" role="radiogroup" aria-label="Какие места показать">` +
      seg("levels", "all", S.levels, "Все уровни", "Все найденные места") +
      seg("levels", "top", S.levels, "Только упоминания", "Уровни 1–2: предмет в тексте пункта или в заголовке над ним") +
      `</span>` : "";
  const out = S.answer === "list" && S.hits.length
    ? `<span class="rout"><button type="button" class="small" data-act="places-copy" title="Документ, место, уровень, цитата — текстом">Копировать список</button>` +
      `<button type="button" class="small" data-act="places-xlsx" title="Все места — в файл Excel в папке результатов">Сохранить в Excel</button>` +
      `<button type="button" class="small" data-act="places-html" title="Все места по документам с картинками страниц">Отчёт HTML</button></span>` : "";
  return `<span class="rview"><span class="seg small" role="radiogroup" aria-label="Как показать найденное">` +
    seg("answer", "list", S.answer, "Все места по документам", "Все места, которые могут касаться вопроса, по документам") +
    seg("answer", "best", S.answer, "Лучшие совпадения", "Список по убыванию оценки — когда нужен один пункт") +
    `</span>${levels}</span>${out}`;
}

function levelCounts(counts) {
  return LEVELS.map((name, k) => (counts[k] ? `${name} — ${counts[k]}` : "")).filter(Boolean).join(" · ");
}

// «Все места по документам»: группы документов, внутри — места по уровням (спецификация 11, 11.5)
function renderGroups(ul, rsum, scoped, absent) {
  const n = S.hits.length;
  const total = [0, 0, 0, 0, 0];
  S.hits.forEach((h) => { total[(h.grade || 1) - 1] += 1; });
  const found = `Найдено ${n} ${plural(n, "место", "места", "мест")} в ${S.ndocs} ` +
    `${plural(S.ndocs, "документе", "документах", "документах")}` +
    (scoped ? ` — в разделах: ${scoped}` : "") +
    (S.limited ? `. Показаны первые ${S.limit || n} — уточните запрос, чтобы увидеть остальные` : "") + ".";
  const more = [S.note, absent].filter(Boolean).join(" ");
  const exp = expansionsText(S.expansions || []);
  rsum.innerHTML = planHTML() + searchedHTML() + esc(found + (more ? " " + more : "")) + suggestHTML() +
    (S.graded ? `<span class="rlevels">Уровни: ${esc(levelCounts(total))}</span>` : "") +
    (exp ? `<span class="rexp">${esc(exp)}</span>` : "") + viewHTML();
  const top = S.graded && S.levels === "top";
  const manySections = allSections().length > 1;
  const html = S.groups.map((g) => {
    const idx = g.hits.filter((i) => !top || S.hits[i].grade <= 2);
    if (!idx.length) return "";
    const open = !S.graded || g.counts[0] + g.counts[1] > 0;
    const st = { level: g.level, text: g.level === "unknown" ? "статус не проверен" : g.status };
    const counts = S.graded ? levelCounts(g.counts) : `${g.hits.length} ${plural(g.hits.length, "место", "места", "мест")}`;
    const sec = S.hits[g.hits[0]].section;
    const head = `<summary class="dg-head"><span class="dg-doc" title="${esc(g.relpath)}">${esc(g.label)}</span>` +
      `<span class="tag st-${g.level}">${esc(st.text)}</span>` +
      (manySections && sec && sec.name ? `<span class="tag sec" title="Раздел библиотеки">раздел ${esc(sec.name)}</span>` : "") +
      (g.sub ? `<span class="dg-sub">${esc(g.sub)}</span>` : "") +
      `<span class="dg-counts">${esc(counts)}</span>` +
      (g.whole_doc ? `<span class="dg-whole">Весь документ о теме вопроса — тема в названии документа (авто, проверить)</span>` : "") +
      `</summary>`;
    return `<li class="dgroup"><details${open ? " open" : ""}>${head}<ul class="dhits">` +
      idx.map((i) => placeHTML(i)).join("") + `</ul></details></li>`;
  }).join("");
  ul.innerHTML = html || `<li class="nohits">Упоминаний нет — нажмите «Все уровни», чтобы увидеть остальные места.</li>`;
}

function placeHTML(i) {
  const h = S.hits[i];
  const tags = [];
  if (h.kind === "ocr" || scanTable(h) === "ocr") tags.push(`<span class="tag ocr">распознано со скана</span>`);
  if (h.kind === "layer" || scanTable(h) === "layer") tags.push(`<span class="tag ocr" title="Текстовый слой скана: распознан не программой, качество неизвестно">слой скана</span>`);
  if (h.kind === "table") tags.push(`<span class="tag table">таблица</span>`);
  if (h.lang === "kk") tags.push(LANG_TAG);
  const lvl = S.graded ? `<span class="lvl lvl-${h.grade}">${esc(h.grade_name)}</span>` : "";
  const note = S.graded && h.grade_note ? `<span class="hit-miss">${esc(h.grade_note)}</span>` : "";
  const open = h.pdf && h.page
    ? `<a class="hit-open" target="_blank" rel="noopener" href="${esc(withToken(`/file/${h.doc_id}#page=${h.page}`))}" ` +
      `title="${h.copy ? "Открыть PDF-копию DjVu на этой странице" : "Открыть PDF на этой странице"}">Открыть на стр. ${h.page}</a>` : "";
  return `<li class="place"><button type="button" class="hit" data-i="${i}" aria-selected="${i === S.sel}">` +
    `<span class="hit-top"><span class="hit-loc">${esc(h.loc)} <span class="auto">(авто, проверить)</span></span>${lvl}</span>` +
    note + `<span class="hit-snip">«${h.quote}»</span>` +
    (tags.length || open ? `<span class="hit-tags">${tags.join("")}</span>` : "") + `</button>${open}</li>`;
}

// Номер первого показанного фрагмента (в «Все места по документам» — не обязательно S.hits[0]).
export function firstShown() {
  const b = shownHits()[0];
  return b ? Number(b.dataset.i) : 0;
}

// Кнопки найденного в порядке на экране, без мест свёрнутых документов.
export function shownHits() {
  return $$("#hits .hit").filter((b) => { const d = b.closest("details"); return !d || d.open; });
}

export function select(i, focus = false, setHash = true) {
  if (i < 0 || i >= S.hits.length) return;
  S.sel = i;
  $$("#hits .hit").forEach((b) => b.setAttribute("aria-selected", String(Number(b.dataset.i) === i)));
  const btn = $(`#hits .hit[data-i="${i}"]`);
  if (btn) {
    const d = btn.closest("details");
    if (d && !d.open) d.open = true;
    if (focus) btn.focus();
    btn.scrollIntoView({ block: "nearest" });
  }
  renderPreview(S.hits[i]);
  if (setHash) updateHash();
}

export function renderPreviewEmpty() {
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
  const all = [...EXAMPLES, ...recent()];
  const chip = (x) => `<button type="button" class="chip" data-k="${all.indexOf(x)}"` +
    (x.mode === "re" ? ` title="Режим «Шаблон»"` : "") + `>${esc(queryLabel(x))}</button>`;
  const rec = all.slice(EXAMPLES.length);
  p.innerHTML = `<div class="empty">
    <h2>Найдите пункт нормы</h2>
    <p>Ищутся все формы слова: «склад» найдёт и «склада», и «складов». Выберите результат слева — здесь появится участок страницы оригинала с выделенными словами. По нему сверяйте цитату.</p>
    <div class="chips-h">Например</div><div class="chips">${EXAMPLES.map(chip).join("")}</div>
    ${rec.length ? `<div class="chips-h">Недавние запросы</div><div class="chips">${rec.map(chip).join("")}</div>` : ""}
  </div>`;
  $$(".chip", p).forEach((b) => b.addEventListener("click", () => {
    const x = all[Number(b.dataset.k)];
    $("#q").value = x.q;
    S.mode = x.mode === "re" ? "re" : "words";
    setSeg("mode", S.mode);
    S.more = moreOf(x.m);              // условия «Ещё условия» примера или недавнего запроса
    paintMore();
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
    // искомые слова — без служебных слов фразы, с «Ещё условиями»; в режиме «Шаблон» — шаблон и слова условий
    const re = S.lastQ.mode === "re";
    const src = withToken(`/api/snapshot?chunk=${h.id}&i=${k}&q=${encodeURIComponent(re ? S.lastQ.q : S.words)}` +
      `&mode=${S.lastQ.mode}` + (re && S.words ? `&w=${encodeURIComponent(S.words)}` : ""));
    const from = h.copy ? `Копия для чтения из DjVu, стр. ${pg}` : `Оригинал, стр. ${pg}`;
    const cap = h.kind === "ocr" || scanTable(h) === "ocr"
      ? `${from}. Здесь текст на картинке: он распознан программой — сверьте цитату с изображением.`
      : h.kind === "layer" || scanTable(h) === "layer"
        ? `${from}. Это скан: текст под картинкой распознала программа сканирования, качество неизвестно — сверьте цитату с изображением.`
        : `${from}. Найденные слова выделены маркером.`;
    return `<figure class="sheet"><img alt="Участок страницы ${pg} оригинала" src="${esc(src)}">` +
      `<figcaption>${cap}</figcaption></figure>`;
  }).join("");
  const openHref = withToken(`/file/${h.doc_id}` + (h.page ? `#page=${h.page}` : ""));
  // DjVu (спецификация 12): в окне — PDF-копия на нужной странице, оригинал — в программе просмотра DjVu
  const openBtn = h.pdf
    ? `<a class="btn primary" target="_blank" rel="noopener" href="${esc(openHref)}">${h.copy ? "Открыть копию" : "Открыть PDF"} на стр. ${h.page || 1}</a>` +
      (h.copy ? `<button type="button" data-act="open-doc">Открыть оригинал</button>` : "")
    : `<button type="button" class="primary" data-act="open-doc">Открыть файл</button>`;
  const secLine = allSections().length > 1 && h.section && h.section.name
    ? `<span class="s">раздел ${esc(h.section.name)}</span>` : "";
  const heads = h.heads && h.heads.length
    ? `<span class="s">Над пунктом: ${h.heads.map(esc).join(" › ")}</span>` : "";
  const noImg = h.pdf ? "" :
    `<p class="note">Для файлов ${esc(h.ext.slice(1).toUpperCase())} картинки страницы нет — сверяйте цитату с самим файлом.</p>`;
  p.innerHTML = `
    <div class="stamp">
      <div class="c c-doc"><span class="k">Документ</span><span class="v">${esc(h.label)}</span>${h.sub ? `<span class="s">${esc(h.sub)}</span>` : ""}</div>
      <div class="c c-cl"><span class="k">Пункт</span><span class="v">${esc(h.clause || "—")}</span></div>
      <div class="c c-pg"><span class="k">Стр.</span><span class="v">${esc(pages)}</span></div>
      <div class="c c-place"><span class="k">Место — определено автоматически, проверить</span><span class="v v-mid">${esc(h.place || "—")}</span>${heads}</div>
      <div class="c c-file"><span class="k">Файл</span><span class="v v-small">${esc(h.relpath)}</span>${secLine}</div>
      <div class="c c-st st-${st.level}"><span class="k">Статус в РК</span><span class="v">${esc(st.text)}</span>${stSub ? `<span class="s">${esc(stSub)}</span>` : ""}</div>
      <div class="c c-src"><span class="k">Источник текста</span><span class="v v-small">${esc(h.source)}</span><span class="s">язык: ${LANG_NAME[h.lang] || "рус"} (авто, по буквам)</span></div>
    </div>
    <div class="pactions">
      ${openBtn}
      <button type="button" data-act="copy">Копировать цитату</button>
      <button type="button" data-act="report">Отчёт по документу</button>
      <button type="button" class="link" data-act="in-doc">Искать только в этом документе</button>
    </div>
    ${imgs}${noImg}
    <h3 class="quote-h">${h.cut ? "Фрагмент целиком" : "Текст фрагмента"} — дословно, как в файле</h3>
    <div class="quote">${h.full}</div>${refsHTML(h)}`;
  $$(".sheet img", p).forEach((img) => img.addEventListener("error", () => {
    const f = img.closest(".sheet");
    if (f) f.outerHTML = `<p class="note">Картинку страницы показать не удалось — откройте PDF.</p>`;
  }));
}

// «Ссылки в пункте» (спецификация 02, 02.5): обозначения документов во фрагменте — есть ли они в библиотеке
function refsHTML(h) {
  if (!h.refs || !h.refs.length) return "";
  const open = (d) => d.ext === ".pdf"
    ? `<a target="_blank" rel="noopener" href="${esc(withToken(`/file/${d.doc_id}`))}" title="${esc(d.relpath)}">открыть</a>`
    : `<button type="button" class="link" data-act="open-ref" data-id="${d.doc_id}" title="${esc(d.relpath)}">открыть</button>`;
  const docs = (r) => r.docs.map((d) => (r.docs.length > 1 ? `${esc(d.label)} — ` : "") + open(d)).join("; ");
  const items = h.refs.map((r) => {
    let lib = "";
    if (r.lib === "есть") lib = `<span class="ref-in">есть в библиотеке</span> (${docs(r)})`;
    else if (r.lib === "другая редакция?") lib = `<span class="ref-other">в библиотеке другая редакция?</span> (${docs(r)}) — проверить`;
    else if (r.lib) lib = `<span class="ref-out">нет в библиотеке</span>`;
    const auto = r.auto ? ` <span class="auto">(сопоставлено по обозначению из текста — авто, проверить)</span>` : "";
    const flag = r.flag ? ` <span class="tag st-warn">${esc(r.flag)}</span>` : "";
    return `<li><b>${esc(r.desig)}</b>${lib ? " — " + lib : ""}${auto}${flag}</li>`;
  }).join("");
  return `<h3 class="quote-h">Ссылки в пункте — найдены автоматически, сверить с текстом</h3><ul class="refs">${items}</ul>`;
}

export async function onPreviewAction(e) {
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
  } else if (act === "open-doc" || act === "open-ref") {
    const r = await api("/api/open", { what: "doc", doc_id: act === "open-ref" ? Number(b.dataset.id) : h.doc_id });
    if (r.error) toast(r.error, true);
  }
}

export async function openReport(docId, btn) {
  busy(btn, true, "Готовлю отчёт…");
  const r = await api("/api/report", { doc_id: docId });
  busy(btn, false);
  if (r.error) toast(r.error, true);
  else window.open(withToken(r.url), "_blank", "noopener");
}
