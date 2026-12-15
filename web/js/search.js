/* Поиск по НТД — окно программы.
   Вкладка «Поиск»: поиск, повтор поиска, адрес страницы. */
import { $, api, S, toast, view } from "./core.js";
import { firstShown, renderHits, renderPreviewEmpty, select } from "./results.js";
import {
  bindSearch, drawWhere, fillDocSelect, hasNumber, moreOf, moreWords, paintMore, readMore, remember, searchHTML,
  setSeg
} from "./search-form.js";
import {
  activeSections, jobRunning, paintSections, saveSectionChoice, sectionByKey, sectionsChanged,
  sectionsForHash, sectionsFromHash, setSections
} from "./sections.js";

// ======================================================================
// ПОИСК
// ======================================================================
export async function renderSearch(params, raw) {
  if (!$(".search")) {
    view.innerHTML = searchHTML();
    bindSearch();
  }
  const q = params.get("q");
  const mode = params.get("mode") === "re" ? "re" : "words";
  if (q !== null) {
    S.kind = params.get("kind") || "";
    S.lang = ["ru", "kk"].includes(params.get("lang")) ? params.get("lang") : "";
    S.docId = params.get("doc") || "";
    S.clause = params.get("clause") || "";
    S.allWords = params.get("all") === "1";
    S.noSyn = params.get("syn") === "0";
    S.smart = params.get("smart") !== "0";
    S.answer = params.get("ans") === "best" ? "best" : "list";
    S.more = moreOf({ ph: params.get("ph") || "", any: params.get("any") || "", ex: params.get("ex") || "",
      pre: params.get("pre") === "1", nf: params.get("nf") || "", nt: params.get("nt") || "",
      nu: params.get("nu") || "" });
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
  paintMore();
  $("#fsyn").checked = S.noSyn;
  $("#fsmart").checked = S.smart;
  S.mode = q !== null ? mode : S.mode;
  setSeg("mode", S.mode);
  setSeg("kind", S.kind);
  setSeg("lang", S.lang);
  await fillDocSelect();
  const changed = q !== null && (q !== S.lastQ.q || mode !== S.lastQ.mode || !S.searched ||
    JSON.stringify(S.more) !== S.lastMore);
  if (changed && (q || S.clause || moreWords())) {
    await doSearch(params.get("sel") ? Number(params.get("sel")) : null);
  } else if (S.searched && (S.stale || sectionsChanged())) {
    // Разделы поменяли на другой странице или индекс обновился после поиска — старые результаты устарели.
    await repeatSearch(q !== null && params.get("sel") ? Number(params.get("sel")) : S.sel);
  } else {
    renderHits();
    if (S.hits.length) select(S.sel >= 0 ? S.sel : firstShown(), false, false);
    else renderPreviewEmpty();
  }
  if (!S.searched) $("#q").focus();
}

// selIndex — какой фрагмент выбрать (номер в S.hits; null — первый показанный).
// again — повтор уже сделанного поиска { q, mode, prev: выбранный фрагмент, record: записать в «Недавние» }:
// ищется то же, что искали, а не то, что сейчас набрано в форме.
export async function doSearch(selIndex = null, again = null) {
  if (!$("#q")) return;              // страницу «Поиск» уже закрыли
  const q = again ? again.q : $("#q").value.trim();
  const mode = again ? again.mode : S.mode;
  if (!again) {
    S.clause = $("#fclause").value.trim();
    S.docId = $("#fdoc").value;
    readMore();
  }
  if (!q && !S.clause && !moreWords()) {
    $("#q").focus();
    toast("Введите, что найти");
    return;
  }
  if (!again) S.q = q;
  if (q !== S.lastQ.q || mode !== S.lastQ.mode) S.keep = [];   // «Вернуть слова» — только для той же фразы
  S.lastQ = { q, mode };
  S.lastMore = JSON.stringify(S.more);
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
  const res = await api("/api/search", searchBody(q, mode, sections));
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
    S.suggest = {};
    S.expansions = [];
    S.phrase = null;
    S.groups = [];
    S.searchedLine = "";
    S.words = q;
  } else {
    S.errors = res.errors || [];
    S.note = res.note || "";
    S.hits = res.hits || [];
    S.ndocs = res.docs || 0;
    S.limited = !!res.limited;
    S.soft = !!res.soft;
    S.absent = res.absent || [];
    S.suggest = res.suggest || {};
    S.expansions = res.expansions || [];
    S.phrase = res.phrase || null;
    S.groups = res.groups || [];
    S.graded = !!res.graded;
    S.limit = res.limit || 0;
    S.searchedLine = res.searched || "";
    S.words = res.words !== undefined ? res.words : q;
  }
  S.sel = -1;
  if ((q || moreWords()) && !S.errors.length && (!again || again.record)) remember(q, mode, S.more);
  if (!shown) return;               // покажем, когда вернутся на «Поиск» (адрес страницы не трогаем)
  renderHits();
  if (S.hits.length) {
    select(again && again.prev ? sameHit(again.prev)
      : selIndex !== null ? Math.min(selIndex, S.hits.length - 1) : firstShown());
  }
  else renderPreviewEmpty();
  updateHash();
}

// Условия поиска для программы: то же для поиска и для выгрузки найденного (спецификация 11, 11.5).
function searchBody(q, mode, sections) {
  return {
    q, mode, kind: S.kind, lang: S.lang, clause: S.clause, doc_ids: S.docId ? [Number(S.docId)] : null,
    sections: sections || [], all_words: S.allWords, synonyms: !S.noSyn, smart: S.smart, keep: S.keep,
    answer: S.answer, phrase: S.more.ph, any: S.more.any, exclude: S.more.ex, prefix: S.more.pre,
    num_from: S.more.nf, num_to: S.more.nt, unit: S.more.nu,
  };
}

// Условия последнего сделанного поиска — для «Копировать список», «Сохранить в Excel», «Отчёт HTML».
export function lastSearchBody() {
  return searchBody(S.lastQ.q, S.lastQ.mode, JSON.parse(S.lastSec || "null"));
}

// Повторить последний поиск (индекс обновился, разделы поменяли на другой странице): то же, что искали,
// не трогая набранное в форме; выбранный фрагмент остаётся выбранным; в «Недавние запросы» не пишется.
export async function repeatSearch(selIndex = S.sel) {
  if (!$("#q")) return;
  if (!S.lastQ.q && !S.clause && !moreWords()) return clearResults();
  await doSearch(null, { q: S.lastQ.q, mode: S.lastQ.mode, prev: S.hits[selIndex] || null, record: false });
}

// Тот же фрагмент в новых результатах: по номеру, а если индекс пересоздан — по документу, странице и пункту.
function sameHit(prev) {
  let i = S.hits.findIndex((h) => h.id === prev.id);
  if (i < 0) i = S.hits.findIndex((h) => h.relpath === prev.relpath && h.page === prev.page && h.clause === prev.clause);
  return i < 0 ? firstShown() : i;
}

// Убрать результаты, которые больше не соответствуют условиям поиска.
export function clearResults() {
  S.searchSeq++;                     // ответ уже отправленного поиска тоже не нужен
  S.searched = false; S.hits = []; S.sel = -1; S.errors = []; S.note = ""; S.stale = false;
  S.soft = false; S.absent = []; S.suggest = {}; S.expansions = []; S.phrase = null; S.keep = []; S.groups = [];
  S.searchedLine = ""; S.words = "";
  S.lastQ = { q: "", mode: S.mode };
  renderHits();
  renderPreviewEmpty();
  updateHash();
}

// «Искать во всей библиотеке» — когда в выбранных разделах ничего не нашлось.
export async function searchEverywhere() {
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
  const more = moreWords();
  if (S.lastQ.q || more) p.set("q", S.lastQ.q);
  if (S.lastQ.mode === "re") p.set("mode", "re");
  if (S.kind) p.set("kind", S.kind);
  if (S.lang) p.set("lang", S.lang);
  if (S.docId) p.set("doc", S.docId);
  if (S.clause) p.set("clause", S.clause);
  if (S.allWords) p.set("all", "1");
  if (S.noSyn) p.set("syn", "0");
  if (!S.smart) p.set("smart", "0");
  if (S.answer === "best") p.set("ans", "best");
  if (S.more.ph) p.set("ph", S.more.ph);
  if (S.more.any) p.set("any", S.more.any);
  if (S.more.ex) p.set("ex", S.more.ex);
  if (S.more.pre) p.set("pre", "1");
  if (hasNumber()) {
    if (S.more.nf) p.set("nf", S.more.nf);
    if (S.more.nt) p.set("nt", S.more.nt);
    p.set("nu", S.more.nu);
  }
  if (S.sel >= 0 && S.sel !== firstShown()) p.set("sel", String(S.sel));
  let qs = p.toString();
  const sec = S.lastQ.q || S.clause || more ? sectionsForHash() : "";
  if (sec) qs += (qs ? "&" : "") + "sec=" + sec;
  history.replaceState(null, "", "#/search" + (qs ? "?" + qs : ""));
}
