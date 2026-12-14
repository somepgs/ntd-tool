/* Поиск по НТД — окно программы.
   Разделы библиотеки: строка «Где искать», запоминание выбора, разделы в адресе страницы. */
import { $$, esc, plural, S } from "./core.js";

// ---------- разделы библиотеки: где искать ----------
// Раздел — папка первого уровня в папке библиотеки. Выбор общий для «Поиска» и «Документов»
// и запоминается между запусками (в памяти окна).
export const allSections = () => (S.state && S.state.sections) || [];
export const sectionByKey = (key) => allSections().find((s) => s.key === key);

export function loadSectionChoice() {
  try {
    const v = JSON.parse(localStorage.getItem("ntd.sections") || "null");
    return Array.isArray(v) && v.length ? v.map(String) : null;
  } catch (e) { return null; }
}
export function saveSectionChoice() {
  try { localStorage.setItem("ntd.sections", JSON.stringify(S.sections)); } catch (e) { /* не страшно */ }
}

export const jobRunning = () => !!(S.state && S.state.job && S.state.job.running);

// Убрать из выбора разделы, которых больше нет; если отмечены все — это «Все».
// Пока индекс обновляется, список разделов в нём неполный: ещё не прочитанные разделы остаются в выборе,
// и «все прочитанные» не превращаются во «Все».
export function setSections(keys) {
  const all = allSections().map((s) => s.key);
  if (keys === null || !all.length) { S.sections = keys; return; }
  const sel = all.filter((k) => keys.includes(k));
  if (jobRunning()) { S.sections = sel.concat(keys.filter((k) => !all.includes(k))); return; }
  S.sections = (sel.length === all.length || (keys.length && !sel.length)) ? null : sel;
}
export function normalizeSections() {
  // Пока индекс обновляется, список разделов в нём неполный — выбор не трогаем, иначе он потеряется.
  if (S.state && S.state.job && S.state.job.running) return;
  const before = JSON.stringify(S.sections);
  setSections(S.sections);
  if (JSON.stringify(S.sections) !== before) saveSectionChoice();
}

// Ключи выбранных разделов для поиска; null — искать во всей библиотеке.
export function activeSections() {
  return allSections().length < 2 || S.sections === null ? null : S.sections;
}

export function sectionsRowHTML(label) {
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

export function paintSections(root) {
  const all = S.sections === null;
  $$(".secchip", root).forEach((b) => b.setAttribute("aria-pressed", String(all || S.sections.includes(b.dataset.key))));
  $$(".secall", root).forEach((b) => b.setAttribute("aria-pressed", String(all)));
}

// Нажатие на «Все» или на раздел. Возвращает true, если выбор изменился.
export function onSectionClick(e) {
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
export function includeSectionOf(docId) {
  const d = (S.docs || []).find((x) => String(x.id) === String(docId));
  if (!d || !d.section || S.sections === null || S.sections.includes(d.section)) return;
  setSections(S.sections.concat(d.section));
  saveSectionChoice();
}

// В адресе страницы разделы записываются названиями через запятую: sec=general,oil
export function sectionsForHash() {
  const act = activeSections();
  if (!act || !act.length) return "";
  return act.map((k) => sectionByKey(k)).filter(Boolean).map((s) => encodeURIComponent(s.name)).join(",");
}
// Выбор разделов поменяли после последнего поиска (на «Документах», по ссылке «Искать в нём»…).
export const sectionsChanged = () => S.searched && JSON.stringify(activeSections()) !== S.lastSec;

// Названия разделов, в которых искал последний поиск; "" — искал во всей библиотеке.
export function searchedSectionNames() {
  let keys = null;
  try { keys = JSON.parse(S.lastSec); } catch (e) { keys = null; }
  if (!Array.isArray(keys) || !keys.length) return "";
  const names = keys.map((k) => (sectionByKey(k) || {}).name).filter(Boolean);
  return names.length > 3 ? `выбрано ${names.length}` : names.join(", ");
}

export function sectionsFromHash(raw) {
  const m = /(?:^|&)sec=([^&]*)/.exec(raw || "");
  if (!m) return null;
  const names = m[1].split(",").map((x) => { try { return decodeURIComponent(x).toLowerCase(); } catch (e) { return ""; } });
  const keys = allSections().filter((s) => names.includes(s.name.toLowerCase())).map((s) => s.key);
  return keys.length ? keys : null;
}
