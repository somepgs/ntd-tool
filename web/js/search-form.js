/* Поиск по НТД — окно программы.
   Вкладка «Поиск»: форма поиска, примеры, «Недавние», список «Документ», строка «Где искать». */
import { $, $$, esc, S } from "./core.js";
import { onPreviewAction, onSummaryAction, select, shownHits } from "./results.js";
import { clearResults, doSearch, searchEverywhere, updateHash } from "./search.js";
import { activeSections, allSections, onSectionClick, paintSections, sectionsRowHTML } from "./sections.js";
import { loadDocs } from "./state.js";

// Примеры: m — условия «Ещё условия» (спецификация 02, 02.0) — то же, что знаками, но без знаков
export const EXAMPLES = [
  { q: "противопожарное расстояние резервуар", mode: "words" },
  { q: "найди все пункты, где упоминается склад нефтепродуктов", mode: "words" },
  { q: "", mode: "words", m: { ph: "категория помещения" } },
  { q: "молниезащит заземлени", mode: "words", m: { pre: true } },
  { q: "", mode: "words", m: { any: "склад хранилище", ex: "жилой" } },
  { q: "расстояние резервуар", mode: "words", m: { nf: "20", nt: "50", nu: "м" } },
  { q: "не менее\\s+\\d+(,\\d+)?\\s*м\\b", mode: "re" },
];

// Единицы поля «Число» (спецификация 02, 02.8) — тот же список, что ntd_measures.UNIT_CHOICES (проверяет тест)
export const UNITS = ["м", "мм", "см", "км", "м²", "га", "м³", "л", "кг", "т", "МПа", "кПа", "Па", "кгс/см²", "°С", "%",
  "кВ", "В", "кВт", "МВт", "кВ·А", "МВ·А", "А", "кА", "мА", "Ом", "МОм", "Гц", "кН", "ч", "мин", "с", "сут", "л/с",
  "м³/ч", "м/с", "км/ч"];

// nf, nt, nu — «Число: от … до … [единица]» (02.8)
const NO_MORE = { ph: "", any: "", ex: "", pre: false, nf: "", nt: "", nu: "м" };
export function moreOf(x) {
  const m = { ...NO_MORE, ...(x || {}) };
  if (!UNITS.includes(m.nu)) m.nu = NO_MORE.nu;
  return m;
}
// Задано ли «Число» (хотя бы одна граница)
export function hasNumber(m = S.more) {
  return !!((m.nf || "").trim() || (m.nt || "").trim());
}

// Подпись примера или недавнего запроса: строка поиска и условия «Ещё условия» словами
export function queryLabel(x) {
  const m = moreOf(x.m);
  const words = (t) => (t.match(/[\p{L}\p{N}]+(?:-[\p{L}\p{N}]+)*/gu) || []);
  const parts = [];
  const start = (w) => (/[\p{L}\p{N}]$/u.test(w) ? w + "…" : w);     // «Слова по началу»: «молниезащит…»
  if (x.q) parts.push(m.pre && x.mode !== "re" ? x.q.split(/\s+/).map(start).join(" ") : x.q);
  if (m.ph) parts.push(`«${words(m.ph).join(" ")}»`);
  if (m.any) parts.push(words(m.any).map((w) => w + (m.pre ? "…" : "")).join(" или "));
  if (m.ex) parts.push("без: " + words(m.ex).join(", "));
  if (hasNumber(m)) parts.push("число " + (m.nf && m.nt ? `${m.nf}–${m.nt}` : m.nf ? `от ${m.nf}` : `до ${m.nt}`) + " " + m.nu);
  return parts.join(" · ") || x.q;
}

export function recent() {
  try { return JSON.parse(localStorage.getItem("ntd.recent") || "[]"); } catch (e) { return []; }
}
export function remember(q, mode, m) {
  try {
    const key = (x) => JSON.stringify([x.q, x.mode, moreOf(x.m)]);
    const item = { q, mode, m: moreOf(m) };
    const list = recent().filter((x) => key(x) !== key(item));
    list.unshift(item);
    localStorage.setItem("ntd.recent", JSON.stringify(list.slice(0, 12)));
  } catch (e) { /* память браузера недоступна — не страшно */ }
}

// ---------- «Ещё условия» (спецификация 02, 02.0) ----------
// Сколько условий задано (на кнопке «Ещё условия»): поля, «Число», «Слова по началу», «Все слова обязательно»
export function moreCount(m = S.more) {
  return [m.ph, m.any, m.ex].filter((v) => v && v.trim()).length + (hasNumber(m) ? 1 : 0) + (m.pre ? 1 : 0) +
    (S.allWords ? 1 : 0);
}
// Есть ли в «Ещё условиях» что искать (слова или «Число»): тогда искать можно и с пустой строкой поиска
// (одни «Без слов» — программа объяснит, что нужно добавить искомые слова)
export function moreWords(m = S.more) {
  return [m.ph, m.any, m.ex].some((v) => v && v.trim()) || hasNumber(m);
}

// Поля → S.more (при поиске)
export function readMore() {
  const m = formMore();
  S.more = { ph: m.ph.trim(), any: m.any.trim(), ex: m.ex.trim(), pre: m.pre, nf: m.nf.trim(), nt: m.nt.trim(),
    nu: m.nu };
}

// S.more → поля и кнопка; блок открыт, если в нём что-то задано (open — открыть в любом случае)
export function paintMore(open = false) {
  if (!$("#more")) return;
  $("#fphrase").value = S.more.ph; $("#fany").value = S.more.any; $("#fexcl").value = S.more.ex;
  $("#fpre").checked = S.more.pre; $("#fall").checked = S.allWords;
  $("#fnfrom").value = S.more.nf; $("#fnto").value = S.more.nt; $("#fnunit").value = S.more.nu;
  countMore();
  if (open || moreCount() || moreWords(formMore())) showMore(true);
}

function formMore() {
  return { ph: $("#fphrase").value, any: $("#fany").value, ex: $("#fexcl").value, pre: $("#fpre").checked,
    nf: $("#fnfrom").value, nt: $("#fnto").value, nu: $("#fnunit").value };
}

// Число на кнопке — по тому, что сейчас в полях
function countMore() {
  const n = moreCount(formMore());
  const b = $("#moreBtn");
  b.textContent = n ? `Ещё условия · ${n}` : "Ещё условия";
  b.classList.toggle("on", n > 0);
}

function showMore(on) {
  $("#more").hidden = !on;
  $("#moreBtn").setAttribute("aria-expanded", String(on));
}

export function searchHTML() {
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
    <button type="button" id="moreBtn" aria-expanded="false" aria-controls="more" title="Точная фраза, любое из слов, без слов, число с единицей, слова по началу — без знаков">Ещё условия</button>
    <button type="button" id="helpBtn" aria-expanded="false" aria-controls="help">Как искать</button>
  </form>
  <div class="more" id="more" hidden>
    <label>Точная фраза <input id="fphrase" spellcheck="false" placeholder="например: категория помещения" title="Слова подряд, именно в таком порядке"></label>
    <label>Любое из слов <input id="fany" spellcheck="false" placeholder="например: склад хранилище" title="Достаточно одного из этих слов"></label>
    <label>Без слов <input id="fexcl" spellcheck="false" placeholder="например: жилой" title="Не показывать пункты, где есть хотя бы одно из этих слов"></label>
    <span class="more-num" title="Пункты, где в тексте есть величина в этих пределах: «от 40 до 60 м» найдёт «не менее 50 м» и «45 000 мм». Величины программа находит сама (авто) — сверяйте с оригиналом">
      <label>Число от <input id="fnfrom" inputmode="decimal" spellcheck="false" placeholder="40"></label>
      <label>до <input id="fnto" inputmode="decimal" spellcheck="false" placeholder="60"></label>
      <select id="fnunit" aria-label="Единица числа">${UNITS.map((u) => `<option>${esc(u)}</option>`).join("")}</select>
    </span>
    <label title="Слова строки поиска и поля «Любое из слов» — как начало слова: «молниезащит» найдёт «молниезащита», «молниезащитный»"><input type="checkbox" id="fpre"> Слова по началу</label>
    <label title="Без пунктов, где есть не все слова запроса"><input type="checkbox" id="fall"> Все слова обязательно</label>
    <span class="more-note">Условия складываются со строкой поиска: найденный пункт подходит ко всем. Enter — искать.</span>
  </div>
  <div id="where"></div>
  <div class="filters">
    <label>Документ <select id="fdoc"><option value="">Все документы</option></select></label>
    <div class="seg small" role="radiogroup" aria-label="Что показывать" id="kind">
      <button type="button" role="radio" data-v="" aria-checked="true">Всё</button>
      <button type="button" role="radio" data-v="text" aria-checked="false">Текст</button>
      <button type="button" role="radio" data-v="table" aria-checked="false">Таблицы</button>
      <button type="button" role="radio" data-v="ocr" aria-checked="false">Распознанное со сканов</button>
    </div>
    <div class="seg small" role="radiogroup" aria-label="Язык фрагмента" id="lang" title="Язык фрагмента программа определяет сама, по казахским буквам">
      <button type="button" role="radio" data-v="" aria-checked="true">Все языки</button>
      <button type="button" role="radio" data-v="ru" aria-checked="false" title="Только фрагменты на русском">рус</button>
      <button type="button" role="radio" data-v="kk" aria-checked="false" title="Только фрагменты на казахском">каз</button>
    </div>
    <label>Пункт <input id="fclause" size="9" placeholder="4.2.3"></label>
    <label title="Не искать служебные слова («найди», «нормы», «точные ссылки»); «в ПУЭ», «п. 7.4», «в разделе …» — фильтры"><input type="checkbox" id="fsmart" checked> Понимать фразу</label>
    <label title="Не искать сокращения, равнозначные и связанные слова из словаря поиска"><input type="checkbox" id="fsyn"> Без синонимов</label>
    <button type="button" class="link" id="fclear">Сбросить фильтры</button>
  </div>
  <div class="help" id="help" hidden>
    <table>
      <tr><td><code>склад резервуар</code></td><td>сначала пункты со всеми словами, ниже — где есть не все слова («Все слова обязательно» в «Ещё условиях» оставит только первые); окончания и форма слова не важны («люди» найдёт и «человек»)</td></tr>
      <tr><td><code>найди нормы, где упоминается склад ГСМ в ПУЭ</code></td><td>фраза (галочка «Понимать фразу»): «найди», «нормы», «где упоминается» не ищутся; «в ПУЭ», «п. 7.4», «в разделе …» — фильтры; «требования», «правила» — желательно, но не обязательно. Как поняла программа — в строке «Понял так»</td></tr>
      <tr><td>Все места по документам</td><td>найденное по документам; у места — уровень: «упоминается» (предмет в тексте пункта, слова понятия рядом), «в заголовке» (часть слов — в заголовке над пунктом), «по связанному слову» (из словаря поиска), «не все слова или не рядом»; уровни 3–4 — проверить, касается ли вашего вопроса. «Только упоминания» — уровни 1–2. «Лучшие совпадения» — список по убыванию оценки</td></tr>
      <tr><td>Ещё условия</td><td>«Точная фраза» — слова подряд; «Любое из слов» — достаточно одного; «Без слов» — без пунктов с этими словами; «Слова по началу» — «молниезащит» найдёт «молниезащита» и «молниезащитный». Условия складываются со строкой поиска; над результатами — строка «Искал:», как программа поняла условия</td></tr>
      <tr><td>Число (в «Ещё условиях»)</td><td>пункты, где есть величина в этих пределах: «от 40 до 60 м» найдёт «не менее 50 м» и «45 000 мм» — миллиметры и метры, кгс/см² и МПа пересчитываются друг в друга. Величины программа находит в тексте сама (авто): величину, записанную необычно (в таблице, формуле, на скане, со степенью), может пропустить или прочитать неверно — сверяйте с оригиналом</td></tr>
      <tr><td>Пункт</td><td>пункт с этим номером и его подпункты</td></tr>
    </table>
    <p class="help-h">Для опытных — то же знаками в строке поиска (и в терминале)</p>
    <table>
      <tr><td><code>"категория помещения"</code></td><td>точная фраза</td></tr>
      <tr><td><code>склад ИЛИ хранилище</code></td><td>любое из слов</td></tr>
      <tr><td><code>молниезащита -здание</code></td><td>без пунктов со словом «здание»</td></tr>
      <tr><td><code>молниезащит*</code></td><td>слова, которые так начинаются</td></tr>
      <tr><td><code>п:4.2.3</code></td><td>пункт с этим номером и его подпункты</td></tr>
    </table>
    <p>Режим «Шаблон» — регулярное выражение для чисел и размеров (проще — поле «Число» в «Ещё условиях»): <code>не менее\\s+\\d+(,\\d+)?\\s*м\\b</code> найдёт «не менее 50 м» и «не менее 1,5 м». <code>\\d</code> — цифра, <code>\\s</code> — пробел, <code>+</code> — один раз или больше, <code>?</code> — может не быть, <code>(а|б)</code> — или.</p>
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

export function bindSearch() {
  $("#qform").addEventListener("submit", (e) => { e.preventDefault(); doSearch(); });
  $("#moreBtn").addEventListener("click", () => {
    showMore($("#more").hidden);
    if (!$("#more").hidden) $("#fphrase").focus();
  });
  $("#more").addEventListener("input", countMore);
  $("#more").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target.matches("input:not([type=checkbox])")) { e.preventDefault(); doSearch(); }
  });
  $("#fpre").addEventListener("change", (e) => { S.more.pre = e.target.checked; if (S.searched) doSearch(); });
  $("#where").addEventListener("click", async (e) => {
    if (!onSectionClick(e)) return;
    paintSections($("#where"));
    await fillDocSelect();
    if (S.searched && ($("#q").value.trim() || $("#fclause").value.trim() || moreWords())) doSearch();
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
  $("#lang").addEventListener("click", (e) => {       // язык фрагмента (спецификация 02, 02.7)
    const b = e.target.closest("button[data-v]");
    if (!b) return;
    S.lang = b.dataset.v;
    setSeg("lang", S.lang);
    if (S.searched) doSearch();
  });
  $("#fdoc").addEventListener("change", (e) => { S.docId = e.target.value; if (S.searched) doSearch(); });
  $("#fall").addEventListener("change", (e) => {
    S.allWords = e.target.checked;
    countMore();
    if (S.searched) doSearch();
  });
  $("#fsyn").addEventListener("change", (e) => { S.noSyn = e.target.checked; if (S.searched) doSearch(); });
  $("#fsmart").addEventListener("change", (e) => { S.smart = e.target.checked; S.keep = []; if (S.searched) doSearch(); });
  $("#fclear").addEventListener("click", () => {
    S.docId = ""; S.kind = ""; S.lang = ""; S.clause = ""; S.allWords = false; S.noSyn = false; S.smart = true; S.keep = [];
    S.more = moreOf();
    $("#fdoc").value = ""; $("#fclause").value = ""; $("#fsyn").checked = false;
    $("#fsmart").checked = true;
    setSeg("kind", "");
    setSeg("lang", "");
    paintMore();
    if (S.searched && $("#q").value.trim()) doSearch();
    else if (S.searched) clearResults();
  });
  $("#helpBtn").addEventListener("click", (e) => {
    const h = $("#help");
    h.hidden = !h.hidden;
    e.currentTarget.setAttribute("aria-expanded", String(!h.hidden));
  });
  const hits = $("#hits");
  $("#rsum").addEventListener("click", onSummaryAction);
  hits.addEventListener("click", (e) => {
    if (e.target.closest('button[data-act="search-all"]')) { searchEverywhere(); return; }
    const b = e.target.closest(".hit");
    if (b) select(Number(b.dataset.i));
  });
  hits.addEventListener("keydown", (e) => {
    // по найденному в порядке на экране (в «Все места по документам» — по документам), без свёрнутых документов
    const order = shownHits().map((b) => Number(b.dataset.i));
    const n = order.length;
    if (!n || !e.target.closest(".hit")) return;
    const at = order.indexOf(S.sel);
    let k = null;
    if (e.key === "ArrowDown") k = Math.min(at + 1, n - 1);
    else if (e.key === "ArrowUp") k = Math.max(at - 1, 0);
    else if (e.key === "Home") k = 0;
    else if (e.key === "End") k = n - 1;
    if (k !== null) { e.preventDefault(); select(order[k], true); }
  });
  $("#preview").addEventListener("click", onPreviewAction);
}
