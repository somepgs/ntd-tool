/* Поиск по НТД — окно программы.
   Вкладка «Поиск»: форма поиска, примеры, «Недавние», список «Документ», строка «Где искать». */
import { $, $$, esc, S } from "./core.js";
import { onPreviewAction, onSummaryAction, select, shownHits } from "./results.js";
import { clearResults, doSearch, searchEverywhere, updateHash } from "./search.js";
import { activeSections, allSections, onSectionClick, paintSections, sectionsRowHTML } from "./sections.js";
import { loadDocs } from "./state.js";

export const EXAMPLES = [
  { q: "противопожарное расстояние резервуар", mode: "words" },
  { q: "найди все пункты, где упоминается склад нефтепродуктов", mode: "words" },
  { q: "\"категория помещения\"", mode: "words" },
  { q: "молниезащит* заземлени*", mode: "words" },
  { q: "склад ИЛИ хранилище -жилой", mode: "words" },
  { q: "не менее\\s+\\d+(,\\d+)?\\s*м\\b", mode: "re" },
];

export function recent() {
  try { return JSON.parse(localStorage.getItem("ntd.recent") || "[]"); } catch (e) { return []; }
}
export function remember(q, mode) {
  try {
    const list = recent().filter((x) => !(x.q === q && x.mode === mode));
    list.unshift({ q, mode });
    localStorage.setItem("ntd.recent", JSON.stringify(list.slice(0, 12)));
  } catch (e) { /* память браузера недоступна — не страшно */ }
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
    <label title="Не искать служебные слова («найди», «нормы», «точные ссылки»); «в ПУЭ», «п. 7.4», «в разделе …» — фильтры"><input type="checkbox" id="fsmart" checked> Понимать фразу</label>
    <label title="Без пунктов, где есть не все слова запроса"><input type="checkbox" id="fall"> Все слова обязательно</label>
    <label title="Не искать сокращения, равнозначные и связанные слова из словаря поиска"><input type="checkbox" id="fsyn"> Без синонимов</label>
    <button type="button" class="link" id="fclear">Сбросить фильтры</button>
  </div>
  <div class="help" id="help" hidden>
    <table>
      <tr><td><code>склад резервуар</code></td><td>сначала пункты со всеми словами, ниже — где есть не все слова (галочка «Все слова обязательно» оставит только первые); окончания и форма слова не важны («люди» найдёт и «человек»)</td></tr>
      <tr><td><code>найди нормы, где упоминается склад ГСМ в ПУЭ</code></td><td>фраза (галочка «Понимать фразу»): «найди», «нормы», «где упоминается» не ищутся; «в ПУЭ», «п. 7.4», «в разделе …» — фильтры; «требования», «правила» — желательно, но не обязательно. Как поняла программа — в строке «Понял так»</td></tr>
      <tr><td>Все места по документам</td><td>найденное по документам; у места — уровень: «упоминается» (предмет в тексте пункта, слова понятия рядом), «в заголовке» (часть слов — в заголовке над пунктом), «по связанному слову» (из словаря поиска), «не все слова или не рядом»; уровни 3–4 — проверить, касается ли вашего вопроса. «Только упоминания» — уровни 1–2. «Лучшие совпадения» — список по убыванию оценки</td></tr>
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

export function bindSearch() {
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
  $("#fall").addEventListener("change", (e) => { S.allWords = e.target.checked; if (S.searched) doSearch(); });
  $("#fsyn").addEventListener("change", (e) => { S.noSyn = e.target.checked; if (S.searched) doSearch(); });
  $("#fsmart").addEventListener("change", (e) => { S.smart = e.target.checked; S.keep = []; if (S.searched) doSearch(); });
  $("#fclear").addEventListener("click", () => {
    S.docId = ""; S.kind = ""; S.clause = ""; S.allWords = false; S.noSyn = false; S.smart = true; S.keep = [];
    $("#fdoc").value = ""; $("#fclause").value = ""; $("#fall").checked = false; $("#fsyn").checked = false;
    $("#fsmart").checked = true;
    setSeg("kind", "");
    if (S.searched && $("#q").value.trim()) doSearch();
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
