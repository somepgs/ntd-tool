/* Поиск по НТД — окно программы.
   Общее: состояние окна S, мелкие помощники, связь с программой (api), всплывающие сообщения. */

const TOKEN = document.querySelector('meta[name="ntd-token"]').content;
export const view = document.getElementById("view");
export const barStatus = document.getElementById("barStatus");
export const jobline = document.getElementById("jobline");
export const S = {
  state: null, docs: null, hits: [], sel: -1, ndocs: 0, limited: false, errors: [], searched: false,
  mode: "words", kind: "", lang: "", docId: "", clause: "", q: "", lastQ: { q: "", mode: "words" },
  allWords: false,  // «Все слова обязательно» — без пунктов, где есть не все слова (спецификация 11, 11.4)
  noSyn: false,     // «Без синонимов» — без словаря поиска (спецификация 11, 11.3)
  smart: true,      // «Понимать фразу» — разбор фразы (спецификация 11, 11.1)
  keep: [],         // служебные слова, которые вернули кнопкой «Вернуть слова»
  // «Ещё условия» (спецификация 02, 02.0): точная фраза, любое из слов, без слов, слова по началу;
  // nf, nt, nu — «Число: от … до … [единица]» (02.8)
  more: { ph: "", any: "", ex: "", pre: false, nf: "", nt: "", nu: "м" },
  searchedLine: "", // «Искал: …» — запрос со знаками или полями обычными словами
  words: "",        // искомые слова (со знаками) — для выделения на картинке страницы
  lastMore: "",     // «Ещё условия» последнего поиска (JSON) — чтобы заметить, что их поменяли в адресе
  phrase: null,     // как понята фраза: {parsed, subject, required, weak, removed, doc, doc_ids, clause, …}
  soft: false, absent: [],  // был ли мягкий поиск и каких слов запроса нет ни в одном документе
  suggest: {},              // подсказки к таким словам: {слово: [похожие слова текста]} (02.6)
  expansions: [],           // что добавил словарь поиска: [{word, text, kind, of}]
  answer: "list",   // «Все места по документам» (list) или «Лучшие совпадения» (best) — спецификация 11, 11.5
  levels: "all",    // какие уровни мест показать: all — все, top — только упоминания (уровни 1–2)
  groups: [],       // места по документам: [{doc_id, label, sub, relpath, level, status, counts, whole_doc, hits}]
  graded: false,    // уровни мест осмыслены (запрос из простых слов)
  limit: 0,         // сколько мест показывается самое большее
  sections: null,   // выбранные разделы библиотеки (ключи); null — все
  lastSec: "null",  // в каких разделах искал последний поиск (JSON) — чтобы заметить, что выбор поменяли
  searchSeq: 0,     // номер последнего поиска: ответ на более ранний, пришедший позже, не показываем
  duringJob: false, // последний поиск шёл, пока обновлялся индекс (часть разделов могла быть ещё не прочитана)
  stale: false,     // индекс обновился после такого поиска — при возврате на «Поиск» искать заново
  note: "",         // пояснение сервера к результатам (например, в каких разделах не искали)
  logLines: [], logSeq: 0, jobPoll: null, closed: false,
};

// ---------- мелочи ----------
export const $ = (sel, el = document) => el.querySelector(sel);
export const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];
export const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
export const plural = (n, one, few, many) => {
  const a = Math.abs(n) % 100, b = a % 10;
  if (a > 10 && a < 20) return many;
  if (b === 1) return one;
  if (b >= 2 && b <= 4) return few;
  return many;
};
export const withToken = (url) => {
  const [base, hash] = url.split("#");
  return base + (base.includes("?") ? "&" : "?") + "t=" + encodeURIComponent(TOKEN) + (hash ? "#" + hash : "");
};

export async function api(path, body) {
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
export function toast(msg, isError = false) {
  const t = $("#toast");
  t.textContent = msg;
  t.className = "toast show" + (isError ? " err" : "");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.className = "toast"; }, isError ? 7000 : 2800);
}

export async function copyText(text) {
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

export function busy(btn, on, label) {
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
