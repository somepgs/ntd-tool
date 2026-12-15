/* Поиск по НТД — окно программы.
   Состояние программы и шапка окна; список документов; разбор адреса страницы. */
import { api, barStatus, jobline, plural, S } from "./core.js";
import { startJobPoll } from "./indexing.js";
import { normalizeSections } from "./sections.js";

// ---------- состояние и шапка ----------
export async function loadState() {
  const s = await api("/api/state");
  if (!s.error) {
    S.state = s;
    const brand = document.querySelector(".brand");
    if (brand) brand.title = `Поиск по НТД, версия ${s.version || ""}`;
    normalizeSections();
    renderBar();
  }
  return s;
}

export function renderBar() {
  const s = S.state;
  if (!s) return;
  const job = s.job || {};
  let text;
  if (job.running) {
    text = job.doc_n ? `${job.kind}: ${job.doc_i} из ${job.doc_n}` : `${job.kind}…`;
  } else if (s.index_exists && s.index_error) {
    text = "Индекс не открылся — подробности на странице «Индекс»";
  } else if (s.index_exists) {
    text = `В индексе ${s.docs} ${plural(s.docs, "документ", "документа", "документов")}`;
  } else {
    text = "Индекс ещё не создан";
  }
  barStatus.textContent = text;
  barStatus.title = job.note || "";
  jobline.classList.toggle("on", !!job.running);
  if (job.running) startJobPoll();
}

export async function loadDocs(force = false) {
  if (S.docs && !force) return S.docs;
  const r = await api("/api/docs");
  S.docs = r.error ? [] : r.docs;
  S.unread = r.error ? [] : (r.unread || []);   // «Не прочитаны» (спецификация 12)
  return S.docs;
}

// ---------- переходы между разделами ----------
const TABS = ["search", "docs", "index", "tools", "settings"];
export function parseHash() {
  const h = location.hash.replace(/^#\/?/, "");
  const i = h.indexOf("?");
  const name = (i >= 0 ? h.slice(0, i) : h) || "search";
  const raw = i >= 0 ? h.slice(i + 1) : "";
  return { name: TABS.includes(name) ? name : "search", params: new URLSearchParams(raw), raw };
}
