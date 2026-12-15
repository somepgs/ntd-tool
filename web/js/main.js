/* Поиск по НТД — окно программы.
   Точка входа окна: связь с программой (окно открыто / закрыто), переходы между вкладками, клавиша «/», старт. */
import { $, $$, S, withToken } from "./core.js";
import { renderDocs } from "./docs.js";
import { renderIndex } from "./indexing.js";
import { renderSearch } from "./search.js";
import { loadSectionChoice } from "./sections.js";
import { renderSettings } from "./settings.js";
import { loadState, parseHash } from "./state.js";
import { renderTools } from "./tools.js";

// ---------- связь с программой: окно открыто / закрыто ----------
// Своё имя у каждого окна: окон к программе бывает несколько (ярлык при открытой программе), и программа
// завершается, только когда закрыто последнее.
const WINDOW_ID = Math.random().toString(36).slice(2) + Date.now().toString(36);
const ping = () => {
  if (!S.closed) fetch(withToken("/api/ping?w=" + WINDOW_ID), { cache: "no-store" }).catch(() => {});
};
ping();
setInterval(ping, 20000);
document.addEventListener("visibilitychange", () => { if (!document.hidden) ping(); });
window.addEventListener("pagehide", () => {
  try { navigator.sendBeacon(withToken("/api/bye?w=" + WINDOW_ID)); } catch (e) { /* окно закрывается */ }
});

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
