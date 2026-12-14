/* Поиск по НТД — окно программы.
   Вкладка «Индекс»: обновление индекса и его журнал, проверка качества поиска по эталону. */
import { $, api, busy, esc, plural, S, toast, view, withToken } from "./core.js";
import { renderDocs } from "./docs.js";
import { repeatSearch } from "./search.js";
import { drawWhere, fillDocSelect } from "./search-form.js";
import { sectionsChanged } from "./sections.js";
import { loadState, parseHash, renderBar } from "./state.js";

// ======================================================================
// ИНДЕКС
// ======================================================================
export async function renderIndex() {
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
      <dt>В индексе</dt><dd>${!s.index_exists ? "индекс ещё не создан" : s.index_error ? `<span class="bad">${esc(s.index_error)}</span>` : `${s.docs} ${plural(s.docs, "документ", "документа", "документов")}, ${s.chunks} ${plural(s.chunks, "фрагмент", "фрагмента", "фрагментов")}`}</dd>
      ${secFact}
      <dt>Последнее обновление</dt><dd>${esc(s.last_indexed || "—")}</dd>
      <dt>Распознавание сканов</dt><dd>${esc(s.ocr.note)}</dd>
    </dl>
    <div class="row-actions">
      <button type="button" class="primary" data-act="index">Обновить индекс</button>
      <button type="button" data-act="reindex">Пересоздать индекс</button>
      <button type="button" data-act="check">Проверить установку</button>
      <button type="button" data-act="backups">Открыть папку с копиями реестра</button>
    </div>
    <p class="note">«Обновить» читает только новые и изменённые файлы. «Пересоздать» читает все документы заново — это дольше. Искать можно и во время обновления. Перед изменением реестра сохраняется его копия.</p>
    <div class="jobbox" id="jobbox" hidden>
      <div class="job-head"><span id="jobTitle"></span><span id="jobCount"></span></div>
      <p class="note" id="jobNote" hidden></p>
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
  $("#jobNote").textContent = job.note || "";
  $("#jobNote").hidden = !job.note;
  const log = $("#jobLog");
  if (full) log.innerHTML = S.logLines.map(logLineHTML).join("\n");
  log.scrollTop = log.scrollHeight;
}

export function startJobPoll() {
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
  if (act === "etalon" || act === "backups") {
    const r = await api("/api/open", { what: act });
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
    if (act === "reindex" && !confirm("Пересоздать индекс? Все документы будут прочитаны заново — это может занять несколько минут. Искать можно и во время пересоздания: по прежнему индексу.")) return;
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
