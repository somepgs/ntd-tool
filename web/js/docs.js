/* Поиск по НТД — окно программы.
   Вкладка «Документы». */
import { $, api, esc, plural, S, toast, view, withToken } from "./core.js";
import { openReport } from "./results.js";
import {
  activeSections, allSections, includeSectionOf, jobRunning, onSectionClick, paintSections, sectionsRowHTML
} from "./sections.js";
import { loadDocs, loadState, parseHash } from "./state.js";

// ======================================================================
// ДОКУМЕНТЫ
// ======================================================================
export async function renderDocs(keepFilter = "") {
  await loadState();
  if (parseHash().name !== "docs") return;   // пока ждали, открыли другую страницу
  view.innerHTML = `<section class="page">
    <div class="page-head"><h1>Документы</h1>
      <div class="tools">
        <input id="dfilter" type="search" placeholder="Найти документ" aria-label="Найти документ">
        <button type="button" data-act="registry">Открыть реестр в Excel</button>
        <button type="button" data-act="tables">Папка с таблицами</button>
      </div>
    </div>
    <div id="dsecs">${sectionsRowHTML("Разделы")}</div>
    <div id="dunread"></div>
    <div id="dlist" class="loading">Загружаю список…</div>
    <p class="note">Статус и обозначение заполняются в реестре Excel: «Статус в РК», «Дата проверки», «Чем подтверждён статус». Сохраните реестр — здесь он обновится сам. Пометку «(авто)» у обозначения уберите, когда проверите его.</p>
  </section>`;
  const page = $(".page", view);
  const docs = await loadDocs(true);
  if (!page.isConnected) return;             // пока ждали список, страницу открыли заново — там свои кнопки
  const filter = $("#dfilter", page);
  filter.value = keepFilter;
  filter.addEventListener("input", (e) => { drawDocTable(e.target.value); drawUnread(e.target.value); });
  $("#dsecs", page).addEventListener("click", (e) => {
    if (!onSectionClick(e)) return;
    paintSections($("#dsecs", page));
    drawDocTable(filter.value);
    drawUnread(filter.value);
  });
  page.addEventListener("click", onDocsAction);
  drawDocTable(keepFilter);
  drawUnread(keepFilter);
  if (!docs.length) {
    $("#dlist").innerHTML = (S.state && S.state.index_exists === false)
      ? `<div class="empty"><h2>Документов пока нет</h2><p>Укажите папку с нормативами в <a href="#/settings">настройках</a> и обновите <a href="#/index">индекс</a>.</p></div>`
      : `<p class="note">В индексе нет документов.</p>`;
  }
}

// Файлы, которые программа не прочитала (не открылись или формат не читается), и документы с нераспознанными
// страницами-сканами (спецификация 03, 03.5) — с причиной и советом.
function drawUnread(filter) {
  const box = $("#dunread");
  if (!box) return;
  const act = activeSections();
  const all = (S.unread || []).filter((x) => !act || act.includes(x.section));     // выбранные разделы
  const f = filter.trim().toLowerCase();
  const list = all.filter((x) => !f || `${x.name} ${x.relpath}`.toLowerCase().includes(f));
  if (!all.length) { box.innerHTML = ""; return; }
  const open = box.querySelector("details") ? box.querySelector("details").open : true;
  box.innerHTML = `<details class="unread"${open ? " open" : ""}><summary>Не прочитаны (${all.length})` +
    `<span class="u-hint">— ${all.some((x) => x.kind === "pages")
      ? "этих файлов или страниц нет в поиске" : "этих файлов нет в поиске"}</span></summary>` +
    (list.length ? `<table class="reg u-list"><tbody>${list.map((x) => `<tr>
      <td><span class="d-name">${esc(x.name)}</span>${x.relpath !== x.name ? `<span class="d-path">${esc(x.relpath)}</span>` : ""}</td>
      <td class="u-why">${esc(x.reason)}</td></tr>`).join("")}</tbody></table>`
      : `<p class="note">Нет файлов с «${esc(filter)}» в названии.</p>`) +
    `</details>`;
}

function drawDocTable(filter) {
  const f = filter.trim().toLowerCase();
  const act = activeSections();
  const inSec = (S.docs || []).filter((d) => !act || act.includes(d.section));
  const docs = inSec.filter((d) => !f || `${d.label} ${d.sub} ${d.relpath}`.toLowerCase().includes(f));
  const list = $("#dlist");
  if ((S.docs || []).length && act && !act.length) {
    list.className = "";
    list.innerHTML = `<p class="note">Не выбран ни один раздел — отметьте нужные или нажмите «Все».</p>`;
    return;
  }
  if ((S.docs || []).length && act && !inSec.length) {
    list.className = "";
    list.innerHTML = `<p class="note">${jobRunning()
      ? "Выбранные разделы ещё читаются — дождитесь окончания обновления индекса или нажмите «Все»."
      : "В выбранных разделах нет документов — отметьте другие или нажмите «Все»."}</p>`;
    return;
  }
  if (!docs.length && inSec.length) {
    list.className = "";
    list.innerHTML = `<p class="note">Нет документов с «${esc(filter)}» в названии${act ? " в выбранных разделах" : ""}.</p>`;
    return;
  }
  if (!docs.length) return;
  const row = (d) => {
    const warn = d.warnings ? `<span class="d-warn" title="${esc(d.warnings)}">${esc(d.warnings.split("\n")[0])}</span>` : "";
    // DjVu (спецификация 12): «Открыть копию» — PDF-копия в окне, «Открыть» — оригинал в программе просмотра
    const open = d.pdf
      ? `<a class="btn" target="_blank" rel="noopener" href="${esc(withToken(`/file/${d.id}`))}">${d.copy ? "Открыть копию" : "Открыть"}</a>` +
        (d.copy ? `<button type="button" data-act="open" data-id="${d.id}">Открыть</button>` : "")
      : `<button type="button" data-act="open" data-id="${d.id}">Открыть</button>`;
    return `<tr>
      <td><span class="d-name">${esc(d.label)}</span>${d.sub ? `<span class="d-sub">${esc(d.sub)}</span>` : ""}<span class="d-path">${esc(d.relpath)}</span>${warn}</td>
      <td><span class="tag st-${d.status.level}">${esc(d.status.label)}</span></td>
      <td class="num">${d.pages || "—"}</td><td class="num">${d.chunks}</td><td class="num">${d.tables || "—"}</td>
      <td class="num">${d.ocr_pages || "—"}</td><td class="num">${d.images || "—"}</td>
      <td class="acts">${open}<button type="button" data-act="report" data-id="${d.id}">Отчёт</button><button type="button" data-act="find" data-id="${d.id}">Искать в нём</button></td>
    </tr>`;
  };
  // Несколько разделов — документы сгруппированы по разделам, у каждого — число документов.
  const secs = allSections();
  let body;
  if (secs.length > 1) {
    const known = new Set(secs.map((s) => s.key));
    const group = (name, path, ds, total) => `<tbody class="grp"><tr class="grp-h"><th colspan="8">` +
      `<span class="g-name">${esc(name)}</span><span class="g-cnt">${f ? `${ds.length} из ${total} ` +
      plural(total, "документа", "документов", "документов") : `${total} ` + plural(total, "документ", "документа", "документов")}</span>${path ? `<span class="g-path">${esc(path)}</span>` : ""}</th></tr>` +
      ds.map(row).join("") + `</tbody>`;
    body = secs.map((s) => {
      const ds = docs.filter((d) => d.section === s.key);
      return ds.length ? group(s.name, s.path, ds, s.docs) : "";
    }).join("");
    const rest = docs.filter((d) => !known.has(d.section));
    if (rest.length) body += group("Без раздела", "", rest, rest.length);
  } else {
    body = `<tbody>${docs.map(row).join("")}</tbody>`;
  }
  list.className = "";
  list.innerHTML = `<table class="reg"><thead><tr>
    <th>Документ</th><th>Статус в РК</th><th class="num">Стр.</th><th class="num">Фрагменты</th><th class="num">Таблицы</th>
    <th class="num">Распознано, стр.</th><th class="num">Картинки без текста</th><th></th></tr></thead>${body}</table>`;
}

async function onDocsAction(e) {
  const b = e.target.closest("button[data-act]");
  if (!b) return;
  const act = b.dataset.act, id = Number(b.dataset.id);
  if (act === "report") await openReport(id, b);
  else if (act === "find") {
    includeSectionOf(id);
    S.docId = String(id);
    S.searched = false; S.hits = []; S.sel = -1; S.searchSeq++;
    location.hash = "#/search";
    setTimeout(() => { const q = $("#q"); if (q) q.focus(); }, 50);
  } else if (act === "open") {
    const r = await api("/api/open", { what: "doc", doc_id: id });
    if (r.error) toast(r.error, true);
  } else if (act === "registry" || act === "tables") {
    const r = await api("/api/open", { what: act });
    if (r.error) toast(r.error, true);
  }
}
