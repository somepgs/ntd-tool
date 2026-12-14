/* Поиск по НТД — окно программы.
   Вкладка «Сравнение и ссылки». */
import { $, api, busy, esc, S, toast, view, withToken } from "./core.js";

// ======================================================================
// СРАВНЕНИЕ И ССЫЛКИ
// ======================================================================
export function renderTools() {
  const win = !!(S.state && S.state.windows);
  const pick = (id) => win ? `<button type="button" data-pick="${id}">Выбрать файл…</button>` : "";
  view.innerHTML = `<section class="page">
    <h1>Сравнение и ссылки</h1>
    <div class="block">
      <h2>Сравнить две редакции документа</h2>
      <p class="lead">Покажет изменённые, новые, исключённые и перенумерованные пункты: удалённое будет зачёркнуто, добавленное — выделено. Старую редакцию не обязательно класть в папку с нормативами.</p>
      <div class="filepick"><label for="fold">Старая редакция</label><div class="pickrow"><input id="fold" placeholder="Путь к файлу PDF, DOCX или TXT">${pick("fold")}</div></div>
      <div class="filepick"><label for="fnew">Новая редакция</label><div class="pickrow"><input id="fnew" placeholder="Путь к файлу PDF, DOCX или TXT">${pick("fnew")}</div></div>
      <button type="button" class="primary" data-act="diff">Сравнить</button>
      <div class="out" id="diffOut"></div>
    </div>
    <div class="block">
      <h2>Перечень ссылок на другие документы</h2>
      <p class="lead">Найдёт в ваших документах обозначения СП РК, СН РК, СТ РК, ГОСТ, СНиП, ПУЭ, ТР ТС, законов и приказов и составит таблицу Excel: где упомянуты, есть ли файл в библиотеке, какой статус в реестре. Документы, применимость которых в РК надо проверить, будут отмечены.</p>
      <button type="button" class="primary" data-act="refs">Составить перечень</button>
      <div class="out" id="refsOut"></div>
    </div>
  </section>`;
  view.querySelector(".page").addEventListener("click", onToolsAction);
}

async function onToolsAction(e) {
  const b = e.target.closest("button");
  if (!b) return;
  if (b.dataset.pick) {
    busy(b, true, "Выбор файла…");
    const r = await api("/api/pick", { kind: "file", title: b.dataset.pick === "fold" ? "Старая редакция" : "Новая редакция" });
    busy(b, false);
    if (r.error) toast(r.error, true);
    else if (r.path) $("#" + b.dataset.pick).value = r.path;
    return;
  }
  if (b.dataset.act === "diff") {
    const out = $("#diffOut");
    busy(b, true, "Сравниваю… (со сканами — до нескольких минут)");
    out.textContent = "";
    const r = await api("/api/diff", { old: $("#fold").value, new: $("#fnew").value });
    busy(b, false);
    if (r.error) { out.innerHTML = `<p class="note err">${esc(r.error)}</p>`; return; }
    out.innerHTML = `<p>${esc(r.summary)}</p><a class="btn" target="_blank" rel="noopener" href="${esc(withToken(r.url))}">Открыть отчёт о сравнении</a>`;
    window.open(withToken(r.url), "_blank", "noopener");
  } else if (b.dataset.act === "refs") {
    const out = $("#refsOut");
    busy(b, true, "Составляю перечень…");
    out.textContent = "";
    const r = await api("/api/refs", {});
    busy(b, false);
    if (r.error) { out.innerHTML = `<p class="note">${esc(r.error)}</p>`; return; }
    out.innerHTML = `<div class="row-actions"><button type="button" class="primary" data-open="${esc(r.name)}">Открыть в Excel</button>` +
      `<a class="btn" href="${esc(withToken(r.url))}">Скачать</a></div>` +
      `<pre class="log mt">${esc(r.summary.join("\n"))}</pre>`;
  } else if (b.dataset.open) {
    const r = await api("/api/open", { what: "result", name: b.dataset.open });
    if (r.error) toast(r.error, true);
  }
}
