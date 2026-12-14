/* Поиск по НТД — окно программы.
   Вкладка «Настройки». */
import { $, api, barStatus, busy, esc, S, toast, view } from "./core.js";
import { loadState } from "./state.js";

// ======================================================================
// НАСТРОЙКИ
// ======================================================================
// Папки библиотеки: у каждой — разделы, которые уже есть в индексе, и кнопка «Убрать».
function libraryHTML(s) {
  const win = !!s.windows;
  const lib = s.library || [];
  const secs = s.sections || [];
  const rows = lib.map((p, i) => {
    const own = secs.filter((x) => x.root === p);
    const info = !s.library_ok[i] ? `<span class="bad">Папка не найдена — проверьте, не переименована ли она, или уберите её из списка.</span>`
      : own.length ? `Разделы в индексе: ${own.map((x) => `${esc(x.name)} (${x.docs})`).join(", ")}`
      : `В индексе её документов пока нет — <a href="#/index">обновите индекс</a>.`;
    return `<li><div class="lib-main"><span class="lib-path">${esc(p)}</span><span class="lib-secs">${info}</span></div>` +
      `<button type="button" data-act="lib-remove" data-path="${esc(p)}">Убрать</button></li>`;
  }).join("");
  const stale = [...new Set(secs.filter((x) => !lib.includes(x.root)).map((x) => x.root))];
  return `
      <ul class="libs">${rows || `<li class="lib-none">Папка с нормативами не указана — добавьте её.</li>`}</ul>
      <div class="lib-add">
        ${win ? `<button type="button" class="primary" data-act="lib-pick">Добавить папку…</button>
        <button type="button" class="link" data-act="lib-manual" aria-expanded="false" aria-controls="libManual">Вписать путь вручную</button>` : ""}
        <div class="pickrow" id="libManual"${win ? " hidden" : ""}>
          <input id="slib" aria-label="Путь к папке с нормативами" placeholder="Путь к папке, например: ${win ? "D:\\НТД" : "/home/user/НТД"}">
          <button type="button"${win ? "" : ` class="primary"`} data-act="lib-add">Добавить папку</button>
        </div>
      </div>
      <p class="note">Подпапки первого уровня станут разделами (например, <code>general</code>, <code>oil</code>): в поиске можно будет выбрать, где искать. Документы, лежащие прямо в папке, — раздел с именем самой папки. После изменения <a href="#/index">обновите индекс</a>. Сами файлы программа не переносит и не удаляет.</p>
      ${stale.length ? `<p class="note warn">В индексе остались документы из папок, которых нет в списке: ${stale.map(esc).join("; ")}. Обновите индекс — они уберутся.</p>` : ""}`;
}

export function renderSettings() {
  const s = S.state || { library: [], windows: false };
  const win = !!s.windows;
  view.innerHTML = `<section class="page">
    <h1>Настройки</h1>
    <div class="block">
      <h2>Папки библиотеки</h2>
      <div id="libBlock">${libraryHTML(s)}</div>
    </div>
    <div class="block">
      <h2>Ярлык программы</h2>
      <p class="lead">Ярлык «Поиск по НТД» появится на рабочем столе и в меню «Пуск». Программа будет открываться двойным щелчком, без VS Code.</p>
      <button type="button" data-act="shortcut" ${win ? "" : "disabled"}>Создать ярлыки</button>
      <div class="out" id="scOut"></div>
    </div>
    <div class="block">
      <h2>Файлы программы</h2>
      <div class="row-actions">
        <button type="button" data-act="registry">Открыть реестр в Excel</button>
        <button type="button" data-act="dictionary" title="Сокращения, равнозначные и связанные слова, которые поиск ищет вместе со словами запроса">Словарь поиска</button>
        <button type="button" data-act="tables">Папка с таблицами</button>
        <button type="button" data-act="folder">Папка программы</button>
      </div>
    </div>
    <div class="block">
      <h2>Работа программы</h2>
      <p class="lead">Программа работает только на этом компьютере, по сети её не видно, интернет ей не нужен. Когда окно закрыто, она завершается сама.</p>
      <button type="button" data-act="quit">Завершить работу</button>
      <p class="meta">Версия программы ${esc(s.version || "")}. Адрес 127.0.0.1:${esc(s.port || "")}. Python ${esc(s.python || "")}. Папка программы: ${esc(s.tool_dir || "")}.</p>
    </div>
  </section>`;
  view.querySelector(".page").addEventListener("click", onSettingsAction);
  view.querySelector(".page").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target.id === "slib") { e.preventDefault(); $('[data-act="lib-add"]').click(); }
  });
}

async function changeLibrary(body, btn, doneMsg) {
  busy(btn, true, "Сохраняю…");
  const r = await api("/api/settings", body);
  busy(btn, false);
  if (r.error) { toast(r.error, true); return false; }
  S.docs = null;
  await loadState();
  const block = $("#libBlock");
  if (block) block.innerHTML = libraryHTML(S.state);
  if (r.missing) toast(doneMsg + (r.note ? " " + r.note + "." : ""), true);   // индекс пока не обновится
  else toast(doneMsg + (r.note ? " " + r.note + "." : "") + " Обновите индекс, чтобы изменения учлись.");
  return true;
}

async function onSettingsAction(e) {
  const b = e.target.closest("button[data-act]");
  if (!b) return;
  const act = b.dataset.act;
  if (act === "lib-pick") {
    busy(b, true, "Выбор папки…");
    const lib = (S.state && S.state.library) || [];
    const r = await api("/api/pick", { kind: "folder", initial: lib[lib.length - 1] || "" });
    busy(b, false);
    if (r.error) toast(r.error, true);
    else if (r.path) await changeLibrary({ add: r.path }, b, "Папка добавлена.");
  } else if (act === "lib-manual") {
    const box = $("#libManual");
    box.hidden = !box.hidden;
    b.setAttribute("aria-expanded", String(!box.hidden));
    if (!box.hidden) $("#slib").focus();
  } else if (act === "lib-add") {
    const path = $("#slib").value.trim();
    if (!path) { toast("Впишите путь к папке", true); $("#slib").focus(); return; }
    await changeLibrary({ add: path }, b, "Папка добавлена.");
  } else if (act === "lib-remove") {
    const path = b.dataset.path;
    if (!confirm(`Убрать папку из списка?\n${path}\n\nСами файлы останутся на месте. Её документы уйдут из поиска после обновления индекса.`)) return;
    await changeLibrary({ remove: path }, b, "Папка убрана из списка.");
  } else if (act === "shortcut") {
    busy(b, true, "Создаю…");
    const r = await api("/api/shortcut", {});
    busy(b, false);
    $("#scOut").innerHTML = r.error ? `<p class="note">${esc(r.error)}</p>`
      : `<p>Ярлыки созданы:</p><ul>${r.created.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>`;
  } else if (["registry", "dictionary", "tables", "folder"].includes(act)) {
    const r = await api("/api/open", { what: act });
    if (r.error) toast(r.error, true);
  } else if (act === "quit") {
    if (!confirm("Завершить работу программы?")) return;
    const r = await api("/api/quit", {});
    if (r.error) { toast(r.error, true); return; }
    S.closed = true;
    view.innerHTML = `<div class="closed"><h2>Программа завершена</h2><p>Это окно можно закрыть. Чтобы снова начать работу, запустите ярлык «Поиск по НТД».</p></div>`;
    barStatus.textContent = "";
  }
}
