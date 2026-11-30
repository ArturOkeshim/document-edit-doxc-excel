const state = {
  package: { versions: [], active_version: null, files: [] },
  messages: [],
  job: null,
  chats: [],
  activeChat: null,
  maxChats: 5,
  pollTimer: null,
  tickTimer: null,
  startedAt: null,
  uploading: false,
  lastMode: "",
  pendingEvict: null,
};

function $(id) {
  return document.getElementById(id);
}

async function api(url, options = {}) {
  const res = await fetch(url, { credentials: "same-origin", ...options });
  const type = res.headers.get("content-type") || "";
  const isJson = type.includes("application/json");
  const data = isJson ? await res.json() : null;
  if (!res.ok) {
    const error = new Error(
      (data && (data.detail || data.message)) || "Ошибка запроса"
    );
    error.status = res.status;
    error.data = data;
    throw error;
  }
  if (isJson) {
    return data;
  }
  return res;
}

function chatMode() {
  const hasFiles = (state.package.files || []).length > 0;
  const status = (state.job && state.job.status) || "";
  if (!hasFiles) {
    return "empty";
  }
  if (status === "running") {
    return "running";
  }
  if (status === "waiting_question") {
    return "waiting";
  }
  if (status === "error") {
    return "error";
  }
  if (status === "done") {
    return "done";
  }
  return "ready";
}

function applyPackage(data) {
  state.package = data || { versions: [], active_version: null, files: [] };
  renderPackage();
  updateUiState();
}

function formatVersionTime(iso) {
  if (!iso) {
    return "";
  }
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) {
    return "";
  }
  const day = String(date.getDate()).padStart(2, "0");
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  return `${day}.${month} ${hours}:${minutes}`;
}

function versionTitle(item) {
  const time = formatVersionTime(item.created_at);
  return time ? `${item.id} · ${time}` : item.id;
}

function renderChats() {
  const box = $("chats");
  box.innerHTML = "";
  const items = state.chats || [];
  if (!items.length) {
    box.innerHTML = '<li class="empty">Пока нет чатов</li>';
    return;
  }
  for (const item of items) {
    const li = document.createElement("li");
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "chat-item" + (item.id === state.activeChat ? " active" : "");
    const title = document.createElement("span");
    title.className = "chat-item-title";
    title.textContent = item.title || "Чат";
    const meta = document.createElement("span");
    meta.className = "chat-item-meta";
    meta.textContent = formatVersionTime(item.last_active || item.created_at);
    btn.appendChild(title);
    btn.appendChild(meta);
    btn.addEventListener("click", () => switchChat(item.id));
    li.appendChild(btn);
    box.appendChild(li);
  }
}

function renderPackage() {
  const versions = $("versions");
  const files = $("files");
  const zipBtn = $("zip-btn");
  versions.innerHTML = "";
  files.innerHTML = "";

  const items = state.package.versions || [];
  if (!items.length) {
    versions.innerHTML = '<li class="empty">Пока нет загрузок</li>';
  } else {
    for (const item of items) {
      const li = document.createElement("li");
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "version" + (item.id === state.package.active_version ? " active" : "");
      btn.textContent = versionTitle(item);
      btn.addEventListener("click", () => setActive(item.id));
      li.appendChild(btn);
      versions.appendChild(li);
    }
  }

  const list = state.package.files || [];
  zipBtn.disabled = list.length === 0;
  if (!list.length) {
    files.innerHTML = '<li class="empty">Нет файлов в активной версии</li>';
    return;
  }
  const busy = chatMode() === "running";
  for (const name of list) {
    const li = document.createElement("li");
    li.className = "file-row";
    const link = document.createElement("a");
    link.href = `/api/package/file/${encodeURIComponent(name)}`;
    link.textContent = name;
    link.download = name;
    const del = document.createElement("button");
    del.type = "button";
    del.className = "file-delete";
    del.title = "Удалить файл";
    del.setAttribute("aria-label", "Удалить " + name);
    del.textContent = "×";
    del.disabled = busy;
    del.addEventListener("click", (event) => {
      event.preventDefault();
      event.stopPropagation();
      deleteFile(name);
    });
    li.appendChild(link);
    li.appendChild(del);
    files.appendChild(li);
  }
}

function renderMessages() {
  const box = $("messages");
  box.innerHTML = "";
  const items = (state.messages || []).filter((item) => item.role !== "progress");
  if (!items.length) {
    const el = document.createElement("div");
    el.className = "bubble system";
    el.textContent = "Загрузите пакет слева и напишите, что нужно изменить.";
    box.appendChild(el);
    return;
  }
  for (const item of items) {
    const el = document.createElement("div");
    const role = item.role || "system";
    el.className = "bubble " + role;
    el.textContent = item.text || "";
    box.appendChild(el);
  }
  box.scrollTop = box.scrollHeight;
}

function formatElapsed(ms) {
  const sec = Math.max(0, Math.floor(ms / 1000));
  const m = Math.floor(sec / 60);
  const s = sec % 60;
  return m ? `${m} мин ${s} с` : `${s} с`;
}

function renderProgress() {
  const panel = $("progress");
  const job = state.job;
  if (job && job.status === "running") {
    panel.classList.remove("hidden");
    if (!state.startedAt && job.started_at) {
      state.startedAt = Date.parse(job.started_at) || Date.now();
    }
    const elapsed = Date.now() - (state.startedAt || Date.now());
    $("progress-text").textContent = "Идёт правка — от вас сейчас ничего не нужно";
    $("progress-time").textContent = "прошло " + formatElapsed(elapsed);
    const ratio = Math.min(0.9, elapsed / 90000);
    $("progress-fill").style.width = Math.round(ratio * 100) + "%";
    const list = $("progress-events");
    list.innerHTML = "";
    const events = (job.events || []).slice(-8);
    for (const event of events) {
      const li = document.createElement("li");
      li.textContent = event.text;
      list.appendChild(li);
    }
    return;
  }
  panel.classList.add("hidden");
  if (!job || job.status !== "running") {
    state.startedAt = null;
  }
}

function updateStatusBanner() {
  const banner = $("status-banner");
  const mode = chatMode();
  const job = state.job || {};
  banner.className = "status-banner mode-" + mode;

  if (mode === "empty") {
    banner.textContent = "Сначала загрузите документы слева — потом можно писать правку.";
    return;
  }
  if (mode === "running") {
    banner.textContent = "Правка выполняется. Подождите: поле ввода сейчас недоступно.";
    return;
  }
  if (mode === "waiting") {
    banner.textContent =
      "Нужен ваш ответ — без него правка не продолжится. Напишите ответ ниже и нажмите «Ответить».";
    return;
  }
  if (mode === "error") {
    banner.textContent =
      "Правка остановилась с ошибкой. Можно попробовать снова или скачать «Отчёт об ошибке».";
    return;
  }
  if (mode === "done") {
    const version = job.result_version;
    banner.textContent = version
      ? `Готово: создана версия ${version}. Можно дать следующую правку или скачать файлы.`
      : "Готово. Можно дать следующую правку или начать новый чат.";
    return;
  }
  banner.textContent = "Можно писать правку. Ответ от вас сейчас не требуется.";
}

function updateComposer() {
  const input = $("input");
  const btn = $("send-btn");
  const mode = chatMode();
  const canType = mode === "ready" || mode === "waiting" || mode === "done" || mode === "error";
  input.disabled = !canType;
  btn.disabled = !canType;
  document.body.dataset.mode = mode;

  if (mode === "empty") {
    input.placeholder = "Сначала загрузите документы";
    btn.textContent = "Отправить";
  } else if (mode === "waiting") {
    input.placeholder = "Ваш ответ на уточнение…";
    btn.textContent = "Ответить";
  } else if (mode === "running") {
    input.placeholder = "Подождите, идёт правка…";
    btn.textContent = "Ждите…";
  } else {
    input.placeholder = "Например: замени покупателя на …";
    btn.textContent = "Отправить";
  }

  if (mode === "waiting" && state.lastMode !== "waiting") {
    input.focus();
  }
  state.lastMode = mode;
}

function updateUiState() {
  updateStatusBanner();
  updateComposer();
  renderProgress();
}

function applyChat(data) {
  if (data.package) {
    state.package = data.package;
  }
  if (Array.isArray(data.chats)) {
    state.chats = data.chats;
  }
  if (data.active_chat) {
    state.activeChat = data.active_chat;
  }
  if (data.max_chats) {
    state.maxChats = data.max_chats;
  }
  state.messages = data.messages || [];
  state.job = data.job || null;
  renderChats();
  renderPackage();
  renderMessages();
  updateUiState();
  const running = state.job && state.job.status === "running";
  if (running) {
    startPolling();
    startTick();
  } else {
    stopPolling();
    stopTick();
  }
}

function startPolling() {
  if (state.pollTimer) {
    return;
  }
  state.pollTimer = setInterval(async () => {
    try {
      const data = await api("/api/chat");
      applyChat(data);
    } catch (_) {
      /* ignore transient poll errors */
    }
  }, 1200);
}

function stopPolling() {
  if (state.pollTimer) {
    clearInterval(state.pollTimer);
    state.pollTimer = null;
  }
}

function startTick() {
  if (state.tickTimer) {
    return;
  }
  state.tickTimer = setInterval(() => {
    if (chatMode() === "running") {
      renderProgress();
    }
  }, 500);
}

function stopTick() {
  if (state.tickTimer) {
    clearInterval(state.tickTimer);
    state.tickTimer = null;
  }
}

function showConfirm(evict) {
  state.pendingEvict = evict;
  const title = (evict && evict.title) || "самый старый чат";
  $("confirm-text").textContent =
    `Уже есть ${state.maxChats} чатов. Если создать новый, будет удалён самый старый («${title}»). Продолжить?`;
  $("confirm-modal").classList.remove("hidden");
}

function hideConfirm() {
  state.pendingEvict = null;
  $("confirm-modal").classList.add("hidden");
}

async function setActive(versionId) {
  $("upload-status").textContent = "";
  try {
    const data = await api("/api/package/active", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ version: versionId }),
    });
    applyPackage(data);
  } catch (error) {
    $("upload-status").textContent = error.message;
  }
}

async function switchChat(chatId) {
  if (chatId === state.activeChat) {
    return;
  }
  $("upload-status").textContent = "";
  try {
    stopPolling();
    stopTick();
    const data = await api("/api/session/active", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ chat: chatId }),
    });
    state.startedAt = null;
    state.lastMode = "";
    $("input").value = "";
    applyChat(data);
  } catch (error) {
    $("upload-status").textContent = error.message;
  }
}

async function uploadSelectedFiles() {
  const input = $("file-input");
  const status = $("upload-status");
  const label = $("upload-label");
  if (!input.files || !input.files.length || state.uploading) {
    return;
  }
  if (chatMode() === "running") {
    status.textContent = "Дождитесь окончания правки";
    input.value = "";
    return;
  }
  const body = new FormData();
  for (const file of input.files) {
    body.append("files", file, file.name);
  }
  state.uploading = true;
  label.textContent = "Загрузка…";
  status.textContent = "";
  try {
    const data = await api("/api/package/upload", { method: "POST", body });
    applyPackage(data);
    status.textContent = "Пакет загружен";
  } catch (error) {
    status.textContent = error.message;
  } finally {
    input.value = "";
    state.uploading = false;
    label.textContent = "Выбрать файлы";
  }
}

async function deleteFile(name) {
  $("upload-status").textContent = "";
  try {
    const data = await api(`/api/package/file/${encodeURIComponent(name)}`, {
      method: "DELETE",
    });
    applyPackage(data);
  } catch (error) {
    $("upload-status").textContent = error.message;
  }
}

async function sendMessage(event) {
  event.preventDefault();
  const input = $("input");
  const text = input.value.trim();
  if (!text || input.disabled) {
    return;
  }
  input.value = "";
  $("send-btn").disabled = true;
  try {
    const data = await api("/api/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ message: text }),
    });
    state.startedAt = Date.now();
    applyChat(data);
  } catch (error) {
    const box = $("messages");
    const el = document.createElement("div");
    el.className = "bubble system";
    el.textContent = error.message;
    box.appendChild(el);
    updateUiState();
  }
}

async function createNewChat(confirm) {
  const btn = $("new-chat-btn");
  const status = $("upload-status");
  btn.disabled = true;
  status.textContent = "";
  try {
    stopPolling();
    stopTick();
    const data = await api("/api/session/new", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ confirm: !!confirm }),
    });
    hideConfirm();
    state.startedAt = null;
    state.uploading = false;
    state.lastMode = "";
    $("file-input").value = "";
    $("upload-label").textContent = "Выбрать файлы";
    $("input").value = "";
    applyChat(data);
  } catch (error) {
    if (error.status === 409 && error.data && error.data.need_confirm) {
      if (error.data.max_chats) {
        state.maxChats = error.data.max_chats;
      }
      showConfirm(error.data.evict);
      return;
    }
    status.textContent = error.message;
  } finally {
    btn.disabled = false;
  }
}

async function newChat() {
  await createNewChat(false);
}

$("file-input").addEventListener("change", uploadSelectedFiles);
$("zip-btn").addEventListener("click", () => {
  window.location.href = "/api/package/zip";
});
$("debug-report-btn").addEventListener("click", () => {
  window.location.href = "/api/debug-report";
});
$("new-chat-btn").addEventListener("click", newChat);
$("composer").addEventListener("submit", sendMessage);
$("confirm-cancel").addEventListener("click", hideConfirm);
$("confirm-ok").addEventListener("click", () => createNewChat(true));
$("confirm-modal").addEventListener("click", (event) => {
  if (event.target === $("confirm-modal")) {
    hideConfirm();
  }
});

api("/api/session")
  .then((data) => {
    applyChat(data);
  })
  .catch(() => {
    const box = $("messages");
    box.innerHTML = "";
    const el = document.createElement("div");
    el.className = "bubble system";
    el.textContent = "Не удалось подключиться к серверу. Обновите страницу.";
    box.appendChild(el);
    $("status-banner").textContent = "Нет связи с сервером. Обновите страницу.";
    $("status-banner").className = "status-banner mode-error";
  });
