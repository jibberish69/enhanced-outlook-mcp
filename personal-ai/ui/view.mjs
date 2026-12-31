import { preview, MAX_SOURCE, DEADLINE_MINUTES } from "./preview.mjs";

const $ = (id) => document.getElementById(id);
const text = (id, value) => {
  $(id).textContent = value;
};
const show = (id, visible) => {
  $(id).hidden = !visible;
};
const ticket = location.hash === "#main" ? "" : location.hash.slice(1);
history.replaceState(null, "", "/");
const storeName = "personal-ai-tab";
let secret,
  state,
  task,
  busy = false,
  page = -1,
  refreshing = false,
  tick,
  poll,
  noticeTimeout;

function remember(value) {
  // Store only the random tab capability. Source and draft stay out of storage.
  try {
    if (value) sessionStorage.setItem(storeName, value);
    else if (sessionStorage.getItem(storeName) === secret)
      sessionStorage.removeItem(storeName);
  } catch {
    /* This tab can still work without reload recovery. */
  }
}
function notice(message) {
  clearTimeout(noticeTimeout);
  text("notice", message);
  noticeTimeout = setTimeout(() => text("notice", ""), 3500);
}
function warn(message = "") {
  text("error", message);
  show("error", !!message);
}
function end(heading, detail) {
  clearInterval(tick);
  clearInterval(poll);
  clearTimeout(noticeTimeout);
  remember(null);
  secret = state = undefined;
  for (const id of ["source", "draft"]) $(id).value = "";
  for (const id of [
    "pending-source",
    "returned-source",
    "prompt",
    "preview",
    "notice",
  ])
    text(id, "");
  $("approved").checked = $("checked").checked = false;
  $("confirm").close();
  show("page", false);
  show("session", false);
  show("offline", true);
  warn();
  text("offline-heading", heading);
  text("offline-detail", detail);
  $("offline-heading").focus();
}
function active() {
  if (!state) return false;
  if (state.expiresAt > Date.now()) return true;
  end(
    "This review expired",
    "The local request is no longer available. Start another review in your AI app.",
  );
  return false;
}

async function send(command, key = secret) {
  const response = await fetch("/review", {
    method: "POST",
    mode: "same-origin",
    // Firefox and WebKit can send a null Origin under no-referrer.
    // Allow the local page URL only for requests to this exact origin.
    referrerPolicy: "same-origin",
    credentials: "omit",
    redirect: "error",
    cache: "no-store",
    signal: AbortSignal.timeout(10000),
    headers: { "Content-Type": "application/json", "X-Review-Key": key },
    body: JSON.stringify(command),
  });
  const item = await response.json();
  if (!response.ok)
    throw Object.assign(new Error(item.error), { status: response.status });
  return item;
}
function updateTimer() {
  if (!active()) return;
  const seconds = Math.ceil((state.expiresAt - Date.now()) / 1000);
  text(
    "timer",
    Math.floor(seconds / 60) +
      ":" +
      String(seconds % 60).padStart(2, "0") +
      " left",
  );
  $("timer").classList.toggle("danger", seconds <= 60);
}

function changeTask(selected) {
  task = selected;
  if (state.product.presetsOnly) {
    $("choice").value = "0";
    $("source").value = task.example;
  }
  text("source-label", task.label);
  $("source").placeholder = "Paste or type the notes you want to use.";
  text(
    "consent-text",
    "I approve sharing this preview with " +
      state.clientName +
      " for “" +
      task.title +
      "”.",
  );
  updatePreview();
}
function updatePreview() {
  $("approved").checked = false;
  const input = $("source").value;
  const result = preview(input);
  text("counter", input.length.toLocaleString() + " / 12,000");
  text("preview", result.text ?? result.error);
  $("preview").classList.toggle("empty", !result.text);
  text("hidden-count", result.count ? result.count + " hidden" : "Preview");
  $("approved").disabled = !result.text || busy;
  $("share").disabled = true;
}
function onApprove() {
  $("share").disabled =
    busy || !$("approved").checked || !preview($("source").value).text;
}
function onCheck() {
  const ready = $("checked").checked && $("draft").value.trim().length > 0;
  $("copy-draft").disabled = $("download").disabled = !ready;
}
function initForm() {
  const p = state.product;
  document.title = p.name + " · Personal AI";
  document.documentElement.dataset.accent = p.accent;
  text("brand", p.name);
  text("area", p.area + " · Personal AI");
  text(
    "host",
    state.clientName === "your local AI app"
      ? "Connected locally"
      : "Connected to " + state.clientName,
  );
  text("privacy", p.privacy);
  if (p.presetsOnly) {
    $("source").readOnly = true;
    for (const id of ["example", "editor-row", "original"]) show(id, false);
    show("scenario", true);
    text(
      "hint",
      "Only these examples can be shared. Any text marked private is removed from the preview.",
    );
  }
  text("share", "Share with " + state.clientName);
  text(
    "handoff",
    "Paste this prompt into the same conversation in " +
      state.clientName +
      ". Approve the read and the draft submission. Keep this tab open.",
  );
  text("guidance", p.review);
  text(
    "lifetime",
    "A shared request and its draft expire together after " +
      DEADLINE_MINUTES +
      " minutes.",
  );
  for (const item of p.tasks) {
    const label = document.createElement("label"),
      radio = document.createElement("input");
    label.className = "task";
    radio.type = "radio";
    radio.name = "task";
    radio.value = item.id;
    radio.checked = item.id === state.taskId;
    radio.onchange = () => changeTask(item);
    const name = document.createElement("b"),
      desc = document.createElement("span"),
      group = document.createElement("span");
    name.textContent = item.title;
    desc.textContent = item.description;
    group.append(name, desc);
    label.append(radio, group);
    $("tasks").append(label);
  }
  show("offline", false);
  show("session", true);
  show("page", true);
}

function render(next) {
  const previous = state?.request;
  state = next;
  const request = state.request;
  const nextPage = !request ? 0 : request.draft === null ? 1 : 2;
  const switched = nextPage !== page || previous?.id !== request?.id;
  page = nextPage;
  const ids = ["prepare", "pending", "returned"];
  ids.forEach((id, i) => show(id, i === page));
  document.querySelectorAll("ol li").forEach((item, i) => {
    if (i === page) item.setAttribute("aria-current", "step");
    else item.removeAttribute("aria-current");
  });
  if (switched) {
    $("draft").value = $("source").value = "";
    $("approved").checked = $("checked").checked = false;
    for (const id of ["pending-source", "returned-source", "prompt", "preview"])
      text(id, "");
    document.querySelectorAll("details").forEach((el) => (el.open = false));
    task = state.product.tasks.find((item) => item.id === state.taskId);
    if (page === 0) {
      for (const r of document.querySelectorAll("#tasks input"))
        r.checked = r.value === task.id;
      changeTask(task);
    } else if (page === 1) {
      text("prompt", request.prompt);
      text("pending-source", request.source);
      text("pending-task", task.title);
    } else {
      text("returned-source", request.source);
      text("review-task", task.title);
      $("draft").value = request.draft;
      onCheck();
    }
    $(ids[page] + "-heading").focus();
  }
  if (page === 1)
    text(
      "activity",
      request.read
        ? "Your AI app read the preview. Waiting for its draft."
        : "Waiting for your AI app to read the preview.",
    );
  updateTimer();
}

async function refresh(userInitiated = false) {
  if (!active() || refreshing || busy || $("confirm").open || document.hidden)
    return;
  const snapshot = state;
  refreshing = true;
  try {
    const next = await send({ action: "view" });
    if (state !== snapshot || busy || $("confirm").open) return;
    if (
      next.revision !== state.revision ||
      next.request?.read !== state.request?.read
    )
      render(next);
    else if (userInitiated) notice("Still waiting for a draft.");
    warn();
  } catch (error) {
    if (state !== snapshot || busy) return;
    if (error.status === 410 || error.status === 403)
      end("Review closed", "Open a new review in your AI app.");
    else
      warn(
        "Can’t reach the local connector. Check that the AI app is still running.",
      );
  } finally {
    refreshing = false;
  }
}
async function change(action, data = {}) {
  if (!active() || busy) return;
  busy = true;
  warn();
  const revision = state.revision;
  const controls = [
    "close",
    "share",
    "cancel",
    "discard",
    "example",
    "private",
    "approved",
    "source",
    "choice",
    "tasks",
  ];
  const buttons = [
    ...controls.map($),
    ...document.querySelectorAll(
      "#tasks input, #returned button, #returned input, #returned textarea",
    ),
  ];
  for (const el of buttons) el.disabled = true;
  try {
    const next = await send({ action, revision, ...data });
    if (!state) return;
    if (next.closed)
      end(
        "Review closed",
        "The local link and request have been cleared. Your AI app may retain text it already read. Start a new review from that app.",
      );
    else render(next);
  } catch (err) {
    if (!state) return;
    if (err.status === 410 || err.status === 403)
      end("Review closed", "Start a new review from your AI app.");
    else if (err.status === 400) warn(err.message);
    else {
      try {
        const current = await send({ action: "view" });
        if (!state) return;
        render(current);
        warn("The review changed. Check its current state before continuing.");
      } catch {
        if (state)
          warn(
            "Could not confirm the change. Keep this tab open and check the local AI connection before trying again.",
          );
      }
    }
  } finally {
    busy = false;
    for (const el of buttons) el.disabled = false;
    if (state && page === 0) updatePreview();
    if (state && page === 2) onCheck();
  }
}
function confirmAction(title, description, button, accepted) {
  const dialog = $("confirm");
  text("confirm-title", title);
  text("confirm-text", description);
  text("confirm-yes", button);
  dialog.returnValue = "";
  dialog.onclose = () => {
    if (dialog.returnValue === "yes" && active()) accepted();
  };
  dialog.showModal();
}
async function copy(value) {
  if (!active()) return;
  try {
    await navigator.clipboard.writeText(value);
    notice("Copied to clipboard.");
  } catch {
    warn("Clipboard unavailable. Select the text and copy it manually.");
  }
}

$("source").oninput = updatePreview;
$("choice").onchange = () => {
  $("source").value =
    $("choice").value === "0" ? task.example : task.alternative;
  updatePreview();
};
$("approved").onchange = onApprove;
$("checked").onchange = onCheck;
$("draft").oninput = () => {
  $("checked").checked = false;
  onCheck();
};
$("example").onclick = () => {
  const fill = () => {
    $("source").value = task.example;
    updatePreview();
    $("source").focus();
  };
  if ($("source").value.trim())
    confirmAction(
      "Replace these notes?",
      "Your current notes will be removed from the editor.",
      "Use example",
      fill,
    );
  else fill();
};
$("private").onclick = () => {
  const box = $("source");
  const a = box.selectionStart,
    b = box.selectionEnd;
  if (b <= a) {
    notice("Select the part to hide first.");
    box.focus();
    return;
  }
  if (box.value.length + 19 > MAX_SOURCE) {
    warn("Shorten your notes before adding tags.");
    return;
  }
  box.setRangeText(
    "[PRIVATE]" + box.value.slice(a, b) + "[/PRIVATE]",
    a,
    b,
    "end",
  );
  box.focus();
  updatePreview();
};
$("share").onclick = () => {
  const result = preview($("source").value);
  if (
    !result.text ||
    result.text !== $("preview").textContent ||
    !$("approved").checked ||
    task.id !== document.querySelector("#tasks input:checked")?.value
  )
    return updatePreview();
  const index = Number($("choice").value);
  const preset = state.product.presetsOnly;
  if (preset && $("source").value !== [task.example, task.alternative][index])
    return changeTask(task);
  void change("share", {
    task: task.id,
    ...(preset ? { choice: index } : { text: result.text }),
    approved: true,
  });
};
$("copy-prompt").onclick = () => {
  if (state?.request) void copy(state.request.prompt);
};
$("refresh").onclick = () => refresh(true);
$("copy-draft").onclick = () => {
  if ($("checked").checked) void copy($("draft").value);
};
$("download").onclick = () => {
  if (!active() || !$("checked").checked || !$("draft").value.trim()) return;
  const link = document.createElement("a");
  const blob = new Blob([$("draft").value], {
    type: "text/plain;charset=utf-8",
  });
  link.href = URL.createObjectURL(blob);
  link.download = state.product.id + "-" + task.id + "-draft.txt";
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 30000);
};
$("close").onclick = () =>
  confirmAction(
    "Close this review?",
    "The request and any unsaved work will be cleared. Text already read by your AI app may remain there.",
    "Close review",
    () => change("close"),
  );
$("cancel").onclick = () =>
  confirmAction(
    "Cancel the request?",
    "This stops further reads and replies. Your AI app may retain any text it has already read.",
    "Cancel request",
    () => change("discard"),
  );
$("discard").onclick = () =>
  confirmAction(
    "Discard this draft?",
    "The shared text, response and edits will be cleared. Copy or save anything you need first.",
    "Discard draft",
    () => change("discard"),
  );
document.addEventListener("visibilitychange", () => {
  if (state && !document.hidden) void refresh();
});
window.addEventListener("pageshow", (event) => {
  if (event.persisted) location.reload();
});

async function start() {
  try {
    secret = ticket || sessionStorage.getItem(storeName);
    if (!secret) throw new Error();
    const next = await send({ action: ticket ? "pair" : "view" });
    if (ticket) {
      secret = next.browser;
      remember(secret);
      delete next.browser;
    }
    state = next;
    initForm();
    render(next);
    tick = setInterval(updateTimer, 1000);
    poll = setInterval(() => {
      if (page === 1) void refresh();
    }, 3000);
  } catch {
    end(
      "This link is unavailable",
      "Use the first tab you opened. A review link works once. If your session ended, ask the AI app for a new one.",
    );
  }
}
void start();
