import { CLIENT_ID, FOLDER } from "./config.js";

const $ = id => document.getElementById(id);
const demo = new URLSearchParams(location.search).has("demo");
const audio = $("audio");
let meetings = [], current = null, view = "audio", token = null, audioUrl = null;

const el = (tag, text, cls) => {
  const e = document.createElement(tag);
  if (text != null) e.textContent = text;
  if (cls) e.className = cls;
  return e;
};
const clock = s => {
  s = Math.max(0, Math.floor(s || 0));
  const h = Math.floor(s / 3600), pad = n => String(n).padStart(2, "0");
  return (h ? h + ":" : "") + pad(Math.floor(s / 60) % 60) + ":" + pad(s % 60);
};
const fmt = (ms, o) => new Date(ms).toLocaleString(undefined, o);
const phoneName = c => c.name || c.notes?.title || "Meeting";
const who = c => c.edits.name || phoneName(c);
const when = c => fmt(c.start, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" });
const total = () => Number.isFinite(audio.duration) ? audio.duration : current?.seconds || 0;

/* ---------- Google Drive ---------- */

async function drive(path, params, method = "GET", body, type) {
  const headers = { Authorization: "Bearer " + token };
  if (type) headers["Content-Type"] = type;
  const r = await fetch("https://www.googleapis.com/" + (body ? "upload/" : "") + "drive/v3/" + path + "?" + new URLSearchParams(params),
    { method, headers, body, cache: "no-store" });
  if (r.status === 401) { signedOut("Your sign-in expired. Sign in again to continue."); throw new Error("signed out"); }
  if (!r.ok) throw new Error("Google Drive error " + r.status);
  return r;
}

async function listFiles(q) {
  const files = [];
  let pageToken;
  do {
    const p = { q, pageSize: 1000, fields: "nextPageToken,files(id,name)", orderBy: "name desc" };
    if (pageToken) p.pageToken = pageToken;
    const page = await (await drive("files", p)).json();
    files.push(...page.files);
    pageToken = page.nextPageToken;
  } while (pageToken);
  return files;
}

const FOLDERS = "mimeType='application/vnd.google-apps.folder' and trashed=false";

async function loadDrive() {
  // A phone and a tablet connected at the same moment could each make the folder, so read every one.
  return (await Promise.all((await listFiles(`name='${FOLDER}' and ${FOLDERS}`)).map(loadFolder))).flat();
}

async function loadFolder(folder) {
  const files = await listFiles(`'${folder.id}' in parents and trashed=false`);
  const sound = new Map(files.filter(f => f.name.endsWith(".m4a")).map(f => [f.name.slice(0, -4), f.id]));
  const edits = new Map(files.filter(f => f.name.endsWith(".edits")).map(f => [f.name.slice(0, -6), f.id]));
  const details = files.filter(f => f.name.endsWith(".json"));
  const out = [];
  const worker = async () => {
    for (let f; (f = details.shift());) {
      const c = await (await drive("files/" + f.id, { alt: "media" })).json();
      c.file = sound.get(f.name.slice(0, -5));
      c.parent = folder.id;
      c.editsFile = edits.get(c.id);
      c.edits = { marks: c.marks }; // highlights made on the phone during the meeting
      if (c.editsFile) try { c.edits = await readEdits(c.editsFile); } catch (e) { if (!(e instanceof SyntaxError)) throw e; }
      out.push(c);
    }
  };
  await Promise.all(Array.from({ length: 8 }, worker));
  return out;
}

/* ---------- Your changes: name, star, folder, tags and highlights ----------
   Kept in <id>.edits beside the recording, because the phone's backup replaces <id>.json. */

const clean = e => ({
  name: String(e?.name || ""), star: !!e?.star, folder: String(e?.folder || ""),
  tags: Array.isArray(e?.tags) ? e.tags.map(String) : [],
  // Highlights made on the phone have only a time, so the time serves as their id.
  marks: Array.isArray(e?.marks) ? e.marks.filter(m => m && Number.isFinite(m.t)).map(m => ({ id: String(m.id ?? "at-" + m.t), t: m.t, text: String(m.text || ""), tag: String(m.tag || "") })) : [],
});
const readEdits = async id => clean(await (await drive("files/" + id, { alt: "media" })).json());

let held = []; // recordings whose changes were still unsaved when the sign-in expired
const unsaved = () => [...held, ...meetings].filter(c => c.pending.length);

/** Makes a change on screen now and saves it. A change may be applied twice, so it must be safe to repeat. */
function change(c, fn) {
  fn(c.edits);
  if (!demo) c.pending.push(fn);
  drawList(); drawHead();
  const top = $("view").scrollTop;
  drawView(); tick();
  $("view").scrollTop = top;
  save(c);
}

function save(c) {
  if (demo) return note("These are samples, so changes aren't saved.");
  return c.saving ||= write(c).finally(() => { c.saving = null; });
}

async function write(c) {
  note("Saving…");
  try {
    while (c.pending.length) {
      const batch = c.pending.slice(), name = c.id + ".edits";
      if (!c.editsFile) c.editsFile = (await listFiles(`name='${name}' and '${c.parent}' in parents and trashed=false`))[0]?.id;
      // Start from what Drive has now, so changes made on another device are kept.
      const e = c.editsFile ? await readEdits(c.editsFile) : clean({ marks: c.marks });
      batch.forEach(fn => fn(e));
      const text = JSON.stringify(e);
      if (c.editsFile) await drive("files/" + c.editsFile, { uploadType: "media" }, "PATCH", text, "application/json");
      else {
        const part = t => `--edison-part\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${t}\r\n`;
        const meta = JSON.stringify({ name, parents: [c.parent], mimeType: "application/json" });
        c.editsFile = (await (await drive("files", { uploadType: "multipart", fields: "id" }, "POST",
          part(meta) + part(text) + "--edison-part--", "multipart/related; boundary=edison-part")).json()).id;
      }
      c.pending.splice(0, batch.length);
      c.pending.forEach(fn => fn(e));
      c.edits = e;
    }
    note(unsaved().length ? "Saving…" : "Saved");
  } catch (e) {
    if (token) note("Couldn't save your changes. " + e.message, true);
  }
}

function note(text, retry) {
  const box = $("status");
  box.replaceChildren(text);
  if (retry) {
    const b = el("button", "Try again", "quiet");
    b.onclick = () => unsaved().forEach(save);
    box.append(b);
  }
}

function signIn() {
  if (!CLIENT_ID) return say("Google sign-in isn't set up yet.");
  if (!window.google) return say("Google sign-in couldn't load. Check your connection and reload.");
  google.accounts.oauth2.initTokenClient({
    client_id: CLIENT_ID,
    scope: "https://www.googleapis.com/auth/drive.file",
    callback: r => { if (r.access_token) { token = r.access_token; start(); } else say("Sign-in was cancelled."); },
    error_callback: () => say("Sign-in was cancelled."),
  }).requestAccessToken({ prompt: "" });
}
const say = t => { $("message").textContent = t; };

function signedOut(text) {
  held = unsaved();
  if (held.length) text += " Your last changes will be saved then.";
  token = null; meetings = []; current = null; note("");
  for (const d of document.querySelectorAll("dialog[open]")) d.close();
  audio.pause(); audio.removeAttribute("src");
  if (audioUrl) URL.revokeObjectURL(audioUrl);
  audioUrl = null;
  $("list").replaceChildren(); $("view").replaceChildren();
  $("main").hidden = $("account").hidden = true;
  $("welcome").hidden = false; $("signin").hidden = false;
  if (text) say(text);
}

async function start() {
  say("Loading your meetings…"); $("signin").hidden = true;
  try {
    meetings = (demo ? await (await import("./demo.js?v=20261225-3")).demoMeetings() : await loadDrive()).sort((a, b) => b.start - a.start);
  } catch (e) {
    if (token || demo) { say("Couldn't load your meetings. " + e.message); $("signin").hidden = false; }
    return;
  }
  for (const c of meetings) { c.edits = clean(c.edits); c.pending = []; }
  for (const old of held.splice(0)) {
    const c = meetings.find(c => c.id === old.id && c.parent === old.parent);
    if (!c) continue;
    c.pending = old.pending; c.pending.forEach(fn => fn(c.edits)); save(c);
  }
  if (!meetings.length) return say("Nothing backed up yet. In the Edison Minutes app, open Settings and connect Google Drive. Your meetings are copied there each night.");
  $("welcome").hidden = true; $("main").hidden = false; $("account").hidden = demo;
  $("filter").value = "all";
  drawList();
  if (matchMedia("(min-width: 761px)").matches) open(meetings[0]);
}

/* ---------- List ---------- */

const names = list => [...new Set(list.filter(Boolean))].sort((a, b) => a.localeCompare(b));
const folders = () => names(meetings.map(c => c.edits.folder));
const tagsOf = c => [...c.edits.tags, ...c.edits.marks.map(m => m.tag)];
const tags = () => names(meetings.flatMap(tagsOf));
const same = (list, v) => list.find(n => n.toLowerCase() === v.toLowerCase()) || v; // reuse the spelling already in use
const fill = (id, list) => $(id).replaceChildren(...list.map(n => { const o = el("option"); o.value = n; return o; }));

function drawFilter() {
  const box = $("filter"), was = box.value;
  const option = (text, value) => { const o = el("option", text); o.value = value; return o; };
  const group = (label, key, list) => {
    const g = el("optgroup"); g.label = label;
    g.append(...list.map(n => option(n, key + n)));
    return list.length ? [g] : [];
  };
  box.replaceChildren(option("All meetings", "all"), option("★ Starred", "star"), option("With highlights", "marks"),
    ...group("Folders", "folder:", folders()), ...group("Tags", "tag:", tags()));
  box.value = was;
  if (box.selectedIndex < 0) box.value = "all";
}

function passes(c) {
  const f = $("filter").value, e = c.edits;
  return f === "star" ? e.star : f === "marks" ? e.marks.length > 0 : f.startsWith("folder:") ? e.folder === f.slice(7)
    : f.startsWith("tag:") ? tagsOf(c).includes(f.slice(4)) : true;
}

function drawList() {
  drawFilter();
  const words = $("search").value.toLowerCase().split(/\s+/).filter(Boolean);
  const list = $("list");
  list.replaceChildren();
  let month = null;
  for (const c of meetings) {
    if (!passes(c)) continue;
    const lines = [...c.edits.marks.map(m => [m.text, m.tag && "#" + m.tag].filter(Boolean).join(" ")), ...notesOf(c).flatMap(n => n.points), ...(c.transcript || []).map(l => l.text)];
    const hay = [who(c), phoneName(c), c.edits.folder, ...c.edits.tags, when(c), ...lines].join("\n").toLowerCase();
    if (!words.every(w => hay.includes(w))) continue;
    const m = fmt(c.start, { month: "long", year: "numeric" });
    if (m !== month) list.append(el("h3", month = m));
    const b = el("button");
    const row = el("span");
    row.append(el("i", when(c)), el("i", clock(c.seconds)));
    row.querySelectorAll("i").forEach(i => { i.style.fontStyle = "normal"; });
    b.append(el("strong", (c.edits.star ? "★ " : "") + who(c)), row);
    const labels = [c.edits.folder && "📁 " + c.edits.folder, ...c.edits.tags.map(t => "#" + t)].filter(Boolean);
    if (labels.length) b.append(el("small", labels.join("  ")));
    const hit = words.length && lines.find(t => words.some(w => t.toLowerCase().includes(w)));
    if (hit) b.append(el("small", hit));
    b.setAttribute("aria-current", c === current);
    b.onclick = () => open(c);
    list.append(b);
  }
  if (!list.children.length) list.append(el("p", words.length || $("filter").value !== "all" ? "Nothing matches." : "No meetings yet."));
}

/* ---------- One meeting ---------- */

/** What Claude wrote, in parts: the summary first, then the lists that have something in them. */
function notesOf(c) {
  const n = c.notes;
  if (!n) return [];
  return [["", [n.summary]], ["Decisions", n.decisions], ["To do", n.to_do], ["Key points", n.key_points]]
    .map(([title, points]) => ({ title, points: (points || []).filter(Boolean) })).filter(p => p.points.length);
}

/** The name, star, folder and tags above the recording. */
function drawHead() {
  const c = current;
  if (!c) return;
  $("who").textContent = who(c);
  $("star").textContent = c.edits.star ? "★" : "☆";
  $("star").setAttribute("aria-pressed", c.edits.star);
  const chip = (text, value) => {
    const b = el("button", text, "quiet");
    b.onclick = () => { $("filter").value = value; drawList(); $("main").classList.remove("open"); };
    return b;
  };
  $("chips").replaceChildren(...(c.edits.folder ? [chip("📁 " + c.edits.folder, "folder:" + c.edits.folder)] : []),
    ...c.edits.tags.map(t => chip("#" + t, "tag:" + t)));
}

async function open(c) {
  current = c;
  audio.pause(); audio.removeAttribute("src"); audio.load();
  if (audioUrl) URL.revokeObjectURL(audioUrl);
  audioUrl = null;
  $("main").classList.add("open");
  $("when").textContent = fmt(c.start, { dateStyle: "long", timeStyle: "short" });
  $("play").disabled = $("download").disabled = $("mark").disabled = true;
  drawHead(); drawList(); drawView(); tick();
  try {
    if (!c.blob) {
      if (!c.file) throw new Error(demo ? "The sample sound couldn't load." : "The audio file isn't in Drive.");
      c.blob = await (await drive("files/" + c.file, { alt: "media" })).blob();
    }
    if (current !== c) return;
    if (!c.levels?.length) measure(c);
    audio.src = audioUrl = URL.createObjectURL(c.blob);
    audio.playbackRate = speeds[speed];
    $("play").disabled = $("download").disabled = $("mark").disabled = false;
  } catch (e) {
    if (current === c) $("when").textContent += " · " + e.message;
  }
}

/** The iPhone and iPad app doesn't save the shape of the sound, so it is worked out here from the recording. */
async function measure(c) {
  try {
    const sound = (await new OfflineAudioContext(1, 1, 8000).decodeAudioData(await c.blob.arrayBuffer())).getChannelData(0);
    const n = Math.min(2000, Math.ceil(sound.length / 2000)), step = sound.length / n, peaks = [];
    for (let i = 0; i < n; i++) {
      let top = 0;
      for (let k = Math.floor(i * step), end = Math.floor((i + 1) * step); k < end; k++) top = Math.max(top, Math.abs(sound[k]));
      peaks.push(top);
    }
    const most = peaks.reduce((a, b) => Math.max(a, b), 0.01);
    c.levels = peaks.map(p => Math.round(100 * p / most));
    if (current === c) drawWave();
  } catch (e) { console.warn("couldn't draw the sound", e); } // it still plays
}

const lineAt = t => (current.transcript || []).findLast(l => l.t <= t + 0.05);

/** Marks a moment, and asks for its name and tag if wanted. */
function addMark(t, ask) {
  const m = { id: crypto.randomUUID(), t: Math.round(t * 10) / 10, text: "", tag: "" };
  change(current, e => {
    if (e.marks.some(x => x.id === m.id)) return;
    e.marks.push({ ...m });
    e.marks.sort((a, b) => a.t - b.t);
  });
  if (ask) editMark(m.id, true);
}

const removeMark = (c, id) => change(c, e => { e.marks = e.marks.filter(m => m.id !== id); });

/** The pop-up that names, tags or removes a highlight. */
function editMark(id, isNew) {
  const c = current, m = c.edits.marks.find(m => m.id === id), box = $("marker"), f = box.querySelector("form");
  if (!m) return;
  box.querySelector("h2").textContent = "Highlight at " + clock(m.t);
  $("said").textContent = lineAt(m.t)?.text || "";
  f.name.value = m.text; f.tag.value = m.tag;
  fill("marktags", tags());
  $("later").textContent = isNew ? "Not now" : "Cancel";
  $("later").onclick = () => box.close();
  $("unmark").onclick = () => { box.close(); removeMark(c, id); };
  f.onsubmit = () => {
    const text = f.name.value.trim(), tag = same(tags(), f.tag.value.trim().replace(/^#+/, ""));
    if (text !== m.text || tag !== m.tag) change(c, e => { const x = e.marks.find(x => x.id === id); if (x) Object.assign(x, { text, tag }); });
  };
  box.showModal();
  f.name.select();
}

function drawMarks(box) {
  const c = current;
  for (const { id, t, text, tag } of c.edits.marks) {
    const row = el("div", null, "mark"), go = el("button", clock(t), "quiet"), name = el("button", text || "Add a name", "name"), x = el("button", "✕", "quiet");
    go.setAttribute("aria-label", "Play from " + clock(t));
    go.onclick = () => { seek(t); if (audio.src) audio.play(); };
    name.classList.toggle("empty", !text);
    if (tag) name.append(el("i", "#" + tag));
    name.onclick = () => editMark(id);
    x.setAttribute("aria-label", "Remove highlight at " + clock(t));
    x.onclick = () => removeMark(c, id);
    row.append(go, name, x);
    const said = lineAt(t);
    if (said) row.append(el("small", said.text));
    box.append(row);
  }
  if (!c.edits.marks.length) box.append(el("p", "No highlights yet. Press Highlight while you listen, or click the sound wave, to mark a moment."));
}

function drawView() {
  document.querySelectorAll("[data-view]").forEach(b => b.setAttribute("aria-pressed", b.dataset.view === view));
  const box = $("view");
  box.replaceChildren();
  if (!current) return;
  if (view === "audio") {
    const cv = el("canvas");
    // A click on a yellow line or its ball opens it; anywhere else adds a new one.
    cv.onclick = e => {
      const far = m => Math.abs(markX(m, cv.clientWidth) - e.offsetX);
      const near = current.edits.marks.toSorted((a, b) => far(a) - far(b))[0];
      if (near && far(near) <= (e.offsetY < 28 ? 16 : 5)) editMark(near.id);
      else addMark(total() * e.offsetX / cv.clientWidth);
    };
    box.append(cv);
    drawWave();
  } else if (view === "transcript") {
    const all = current.transcript || [];
    for (const [i, l] of all.entries()) {
      const row = el("div", null, "said"), h = el("button", null, "quiet");
      const on = current.edits.marks.find(m => m.t >= l.t - 0.05 && m.t < (all[i + 1]?.t ?? Infinity) - 0.05);
      row.classList.toggle("marked", !!on);
      h.textContent = on ? "Highlighted" : "Highlight";
      h.onclick = () => on ? editMark(on.id) : addMark(l.t, true);
      const b = el("button", null, "line");
      b.append(el("time", clock(l.t)), el("span", l.text));
      b.onclick = () => seek(l.t);
      row.append(b, h);
      box.append(row);
    }
    if (!box.children.length) box.append(el("p", "No transcript yet."));
  } else if (view === "marks") drawMarks(box);
  else {
    for (const { title, points } of notesOf(current)) {
      if (!title) { box.append(el("p", points[0])); continue; }
      const list = el("ul");
      list.append(...points.map(p => el("li", p)));
      box.append(el("h3", title), list);
    }
    if (!box.children.length) box.append(el("p", "No summary yet."));
  }
}

const markX = (m, w) => Math.min(w - 8, Math.max(8, w * m.t / (total() || 1)));

function drawWave() {
  const cv = $("view").querySelector("canvas");
  if (!cv) return;
  const r = devicePixelRatio || 1, w = cv.clientWidth, h = cv.clientHeight;
  cv.width = w * r; cv.height = h * r;
  const g = cv.getContext("2d"), src = current.levels || [], n = Math.max(1, Math.floor(w / 7));
  g.scale(r, r); g.lineWidth = 3; g.lineCap = "round";
  const at = total() ? audio.currentTime / total() : 0;
  for (let i = 0; i < n; i++) {
    const a = Math.floor(i * src.length / n), b = Math.max(a + 1, Math.floor((i + 1) * src.length / n));
    const v = Math.max(0, ...src.slice(a, b)) / 100 * Math.min(h * 0.7, 320) / 2 + 1;
    g.strokeStyle = i / n < at ? "#ffc247" : "#7d8791";
    g.beginPath(); g.moveTo(i * 7 + 3, h / 2 - v); g.lineTo(i * 7 + 3, h / 2 + v); g.stroke();
  }
  g.fillStyle = "#f3f1ec";
  g.font = "14px system-ui, sans-serif"; g.textBaseline = "middle";
  const marks = current.edits.marks;
  let used = 0; // how far right the previous line or its name reaches
  marks.forEach((m, i) => {
    const x = markX(m, w), room = (i + 1 < marks.length ? markX(marks[i + 1], w) - 9 : w) - x - 13;
    g.fillRect(x - 1, 0, 2, h); g.beginPath(); g.arc(x, 8, 7, 0, 7); g.fill();
    const name = m.text || (m.tag && "#" + m.tag), wide = g.measureText(name).width, left = x - 13 - used;
    const flip = wide > room && left > room, space = flip ? left : room;
    if (name && space > 24) {
      let s = name;
      while (s && g.measureText(s + (s === name ? "" : "…")).width > space) s = s.slice(0, -1);
      if (s !== name) s += "…";
      g.textAlign = flip ? "right" : "left";
      g.fillText(s, flip ? x - 13 : x + 13, 9);
      used = flip ? x + 9 : x + 13 + g.measureText(s).width;
    } else used = x + 9;
  });
}

function tick() {
  const t = audio.currentTime || 0, d = total();
  $("seek").max = d || 1; $("seek").value = t;
  $("now").textContent = clock(t); $("left").textContent = "-" + clock(d - t);
  $("play").textContent = audio.paused ? "▶" : "❚❚";
  $("play").setAttribute("aria-label", audio.paused ? "Play" : "Pause");
  if (view === "audio") drawWave();
  if (view === "transcript" && current?.transcript) {
    const i = current.transcript.findLastIndex(l => l.t <= t + 0.05);
    $("view").querySelectorAll(".line").forEach((b, k) => b.classList.toggle("on", k === i));
  }
}

const seek = t => { if (audio.src) { audio.currentTime = Math.min(Math.max(0, t), total()); tick(); } };
const speeds = [1, 1.25, 1.5, 2, 0.75];
let speed = 0;

for (const e of ["timeupdate", "play", "pause", "loadedmetadata", "ended"]) audio.addEventListener(e, tick);
new ResizeObserver(drawWave).observe($("view"));
$("play").onclick = () => audio.paused ? audio.play() : audio.pause();
$("rew").onclick = () => seek(audio.currentTime - 5);
$("fwd").onclick = () => seek(audio.currentTime + 10);
$("seek").oninput = e => seek(+e.target.value);
$("speed").onclick = () => {
  speed = (speed + 1) % speeds.length;
  audio.playbackRate = speeds[speed];
  $("speed").textContent = speeds[speed] + "×";
};
$("download").onclick = () => {
  const a = el("a");
  a.href = audioUrl; a.download = current.id + ".m4a"; a.click();
};
$("back").onclick = () => { audio.pause(); $("main").classList.remove("open"); };
$("search").oninput = $("filter").onchange = drawList;
$("mark").onclick = () => addMark(audio.currentTime, true);
$("star").onclick = () => { const on = !current.edits.star; change(current, e => { e.star = on; }); };
$("rename").onclick = () => {
  const c = current, f = $("edit").querySelector("form");
  fill("folders", folders());
  f.name.value = who(c); f.folder.value = c.edits.folder; f.tags.value = c.edits.tags.join(", ");
  $("used").textContent = tags().length ? "Tags you've used: " + tags().join(", ") : "";
  f.onsubmit = () => {
    const typed = f.name.value.trim(), name = typed === phoneName(c) ? "" : typed;
    const folder = same(folders(), f.folder.value.trim());
    const list = [...new Set(f.tags.value.split(",").map(t => t.trim().replace(/^#+/, "")).filter(Boolean).map(t => same(tags(), t)))];
    const newName = name !== c.edits.name, newFolder = folder !== c.edits.folder, newTags = list.join() !== c.edits.tags.join();
    if (newName || newFolder || newTags) change(c, e => {
      if (newName) e.name = name;
      if (newFolder) e.folder = folder;
      if (newTags) e.tags = [...list];
    });
  };
  $("edit").showModal();
  f.name.select();
};
$("who").onclick = () => $("rename").click();
$("cancel").onclick = () => $("edit").close();
addEventListener("beforeunload", e => { if (unsaved().length) e.preventDefault(); });
$("signin").onclick = signIn;
// Only forgets the token here: revoking it would also disconnect the phone's nightly backup.
$("account").onclick = async () => {
  await Promise.all(unsaved().map(save));
  if (token && !unsaved().length) signedOut("You're signed out.");
};
document.querySelectorAll("[data-view]").forEach(b => { b.onclick = () => { view = b.dataset.view; drawView(); tick(); }; });

$("welcome").hidden = false;
if (demo) start();
else {
  const s = el("script");
  s.src = "https://accounts.google.com/gsi/client"; s.async = true;
  document.head.append(s);
}
