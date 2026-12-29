import { GROUPS, describe, inOrder, split } from "./files.js?v=20261229b";
import { crewFolders, forgetFolder, readLink, saveFolder } from "./crew.js?v=20261229b";
import * as google from "./google.js?v=20261229b";
import * as microsoft from "./onedrive.js?v=20261229b";

const $ = id => document.getElementById(id);
const el = (tag, text, cls) => {
  const e = document.createElement(tag);
  if (text != null) e.textContent = text;
  if (cls) e.className = cls;
  return e;
};
const date = (d, o) => new Date(d).toLocaleDateString(undefined, o);
const size = n => n > 1e6 ? (n / 1e6).toFixed(1) + " MB" : Math.max(1, Math.round(n / 1000)) + " KB";
const KINDS = { image: "Photo", pdf: "PDF", docx: "Word", xlsx: "Excel" };
const small = matchMedia("(max-width: 760px)");

let source = null, projects = [], current = null, files = [], shown = false;

/* ---------- Projects ---------- */

async function start(from) {
  source = from;
  $("message").textContent = "Loading your projects…";
  $("signin").hidden = true;
  try {
    const found = await source.projects();
    if (source !== from) return;
    projects = found.map(p => ({ ...p, ...split(p.name) })).sort((a, b) => new Date(b.modified) - new Date(a.modified));
  } catch (e) {
    return signedOut(e.signedOut ? e.message : "Couldn't load your projects. " + e.message);
  }
  $("welcome").hidden = true;
  $("main").hidden = $("search").hidden = false;
  $("account").hidden = !source.signOut;
  $("add").hidden = !source.addCrew && source !== microsoft;
  notice(source.problems?.length ? "Some crew projects couldn't be opened. The folder may not be shared with this account any more." : wantCrew && source === google ? "Press Add crew projects, then pick the ones to see. Each new project needs to be picked once." : "");
  route();
}

/** Back to the sign-in screen, with nothing of the last account left on the page. */
function signedOut(text) {
  source?.signOut?.();
  source = current = null; projects = []; files = []; shown = false;
  if ($("viewer").open) $("viewer").close();
  history.replaceState(null, "", location.pathname + location.search);
  $("search").value = "";
  for (const id of ["list", "groups", "customer", "about"]) $(id).replaceChildren();
  freePictures();
  notice("");
  $("main").hidden = $("search").hidden = $("account").hidden = $("add").hidden = true;
  $("welcome").hidden = $("signin").hidden = false;
  $("message").textContent = text;
}

function drawList() {
  const words = $("search").value.toLowerCase().split(/\s+/).filter(Boolean);
  const list = $("list");
  list.replaceChildren();
  let month = null;
  for (const p of projects) {
    if (!words.every(w => (p.name + " " + (p.crew || "")).toLowerCase().includes(w))) continue;
    const m = date(p.modified, { month: "long", year: "numeric" });
    if (m !== month) list.append(el("h3", month = m));
    const b = el("button");
    b.append(el("strong", p.customer));
    if (p.address) b.append(el("span", p.address));
    if (p.crew) b.append(el("span", "From " + p.crew, "crew"));
    b.append(el("span", "Saved " + date(p.modified, { month: "short", day: "numeric" })));
    b.setAttribute("aria-current", p === current);
    b.onclick = () => { location.hash = p.id; };
    list.append(b);
  }
  if (!list.children.length) list.append(el("p", projects.length ? "No customer or address matches." : "No projects in this account yet. Save one from the app, press Add crew projects to see your crew's, or sign in with a different account."));
}

/** The address bar says which project is open, so the browser's Back button works. */
function route() {
  if (!source) return;
  $("project").hidden = !projects.length;
  if (!projects.length) return drawList();
  const p = projects.find(p => p.id === decodeURIComponent(location.hash.slice(1)));
  if ($("viewer").open) $("viewer").close();
  $("main").classList.toggle("open", !!p);
  if (p || !small.matches) open(p || projects[0]);
  else { current = null; drawList(); }
}

async function open(p) {
  current = p; files = []; shown = false; // licences and cheques are covered again each time
  drawList();
  $("customer").textContent = p.customer;
  $("about").textContent = "Loading…";
  $("groups").replaceChildren();
  $("folder").scrollTop = 0;
  freePictures();
  try {
    const found = (await source.files(p)).map(f => f.group ? f : describe(f)).filter(Boolean).sort(inOrder);
    if (current !== p) return;
    files = found;
    $("about").textContent = `${p.address ? p.address + ". " : ""}${p.crew ? "From " + p.crew + ". " : ""}Saved ${date(p.modified, { dateStyle: "long" })}, ${files.length === 1 ? "1 file" : files.length + " files"}.`;
    if (p.folder) {
      const a = el("a", "Open the folder in Google Drive");
      a.href = p.folder; a.target = "_blank"; a.rel = "noopener";
      $("about").append(" These are the photos and scans. PDFs, drawings and forms are in the folder. ", a);
    }
    drawGroups();
  } catch (e) {
    if (current !== p) return;
    if (e.signedOut) return signedOut(e.message);
    $("about").textContent = "Couldn't open this project. " + e.message;
  }
}

function drawGroups() {
  $("groups").replaceChildren();
  for (const { key, title } of GROUPS) {
    const own = files.filter(f => f.group === key);
    if (!own.length) continue;
    const box = el("section", null, "group"), head = el("h3", title);
    box.append(head);
    if (key === "private") {
      const b = el("button", shown ? "Hide" : "Show");
      b.onclick = () => { shown = !shown; drawGroups(); $("groups").querySelector("h3 button").focus(); };
      head.append(b);
    }
    if (key === "private" && !shown) box.append(el("p", "Covered so nobody nearby can read them. Press Show when you need them.", "covered"));
    else {
      const grid = el("div", null, "files");
      grid.append(...own.map(tile));
      box.append(grid);
    }
    $("groups").append(box);
  }
  if (!files.length) $("groups").append(el("p", "This project's folder has no photos or documents in it.", "group"));
}

// Crew projects from Google arrive as one file, so their pictures are already here
let pictures = [];
function freePictures() { pictures.forEach(u => URL.revokeObjectURL(u)); pictures = []; }

const picture = async (box, file) => {
  if (file.blob && !file.small) pictures.push(file.small = URL.createObjectURL(file.blob));
  const url = file.small || await source.thumb(file).catch(() => null);
  if (!url) return;
  const img = el("img");
  img.alt = "";
  img.referrerPolicy = "no-referrer";
  img.onload = () => box.replaceChildren(img);
  img.src = url;
};

function tile(file) {
  const b = el("button", null, "file"), box = el("span", KINDS[file.kind] || KINDS[file.ext], "thumb");
  b.append(box, el("b", file.title), el("i", `${KINDS[file.kind] || KINDS[file.ext]}, ${size(file.size)}`));
  b.onclick = () => view(file);
  picture(box, file);
  return b;
}

/* ---------- One file ---------- */

let viewing = null, url = null;
const order = () => GROUPS.flatMap(g => g.key === "private" && !shown ? [] : files.filter(f => f.group === g.key));

function clear() {
  $("stage").replaceChildren();
  if (url) URL.revokeObjectURL(url);
  url = null;
}

async function view(file) {
  viewing = file;
  clear();
  const all = order(), at = all.indexOf(file);
  $("title").textContent = file.note ? `${file.title} (${file.note})` : file.title;
  $("count").textContent = `${at + 1} of ${all.length}`;
  $("prev").disabled = at === 0;
  $("next").disabled = at === all.length - 1;
  $("print").disabled = $("download").disabled = true;
  $("print").hidden = file.kind === "office" || (file.kind === "pdf" && !inPage());
  $("stage").append(el("p", "Loading…"));
  if (!$("viewer").open) $("viewer").showModal();
  try {
    const blob = await source.blob(file);
    if (viewing !== file) return;
    url = URL.createObjectURL(blob);
    $("stage").replaceChildren(body(file));
    $("print").disabled = $("download").disabled = false;
  } catch (e) {
    if (viewing !== file) return;
    if (e.signedOut) return signedOut(e.message);
    $("stage").replaceChildren(el("p", "Couldn't open this file. " + e.message));
  }
}

// Phones show only the first page of a PDF inside a web page, so there it opens on its own.
const inPage = () => navigator.pdfViewerEnabled && !small.matches && !matchMedia("(pointer: coarse)").matches;

function body(file) {
  if (file.kind === "image") {
    const img = el("img");
    img.src = url; img.alt = file.title;
    return img;
  }
  if (file.kind === "pdf" && inPage()) {
    const frame = el("iframe");
    frame.src = url + "#navpanes=0&view=Fit"; frame.title = file.title;
    return frame;
  }
  const box = el("div", null, "open");
  if (file.kind === "pdf") {
    const pic = el("div"), a = el("a", "Open the PDF");
    picture(pic, file);
    a.href = url; a.target = "_blank";
    box.append(pic, a);
  } else box.append(el("p", `Download this file to open it in ${KINDS[file.ext]}.`));
  return box;
}

const step = by => { const f = order()[order().indexOf(viewing) + by]; if (f) view(f); };
$("prev").onclick = () => step(-1);
$("next").onclick = () => step(1);
$("close").onclick = () => $("viewer").close();
$("viewer").onclose = () => { viewing = null; clear(); };
$("viewer").onkeydown = e => { if (e.key === "ArrowLeft") step(-1); else if (e.key === "ArrowRight") step(1); };
$("download").onclick = () => {
  const a = el("a");
  a.href = url; a.download = viewing.name;
  a.click();
};
$("print").onclick = () => {
  const frame = $("stage").querySelector("iframe");
  if (!frame) return print();
  try { frame.contentWindow.focus(); frame.contentWindow.print(); } catch { window.open(url); } // Firefox: print from its own tab
};

$("search").oninput = drawList;
$("back").onclick = () => { location.hash = ""; };
onhashchange = () => { takeLink(); route(); };
small.onchange = route;
const SOURCES = { google, microsoft };
$("signin").onclick = async e => {
  const from = SOURCES[e.target.dataset.source];
  if (!from) return;
  try { await from.signIn(); } catch (err) { $("message").textContent = err.message; return; }
  start(from);
};
$("account").onclick = () => signedOut("You're signed out.");

/* ---------- Crew projects ---------- */

let wantCrew = false;
function notice(text) { $("notice").textContent = text; $("notice").hidden = !text; }

$("add").onclick = async () => {
  if (source === microsoft) { drawCrew(); $("crew").showModal(); return; }
  const from = source;
  $("add").disabled = true;
  try { if (await from.addCrew() && source === from) { wantCrew = false; await start(from); } }
  catch (e) { notice(e.message); }
  finally { $("add").disabled = false; }
};

function drawCrew() {
  $("crew-error").textContent = "";
  $("crew-list").replaceChildren(...crewFolders().map(f => {
    const row = el("p", f.name || "Crew folder"), b = el("button", "Remove");
    b.onclick = () => { forgetFolder(f); drawCrew(); start(microsoft); };
    row.append(b);
    return row;
  }));
}
$("crew-close").onclick = () => $("crew").close();
$("crew-add").onclick = async () => {
  const link = readLink($("crew-link").value);
  if (link?.cloud !== "microsoft") {
    $("crew-error").textContent = link ? "That link is for Google Drive. Sign out, then sign in with Google." : "That isn't a crew link. In the app, your crew member opens Settings, My Manager, and sends it to you.";
    return;
  }
  saveFolder({ drive: link.drive, item: link.item });
  $("crew-add").disabled = true;
  await microsoft.signIn(); // asks for the wider permission, and comes back here
};

/** Someone opened a link from their crew. */
function takeLink() {
  const link = readLink(location.hash);
  if (!link) return;
  history.replaceState(null, "", location.pathname + location.search);
  if (link.cloud === "microsoft") saveFolder({ drive: link.drive, item: link.item });
  wantCrew = true;
  const text = `Your crew shared projects with you. Sign in with the ${link.cloud === "google" ? "Google" : "Microsoft"} account they were shared with.`;
  if (source) signedOut(text); else $("message").textContent = text;
}

takeLink();
if (new URLSearchParams(location.search).has("demo")) start((await import("./demo.js?v=20261229b")).default);
else try { if (await microsoft.finishSignIn()) start(microsoft); } catch (e) { $("message").textContent = e.message; }
