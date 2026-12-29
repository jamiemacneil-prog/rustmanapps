// Reads projects from Google Drive. Only ever reads: every request here is a GET.
// The client ID is public by design; it only works from this site's address. It belongs to the same Google
// Cloud project as the phone apps, which is what lets this page see the files the app made, and no others.
const CLIENT_ID = "133012910218-asog1h6grvdmbdjcj7d52977gcbo812t.apps.googleusercontent.com";
import { PROJECT_FILE, unpack } from "./crew.js?v=20261229b";
// Google's file list for "Add crew projects". The key is public by design too: it only opens that list, only from this site.
const PICKER_KEY = "AIzaSyD2zMw4bwWcfbMWUulediOrAsh4mgVmE7k", PROJECT_NUMBER = "133012910218";
const FOLDER = "application/vnd.google-apps.folder";
let token = null;

export function signIn() {
  return new Promise((done, fail) => {
    if (!window.google) return fail(new Error("Google sign-in couldn't load. Check your connection and reload."));
    google.accounts.oauth2.initTokenClient({
      client_id: CLIENT_ID,
      scope: "https://www.googleapis.com/auth/drive.file",
      callback: r => {
        if (r.access_token && google.accounts.oauth2.hasGrantedAllScopes(r, "https://www.googleapis.com/auth/drive.file")) { token = r.access_token; done(); }
        else fail(new Error("Google didn't give this page access to your PDF Camera files. Sign in again and allow it."));
      },
      error_callback: () => fail(new Error("Sign-in was cancelled.")),
    }).requestAccessToken({ prompt: "" });
  });
}
export const signOut = () => { token = null; };

async function drive(path, params) {
  const r = await fetch("https://www.googleapis.com/drive/v3/" + path + "?" + new URLSearchParams(params),
    { headers: { Authorization: "Bearer " + token }, cache: "no-store" });
  if (r.status === 401) throw Object.assign(new Error("Your sign-in expired. Sign in again to continue."), { signedOut: true });
  if (!r.ok) throw new Error("Google Drive error " + r.status + ".");
  return r;
}

export async function projects() {
  const all = [];
  let pageToken;
  do {
    const p = { q: "trashed=false", pageSize: 1000, fields: "nextPageToken,files(id,name,parents,mimeType,size,modifiedTime,thumbnailLink,ownedByMe,owners(displayName,emailAddress))" };
    if (pageToken) p.pageToken = pageToken;
    const page = await (await drive("files", p)).json();
    all.push(...page.files);
    pageToken = page.nextPageToken;
  } while (pageToken);
  return group(all);
}

/** Puts each file in the project whose folder holds it. Rebate folders belong to the project around them. */
export function group(all) {
  const folders = new Map(all.filter(f => f.mimeType === FOLDER).map(f => [f.id, f])), found = new Map();
  for (const f of all) {
    if (f.mimeType === FOLDER) continue;
    if (f.ownedByMe === false) { // picked in "Add crew projects"
      if (f.mimeType !== PROJECT_FILE) continue;
      found.set(f.id, { id: f.id, name: f.name.replace(/ - Open in PDF Camera( \(\d+\))?\.pdfcamera$/i, ""), modified: f.modifiedTime, crew: f.owners?.[0]?.displayName || f.owners?.[0]?.emailAddress || "Crew",
        file: f.id, folder: f.parents?.[0] && "https://drive.google.com/drive/folders/" + encodeURIComponent(f.parents[0]) });
      continue;
    }
    let home = folders.get(f.parents?.[0]);
    const inside = [];
    while (home && /^(rebate|base boards)$/i.test(home.name) && folders.has(home.parents?.[0])) {
      inside.unshift(home.name);
      home = folders.get(home.parents[0]);
    }
    if (!home) continue;
    if (!found.has(home.id)) found.set(home.id, { id: home.id, name: home.name === "PDF Camera" ? "Not in a project folder" : home.name, modified: "", files: [] });
    const p = found.get(home.id);
    p.files.push({ id: f.id, name: f.name, folder: inside.join("/"), size: Number(f.size || 0), thumb: f.thumbnailLink });
    if (f.modifiedTime > p.modified) p.modified = f.modifiedTime;
  }
  return [...found.values()];
}

export const files = async project => project.file ? unpack(await (await drive("files/" + project.file, { alt: "media" })).text()) : project.files;
export const blob = async file => file.blob || (await drive("files/" + file.id, { alt: "media" })).blob();

/** Shows Google's list of the projects shared with this person. True when they picked some. */
export async function addCrew() {
  if (!window.google?.picker) await new Promise((done, fail) => {
    const s = document.createElement("script");
    s.src = "https://apis.google.com/js/api.js";
    s.onload = () => gapi.load("picker", { callback: done, onerror: fail });
    s.onerror = fail;
    document.head.append(s);
  }).catch(() => { throw new Error("Google's file list couldn't load. Check your connection."); });
  const { picker } = google;
  // No setOwnedByMe here: with it, Google leaves out everything inside a shared Team Projects folder.
  // Google's list has no tick boxes: a click picks one project, and a key held down picks more
  const more = matchMedia("(pointer: coarse)").matches ? "" : ` Hold ${/Mac/.test(navigator.platform) ? "Command" : "Ctrl"} to pick more.`;
  return new Promise(done => new picker.PickerBuilder()
    .addView(new picker.DocsView(picker.ViewId.DOCS).setMimeTypes(PROJECT_FILE).setMode(picker.DocsViewMode.LIST))
    .enableFeature(picker.Feature.MULTISELECT_ENABLED)
    .setTitle(`Click a project, then press Select.${more}`)
    .setOAuthToken(token).setDeveloperKey(PICKER_KEY).setAppId(PROJECT_NUMBER).setOrigin(location.origin)
    .setCallback(d => { if (d.action === picker.Action.PICKED) done(true); else if (d.action === picker.Action.CANCEL) done(false); })
    .build().setVisible(true));
}
export const thumb = async file => file.thumb?.replace(/=s\d+$/, "=s400");
