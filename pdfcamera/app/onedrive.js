// Reads projects from OneDrive. Only ever reads: every request to OneDrive is a GET. It asks Microsoft for Files.Read, or
// Files.Read.All (also files shared with the person) once they have added a crew folder.
// The client ID is public by design; Microsoft only sends sign-ins back to this page's address.
const CLIENT_ID = "1f70ee06-b51c-4938-913d-02432a336958";
import { crewFolders, saveFolder } from "./crew.js?v=20261229b";
const LOGIN = "https://login.microsoftonline.com/common/oauth2/v2.0/";
const scope = () => crewFolders().length ? "Files.Read.All" : "Files.Read";
const GRAPH = "https://graph.microsoft.com/v1.0/", MINE = "me/drive/";
const back = () => location.origin + location.pathname;
let token = null, withCrew = false;
export const problems = []; // crew folders that wouldn't open

const b64url = bytes => btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
const random = () => b64url(crypto.getRandomValues(new Uint8Array(32)));

/** Leaves for Microsoft's sign-in page, which comes back here with a one-time code. */
export async function signIn() {
  const verifier = random(), state = random();
  sessionStorage.setItem("ms-sign-in", JSON.stringify({ verifier, state }));
  const challenge = b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
  location.assign(LOGIN + "authorize?" + new URLSearchParams({ client_id: CLIENT_ID, response_type: "code", redirect_uri: back(),
    response_mode: "fragment", scope: scope(), state, code_challenge: challenge, code_challenge_method: "S256", prompt: "select_account" }));
  await new Promise(() => {}); // the page is leaving
}

/** True when this page load is the return from Microsoft and the sign-in worked. */
export async function finishSignIn() {
  const p = new URLSearchParams(location.hash.slice(1));
  if (!p.has("state") || !(p.has("code") || p.has("error"))) return false;
  const saved = JSON.parse(sessionStorage.getItem("ms-sign-in") || "null");
  sessionStorage.removeItem("ms-sign-in");
  history.replaceState(null, "", back());
  if (!saved || saved.state !== p.get("state")) throw new Error("That sign-in wasn't started from this page. Try again.");
  if (p.has("error")) {
    if (p.get("error") === "access_denied") throw new Error("Sign-in was cancelled.");
    throw new Error("Microsoft couldn't sign you in. " + (p.get("error_description") || "").split(/\r?\n/)[0]);
  }
  const r = await fetch(LOGIN + "token", { method: "POST", body: new URLSearchParams({ client_id: CLIENT_ID, grant_type: "authorization_code",
    code: p.get("code"), redirect_uri: back(), code_verifier: saved.verifier, scope: scope() }) });
  const t = await r.json();
  if (!t.access_token) throw new Error("Microsoft couldn't finish the sign-in. Try again.");
  token = t.access_token;
  withCrew = /Files\.Read\.All/i.test(t.scope || "");
  return true;
}
export const signOut = () => { token = null; withCrew = false; };

async function graph(url) {
  for (let tries = 0; ; tries++) {
    const r = await fetch(url, { headers: { Authorization: "Bearer " + token }, cache: "no-store" });
    if (r.status === 401) throw Object.assign(new Error("Your sign-in expired. Sign in again to continue."), { signedOut: true });
    if ((r.status === 429 || r.status === 503) && tries < 3) {
      await new Promise(done => setTimeout(done, 1000 * (Number(r.headers.get("Retry-After")) || 2)));
      continue;
    }
    if (!r.ok) throw Object.assign(new Error("OneDrive error " + r.status + "."), { status: r.status });
    return r.json();
  }
}

const crewBase = f => `drives/${encodeURIComponent(f.drive)}/`;

async function children(where, more = "") {
  const out = [];
  let url = GRAPH + where + "/children?$top=200" + more;
  while (url) {
    const page = await graph(url);
    out.push(...page.value);
    url = page["@odata.nextLink"];
  }
  return out;
}

const INSIDE = /^(rebate|base boards)$/i; // folders the app makes within a project
const LIST = "&$select=id,name,folder,lastModifiedDateTime";

/** Projects can sit in folders of the contractor's own, such as "01. Customers", so those are opened too. */
export async function projects() {
  const found = [], todo = [{ base: MINE, where: MINE + "root:/PDF%20Camera:", name: "Not in a project folder", depth: 0 }];
  problems.length = 0;
  if (withCrew) await Promise.all(crewFolders().map(async f => {
    const base = crewBase(f), where = base + "items/" + encodeURIComponent(f.item);
    try {
      const top = await graph(GRAPH + where + "?$select=id,name,createdBy");
      const crew = top.createdBy?.user?.displayName || f.name || "Crew";
      if (crew !== f.name) saveFolder({ ...f, name: crew });
      todo.push({ base, where, name: "Not in a project folder", depth: 0, crew });
    } catch (e) { if (e.signedOut) throw e; problems.push(f); }
  }));
  let busy = 0, failed = null;
  const one = async f => {
    let kids;
    try { kids = await children(f.where, LIST); }
    catch (e) { if (f.depth === 0 && e.status === 404) return; throw e; } // nothing saved here yet
    const own = kids.filter(k => !k.folder);
    if (own.length || (f.depth && kids.some(k => k.folder && INSIDE.test(k.name)))) {
      const modified = own.map(k => k.lastModifiedDateTime).sort().at(-1) || f.modified;
      found.push({ id: f.id || (f.crew ? "loose-" + f.where : "loose"), base: f.base, crew: f.crew, where: f.where, name: f.name, modified });
    }
    if (f.depth < 4) for (const k of kids) if (k.folder?.childCount && !k.name.startsWith(".") && !INSIDE.test(k.name))
      todo.push({ id: k.id, base: f.base, crew: f.crew, where: f.base + "items/" + k.id, name: k.name, modified: k.lastModifiedDateTime, depth: f.depth + 1 });
  };
  await new Promise(done => {
    const next = () => {
      while (busy < 6 && todo.length && !failed) {
        busy++;
        one(todo.shift()).catch(e => { failed ||= e; }).finally(() => { busy--; next(); });
      }
      if (!busy) done();
    };
    next();
  });
  if (failed) throw failed;
  return found;
}

export async function files(project, where = project.where, folder = "") {
  const kids = await children(where, "&$expand=thumbnails");
  const own = kids.filter(k => !k.folder).map(k => ({ id: k.id, name: k.name, folder, size: k.size || 0, base: project.base, thumb: k.thumbnails?.[0]?.large?.url }));
  const deeper = await Promise.all(kids.filter(k => k.folder && INSIDE.test(k.name)).map(k => files(project, project.base + "items/" + k.id, folder ? folder + "/" + k.name : k.name)));
  return [...own, ...deeper.flat()];
}
export async function blob(file) {
  const r = await fetch((await graph(GRAPH + file.base + "items/" + file.id))["@microsoft.graph.downloadUrl"]);
  if (!r.ok) throw new Error("OneDrive error " + r.status + ".");
  return r.blob();
}
export const thumb = async file => file.thumb;
