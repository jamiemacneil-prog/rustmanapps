// Crew projects: projects other people share with the person signed in, usually their manager.
//
// OneDrive: the crew member's "Team Projects" folder is opened by its address. The app sends that address in a link,
// "#crew=<drive>/<folder>", and this browser remembers it. It opens nothing for anyone the folder isn't shared with.
// Google Drive: this page may only open files the person picks in Google's own list, one per project. Each is the whole
// project in one file, "<name> - Open in PDF Camera.pdfcamera", made by the app (shared_open.js there).
const KEY = "crew-folders", ID = /^[\w!.$-]{1,200}$/;
export const PROJECT_FILE = "application/vnd.pdfcamera";

const read = () => { try { return JSON.parse(localStorage.getItem(KEY)) || []; } catch { return []; } };
const write = list => { try { localStorage.setItem(KEY, JSON.stringify(list)); } catch { /* private window: until it closes */ } };
let folders = read().filter(f => ID.test(f?.drive) && ID.test(f?.item));
export const crewFolders = () => folders;
export function saveFolder(f) {
  folders = [...folders.filter(o => o.drive !== f.drive || o.item !== f.item), f];
  write(folders);
}
export function forgetFolder(f) { folders = folders.filter(o => o.drive !== f.drive || o.item !== f.item); write(folders); }

/** What a link from the app stands for: { cloud: "google" } or { cloud: "microsoft", drive, item }, or null. */
export function readLink(text) {
  const m = String(text).trim().match(/#crew=([^\s&]+)$/);
  if (!m) return null;
  if (m[1] === "google") return { cloud: "google" };
  try {
    const [drive, item, more] = m[1].split("/").map(decodeURIComponent);
    return more === undefined && ID.test(drive) && ID.test(item) ? { cloud: "microsoft", drive, item } : null;
  } catch { return null; }
}

// What the app calls the pictures it keeps under a key (rebates and finance)
const NAMES = { driversLicence: "Driver's Licence", coSignerDriversLicence: "Co-Signer Driver's Licence", voidCheque: "Void Cheque" };
const words = k => NAMES[k] || k.replace(/([a-z])([A-Z0-9])/g, "$1 $2").replace(/^./, c => c.toUpperCase());

/** A picture in the project file. Someone else wrote the file, so only real JPEG, PNG and WebP pictures are taken. */
function picture(data) {
  const m = typeof data === "string" && data.match(/^data:image\/(jpeg|jpg|png|webp);base64,([A-Za-z0-9+/=\s]+)$/i);
  if (!m) return null;
  try { return new Blob([Uint8Array.from(atob(m[2]), c => c.charCodeAt(0))], { type: "image/" + m[1].toLowerCase().replace("jpg", "jpeg") }); }
  catch { return null; }
}

/** The project file as files for the page, in the same groups as a project folder (files.js). */
export function unpack(text) {
  let d;
  try { d = JSON.parse(text).data; } catch { /* told below */ }
  if (!d || typeof d !== "object") throw new Error("This project file is damaged.");
  const out = [], list = v => Array.isArray(v) ? v : [], own = v => v && typeof v === "object" ? Object.entries(v) : [];
  const text1 = v => typeof v === "string" ? v.trim() : "";
  const add = (group, title, data, marks, side = 0) => {
    const blob = picture(data);
    if (!blob) return;
    const ext = blob.type.slice(6).replace("jpeg", "jpg"), n = out.length;
    out.push({ id: "p" + n, name: `${title}.${ext}`.replace(/[\/\\:*?"<>|]/g, "-"), title, group, kind: "image", ext, order: n, side, size: blob.size, blob,
      note: list(marks).map(b => text1(b?.text)).filter(Boolean).join(", ") });
  };
  const count = { site: 0, done: 0, notes: 0 };
  list(d.imagesB64).forEach((pic, i) => {
    const note = list(d.imageNoteTexts)[i], group = note != null ? "notes" : list(d.imageStages)[i] === "completed" ? "done" : "site";
    const name = `${{ site: "Site Pics", done: "Completed Project", notes: "Note" }[group]} ${++count[group]}`, label = text1(list(d.imageLabels)[i]);
    add(group, label ? `${name}: ${label}` : name, pic, list(d.imageBubbles)[i]);
  });
  list(d.jobPairsB64).forEach((p, i) => { add("job", `Before ${i + 1}`, p?.before); add("job", `After ${i + 1}`, p?.after, null, 1); });
  list(d.scannedImagesB64).forEach((pic, i) => add("scans", text1(list(d.scannedImageLabels)[i]) || `Scan ${i + 1}`, pic, list(d.scannedImageBubbles)[i]));
  for (const [k, pic] of own(d.rebateB64)) add("rebate", words(k), pic, d.rebateBubbles?.[k]);
  for (const [k, pic] of own(d.bankDocsB64)) add("private", words(k), pic);
  return out;
}
