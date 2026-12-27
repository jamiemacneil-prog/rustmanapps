// Sorts a project's files into groups, from the names the PDF Camera x app gives them
// (buildProjectDocuments in the app's cloud.js): "<customer> - 01.2. - Site Pics.jpg".
export const GROUPS = [
  { key: "site", title: "Site Pics" }, { key: "job", title: "Before and After" }, { key: "done", title: "Completed Project" },
  { key: "notes", title: "Notes" }, { key: "scans", title: "Scans" }, { key: "rebate", title: "Rebate" },
  { key: "private", title: "Licence and cheque" }, { key: "other", title: "Other files" },
];
const NUMBERS = { "01": "site", "02": "private", "03": "private", "09": "scans", "10": "notes", "11": "job", "12": "done" };
const IMAGES = ["jpg", "jpeg", "png"];

/** Adds group, title, kind and sort order to a file. Returns null for files that aren't for people to see. */
export function describe(file) {
  const dot = file.name.lastIndexOf(".");
  if (file.name.startsWith(".") || dot < 1) return null;
  const ext = file.name.slice(dot + 1).toLowerCase(), base = file.name.slice(0, dot);
  const kind = IMAGES.includes(ext) ? "image" : ext === "pdf" ? "pdf" : ["docx", "xlsx"].includes(ext) ? "office" : null;
  if (!kind) return null;
  const m = base.match(/ - (\d+)\.(\d*)\.? - (.+)$/);
  let group = /^rebate(\/|$)/i.test(file.folder || "") ? "rebate" : m && NUMBERS[m[1]] || "other";
  if (group !== "rebate" && /licen[cs]e|void cheque|void check/i.test(m ? m[3] : base)) group = "private";
  let title = m ? m[3] : base.includes(" - ") ? base.slice(base.indexOf(" - ") + 3) : base;
  const numbered = (group === "site" || group === "done" || group === "scans") && m?.[2];
  if (numbered) title = title.replace(/^(Site Pics|Completed Project|Scan)/, "$1 " + m[2]);
  const order = m ? Number(m[1]) * 1000 + Number(m[2] || 0) : 1e9;
  return { ...file, group, title, kind, ext, order, side: /^After\b/.test(title) ? 1 : 0 };
}

export const inOrder = (a, b) => a.order - b.order || a.side - b.side || a.title.localeCompare(b.title, undefined, { numeric: true });

/** "Alex Carter - 12 Sample Street" -> customer and address */
export function split(name) {
  const at = name.indexOf(" - ");
  return at < 0 ? { customer: name, address: "" } : { customer: name.slice(0, at), address: name.slice(at + 3) };
}
