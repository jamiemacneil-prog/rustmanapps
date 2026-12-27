// Made-up projects for trying the page without signing in: ?demo
// They come from web-demo/make.py in the pdf-camera project.
// Every source of projects (samples now, Google Drive and OneDrive next) offers these four functions.
const get = async path => {
  const r = await fetch("demo/" + path);
  if (!r.ok) throw new Error("The samples couldn't load.");
  return r;
};
export default {
  projects: async () => (await get("jobs.json")).json(),
  files: async project => project.files,
  blob: async file => (await get(file.id)).blob(),
  thumb: async file => "demo/" + file.id.replace(/\.\w+$/, "-small.jpg"),
};
