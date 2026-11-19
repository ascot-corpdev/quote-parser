// Runs Python (Pyodide) off the main thread so the page stays responsive.
// Everything happens in this browser tab: no file is sent anywhere.
importScripts("pyodide/pyodide.js");

const BASE = new URL("./", self.location).href;
const WHEELS = [
  "wheels/pdfminer_six-20260107-py3-none-any.whl",
  "wheels/pdfplumber-0.11.10-py3-none-any.whl",
  "wheels/et_xmlfile-2.0.0-py3-none-any.whl",
  "wheels/openpyxl-3.1.5-py2.py3-none-any.whl",
].map((w) => BASE + w);

const status = (text) => postMessage({ type: "status", text });

const ready = (async () => {
  status("Loading Python...");
  const py = await loadPyodide({ indexURL: BASE + "pyodide/" });
  status("Loading PDF and Excel libraries...");
  await py.loadPackage(["cryptography", "charset-normalizer", "python-dateutil"], { messageCallback: () => {} });
  await py.loadPackage(WHEELS, { messageCallback: () => {} });
  for (const f of ["quote_parser.py", "web_runner.py"]) {
    const r = await fetch(BASE + f, { cache: "no-cache" });
    if (!r.ok) throw new Error(`Could not load ${f} (${r.status})`);
    py.FS.writeFile("/home/pyodide/" + f, await r.text());
  }
  py.runPython("import sys; sys.path.insert(0, '/home/pyodide'); import web_runner");
  return py;
})();

ready.then(
  () => postMessage({ type: "ready" }),
  (e) => postMessage({ type: "error", text: "Python failed to load: " + e.message })
);

function rmTree(py, dir) {
  try {
    for (const f of py.FS.readdir(dir)) if (f !== "." && f !== "..") py.FS.unlink(dir + "/" + f);
    py.FS.rmdir(dir);
  } catch (_) {}
}

onmessage = async (e) => {
  const { files, template, outname } = e.data;
  let py;
  try {
    py = await ready;
  } catch (err) {
    postMessage({ type: "error", text: "Python failed to load: " + err.message });
    return;
  }
  const dir = "/tmp/run";
  rmTree(py, dir);
  py.FS.mkdirTree(dir);
  try {
    const wr = py.pyimport("web_runner");
    wr.reset();
    const used = new Set();
    for (let i = 0; i < files.length; i++) {
      let name = files[i].name.replace(/[\/\\\x00]/g, "_");
      while (used.has(name.toLowerCase())) name = "_" + name;
      used.add(name.toLowerCase());
      py.FS.writeFile(`${dir}/${name}`, new Uint8Array(files[i].buf));
      postMessage({ type: "progress", done: i, total: files.length, text: `Reading ${i + 1} of ${files.length}: ${name}` });
      const r = JSON.parse(wr.add_letter(`${dir}/${name}`));
      postMessage({ type: "letter", ...r });
    }
    let tplPath = "";
    if (template) {
      tplPath = `${dir}/template${template.name.toLowerCase().endsWith(".xlsm") ? ".xlsm" : ".xlsx"}`;
      py.FS.writeFile(tplPath, new Uint8Array(template.buf));
    }
    postMessage({ type: "progress", done: files.length, total: files.length, text: "Building the tower and workbook..." });
    const res = JSON.parse(wr.finish(dir, tplPath, outname || ""));
    const bytes = py.FS.readFile(res.out_path);
    postMessage({ type: "done", result: res, bytes }, [bytes.buffer]);
  } catch (err) {
    postMessage({ type: "error", text: "The parser stopped: " + (err.message || err).toString().split("\n").slice(-3).join(" ") });
  } finally {
    rmTree(py, dir);
  }
};
