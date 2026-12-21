import { loadPyodide } from "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/pyodide.mjs";

const PYODIDE = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/";
const WHEELS = ["../demo/wheels/et_xmlfile-2.0.0-py3-none-any.whl", "../demo/wheels/openpyxl-3.1.5-py2.py3-none-any.whl"];
const HOME = "/home/pyodide";
let ready = null;
let runNo = 0;

async function boot() {
  const t0 = performance.now();
  postMessage({ type: "status" });
  const py = await loadPyodide({ indexURL: PYODIDE });
  await py.loadPackage(WHEELS.map((w) => new URL(w, self.location.href).href));
  for (const name of ["xlmerge.py", "run.py"]) {
    py.FS.writeFile(`${HOME}/${name}`, await (await fetch(name + self.location.search)).text());
  }
  py.runPython(`import sys; sys.path.insert(0, '${HOME}'); import run`);
  postMessage({ type: "ready", seconds: (performance.now() - t0) / 1000 });
  return py;
}

self.onmessage = async (e) => {
  const msg = e.data;
  try {
    ready = ready || boot();
    const py = await ready;
    if (msg.type !== "merge") return;
    const t0 = performance.now();
    runNo += 1;
    const paths = msg.files.map((f, i) => {
      const dir = `/tmp/run${runNo}/${i}`;
      py.FS.mkdirTree(dir);
      py.FS.writeFile(`${dir}/${f.name}`, new Uint8Array(f.bytes));
      return `${dir}/${f.name}`;
    });
    py.globals.set("ARGS", py.toPy([paths, msg.rules || "", msg.dedupeOn || "", !!msg.noDedupe, msg.lang || "ko"]));
    const result = JSON.parse(py.runPython("run.merge_files(*ARGS)"));
    // An input error writes no workbook; send the message instead of reading a missing (or stale) file.
    if (result.error) return postMessage({ type: "done", result });
    const bytes = py.FS.readFile("/tmp/out.xlsx");
    postMessage({ type: "done", result, bytes, seconds: (performance.now() - t0) / 1000 }, [bytes.buffer]);
  } catch (err) {
    postMessage({ type: "error", message: String((err && err.message) || err).split("\n").slice(-3).join("\n") });
  }
};
