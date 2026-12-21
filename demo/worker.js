import { loadPyodide } from "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/pyodide.mjs";

const PYODIDE = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/";

const WHEELS = [
  "wheels/et_xmlfile-2.0.0-py3-none-any.whl",
  "wheels/openpyxl-3.1.5-py2.py3-none-any.whl",
  "wheels/pdfminer_six-20260107-py3-none-any.whl",
  "wheels/pdfplumber-0.11.11-py3-none-any.whl",
];

let ready = null;

async function boot() {
  const t0 = performance.now();
  postMessage({ type: "status", key: "loading" });
  const py = await loadPyodide({ indexURL: PYODIDE });
  await py.loadPackage(["numpy", "pillow", "cryptography", "charset-normalizer"]);
  await py.loadPackage(WHEELS.map((w) => new URL(w, self.location.href).href));
  for (const name of ["pdf2xlsx.py", "run.py"]) {
    const src = await (await fetch(name + self.location.search)).text();
    py.FS.writeFile("/home/pyodide/" + name, src);
  }
  py.runPython("import sys; sys.path.insert(0, '/home/pyodide'); import run");
  postMessage({ type: "ready", seconds: (performance.now() - t0) / 1000 });
  return py;
}

self.onmessage = async (e) => {
  const msg = e.data;
  try {
    ready = ready || boot();
    const py = await ready;
    if (msg.type === "boot") return;
    if (msg.type === "count") {
      py.FS.writeFile("/tmp/in.pdf", new Uint8Array(msg.bytes));
      const n = py.runPython("run.page_count('/tmp/in.pdf')");
      postMessage({ type: "count", pages: n });
    } else if (msg.type === "scans") {
      py.globals.set("ARGS", py.toPy([msg.pages || ""]));
      const found = JSON.parse(py.runPython("run.scan_images('/tmp/in.pdf', ARGS[0])"));
      const images = found.pages.map((p) => py.FS.readFile(`/tmp/scan-${p}.png`));
      postMessage({ type: "scans", ...found, images }, images.map((b) => b.buffer));
    } else if (msg.type === "convert") {
      const t0 = performance.now();
      py.globals.set("ARGS", py.toPy([msg.pages || "", !!msg.singleSheet, !!msg.unruled, msg.words ? JSON.stringify(msg.words) : ""]));
      const out = py.runPython("run.convert('/tmp/in.pdf', '/tmp/out.xlsx', ARGS[0], ARGS[1], ARGS[2], ARGS[3])");
      const bytes = py.FS.readFile("/tmp/out.xlsx");
      postMessage({ type: "done", result: JSON.parse(out), bytes, seconds: (performance.now() - t0) / 1000 }, [bytes.buffer]);
    }
  } catch (err) {
    postMessage({ type: "error", message: String(err && err.message || err).split("\n").slice(-3).join("\n") });
  }
};
