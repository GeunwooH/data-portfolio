const $ = (id) => document.getElementById(id);
const VERSION = new URL(document.currentScript.src).searchParams.get("v") || "";
const worker = new Worker(`worker.js?v=${VERSION}`, { type: "module" });
const EXAMPLE = ["pop-2022.csv", "pop-2023-cp949.csv", "pop-2024.csv"];
const ACCEPT = /\.(xlsx|xlsm|csv|tsv|txt)$/i;
const state = { files: [], engineReady: false, pending: null, url: null, fromExample: false };

const say = (text, isError = false) => {
  $("status").textContent = text;
  $("status").className = isError ? "err" : "";
};
const esc = (v) => String(v ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const fmt = (v) => (typeof v === "number" ? v.toLocaleString("en-US") : v);

worker.onmessage = (e) => {
  const m = e.data;
  if (m.type === "status") say("엔진을 내려받는 중입니다. 처음 한 번만 5~20초쯤 걸립니다… / Downloading the engine (first time only, 5-20 s)…");
  if (m.type === "ready") {
    state.engineReady = true;
    window.mergeBootSeconds = m.seconds;
    if (!state.pending) say(`엔진 준비 완료 (${m.seconds.toFixed(1)}초). 파일을 고르세요. / Ready (${m.seconds.toFixed(1)} s). Choose files.`);
  }
  if (m.type === "done") showResult(m);
  if (m.type === "error") fail(`합치지 못했습니다 / Merge failed: ${m.message.trim().split("\n").pop()}`);
};
worker.onerror = (e) => {
  e.preventDefault();
  fail(`엔진을 불러오지 못했습니다 / Could not load the engine: ${e.message || "네트워크를 확인해 주세요 / check your network"}`);
};
worker.postMessage({ type: "boot" });

function fail(text) {
  say(text, true);
  state.pending = null;
  $("go").disabled = !state.files.length;
  window.mergeLast = { error: text };
}

function renderFiles() {
  $("files").innerHTML = state.files
    .map((f, i) => `<li><span>${esc(f.name)} <span class="small">${(f.bytes.byteLength / 1024).toFixed(1)}KB</span></span><button type="button" class="x" data-rm="${i}" aria-label="${esc(f.name)} 빼기">×</button></li>`)
    .join("");
  $("go").disabled = !state.files.length;
}
$("files").addEventListener("click", (e) => {
  const i = e.target.dataset.rm;
  if (i !== undefined) {
    state.files.splice(Number(i), 1);
    renderFiles();
  }
});

async function addFiles(list) {
  const picked = [...list];
  const bad = picked.filter((f) => !ACCEPT.test(f.name));
  if (state.fromExample) {
    state.files = [];
    $("rules").value = "";
  }
  for (const f of picked.filter((f) => ACCEPT.test(f.name))) {
    state.files = state.files.filter((x) => x.name !== f.name);
    state.files.push({ name: f.name, bytes: await f.arrayBuffer() });
  }
  state.fromExample = false;
  renderFiles();
  if (bad.length) say(`엑셀·CSV가 아닌 파일은 뺐습니다 / Skipped non Excel/CSV files: ${bad.map((f) => f.name).join(", ")}`, true);
  else if (state.files.length) say(`파일 ${state.files.length}개를 골랐습니다. 합치기를 누르세요. / ${state.files.length} files chosen. Press merge.`);
}

$("file").addEventListener("change", () => addFiles($("file").files));
const drop = $("drop");
drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
drop.addEventListener("dragleave", () => drop.classList.remove("over"));
drop.addEventListener("drop", (e) => {
  e.preventDefault();
  drop.classList.remove("over");
  addFiles(e.dataTransfer.files);
});

for (const b of document.querySelectorAll("[data-example]")) {
  b.addEventListener("click", async () => {
    say("공개 예제 3개를 불러와 바로 합칩니다… / Loading the 3 sample files and merging…");
    const [files, rules] = await Promise.all([
      Promise.all(EXAMPLE.map(async (name) => ({ name, bytes: await (await fetch(`examples/${name}`)).arrayBuffer() }))),
      fetch("examples/rules.json").then((r) => r.text()),
    ]);
    state.files = files;
    $("rules").value = rules;
    $("rulesbox").open = true;
    $("dedupe").value = "";
    $("nodedupe").checked = false;
    renderFiles();
    state.fromExample = true;
    start();
  });
}

$("go").addEventListener("click", start);

function start() {
  const rules = $("rules").value.trim();
  if (rules) {
    try {
      JSON.parse(rules);
    } catch (err) {
      say(`규칙 JSON을 읽지 못했습니다 / Could not parse the rules JSON: ${err.message}`, true);
      return;
    }
  }
  $("go").disabled = true;
  $("result").hidden = true;
  say(state.engineReady ? "합치는 중입니다… / Merging…" : "엔진을 내려받는 중입니다. 준비되면 바로 이어서 합칩니다… / Downloading the engine; it will merge automatically…");
  state.pending = { type: "merge", files: state.files.map((f) => ({ name: f.name, bytes: f.bytes.slice(0) })), rules, dedupeOn: $("dedupe").value, noDedupe: $("nodedupe").checked };
  worker.postMessage(state.pending, state.pending.files.map((f) => f.bytes));
}

function table(rows, okCol) {
  const [head, ...body] = rows;
  return "<tr>" + head.map((h) => `<th>${esc(h)}</th>`).join("") + "</tr>" +
    body.map((row) => "<tr>" + row.map((v, i) => {
      const cls = i === okCol && (v === "OK" || v === "불일치") ? (v === "OK" ? "ok" : "bad") : typeof v === "number" ? "num" : "";
      return `<td${cls ? ` class="${cls}"` : ""}>${esc(fmt(v))}</td>`;
    }).join("") + "</tr>").join("");
}

function showResult(m) {
  state.pending = null;
  $("go").disabled = false;
  const r = m.result;
  if (r.error) return fail(r.error);
  const rep = r.report;
  if (state.url) URL.revokeObjectURL(state.url);
  state.url = URL.createObjectURL(new Blob([m.bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  $("download").href = state.url;
  $("download").download = state.fromExample ? "공개예제_합친결과.xlsx" : "합친결과.xlsx";
  const sums = Object.entries(rep.sums).map(([k, v]) => `${k} ${fmt(v.before)} − 중복 ${fmt(v.duplicates)} = ${fmt(v.after)}`).join(" · ");
  $("summary").textContent = `파일 ${rep.sources.length}개(시트 포함)에서 ${fmt(rep.rows_in)}행을 읽어 중복 ${rep.duplicates}행을 빼고 ${fmt(rep.rows_out)}행을 합쳤습니다. 검산 ${rep.check_ok}/${rep.check_total} OK, 확인 필요 ${rep.needs_check}행. ${sums ? sums + ". " : ""}${m.seconds < 0.1 ? "0.1초 안에 끝났습니다" : `${m.seconds.toFixed(1)}초 걸렸습니다`}. 시트: ${r.sheets.join(", ")} / Read ${fmt(rep.rows_in)} rows from ${rep.sources.length} files, removed ${rep.duplicates} duplicates, kept ${fmt(rep.rows_out)}. Checksum ${rep.check_ok}/${rep.check_total} OK, ${rep.needs_check} rows need review. (취합 = merged, 검산 = checksum, 중복 = duplicates, 확인 필요 = needs review)`;
  const blank = r.checksum.findIndex((row) => row.every((v) => v === null));
  const perSource = blank < 0 ? r.checksum : r.checksum.slice(0, blank);
  const after = blank < 0 ? [] : r.checksum.slice(blank + 1);
  const checkEnd = after.findIndex((row) => row.every((v) => v === null));
  const checks = (checkEnd < 0 ? after : after.slice(0, checkEnd)).map((row) => row.slice(0, 4));
  $("checksum").innerHTML = table(perSource) + (checks.length ? table(checks, 3) : "");
  $("preview").innerHTML = table(r.preview);
  $("result").hidden = false;
  if (state.fromExample) $("result").scrollIntoView({ behavior: "smooth", block: "start" });
  say("완료되었습니다. 아래에서 결과를 확인하고 내려받으세요. / Done. Check the result below and download it.");
  window.mergeLast = { seconds: m.seconds, result: r, bytes: m.bytes };
}
