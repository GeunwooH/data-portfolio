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
  if (m.type === "error") {
    console.warn("xlmerge demo error:", m.message);
    fail("파일을 합치지 못했습니다. 파일을 하나씩 넣어 어느 파일에서 막히는지 확인하고, 계속 안 되면 GitHub 이슈로 알려 주세요. / Could not merge these files. Try them one at a time to find the one that fails; if it keeps failing, please open a GitHub issue.");
  }
};
worker.onerror = (e) => {
  e.preventDefault();
  fail(`엔진을 불러오지 못했습니다 / Could not load the engine: ${e.message || "네트워크를 확인해 주세요 / check your network"}`);
};
worker.postMessage({ type: "boot" });

// xlmerge.InputError messages are Korean; add what to try and an English line for each known case.
const HINTS = [
  [/읽을 행이 없습니다/, "내용이 있는 파일인지 열어 보고 다시 올려 주세요.", "No data rows: the file is empty or has only a header. Open it to check, then upload again."],
  [/인코딩/, "엑셀에서 'CSV UTF-8'로 다시 저장해 올려 주세요.", "Unknown text encoding. Re-save it from Excel as 'CSV UTF-8' and upload again."],
  [/엑셀 파일로 열지 못했습니다/, "암호가 걸렸거나 손상된 파일일 수 있습니다. 엑셀에서 열어 암호를 푼 뒤 .xlsx로 다시 저장해 주세요.", "Could not open as Excel (password-protected or damaged?). Open it in Excel, remove the password and save as .xlsx."],
  [/열이 없습니다/, "규칙이나 중복 기준에 적은 열 이름이 파일 머리글과 같은지 확인해 주세요.", "A column named in the rules or the duplicate key is not in the files. Check the spelling against the header row."],
  [/규칙/, "규칙 칸을 비우면 규칙 없이 합칩니다.", "The rules JSON is not valid. Clear the rules box to merge without rules."],
];
function explainInput(msg) {
  const h = HINTS.find(([re]) => re.test(msg));
  return h ? `${msg} ${h[1]} / ${h[2]}` : `${msg} / Input error (see the Korean message above).`;
}

function setPending(request) {
  state.pending = request;
  $("go").disabled = !!request || !state.files.length;
  $("lang").disabled = !!request;
  for (const b of document.querySelectorAll("[data-example]")) b.disabled = !!request;
}

function fail(text) {
  say(text, true);
  setPending(null);
  window.mergeLast = { error: text };
}

function renderFiles() {
  $("files").innerHTML = state.files
    .map((f, i) => `<li><span>${esc(f.name)} <span class="small">${(f.bytes.byteLength / 1024).toFixed(1)}KB</span></span><button type="button" class="x" data-rm="${i}" aria-label="${esc(f.name)} 빼기">×</button></li>`)
    .join("");
  $("go").disabled = !!state.pending || !state.files.length;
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
  const empty = picked.filter((f) => ACCEPT.test(f.name) && !f.size);
  if (state.fromExample) {
    state.files = [];
    $("rules").value = "";
  }
  for (const f of picked.filter((f) => ACCEPT.test(f.name) && f.size)) {
    state.files = state.files.filter((x) => x.name !== f.name);
    state.files.push({ name: f.name, bytes: await f.arrayBuffer() });
  }
  state.fromExample = false;
  renderFiles();
  const notes = [];
  if (bad.length) {
    const names = bad.map((f) => f.name).join(", ");
    const pdf = bad.some((f) => /\.pdf$/i.test(f.name)) ? " PDF 표는 PDF 변환 데모(../demo/)에서 엑셀로 바꾼 뒤 넣으세요. / Convert PDF tables first with the PDF demo (../demo/)." : "";
    const xls = bad.some((f) => /\.xls$/i.test(f.name)) ? " .xls는 엑셀에서 .xlsx로 다시 저장해 주세요. / Re-save .xls files as .xlsx in Excel." : "";
    notes.push(`엑셀·CSV(.xlsx .xlsm .csv .tsv .txt)가 아닌 파일은 뺐습니다: ${names}. / Skipped files that are not Excel/CSV: ${names}.${pdf}${xls}`);
  }
  if (empty.length) {
    const names = empty.map((f) => f.name).join(", ");
    notes.push(`빈 파일(0바이트)은 뺐습니다: ${names}. 저장이 끝났는지 확인해 주세요. / Skipped empty (0-byte) files: ${names}. Check that they finished saving.`);
  }
  if (notes.length) {
    say(notes.join(" "), true);
    window.mergeLast = { error: notes.join(" ") };
  }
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
    if (state.pending) return;
    if (b.dataset.example === "en") $("lang").value = "en";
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
$("lang").addEventListener("change", () => {
  if ($("result").hidden) return;
  $("result").hidden = true;
  say("선택한 언어로 다시 합치려면 합치기를 누르세요. / Press Merge to apply the new workbook language.");
});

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
  $("result").hidden = true;
  say(state.engineReady ? "합치는 중입니다… / Merging…" : "엔진을 내려받는 중입니다. 준비되면 바로 이어서 합칩니다… / Downloading the engine; it will merge automatically…");
  setPending({
    type: "merge", files: state.files.map((f) => ({ name: f.name, bytes: f.bytes.slice(0) })),
    rules, dedupeOn: $("dedupe").value, noDedupe: $("nodedupe").checked, lang: $("lang").value,
  });
  worker.postMessage(state.pending, state.pending.files.map((f) => f.bytes));
}

function table(rows, okCol) {
  const [head, ...body] = rows;
  return "<tr>" + head.map((h) => `<th>${esc(h)}</th>`).join("") + "</tr>" +
    body.map((row) => "<tr>" + row.map((v, i) => {
      const cls = i === okCol && ["OK", "불일치", "Needs check"].includes(v) ? (v === "OK" ? "ok" : "bad") : typeof v === "number" ? "num" : "";
      return `<td${cls ? ` class="${cls}"` : ""}>${esc(fmt(v))}</td>`;
    }).join("") + "</tr>").join("");
}

function showResult(m) {
  const r = m.result;
  if (r.error) return fail(explainInput(r.error));
  const english = state.pending.lang === "en";
  setPending(null);
  const rep = r.report;
  if (state.url) URL.revokeObjectURL(state.url);
  state.url = URL.createObjectURL(new Blob([m.bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  $("download").href = state.url;
  $("download").download = english
    ? (state.fromExample ? "sample-merged.xlsx" : "merged.xlsx")
    : (state.fromExample ? "공개예제_합친결과.xlsx" : "합친결과.xlsx");
  const sums = Object.entries(rep.sums).map(([k, v]) => `${k} ${fmt(v.before)} − 중복 ${fmt(v.duplicates)} = ${fmt(v.after)}`).join(" · ");
  $("summary").textContent = `파일 ${rep.sources.length}개(시트 포함)에서 ${fmt(rep.rows_in)}행을 읽어 중복 ${rep.duplicates}행을 빼고 ${fmt(rep.rows_out)}행을 합쳤습니다. 검산 ${rep.check_ok}/${rep.check_total} OK, 확인 필요 ${rep.needs_check}행. ${sums ? sums + ". " : ""}${m.seconds < 0.1 ? "0.1초 안에 끝났습니다" : `${m.seconds.toFixed(1)}초 걸렸습니다`}. 시트: ${r.sheets.join(", ")} / Read ${fmt(rep.rows_in)} rows from ${rep.sources.length} files, removed ${rep.duplicates} duplicates, kept ${fmt(rep.rows_out)}. Checksum ${rep.check_ok}/${rep.check_total} OK, ${rep.needs_check} rows need review.`;
  if (!english) $("summary").textContent += " (취합 = merged, 검산 = checksum, 중복 = duplicates, 확인 필요 = needs review)";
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
