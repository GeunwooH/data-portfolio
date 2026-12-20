const $ = (id) => document.getElementById(id);
const VERSION = new URL(document.currentScript.src).searchParams.get("v") || "";
const worker = new Worker(`worker.js?v=${VERSION}`, { type: "module" });
const state = { name: "", pages: 0, bootStart: performance.now(), engineReady: false, url: null, autoConvert: false, fromExample: false };

const say = (text, isError = false) => {
  $("status").textContent = text;
  $("status").className = isError ? "err" : "";
};

const esc = (v) => String(v ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

worker.onmessage = (e) => {
  const m = e.data;
  if (m.type === "status") say("변환 엔진을 내려받는 중입니다. 처음 한 번만 10~30초쯤 걸립니다…");
  if (m.type === "ready") {
    state.engineReady = true;
    window.demoBootSeconds = m.seconds;
    if (!state.name) say(`변환 엔진 준비 완료 (${m.seconds.toFixed(1)}초). PDF를 고르세요.`);
  }
  if (m.type === "count") {
    state.pages = m.pages;
    $("fileinfo").textContent = `${state.name}: ${m.pages}쪽`;
    $("go").disabled = false;
    if (state.autoConvert) {
      state.autoConvert = false;
      $("pages").value = "";
      $("go").click();
    } else say("쪽을 고른 뒤(비우면 전체) 변환을 누르세요.");
  }
  if (m.type === "done") showResult(m);
  if (m.type === "error") {
    const notPdf = /PdfminerException|PDFSyntaxError|No \/Root|PSEOF/.test(m.message);
    say(notPdf ? "PDF로 읽을 수 없는 파일입니다. 파일이 손상됐거나 암호가 걸려 있는지 확인해 주세요." : `변환하지 못했습니다: ${m.message.trim().split("\n").pop()}`, true);
    $("go").disabled = !state.pages;
    if (!state.pages) $("fileinfo").textContent = `${state.name}: 열 수 없음`;
    window.demoLast = { error: m.message };
  }
};
worker.onerror = (e) => {
  e.preventDefault();
  say(`변환 엔진을 불러오지 못했습니다: ${e.message || "네트워크를 확인해 주세요"}`, true);
  window.demoLast = { error: e.message || "worker error" };
};
worker.postMessage({ type: "boot" });

async function useFile(name, buffer, autoConvert = false) {
  state.name = name;
  state.autoConvert = autoConvert;
  state.fromExample = autoConvert;
  state.pages = 0;
  $("go").disabled = true;
  $("result").hidden = true;
  $("notext").hidden = true;
  $("fileinfo").textContent = `${name}: 쪽 수를 세는 중…`;
  if (!state.engineReady) say("변환 엔진을 내려받는 중입니다. 준비되면 바로 이어서 진행합니다…");
  worker.postMessage({ type: "count", bytes: buffer }, [buffer]);
}

$("file").addEventListener("change", async () => {
  const f = $("file").files[0];
  if (f) useFile(f.name, await f.arrayBuffer());
});
const drop = $("drop");
drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
drop.addEventListener("dragleave", () => drop.classList.remove("over"));
drop.addEventListener("drop", async (e) => {
  e.preventDefault();
  drop.classList.remove("over");
  const f = [...e.dataTransfer.files].find((x) => /\.pdf$/i.test(x.name) || x.type === "application/pdf");
  if (f) useFile(f.name, await f.arrayBuffer());
  else say("PDF 파일만 넣을 수 있습니다.", true);
});
for (const b of document.querySelectorAll("[data-example]")) {
  b.addEventListener("click", async () => {
    const url = b.dataset.example;
    say("예제 PDF를 불러와 바로 변환합니다…");
    useFile(url.split("/").pop(), await (await fetch(url)).arrayBuffer(), true);
  });
}

$("go").addEventListener("click", () => {
  const pages = $("pages").value.replace(/\s+/g, "");
  if (pages && !/^\d+(-\d+)?(,\d+(-\d+)?)*$/.test(pages)) {
    say("쪽은 1-3,7 처럼 숫자와 쉼표, 붙임표로 적어 주세요.", true);
    return;
  }
  if (pages && !pages.split(",").some((part) => Number(part.split("-")[0]) >= 1 && Number(part.split("-")[0]) <= state.pages)) {
    say(`이 PDF는 ${state.pages}쪽입니다. 1~${state.pages} 안에서 쪽을 골라 주세요.`, true);
    return;
  }
  $("go").disabled = true;
  $("result").hidden = true;
  say("변환하는 중입니다…");
  worker.postMessage({ type: "convert", pages, singleSheet: $("single").checked });
});

function showResult(m) {
  const r = m.result;
  const [head, ...rows] = r.checks;
  const ok = rows.filter((row) => row[11] === "OK").length;
  if (state.url) URL.revokeObjectURL(state.url);
  state.url = URL.createObjectURL(new Blob([m.bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  const a = $("download");
  a.href = state.url;
  a.download = state.name.replace(/\.pdf$/i, "") + ".xlsx";
  $("summary").textContent = rows.length
    ? `표 ${rows.length}개를 찾았고, 검산 ${ok}/${rows.length}개가 OK입니다. ${r.pages.length}쪽을 ${m.seconds < 0.1 ? "0.1초 안에" : `${m.seconds.toFixed(1)}초에`} 변환했습니다. 시트: ${r.sheets.join(", ")}`
    : r.noText.length === r.pages.length
      ? "고른 쪽에 글자층이 없어 스캔본으로 보입니다. 데모에는 OCR이 없으니 명령줄 도구를 쓰거나 주문해 주세요."
      : `고른 ${r.pages.length}쪽에서 표를 찾지 못했습니다. 쪽 번호나 PDF를 확인해 주세요.`;
  $("notext").hidden = !r.noText.length;
  $("notext").textContent = r.noText.length
    ? `글자층이 없는 쪽(${r.noText.join(", ")}쪽)은 스캔본으로 보여 건너뛰었습니다. 이 쪽들은 명령줄 도구의 OCR로 변환할 수 있습니다.`
    : "";
  $("checks").innerHTML =
    "<tr>" + head.map((h) => `<th>${esc(h)}</th>`).join("") + "</tr>" +
    rows.map((row) => "<tr>" + row.map((v, i) => `<td${i === 11 ? ` class="${v === "OK" ? "ok" : "bad"}"` : ""}>${esc(typeof v === "number" ? v.toLocaleString("en-US") : v)}</td>`).join("") + "</tr>").join("");
  const p = r.preview;
  $("previewbox").hidden = !p;
  if (p) {
    $("previewtitle").textContent = `미리보기: ${p.sheet} 시트 (앞부분만, 숫자 칸은 오른쪽 정렬)`;
    $("preview").innerHTML = p.rows
      .map((row, i) => "<tr>" + row.map((v) => (i === 0 ? `<th>${esc(v)}</th>` : typeof v === "number" ? `<td class="num">${esc(v.toLocaleString("en-US"))}</td>` : `<td>${esc(v)}</td>`)).join("") + "</tr>")
      .join("");
  }
  $("result").hidden = false;
  if (state.fromExample) $("result").scrollIntoView({ behavior: "smooth", block: "start" });
  $("go").disabled = false;
  say("완료되었습니다. 아래에서 결과를 확인하고 내려받으세요.");
  window.demoLast = { seconds: m.seconds, result: r, bytes: m.bytes };
}
