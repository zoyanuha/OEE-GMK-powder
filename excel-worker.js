<input type="file" id="fileOEE" accept=".xlsx,.xls" />
<input type="file" id="fileJPT" accept=".xlsx,.xls" />
<input type="file" id="fileJPR" accept=".xlsx,.xls" />
<button id="btnExport" disabled>Download Hasil Cocok (.xlsx)</button>
<div id="status">Siap.</div>
<table id="previewTable"><thead></thead><tbody></tbody></table>

<script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
<script>
  const worker = new Worker("./excel-worker.js");
  const state = { bnToPor: {}, jpt: [], jpr: [] };
  const statusEl = document.getElementById("status");

  function runWorker(payload) {
    return new Promise((resolve, reject) => {
      const handler = (ev) => {
        const msg = ev.data;
        if (msg.type === "progress") statusEl.textContent = msg.message;
        if (msg.type === "error") {
          worker.removeEventListener("message", handler);
          reject(new Error(msg.message));
        }
        if (msg.type === "done") {
          worker.removeEventListener("message", handler);
          resolve(msg);
        }
      };
      worker.addEventListener("message", handler);
      worker.postMessage(payload);
    });
  }

  document.getElementById("fileOEE").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const res = await runWorker({ type: "OEE", file });
    state.bnToPor = { ...state.bnToPor, ...res.bnToPor };
    statusEl.textContent = `OEE siap (${Object.keys(state.bnToPor).length} BN ? POR).`;
  });

  document.getElementById("fileJPT").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const res = await runWorker({ type: "JPT", file });
    state.jpt = res.rows;
    // Tambahkan fallback BN -> POR dari JPT
    res.rows.forEach(r => {
      if (r.BN && r["POR No"]) {
        const base = r.BN.split("#")[0].trim();
        if (!state.bnToPor[base]) state.bnToPor[base] = r["POR No"];
      }
    });
    statusEl.textContent = `JPT (${res.usedSheet}): ${res.rows.length} baris. ${res.warnings.join(" ")}`;
    renderTableChunked(res.rows.slice(0, 200));
    document.getElementById("btnExport").disabled = false;
  });

  document.getElementById("fileJPR").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const res = await runWorker({ type: "JPR", file, bnToPor: state.bnToPor });
    state.jpr = res.rows;
    statusEl.textContent = `JPR (${res.usedSheet}): ${res.rows.length} baris. ${res.warnings.join(" ")}`;
    renderTableChunked(res.rows.slice(0, 200));
    document.getElementById("btnExport").disabled = false;
  });

  function renderTableChunked(rows) {
    const thead = document.querySelector("#previewTable thead");
    const tbody = document.querySelector("#previewTable tbody");
    thead.innerHTML = "";
    tbody.innerHTML = "";
    if (!rows.length) return;

    const cols = Object.keys(rows[0]);
    thead.innerHTML = "<tr>" + cols.map(c => `<th>${c}</th>`).join("") + "</tr>";

    let idx = 0;
    const CHUNK = 50;
    function step() {
      const frag = document.createDocumentFragment();
      for (let i = 0; i < CHUNK && idx < rows.length; i++, idx++) {
        const tr = document.createElement("tr");
        tr.innerHTML = cols.map(c => `<td>${rows[idx][c] ?? ""}</td>`).join("");
        frag.appendChild(tr);
      }
      tbody.appendChild(frag);
      if (idx < rows.length) requestAnimationFrame(step);
    }
    requestAnimationFrame(step);
  }

  document.getElementById("btnExport").addEventListener("click", () => {
    const wb = XLSX.utils.book_new();
    if (state.jpt.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.jpt), "JPT_Aligned_OEE");
    if (state.jpr.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.jpr), "JPR_Aligned_OEE");
    XLSX.writeFile(wb, "JPT_JPR_Cocok_OEE_Web.xlsx");
  });
</script>