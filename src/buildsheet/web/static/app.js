let sessionId = null;
let subsetsByVendor = null;
let currentFiles = []; // [{filename, columns, rows: [...]}]

const $ = (id) => document.getElementById(id);

function setError(msg) {
  $("error").textContent = msg || "";
}

$("xlsx").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  setError("");
  $("status").textContent = "Uploading...";
  const form = new FormData();
  form.append("file", file);
  try {
    const res = await fetch("/api/upload", { method: "POST", body: form });
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    sessionId = data.session_id;
    subsetsByVendor = data.subsets;
    $("status").textContent = `Loaded ${data.filename}`;
    populateVendors();
    $("selectSection").style.display = "block";
  } catch (err) {
    setError("Upload failed: " + err.message);
    $("status").textContent = "";
  }
});

function populateVendors() {
  const vendorSel = $("vendor");
  vendorSel.innerHTML = "";
  for (const vendor of Object.keys(subsetsByVendor)) {
    const opt = document.createElement("option");
    opt.value = vendor;
    opt.textContent = vendor.toUpperCase();
    vendorSel.appendChild(opt);
  }
  populateSubsets();
}

function populateSubsets() {
  const vendor = $("vendor").value;
  const subsetSel = $("subset");
  subsetSel.innerHTML = "";
  for (const [key, label] of Object.entries(subsetsByVendor[vendor])) {
    const opt = document.createElement("option");
    opt.value = key;
    opt.textContent = label;
    subsetSel.appendChild(opt);
  }
  $("cosWrap").style.display = subsetSel.value === "unity" ? "block" : "none";
}

$("vendor").addEventListener("change", populateSubsets);
$("subset").addEventListener("change", () => {
  $("cosWrap").style.display = $("subset").value === "unity" ? "block" : "none";
});

$("generate").addEventListener("click", async () => {
  setError("");
  $("generate").disabled = true;
  try {
    const res = await fetch("/api/plan", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        session_id: sessionId,
        vendor: $("vendor").value,
        subset: $("subset").value,
        unity_cos: $("cos").value || null,
      }),
    });
    if (!res.ok) throw new Error((await res.json()).detail || res.statusText);
    const data = await res.json();
    currentFiles = data.files;
    renderFiles();
    $("resultsSection").style.display = "block";
  } catch (err) {
    setError("Generate failed: " + err.message);
  } finally {
    $("generate").disabled = false;
  }
});

function renderFiles() {
  const container = $("files");
  container.innerHTML = "";
  if (currentFiles.length === 0) {
    container.textContent = "Nothing to export for this selection.";
    return;
  }
  currentFiles.forEach((file, fileIdx) => {
    const block = document.createElement("div");
    block.className = "file-block";

    const header = document.createElement("div");
    header.className = "file-block-header";
    const title = document.createElement("span");
    title.className = "file-name";
    title.innerHTML = `${file.filename} <span class="row-count">(${file.rows.length} rows)</span>`;
    const dl = document.createElement("button");
    dl.className = "secondary";
    dl.textContent = "Download CSV";
    dl.addEventListener("click", () => downloadCsv(file));
    header.appendChild(title);
    header.appendChild(dl);
    block.appendChild(header);

    const wrap = document.createElement("div");
    wrap.className = "table-wrap";
    wrap.appendChild(buildTable(file, fileIdx));
    block.appendChild(wrap);

    container.appendChild(block);
  });
}

function buildTable(file, fileIdx) {
  const table = document.createElement("table");
  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");
  file.columns.forEach((col) => {
    const th = document.createElement("th");
    th.textContent = col;
    headRow.appendChild(th);
  });
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  file.rows.forEach((row, rowIdx) => {
    const tr = document.createElement("tr");
    file.columns.forEach((col) => {
      const td = document.createElement("td");
      td.contentEditable = "true";
      td.textContent = row[col] ?? "";
      td.addEventListener("input", () => {
        currentFiles[fileIdx].rows[rowIdx][col] = td.textContent;
      });
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  return table;
}

function toCsv(file) {
  const esc = (v) => {
    const s = String(v ?? "");
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  const lines = [file.columns.map(esc).join(",")];
  for (const row of file.rows) {
    lines.push(file.columns.map((c) => esc(row[c])).join(","));
  }
  return lines.join("\r\n") + "\r\n";
}

function downloadCsv(file) {
  const blob = new Blob([toCsv(file)], { type: "text/csv" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = file.filename;
  a.click();
  URL.revokeObjectURL(a.href);
}

$("downloadAll").addEventListener("click", async () => {
  if (currentFiles.length === 0) return;
  const zip = new JSZip();
  currentFiles.forEach((file) => zip.file(file.filename, toCsv(file)));
  const blob = await zip.generateAsync({ type: "blob" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "buildsheet-export.zip";
  a.click();
  URL.revokeObjectURL(a.href);
});
