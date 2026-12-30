const state = {
  sessionId: null,
  headers: [],
  groups: [],
  selectedFilterCols: new Set(),
  presets: {
    all_label_cols: [],
    basic_cols: [],
  },
  tableFile: null,
  pdfFiles: [],
};

const $ = (id) => document.getElementById(id);

function setStatus(text, busy = false) {
  const badge = $("statusBadge");
  const textEl = badge.querySelector(".status-text");
  if (textEl) {
    textEl.textContent = text;
  } else {
    badge.textContent = text;
  }
  badge.classList.toggle("busy", busy);
}

function showAlert(boxId, message, type = "error") {
  const box = $(boxId);
  box.textContent = message;
  box.className = `alert ${type}`;
  box.classList.remove("hidden");
}

function hideAlert(boxId) {
  $(boxId).classList.add("hidden");
}

function formatNumber(n) {
  return Number(n || 0).toLocaleString("vi-VN");
}

function formatCompact(n) {
  const num = Number(n || 0);
  if (num >= 1000 && num % 1000 === 0) return `${num / 1000}k`;
  return formatNumber(num);
}

// Theme toggle (Dark default matching ReUI)
function initTheme() {
  const saved = localStorage.getItem("dt-studio-theme");
  const theme = saved === "light" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", theme);
}

$("btnThemeToggle").addEventListener("click", () => {
  const current = document.documentElement.getAttribute("data-theme") || "dark";
  const next = current === "dark" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", next);
  localStorage.setItem("dt-studio-theme", next);
});

initTheme();

// Synced Tabs (both topbar nav and segmented control inside Input Frame)
function switchInputTab(tabName) {
  document.querySelectorAll(".tab-btn").forEach((b) => {
    b.classList.toggle("active", b.dataset.tab === tabName);
  });
  document.querySelectorAll(".tab-panel").forEach((p) => {
    p.classList.toggle("active", p.id === `tab-${tabName}`);
  });
  hideAlert("alertBox");
}

document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    switchInputTab(btn.dataset.tab);
  });
});

// Sidebar smooth navigation
document.querySelectorAll("[data-scroll]").forEach((btn) => {
  btn.addEventListener("click", (e) => {
    const targetId = btn.dataset.scroll;
    const target = $(targetId);
    if (!target) return;
    if (btn.hasAttribute("data-requires-results") && $("resultsSection").classList.contains("hidden")) {
      return;
    }
    e.preventDefault();
    target.scrollIntoView({ behavior: "smooth", block: "start" });
    if (btn.classList.contains("sidebar-item") && !btn.classList.contains("filter-nav")) {
      document.querySelectorAll(".sidebar-item:not(.filter-nav)").forEach((el) => el.classList.remove("active"));
      btn.classList.add("active");
    }
  });
});

// Subbar "Cấu hình cột" shortcut
$("btnToggleConfig").addEventListener("click", () => {
  const resultsHidden = $("resultsSection").classList.contains("hidden");
  const target = resultsHidden ? $("section-input") : $("section-config");
  if (target) {
    target.scrollIntoView({ behavior: "smooth", block: "start" });
  }
});

// Sidebar Quick Filters synced with #filterMode
function setFilterMode(mode, shouldScroll = false) {
  $("filterMode").value = mode;
  document.querySelectorAll(".filter-nav").forEach((b) => {
    b.classList.toggle("active", b.dataset.filter === mode);
  });
  renderTable();
  if (shouldScroll && !$("resultsSection").classList.contains("hidden")) {
    $("section-table").scrollIntoView({ behavior: "smooth", block: "start" });
  }
}

document.querySelectorAll(".filter-nav").forEach((btn) => {
  btn.addEventListener("click", () => {
    setFilterMode(btn.dataset.filter, true);
  });
});

$("filterMode").addEventListener("change", (e) => {
  setFilterMode(e.target.value, false);
});

// File inputs
$("tableFileInput").addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (file) {
    state.tableFile = file;
    $("tableFileName").textContent = `Đã chọn: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    $("excelDropzone").classList.add("ready");
  }
});

// Drag & drop for Excel/CSV
const excelDz = $("excelDropzone");
excelDz.addEventListener("dragover", (e) => {
  e.preventDefault();
  excelDz.classList.add("dragover");
});
excelDz.addEventListener("dragleave", () => excelDz.classList.remove("dragover"));
excelDz.addEventListener("drop", (e) => {
  e.preventDefault();
  excelDz.classList.remove("dragover");
  const file = e.dataTransfer.files[0];
  if (file) {
    state.tableFile = file;
    $("tableFileName").textContent = `Đã chọn: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    excelDz.classList.add("ready");
  }
});

$("pdfFolderInput").addEventListener("change", (e) => {
  const all = Array.from(e.target.files || []);
  const pdfs = all.filter((f) => f.name.toLowerCase().endsWith(".pdf"));
  state.pdfFiles = pdfs;
  if (pdfs.length > 0) {
    const firstPath = pdfs[0].webkitRelativePath || pdfs[0].name;
    const folderName = firstPath.includes("/") ? firstPath.split("/")[0] : "Thư mục đã chọn";
    $("pdfFolderInfo").textContent = `Thư mục "${folderName}" — tìm thấy ${pdfs.length} file PDF`;
    $("pdfDropzone").classList.add("ready");
  } else {
    $("pdfFolderInfo").textContent = "Không tìm thấy file .pdf nào trong thư mục này";
    $("pdfDropzone").classList.remove("ready");
  }
});

// Load sample output directory from backend
async function loadSampleInfo() {
  try {
    const res = await fetch("/api/sample-info");
    const data = await res.json();
    if (data.ok && data.default_output_dir && $("localOutputDir")) {
      $("localOutputDir").value = data.default_output_dir;
    }
  } catch (err) {
    console.warn("Không thể tải thông tin thư mục mẫu:", err);
  }
}

function renderFilterColChips() {
  const grid = $("filterColsGrid");
  const coCol = $("colCo").value;
  const qtyCol = $("colQty").value;
  grid.innerHTML = "";

  let availableCount = 0;
  let activeCount = 0;

  state.headers.forEach((h) => {
    const isLocked = h === coCol || h === qtyCol;
    const isActive = !isLocked && state.selectedFilterCols.has(h);
    if (!isLocked) availableCount += 1;
    if (isActive) activeCount += 1;

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `col-chip${isActive ? " active" : ""}${isLocked ? " locked" : ""}`;
    btn.disabled = isLocked;
    btn.title = isLocked
      ? h === coCol
        ? "Đang dùng làm cột tên CO / PDF"
        : "Đang dùng làm cột số lượng"
      : `Bật/tắt lọc theo cột "${h}"`;

    btn.innerHTML = `
      <span class="col-chip-check">${isActive ? "✓" : ""}</span>
      <span>${escapeHtml(h)}</span>
    `;

    if (!isLocked) {
      btn.addEventListener("click", () => {
        if (state.selectedFilterCols.has(h)) {
          state.selectedFilterCols.delete(h);
        } else {
          state.selectedFilterCols.add(h);
        }
        renderFilterColChips();
      });
    }
    grid.appendChild(btn);
  });

  $("filterColsSummary").textContent = `Các cột dùng để lọc trùng (đang chọn ${activeCount}/${availableCount} cột)`;
}

function populateColumnSelects(headers, config, presets) {
  const selects = [
    { id: "colCo", value: config.co_col },
    { id: "colQty", value: config.qty_col },
  ];
  selects.forEach(({ id, value }) => {
    const sel = $(id);
    sel.innerHTML = "";
    headers.forEach((h) => {
      const opt = document.createElement("option");
      opt.value = h;
      opt.textContent = h;
      if (h === value) opt.selected = true;
      sel.appendChild(opt);
    });
  });

  $("cfgThreshold").value = config.threshold;
  if (presets) {
    state.presets = presets;
  }
  state.selectedFilterCols = new Set(config.filter_cols || []);
  renderFilterColChips();
}

$("colCo").addEventListener("change", () => {
  state.selectedFilterCols.delete($("colCo").value);
  renderFilterColChips();
});

$("colQty").addEventListener("change", () => {
  state.selectedFilterCols.delete($("colQty").value);
  renderFilterColChips();
});

$("btnPresetAll").addEventListener("click", () => {
  const coCol = $("colCo").value;
  const qtyCol = $("colQty").value;
  const excluded = new Set(["底图名称", "co", "co名称", "filename", "参考数", "qty", "quantity", "数量", "pc", "工单号"]);
  state.selectedFilterCols = new Set(
    state.headers.filter((h) => h && h !== coCol && h !== qtyCol && !excluded.has(h.trim().toLowerCase()))
  );
  renderFilterColChips();
});

$("btnPresetBasic").addEventListener("click", () => {
  const coCol = $("colCo").value;
  const qtyCol = $("colQty").value;
  const basic = (state.presets.basic_cols || []).filter((h) => h !== coCol && h !== qtyCol);
  state.selectedFilterCols = new Set(basic);
  renderFilterColChips();
});

$("btnPresetClear").addEventListener("click", () => {
  state.selectedFilterCols.clear();
  renderFilterColChips();
});

function renderResults(data) {
  state.sessionId = data.session_id;
  if (data.headers) {
    state.headers = data.headers;
  }
  state.groups = data.groups || [];

  populateColumnSelects(state.headers, data.config, data.presets);

  const s = data.summary;
  $("statTotalRows").textContent = formatNumber(s.total_rows);
  $("statTotalGroups").textContent = formatNumber(s.total_groups);
  $("statRepeated").textContent = formatNumber(s.repeated_groups);
  $("statSplitFiles").textContent = formatNumber(s.total_split_files);
  $("statDtLines").textContent = formatNumber(s.total_dt_lines);
  $("statMissing").textContent = formatNumber(s.missing_pdf_count);

  // Sync sidebar live counts
  $("sideCountThreshold").textContent = formatCompact(data.config.threshold);
  $("sideCountSplits").textContent = formatNumber(s.total_split_files);
  $("sideCountGroups").textContent = formatNumber(s.total_groups);
  $("sideCountDtLines").textContent = formatNumber(s.total_dt_lines);
  $("sideCountAll").textContent = formatNumber(s.total_groups);
  $("sideCountRepeated").textContent = formatNumber(s.repeated_groups);
  $("sideCountMissing").textContent = formatNumber(s.missing_pdf_count);
  $("dotRepeated").classList.toggle("hidden", s.repeated_groups <= 0);
  $("dotMissing").classList.toggle("hidden", s.missing_pdf_count <= 0);
  $("dtLineCountBadge").textContent = `${formatNumber(s.total_dt_lines)} dòng`;

  $("statMissingCard").style.opacity = s.missing_pdf_count > 0 ? "1" : "0.55";
  $("dtTxtPreview").value = data.dt_txt || "";
  const zipName = data.zip_filename || "DT_Output.zip";
  $("btnDownloadZip").textContent = `⬇ Tải ${zipName}`;

  $("resultsSection").classList.remove("hidden");
  hideAlert("exportResultBox");
  renderTable();
}

function renderTable() {
  const query = ($("searchInput").value || "").trim().toLowerCase();
  const mode = $("filterMode").value;
  const tbody = $("groupsTableBody");
  tbody.innerHTML = "";

  const filtered = state.groups.filter((g) => {
    if (mode === "repeated" && g.copies <= 1) return false;
    if (mode === "missing" && g.pdf_found) return false;
    if (query) {
      const kvStr = g.key_values ? Object.values(g.key_values).join(" ") : "";
      const hay = `${g.first_co} ${g.style} ${g.content_code} ${g.size || ""} ${kvStr}`.toLowerCase();
      if (!hay.includes(query)) return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td colspan="9" class="center" style="padding:28px;color:var(--text-muted);">Không có dòng nào phù hợp bộ lọc.</td>`;
    tbody.appendChild(tr);
    return;
  }

  filtered.forEach((g) => {
    const tr = document.createElement("tr");
    if (!g.pdf_found) tr.classList.add("row-missing");
    else if (g.copies > 1) tr.classList.add("row-repeated");

    const copiesBadge =
      g.copies > 1
        ? `<span class="pill pill-warn">×${g.copies} bản</span>`
        : `<span class="pill pill-normal">1 bản</span>`;

    const pdfBadge = g.pdf_found
      ? `<span class="pill pill-ok">OK · ${g.page_count} trang</span>`
      : `<span class="pill pill-err">Thiếu PDF</span>`;

    const sizeCell = g.size
      ? `<code>${escapeHtml(g.size)}</code>`
      : `<span style="color:var(--text-muted);">—</span>`;

    const extraHtml =
      g.extra_tags && g.extra_tags.length > 0
        ? `<div class="extra-tags">${g.extra_tags
            .map((t) => `<span class="extra-tag">${escapeHtml(t.col)}: ${escapeHtml(t.val)}</span>`)
            .join("")}</div>`
        : "";

    tr.innerHTML = `
      <td style="color:var(--text-muted);font-variant-numeric:tabular-nums;">${g.index}</td>
      <td>
        <span class="co-link" data-idx="${g.index}">${escapeHtml(g.first_co)}</span>
        ${extraHtml}
      </td>
      <td><code>${escapeHtml(g.style || "—")}</code></td>
      <td><code>${escapeHtml(g.content_code || "—")}</code></td>
      <td>${sizeCell}</td>
      <td class="num">${g.row_count}</td>
      <td class="num"><strong>${formatNumber(g.total_qty)}</strong></td>
      <td class="center">${copiesBadge}</td>
      <td>${pdfBadge}</td>
    `;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll(".co-link").forEach((el) => {
    el.addEventListener("click", () => {
      const idx = Number(el.dataset.idx);
      const group = state.groups.find((x) => x.index === idx);
      if (group) openMembersModal(group);
    });
  });
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function openMembersModal(group) {
  $("modalTitle").textContent = `Chi tiết nhóm #${group.index}: ${group.first_co}`;
  const sizePart = group.size ? ` · Size: <code>${escapeHtml(group.size)}</code>` : "";
  const kvEntries = Object.entries(group.key_values || {}).filter(([, v]) => v !== "");
  const kvHtml =
    kvEntries.length > 0
      ? `<div class="modal-kv-grid">${kvEntries
          .map(([k, v]) => `<span class="modal-kv-chip">${escapeHtml(k)}: <strong>${escapeHtml(v)}</strong></span>`)
          .join("")}</div>`
      : "";

  $("modalMeta").innerHTML = `Style: <code>${escapeHtml(group.style || "—")}</code> · ContentCode: <code>${escapeHtml(
    group.content_code || "—"
  )}</code>${sizePart} · Tổng 参考数: <strong>${formatNumber(group.total_qty)}</strong> · Số bản: <strong>${group.copies}</strong>${kvHtml}`;

  const tbody = $("modalTableBody");
  tbody.innerHTML = "";
  group.members.forEach((m, i) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>Dòng ${m.row}</td>
      <td>${escapeHtml(m.co)} ${i === 0 ? '<span class="pill pill-ok" style="margin-left:6px;">CO đầu</span>' : ""}</td>
      <td class="num">${formatNumber(m.qty)}</td>
    `;
    tbody.appendChild(tr);
  });
  $("membersModal").classList.remove("hidden");
}

function closeMembersModal() {
  $("membersModal").classList.add("hidden");
}

$("btnCloseModal").addEventListener("click", closeMembersModal);
$("modalBackdrop").addEventListener("click", closeMembersModal);
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !$("membersModal").classList.contains("hidden")) {
    closeMembersModal();
  }
});

$("searchInput").addEventListener("input", renderTable);

// Analyze upload
$("btnAnalyzeUpload").addEventListener("click", async () => {
  hideAlert("alertBox");
  if (!state.tableFile) {
    return showAlert("alertBox", "Vui lòng chọn file Excel / CSV trước.");
  }
  if (state.pdfFiles.length === 0) {
    return showAlert("alertBox", "Vui lòng chọn thư mục chứa các file PDF.");
  }

  const form = new FormData();
  form.append("table_file", state.tableFile);
  form.append("threshold", $("uploadThreshold").value || "8000");
  state.pdfFiles.forEach((f) => form.append("pdf_files", f, f.name));

  setStatus("Đang phân tích...", true);
  $("btnAnalyzeUpload").disabled = true;
  try {
    const res = await fetch("/api/analyze-upload", { method: "POST", body: form });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Lỗi xử lý dữ liệu.");
    renderResults(data);
    setStatus("Đã phân tích xong");
  } catch (err) {
    showAlert("alertBox", err.message);
    setStatus("Có lỗi");
  } finally {
    $("btnAnalyzeUpload").disabled = false;
  }
});

// Recalculate
$("btnRecalculate").addEventListener("click", async () => {
  if (!state.sessionId) return;
  setStatus("Đang tính lại...", true);
  $("btnRecalculate").disabled = true;
  try {
    const res = await fetch("/api/recalculate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        session_id: state.sessionId,
        co_col: $("colCo").value,
        qty_col: $("colQty").value,
        filter_cols: state.headers.filter((h) => state.selectedFilterCols.has(h)),
        threshold: Number($("cfgThreshold").value || 8000),
      }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Không thể tính lại.");
    renderResults(data);
    setStatus("Đã cập nhật");
  } catch (err) {
    showAlert("alertBox", err.message);
    setStatus("Có lỗi");
  } finally {
    $("btnRecalculate").disabled = false;
  }
});

// Download ZIP
$("btnDownloadZip").addEventListener("click", () => {
  if (!state.sessionId) return;
  window.location.href = `/api/download-zip/${state.sessionId}`;
});

// Download DT.txt
$("btnDownloadTxt").addEventListener("click", () => {
  if (!state.sessionId) return;
  window.location.href = `/api/download-txt/${state.sessionId}`;
});

// Copy DT.txt
$("btnCopyTxt").addEventListener("click", async () => {
  const txt = $("dtTxtPreview").value;
  if (!txt) return;
  const label = $("copyBtnLabel");
  try {
    await navigator.clipboard.writeText(txt);
    if (label) label.textContent = "✓ Đã copy!";
    setTimeout(() => {
      if (label) label.textContent = "Copy DT.txt";
    }, 1600);
  } catch {
    $("dtTxtPreview").select();
    document.execCommand("copy");
  }
});

// Export local folder
$("btnExportLocal").addEventListener("click", async () => {
  if (!state.sessionId) return;
  hideAlert("exportResultBox");
  const output_dir = $("localOutputDir").value.trim();
  const clean_existing = $("chkCleanExisting").checked;
  if (!output_dir) {
    return showAlert("exportResultBox", "Vui lòng nhập đường dẫn thư mục đích.");
  }

  setStatus("Đang tách PDF & lưu...", true);
  $("btnExportLocal").disabled = true;
  try {
    const res = await fetch("/api/export-local", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        session_id: state.sessionId,
        output_dir,
        clean_existing,
      }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Xuất file thất bại.");

    let msg = `Đã xuất thành công ${data.split_file_count} file PDF vào "${data.dt_dir}" và tạo "${data.dt_txt_path}" (${data.dt_line_count} dòng).`;
    if (data.missing_pdfs && data.missing_pdfs.length > 0) {
      msg += ` Lưu ý thiếu ${data.missing_pdfs.length} PDF: ${data.missing_pdfs.join(", ")}.`;
    }
    showAlert("exportResultBox", msg, "success");
    setStatus("Xuất thành công");
  } catch (err) {
    showAlert("exportResultBox", err.message, "error");
    setStatus("Có lỗi");
  } finally {
    $("btnExportLocal").disabled = false;
  }
});

$("btnReloadPage").addEventListener("click", () => {
  window.location.reload();
});

loadSampleInfo();
