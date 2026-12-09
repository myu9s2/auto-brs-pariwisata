/**
 * Client Application Logic for BPS Automated Statistical Report System.
 */

let currentReport = null;
let currentFacts = [];
let trendChartInstance = null;
let latestPipelineRequest = 0;

function bind(id, eventName, handler) {
  const element = document.getElementById(id);
  if (element) element.addEventListener(eventName, handler);
}

document.addEventListener("DOMContentLoaded", () => {
  initTheme();
  initTabs();
  initUpload();
  loadPeriods();
  loadObservations();
  loadTimeseries();

  loadUploadHistory();

  // Event listeners
  const btnRunPipeline = document.getElementById("btnRunPipeline");
  if (btnRunPipeline) {
    btnRunPipeline.addEventListener("click", () => {
      const period = (document.getElementById("reportPeriodSelect")?.value) || (document.getElementById("headerPeriodSelect")?.value);
      if (period) runPipeline(period);
    });
  }

  const manualReleaseNoInput = document.getElementById("manualReleaseNoInput");
  if (manualReleaseNoInput) {
    manualReleaseNoInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        const p = (document.getElementById("headerPeriodSelect")?.value) || (document.getElementById("reportPeriodSelect")?.value);
        if (p) runPipeline(p);
      }
    });
  }

  bind("btnRefreshUploadHistory", "click", async (event) => {
    const button = event.currentTarget;
    const originalLabel = button.textContent;
    button.disabled = true;
    button.textContent = "⏳ Memuat riwayat...";
    try {
      const loaded = await loadUploadHistory();
      if (!loaded) throw new Error("Periksa koneksi aplikasi lalu coba lagi.");
      showToast("Riwayat unggahan berhasil diperbarui.", "success");
    } catch (err) {
      showToast("Gagal menyegarkan riwayat: " + err.message, "danger");
    } finally {
      button.disabled = false;
      button.textContent = originalLabel;
    }
  });

  bind("uploadHistoryTableBody", "click", async (event) => {
    const target = event.target instanceof Element
      ? event.target.closest(".btn-delete-upload")
      : null;
    if (!target) return;

    const uploadId = Number(target.dataset.uploadId);
    if (!Number.isSafeInteger(uploadId) || uploadId < 1) {
      showToast("ID berkas tidak valid; segarkan riwayat lalu coba lagi.", "danger");
      return;
    }

    const confirmed = window.confirm(
      "Hapus file mentah tersimpan ini? File tidak dapat dipulihkan. Data observasi hasil impor tetap tersimpan."
    );
    if (!confirmed) return;

    const originalLabel = target.textContent;
    target.disabled = true;
    target.textContent = "Menghapus...";
    try {
      const response = await fetch(`/api/upload-history/${uploadId}`, { method: "DELETE" });
      const result = await response.json();
      if (!response.ok || !result.success) {
        throw new Error(result.detail || "Gagal menghapus file mentah.");
      }

      const loaded = await loadUploadHistory();
      if (!loaded) {
        throw new Error("File telah dihapus, tetapi daftar riwayat gagal dimuat.");
      }
      showToast(result.message, "success");
    } catch (err) {
      showToast("Gagal menghapus data mentah: " + err.message, "danger");
    } finally {
      if (target.isConnected) {
        target.disabled = false;
        target.textContent = originalLabel;
      }
    }
  });

  const btnApplyNarrativeMode = document.getElementById("btnApplyNarrativeMode");
  if (btnApplyNarrativeMode) {
    btnApplyNarrativeMode.addEventListener("click", async () => {
      const mode = document.getElementById("narrativeModeSelect").value;
      if (!currentReport) {
        showToast("Pilih atau generate laporan terlebih dahulu", "warning");
        return;
      }
      showToast(`Menerapkan gaya narasi: ${mode === 'best' ? 'Narasi Terbaik' : 'Default'}...`, "info");
      btnApplyNarrativeMode.disabled = true;
      const originalLabel = btnApplyNarrativeMode.textContent;
      btnApplyNarrativeMode.textContent = "⏳ Menerapkan...";
      try {
        const res = await fetch(`/api/report/${currentReport.report_id}/change-narrative-mode?mode=${mode}`, {
          method: "POST"
        });
        if (!res.ok) throw new Error(await res.text());
        currentReport = await res.json();
        renderReportData(currentReport);
        showToast(`Gaya narasi berhasil diubah ke: ${mode === 'best' ? 'Rekomendasi Terbaik' : 'Default'}!`, "success");
      } catch (err) {
        showToast("Gagal mengubah mode narasi: " + err.message, "danger");
      } finally {
        btnApplyNarrativeMode.disabled = false;
        btnApplyNarrativeMode.textContent = originalLabel;
      }
    });
  }

  const headerPeriodSelect = document.getElementById("headerPeriodSelect");
  if (headerPeriodSelect) {
    headerPeriodSelect.addEventListener("change", (e) => {
      if (e.target.value) {
        const reportPeriodSelect = document.getElementById("reportPeriodSelect");
        if (reportPeriodSelect) reportPeriodSelect.value = e.target.value;
        runPipeline(e.target.value);
      }
    });
  }

  const btnGenerateHeader = document.getElementById("btnGenerateHeader");
  if (btnGenerateHeader) {
    btnGenerateHeader.addEventListener("click", () => {
      const p = (headerPeriodSelect && headerPeriodSelect.value) || (document.getElementById("reportPeriodSelect")?.value);
      if (p) runPipeline(p);
    });
  }

  bind("btnSyncExisting", "click", async (event) => {
    const button = event.currentTarget;
    const originalLabel = button.textContent;
    button.disabled = true;
    button.textContent = "⏳ Memuat ulang...";
    showToast("Memuat ulang data TPK.xlsx...", "info");
    try {
      const res = await fetch("/api/upload", {
        method: "POST",
        body: new FormData() // empty triggers local default
      });
      const data = await res.json();
      if (!res.ok || !data.success) {
        throw new Error(data.detail || JSON.stringify(data.validation_report?.errors || "Gagal memuat dataset"));
      }
      showToast("Data TPK.xlsx berhasil disinkronisasi!", "success");
      loadPeriods();
      loadObservations();
      loadTimeseries();
      await loadUploadHistory();
    } catch (e) {
      showToast("Gagal memuat: " + e.message, "danger");
    } finally {
      button.disabled = false;
      button.textContent = originalLabel;
    }
  });

  bind("obsPeriodFilter", "change", loadObservations);
  bind("obsIndicatorFilter", "change", loadObservations);
  bind("btnReverifyAll", "click", reverifyReport);
  bind("btnApproveReport", "click", approveReport);

  bind("closeModalBtn", "click", () => {
    document.getElementById("claimModal").style.display = "none";
  });
});

// Theme Management
function initTheme() {
  const saved = localStorage.getItem("bps-theme") || "light";
  document.documentElement.setAttribute("data-theme", saved);
  bind("themeToggleBtn", "click", () => {
    const current = document.documentElement.getAttribute("data-theme");
    const next = current === "dark" ? "light" : "dark";
    document.documentElement.setAttribute("data-theme", next);
    localStorage.setItem("bps-theme", next);
  });
}

// Tab Switching
function initTabs() {
  const buttons = document.querySelectorAll(".step-btn");
  buttons.forEach(btn => {
    btn.addEventListener("click", () => {
      buttons.forEach(b => b.classList.remove("active"));
      document.querySelectorAll(".tab-pane").forEach(p => p.classList.remove("active"));
      btn.classList.add("active");
      const targetId = btn.getAttribute("data-tab");
      const targetPane = document.getElementById(targetId);
      if (targetPane) targetPane.classList.add("active");
    });
  });
}

// Toast helper
function showToast(message, type = "info") {
  const container = document.getElementById("toastContainer");
  if (!container) return;
  const toast = document.createElement("div");
  toast.className = `toast badge-${type}`;
  toast.innerHTML = `<span>${message}</span>`;
  container.appendChild(toast);
  setTimeout(() => toast.remove(), 4000);
}

// Load Upload History
async function loadUploadHistory() {
  const tbody = document.getElementById("uploadHistoryTableBody");
  if (!tbody) return;

  try {
    const res = await fetch("/api/upload-history?limit=30");
    if (!res.ok) throw new Error(await res.text());
    const json = await res.json();
    const rows = json.history || [];

    if (rows.length === 0) {
      tbody.innerHTML = '<tr><td colspan="8" style="text-align: center; color: var(--text-muted);">Belum ada riwayat berkas yang diunggah.</td></tr>';
      return true;
    }

    tbody.innerHTML = rows.map(r => {
      const sizeKb = r.file_size ? (r.file_size / 1024).toFixed(1) + " KB" : "-";
      const periods = (r.detected_periods || []).join(", ") || "-";
      return `
        <tr>
          <td><code style="font-size: 0.8rem;">${r.upload_timestamp}</code></td>
          <td><strong>${r.original_filename}</strong></td>
          <td><code style="font-size: 0.75rem; color: #0284c7;">${r.saved_filename}</code></td>
          <td>${sizeKb}</td>
          <td><span class="badge badge-neutral">${periods}</span></td>
          <td><strong>${r.upserted_count} baris</strong></td>
          <td><span class="badge ${r.status === 'SUCCESS' ? 'badge-success' : 'badge-danger'}">${r.status}</span></td>
          <td><button type="button" class="btn btn-danger btn-delete-upload" data-upload-id="${r.id}" aria-label="Hapus file mentah tersimpan">Hapus</button></td>
        </tr>
      `;
    }).join("");
    return true;
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="8" style="color: red; text-align: center;">Gagal memuat riwayat: ${err.message}</td></tr>`;
    return false;
  }
}

// Upload Handling
function initUpload() {
  const dropzone = document.getElementById("uploadDropzone");
  const fileInput = document.getElementById("fileInput");
  if (!dropzone || !fileInput) return;

  dropzone.addEventListener("click", () => fileInput.click());

  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  });

  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));

  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    if (e.dataTransfer.files.length > 0) {
      handleFileUpload(e.dataTransfer.files[0]);
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files.length > 0) {
      handleFileUpload(fileInput.files[0]);
      fileInput.value = "";
    }
  });
}

async function handleFileUpload(file) {
  const statusDiv = document.getElementById("uploadStatus");
  statusDiv.style.display = "block";
  statusDiv.innerHTML = `<span class="badge badge-neutral">Mengunggah dan memvalidasi ${file.name}...</span>`;

  const formData = new FormData();
  formData.append("file", file);

  try {
    const res = await fetch("/api/upload", {
      method: "POST",
      body: formData
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Gagal mengunggah file");
    if (data.success) {
      const detected = (data.detected_periods || []).join(", ");
      const latest = data.latest_period || (data.detected_periods && data.detected_periods[data.detected_periods.length - 1]);
      statusDiv.innerHTML = `
        <div style="background: var(--success-bg); border: 1px solid var(--success); padding: 1rem; border-radius: var(--radius-md); margin-top: 0.5rem;">
          <h4 style="color: var(--success); font-weight: 700;">✅ File Berhasil Disinkronisasi!</h4>
          <p style="font-size: 0.85rem; margin-top: 0.25rem;">
            Observasi tersimpan: <strong>${data.upserted_count} baris</strong>.<br>
            Periode terdeteksi: <strong>${detected || 'Otomatis'}</strong>. Periode rilis terbaru: <strong>${latest}</strong>.
          </p>
          <div style="margin-top: 0.75rem;">
            <button class="btn btn-primary" onclick="runPipeline('${latest}')">⚡ Generate BRS Periode ${latest}</button>
          </div>
        </div>
      `;
      showToast(`Dataset ${file.name} berhasil di-ingest! Periode terbaru: ${latest}`, "success");
      await loadPeriods(latest);
      loadObservations();
      loadTimeseries();
      loadUploadHistory();
      if (latest) {
        runPipeline(latest);
      }
    } else {
      statusDiv.innerHTML = `<span class="badge badge-danger">❌ Validasi gagal: ${JSON.stringify(data.validation_report?.errors || 'Error')}</span>`;
      showToast("Validasi dataset gagal!", "danger");
    }
  } catch (err) {
    statusDiv.innerHTML = `<span class="badge badge-danger">Gagal mengunggah: ${err.message}</span>`;
  }
}

// Load Periods
async function loadPeriods(preferredPeriod = null) {
  try {
    const res = await fetch("/api/periods");
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    const periods = data.periods || [];

    const select = document.getElementById("reportPeriodSelect");
    const headerSelect = document.getElementById("headerPeriodSelect");
    const filterSelect = document.getElementById("obsPeriodFilter");

    if (select) select.innerHTML = "";
    if (headerSelect) headerSelect.innerHTML = "";
    if (filterSelect) filterSelect.innerHTML = '<option value="">Semua Periode</option>';

    periods.forEach(p => {
      if (select) {
        const opt = document.createElement("option");
        opt.value = p.code;
        opt.textContent = `${p.label} (${p.code})`;
        select.appendChild(opt);
      }
      if (headerSelect) {
        const optH = document.createElement("option");
        optH.value = p.code;
        optH.textContent = `${p.label} (${p.code})`;
        headerSelect.appendChild(optH);
      }
      if (filterSelect) {
        const optFilter = document.createElement("option");
        optFilter.value = p.code;
        optFilter.textContent = p.label;
        filterSelect.appendChild(optFilter);
      }
    });

    if (periods.length > 0) {
      let chosen = preferredPeriod || currentReport?.metadata?.period;
      if (!chosen) {
        chosen = periods[periods.length - 1].code;
      }
      const matched = periods.find(p => p.code === chosen) || periods[periods.length - 1];
      if (select) select.value = matched.code;
      if (headerSelect) headerSelect.value = matched.code;
      document.getElementById("activePeriodBadge").textContent = `Periode: ${matched.label}`;

      if (!preferredPeriod && !currentReport) {
        runPipeline(matched.code);
      }
    }
  } catch (err) {
    console.error("Error loading periods:", err);
    showToast("Gagal memuat daftar periode: " + err.message, "danger");
  }
}

// Load Observations Table
async function loadObservations() {
  const period = document.getElementById("obsPeriodFilter").value;
  const indicator = document.getElementById("obsIndicatorFilter").value;

  let url = `/api/observations?limit=100`;
  if (period) url += `&period_code=${period}`;
  if (indicator) url += `&indicator_code=${indicator}`;

  const tbody = document.getElementById("observationsTableBody");
  tbody.innerHTML = '<tr><td colspan="8" style="text-align: center;">Memuat data observasi...</td></tr>';

  try {
    const res = await fetch(url);
    if (!res.ok) throw new Error(await res.text());
    const result = await res.json();
    const rows = result.data || [];

    if (rows.length === 0) {
      tbody.innerHTML = '<tr><td colspan="8" style="text-align: center;">Tidak ada data observasi ditemukan.</td></tr>';
      return;
    }

    tbody.innerHTML = rows.map(o => {
      const prov = o.provenance || {};
      const provStr = `${prov.sheet_name || '-'} [${prov.source_cell || '-'}]`;
      return `
        <tr>
          <td><code>${o.observation_id.split('_').slice(1, 4).join('_')}</code></td>
          <td><strong>${o.period_label}</strong></td>
          <td><span class="badge ${o.indicator_code === 'TPK' ? 'badge-neutral' : 'badge-success'}">${o.indicator_code}</span></td>
          <td>${o.category_code}</td>
          <td>${o.subcategory_code || 'GABUNGAN'}</td>
          <td><strong>${o.value}</strong></td>
          <td>${o.unit}</td>
          <td><span class="prov-tag">${provStr}</span></td>
        </tr>
      `;
    }).join("");
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="8" style="color: red; text-align: center;">Gagal memuat: ${err.message}</td></tr>`;
  }
}

// Timeseries Chart
async function loadTimeseries(periodCode = null) {
  try {
    const activeP = periodCode || (document.getElementById("headerPeriodSelect")?.value) || (document.getElementById("reportPeriodSelect")?.value);
    let url = "/api/timeseries?limit=13";
    if (activeP) url += `&period_code=${activeP}`;

    const res = await fetch(url);
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();

    const chartCardTitle = document.getElementById("trendChartTitle");
    if (chartCardTitle && data.labels && data.labels.length > 0) {
      chartCardTitle.textContent = `📈 Tren Perkembangan TPK 13 Bulan (${data.labels[0]} - ${data.labels[data.labels.length - 1]})`;
    }

    const ctx = document.getElementById("trendChart").getContext("2d");
    if (trendChartInstance) trendChartInstance.destroy();

    trendChartInstance = new Chart(ctx, {
      type: "line",
      data: {
        labels: data.labels,
        datasets: [
          {
            label: "TPK Gabungan (Total)",
            data: data.total,
            borderColor: "#0284c7",
            backgroundColor: "rgba(2, 132, 199, 0.1)",
            borderWidth: 3,
            tension: 0.3,
            fill: true
          },
          {
            label: "TPK Hotel Bintang",
            data: data.bintang,
            borderColor: "#f59e0b",
            borderWidth: 2,
            borderDash: [5, 5],
            tension: 0.3,
            fill: false
          },
          {
            label: "TPK Hotel Nonbintang",
            data: data.nonbintang,
            borderColor: "#10b981",
            borderWidth: 2,
            borderDash: [3, 3],
            tension: 0.3,
            fill: false
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: "top" },
          tooltip: {
            callbacks: {
              label: (context) => `${context.dataset.label}: ${context.parsed.y}%`
            }
          }
        },
        scales: {
          y: {
            title: { display: true, text: "Tingkat Penghunian Kamar (%)" },
            min: 0,
            max: 80
          }
        }
      }
    });
  } catch (err) {
    console.error("Error loading timeseries:", err);
  }
}


// Pipeline Execution
async function runPipeline(periodCode) {
  const requestId = ++latestPipelineRequest;
  const periodBadge = document.getElementById("activePeriodBadge");
  const previousPeriod = currentReport?.metadata?.period;
  const previousPeriodLabel = currentReport?.metadata?.period_label;
  if (periodBadge) periodBadge.textContent = `Periode: Memproses ${periodCode}...`;
  showToast(`Menjalankan pipeline untuk periode ${periodCode}...`, "info");
  try {
    const manualNo = document.getElementById("manualReleaseNoInput")?.value?.trim();
    const payload = { period_code: periodCode };
    if (manualNo) {
      payload.release_no = manualNo;
    }
    const res = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
    if (!res.ok) throw new Error(await res.text());

    const report = await res.json();
    if (requestId !== latestPipelineRequest) return;
    currentReport = report;
    currentFacts = currentReport.facts || [];

    showToast("Pipeline statistik berhasil dijalankan!", "success");
    renderReportData(currentReport);
  } catch (err) {
    if (requestId === latestPipelineRequest) {
      if (periodBadge) {
        periodBadge.textContent = previousPeriodLabel ? `Periode: ${previousPeriodLabel}` : "Periode: Gagal dimuat";
      }
      if (previousPeriod) {
        const headerSelect = document.getElementById("headerPeriodSelect");
        const reportSelect = document.getElementById("reportPeriodSelect");
        if (headerSelect) headerSelect.value = previousPeriod;
        if (reportSelect) reportSelect.value = previousPeriod;
      }
      showToast("Gagal menjalankan pipeline: " + err.message, "danger");
    }
  }
}

// Render Report Artifacts across all tabs
function renderReportData(report) {
  // Update header badge and manual release no input placeholder
  document.getElementById("activePeriodBadge").textContent = `Periode: ${report.metadata.period_label}`;
  const periodSelect = document.getElementById("headerPeriodSelect");
  const reportPeriodSelect = document.getElementById("reportPeriodSelect");
  if (periodSelect && report.metadata.period) periodSelect.value = report.metadata.period;
  if (reportPeriodSelect && report.metadata.period) reportPeriodSelect.value = report.metadata.period;
  const manualNoEl = document.getElementById("manualReleaseNoInput");
  if (manualNoEl && report.metadata?.release_no) {
    manualNoEl.placeholder = report.metadata.release_no;
  }
  if (report.metadata && report.metadata.period) {
    loadTimeseries(report.metadata.period);
  }

  // 1. Metrics Overview
  const facts = report.facts || [];
  const factMap = {};
  facts.forEach(f => factMap[f.fact_code] = f);

  const tpkTot = factMap["TPK_TOTAL_LEVEL"];
  const tpkTotMom = factMap["TPK_TOTAL_MOM"];
  const tpkBin = factMap["TPK_BINTANG_LEVEL"];
  const tpkBinMom = factMap["TPK_BINTANG_MOM"];
  const tpkNon = factMap["TPK_NONBINTANG_LEVEL"];
  const tpkNonMom = factMap["TPK_NONBINTANG_MOM"];
  const rlmtTot = factMap["RLMT_TOTAL_LEVEL"] || factMap["RLMT_TOTAL_GABUNGAN_LEVEL"];
  const rlmtTotMom = factMap["RLMT_TOTAL_MOM"] || factMap["RLMT_TOTAL_GABUNGAN_MOM"];

  if (tpkTot) document.getElementById("valTpkTotal").textContent = `${tpkTot.value.value}%`;
  if (tpkTotMom && tpkTotMom.comparison) {
    const c = tpkTotMom.comparison;
    const isUp = c.direction === "increase";
    document.getElementById("trendTpkTotal").innerHTML = `
      <span class="${isUp ? 'trend-up' : 'trend-down'}">${isUp ? '▲' : '▼'} ${Math.abs(c.change_value)} pt MoM</span>
      <span style="color: var(--text-muted); font-size: 0.75rem;">(vs ${c.period_label})</span>
    `;
  }

  if (tpkBin) document.getElementById("valTpkBintang").textContent = `${tpkBin.value.value}%`;
  if (tpkBinMom && tpkBinMom.comparison) {
    const c = tpkBinMom.comparison;
    const isUp = c.direction === "increase";
    document.getElementById("trendTpkBintang").innerHTML = `
      <span class="${isUp ? 'trend-up' : 'trend-down'}">${isUp ? '▲' : '▼'} ${Math.abs(c.change_value)} pt MoM</span>
    `;
  }

  if (tpkNon) document.getElementById("valTpkNonbintang").textContent = `${tpkNon.value.value}%`;
  if (tpkNonMom && tpkNonMom.comparison) {
    const c = tpkNonMom.comparison;
    const isUp = c.direction === "increase";
    document.getElementById("trendTpkNonbintang").innerHTML = `
      <span class="${isUp ? 'trend-up' : 'trend-down'}">${isUp ? '▲' : '▼'} ${Math.abs(c.change_value)} pt MoM</span>
    `;
  }

  if (rlmtTot) document.getElementById("valRlmtTotal").textContent = `${rlmtTot.value.value} mlm`;
  if (rlmtTotMom && rlmtTotMom.comparison) {
    const c = rlmtTotMom.comparison;
    const isUp = c.direction === "increase";
    document.getElementById("trendRlmtTotal").innerHTML = `
      <span class="${isUp ? 'trend-up' : 'trend-down'}">${isUp ? '▲' : '▼'} ${Math.abs(c.change_value)} malam MoM</span>
    `;
  }

  // 2. FactJSON Table
  const factTbody = document.getElementById("factTableBody");
  factTbody.innerHTML = facts.map(f => {
    const comp = f.comparison || {};
    const prov = (f.provenance && f.provenance[0]) || {};
    const dirBadge = comp.direction === "increase"
      ? '<span class="badge badge-success">▲ Naik</span>'
      : comp.direction === "decrease"
      ? '<span class="badge badge-danger">▼ Turun</span>'
      : '-';

    return `
      <tr>
        <td><strong><code>${f.fact_code}</code></strong></td>
        <td><span class="badge badge-neutral">${f.fact_type}</span></td>
        <td><strong>${f.value.value} ${f.value.unit}</strong></td>
        <td>${comp.previous_value !== undefined && comp.previous_value !== null ? `${comp.previous_value} ${f.value.unit}` : '-'}</td>
        <td>${comp.change_value !== undefined && comp.change_value !== null ? `${comp.change_value > 0 ? '+' : ''}${comp.change_value}` : '-'}</td>
        <td>${dirBadge}</td>
        <td><code style="font-size: 0.75rem;">${f.calculation.formula_id || f.calculation.method}</code></td>
        <td><span class="prov-tag">${prov.sheet_name || '-'} [${prov.source_cell || '-'}]</span></td>
      </tr>
    `;
  }).join("");

  // 3. Insights Container
  const insContainer = document.getElementById("insightsContainer");
  const insights = report.insights || [];
  insContainer.innerHTML = insights.map(ins => `
    <div style="background: var(--bg-alt); border-left: 4px solid var(--accent); padding: 1rem; border-radius: var(--radius-md);">
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
        <h4 style="font-size: 0.95rem; font-weight: 700;">${ins.title}</h4>
        <span class="badge badge-warning">${ins.priority.toUpperCase()}</span>
      </div>
      <p style="font-size: 0.9rem; margin-bottom: 0.5rem;">${ins.description}</p>
      <div style="font-size: 0.75rem; color: var(--text-muted);">
        <strong>Rasional:</strong> ${ins.rationale}
      </div>
    </div>
  `).join("");

  // 4. Content Plan
  const planContainer = document.getElementById("contentPlanContainer");
  const planSections = report.content_plan?.sections || [];
  planContainer.innerHTML = planSections.map(sec => `
    <div style="border: 1px solid var(--border); border-radius: var(--radius-md); padding: 1rem; background: var(--bg-card);">
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem;">
        <h4 style="font-size: 0.95rem; font-weight: 700; color: var(--primary-light);"><code>${sec.section_code}</code> — ${sec.section_title}</h4>
        <span class="badge badge-neutral">Maks. ${sec.generation_constraints.max_sentences || 5} Kalimat</span>
      </div>
      <p style="font-size: 0.85rem; color: var(--text-muted); margin-bottom: 0.5rem;"><strong>Tujuan:</strong> ${sec.objective}</p>
      <div style="font-size: 0.8rem;">
        <strong>Fakta yang Ditugaskan:</strong>
        ${sec.fact_refs.map(fid => `<span class="badge badge-neutral" style="margin: 0.1rem;">${fid}</span>`).join("")}
      </div>
    </div>
  `).join("");

  // 5. Verification & Narrative Section Editor
  const vSum = report.verification_summary || {};
  document.getElementById("badgeReportStatus").innerHTML = report.status === "verified"
    ? '<span style="color: var(--success);">VERIFIED (Lolos)</span>'
    : '<span style="color: var(--warning);">REVIEW REQUIRED</span>';
  document.getElementById("valTotalClaims").textContent = vSum.total_claims || 0;
  document.getElementById("valPassedClaims").textContent = vSum.passed || 0;
  document.getElementById("valFailedClaims").textContent = (vSum.failed || 0) + (vSum.review_required || 0);

  renderNarrativeSections(report);

  // 6. Report preview (seven-slide layout)
  renderSlidePreviews(report);

  // 7. Update report download link
  const btnJson = document.getElementById("btnDownloadReportJson");
  if (btnJson) btnJson.href = `/api/report/${report.report_id}/download/json`;
}

// Render Interactive Narrative Editor with Claims Highlighting
function renderNarrativeSections(report) {
  const container = document.getElementById("narrativeSectionsContainer");
  const sections = report.sections || [];

  container.innerHTML = sections.map(sec => {
    // Generate text with highlighted claim chips
    let highlightedText = sec.text;

    // Sort claims by text length descending so longer phrases match first
    const sortedClaims = [...sec.claims].sort((a, b) => b.claim_text.length - a.claim_text.length);

    sortedClaims.forEach(c => {
      const ver = sec.verification_results.find(v => v.claim_id === c.claim_id);
      const isFail = ver && ver.result === "FAIL";
      const chipClass = isFail ? "claim-chip fail" : "claim-chip";

      // Replace occurrence
      const regex = new RegExp(`\\b${escapeRegExp(c.claim_text)}\\b`, "i");
      highlightedText = highlightedText.replace(
        regex,
        `<span class="${chipClass}" data-claim-id="${c.claim_id}" data-sec-code="${sec.section_code}">${c.claim_text}</span>`
      );
    });

    const statusBadge = sec.verified
      ? '<span class="badge badge-success">✓ Terverifikasi</span>'
      : '<span class="badge badge-warning">⚠ Belum Terverifikasi / Butuh Review</span>';

    return `
      <div class="card" id="card_sec_${sec.section_code}">
        <div class="card-header">
          <div>
            <h3 class="card-title">${sec.title}</h3>
            <span class="card-subtitle">Kode: <code>${sec.section_code}</code></span>
          </div>
          <div>${statusBadge}</div>
        </div>

        <div class="narrative-box">
          ${highlightedText}
        </div>

        <div style="margin-top: 1rem;">
          <details>
            <summary style="cursor: pointer; font-size: 0.85rem; font-weight: 600; color: var(--primary-light);">✏️ Edit Narasi Teks (Human-in-the-Loop)</summary>
            <div style="margin-top: 0.75rem;">
              <textarea id="edit_text_${sec.section_code}" style="width: 100%; min-height: 100px; padding: 0.75rem; border-radius: var(--radius-md); border: 1px solid var(--border); font-family: inherit; font-size: 0.9rem;">${sec.text}</textarea>
              <div style="margin-top: 0.5rem; display: flex; gap: 0.5rem;">
                <button class="btn btn-primary" onclick="saveSectionNarrative('${report.report_id}', '${sec.section_code}')">Simpan & Verifikasi Ulang</button>
              </div>
            </div>
          </details>
        </div>
      </div>
    `;
  }).join("");

  // Attach click listeners to claim chips
  document.querySelectorAll(".claim-chip").forEach(chip => {
    chip.addEventListener("click", () => {
      const claimId = chip.getAttribute("data-claim-id");
      const secCode = chip.getAttribute("data-sec-code");
      showClaimModal(secCode, claimId);
    });
  });

  // Render Slide Previews
  renderSlidePreviews(report);
}

function escapeRegExp(string) {
  return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// Show Claim Detail Modal
function showClaimModal(secCode, claimId) {
  if (!currentReport) return;
  const sec = currentReport.sections.find(s => s.section_code === secCode);
  if (!sec) return;
  const claim = sec.claims.find(c => c.claim_id === claimId);
  const ver = sec.verification_results.find(v => v.claim_id === claimId);
  if (!claim) return;

  const modalBody = document.getElementById("modalClaimBody");
  modalBody.innerHTML = `
    <div style="margin-bottom: 1rem;">
      <p style="font-size: 0.85rem; color: var(--text-muted);">Teks Klaim:</p>
      <h3 style="font-size: 1.25rem; font-weight: 800; color: var(--primary-light); margin: 0.25rem 0;">"${claim.claim_text}"</h3>
      <span class="badge badge-neutral">Tipe: ${claim.claim_type}</span>
    </div>

    <div style="margin-bottom: 1rem; background: var(--bg-alt); padding: 0.75rem; border-radius: var(--radius-md);">
      <p style="font-size: 0.8rem; color: var(--text-muted); margin-bottom: 0.25rem;">Konteks Kalimat:</p>
      <p style="font-size: 0.85rem; font-style: italic;">"${claim.extraction?.sentence || '-'}"</p>
    </div>

    <h4 style="font-size: 0.95rem; font-weight: 700; margin-bottom: 0.5rem;">Hasil Pemeriksaan Verifikasi:</h4>
    ${(ver?.checks || []).map(ch => `
      <div style="border-left: 3px solid ${ch.status === 'PASS' ? 'var(--success)' : 'var(--danger)'}; background: var(--bg-card); padding: 0.5rem 0.75rem; margin-bottom: 0.5rem; border-radius: 4px; box-shadow: var(--shadow-sm);">
        <div style="display: flex; justify-content: space-between; font-size: 0.8rem;">
          <strong>Pemeriksaan: ${ch.check_type.toUpperCase()}</strong>
          <span class="badge ${ch.status === 'PASS' ? 'badge-success' : 'badge-danger'}">${ch.status}</span>
        </div>
        <p style="font-size: 0.85rem; margin-top: 0.25rem;">${ch.message}</p>
        <p style="font-size: 0.75rem; color: var(--text-muted); margin-top: 0.2rem;">Ekspektasi: ${ch.expected} • Observasi: ${ch.observed}</p>
      </div>
    `).join("")}
  `;

  document.getElementById("claimModal").style.display = "flex";
}

// Save Narrative & Re-verify
async function saveSectionNarrative(reportId, secCode) {
  const newText = document.getElementById(`edit_text_${secCode}`).value;
  try {
    const res = await fetch(`/api/report/${reportId}/section/${secCode}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ section_code: secCode, new_text: newText })
    });
    if (!res.ok) throw new Error(await res.text());

    // Re-verify
    reverifyReport();
  } catch (err) {
    showToast("Gagal menyimpan teks: " + err.message, "danger");
  }
}

async function reverifyReport() {
  if (!currentReport) {
    showToast("Generate atau pilih laporan terlebih dahulu.", "warning");
    return;
  }
  const button = document.getElementById("btnReverifyAll");
  const originalLabel = button?.textContent;
  if (button) {
    button.disabled = true;
    button.textContent = "⏳ Memverifikasi...";
  }
  showToast("Menjalankan ulang verifikasi fakta...", "info");
  try {
    const res = await fetch(`/api/report/${currentReport.report_id}/reverify`, {
      method: "POST"
    });
    if (!res.ok) throw new Error(await res.text());
    currentReport = await res.json();
    renderReportData(currentReport);
    showToast("Verifikasi selesai diperbarui!", "success");
  } catch (err) {
    showToast("Gagal verifikasi: " + err.message, "danger");
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = originalLabel;
    }
  }
}

async function approveReport() {
  if (!currentReport) {
    showToast("Generate atau pilih laporan terlebih dahulu.", "warning");
    return;
  }
  const button = document.getElementById("btnApproveReport");
  const originalLabel = button?.textContent;
  if (button) {
    button.disabled = true;
    button.textContent = "⏳ Menyimpan...";
  }
  try {
    const res = await fetch(`/api/report/${currentReport.report_id}/approve`, {
      method: "POST"
    });
    if (!res.ok) throw new Error(await res.text());
    currentReport = await res.json();
    renderReportData(currentReport);
    showToast("Laporan Berhasil Disetujui & Difinalisasi!", "success");
  } catch (err) {
    showToast("Gagal menyetujui: " + err.message, "danger");
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = originalLabel;
    }
  }
}

// Render Slide Previews (Matching 7-Slide Layout)
function renderSlidePreviews(report) {
  const meta = report.metadata || {};
  const secDict = {};
  (report.sections || []).forEach(s => secDict[s.section_code] = s);

  // Sync narrative mode selector with current report metadata
  const modeSelect = document.getElementById("narrativeModeSelect");
  if (modeSelect && meta.narrative_mode) {
    modeSelect.value = meta.narrative_mode;
  }

  // Slide 1
  const s1Rel = document.getElementById("s1ReleaseNo");
  if (s1Rel) s1Rel.textContent = `${meta.release_no || ''}, ${meta.release_date || ''}`;
  const s1Title = document.getElementById("s1Title");
  if (s1Title) s1Title.textContent = meta.title || "Perkembangan Tingkat Penghunian Kamar Hotel di Kota Tasikmalaya";
  const s1Headline = document.getElementById("s1Headline");
  if (s1Headline) s1Headline.textContent = secDict["COVER_HEADLINE"]?.text || "Tidak ada narasi headline.";

  // Slide 2
  const bullets = secDict["EXECUTIVE_BULLETS"]?.bullets || (secDict["EXECUTIVE_BULLETS"]?.text?.split("\n") || []);
  const s2Bullets = document.getElementById("s2BulletsList");
  if (s2Bullets) s2Bullets.innerHTML = bullets.map(b => `<li>${b}</li>`).join("");

  // Slide 3
  const s3Tpk = document.getElementById("s3TpkNarrative");
  if (s3Tpk) s3Tpk.textContent = secDict["ANALISIS_TPK"]?.text || "Tidak ada narasi TPK.";

  // Slide 4 Table 1 (TPK)
  const facts = report.facts || [];
  const fMap = {};
  facts.forEach(f => fMap[f.fact_code] = f);

  const t1Body = document.querySelector("#s3Table1 tbody");
  if (t1Body) {
    const cats = [
      { name: "Bintang", lvl: "TPK_BINTANG_LEVEL", mom: "TPK_BINTANG_MOM", yoy: "TPK_BINTANG_YOY" },
      { name: "Non bintang", lvl: "TPK_NONBINTANG_LEVEL", mom: "TPK_NONBINTANG_MOM", yoy: "TPK_NONBINTANG_YOY" },
      { name: "Total", lvl: "TPK_TOTAL_LEVEL", mom: "TPK_TOTAL_MOM", yoy: "TPK_TOTAL_YOY" },
    ];

    t1Body.innerHTML = cats.map(c => {
      const fLvl = fMap[c.lvl];
      const fMom = fMap[c.mom];
      const fYoy = fMap[c.yoy];
      return `
        <tr>
          <td><strong>${c.name}</strong></td>
          <td>${fYoy?.comparison?.previous_value ?? '-'}</td>
          <td>${fMom?.comparison?.previous_value ?? '-'}</td>
          <td><strong>${fLvl?.value?.value ?? '-'}</strong></td>
          <td>${fYoy?.comparison?.change_value ?? '-'}</td>
          <td>${fMom?.comparison?.change_value ?? '-'}</td>
        </tr>
      `;
    }).join("");
  }

  // Slide 4 Table 2 (RLMT)
  const t2Body = document.querySelector("#s3Table2 tbody");
  if (t2Body) {
    const rlmtCats = [
      { name: "Asing", lvl: "RLMT_TOTAL_ASING_LEVEL", mom: "RLMT_TOTAL_ASING_MOM", yoy: "RLMT_TOTAL_ASING_YOY" },
      { name: "Indonesia", lvl: "RLMT_TOTAL_NUSANTARA_LEVEL", mom: "RLMT_TOTAL_NUSANTARA_MOM", yoy: "RLMT_TOTAL_NUSANTARA_YOY" },
      { name: "Total", lvl: "RLMT_TOTAL_LEVEL", mom: "RLMT_TOTAL_MOM", yoy: "RLMT_TOTAL_YOY" },
    ];

    t2Body.innerHTML = rlmtCats.map(c => {
      const fLvl = fMap[c.lvl];
      const fMom = fMap[c.mom];
      const fYoy = fMap[c.yoy];
      return `
        <tr>
          <td><strong>${c.name}</strong></td>
          <td>${fYoy?.comparison?.previous_value ?? '-'}</td>
          <td>${fMom?.comparison?.previous_value ?? '-'}</td>
          <td><strong>${fLvl?.value?.value ?? '-'}</strong></td>
        </tr>
      `;
    }).join("");
  }

  // Slide 7
  const s4Title = document.getElementById("s4HeadTitle");
  if (s4Title) s4Title.textContent = meta.head_title || "Kepala BPS Kota Tasikmalaya";
  const s4Name = document.getElementById("s4HeadName");
  if (s4Name) s4Name.textContent = meta.head_name || "Agung Hartadi, S.ST.,M.E";
}

// 1-Click Sync to Google Drive / Sheets
document.addEventListener("DOMContentLoaded", () => {
  const btnSyncDrive = document.getElementById("btnSyncGoogleDrive");
  const sheetsLink = document.getElementById("btnOpenGoogleSheets");
  if (sheetsLink) {
    sheetsLink.addEventListener("click", (event) => {
      if (sheetsLink.getAttribute("aria-disabled") === "true") {
        event.preventDefault();
        showToast("Sinkronkan laporan terlebih dahulu untuk membuka spreadsheet tujuan.", "warning");
      }
    });
  }

  if (btnSyncDrive) {
    btnSyncDrive.addEventListener("click", async () => {
      if (!currentReport) {
        showToast("Silakan generate atau pilih laporan terlebih dahulu.", "warning");
        return;
      }
      btnSyncDrive.disabled = true;
      btnSyncDrive.textContent = "⏳ Menyinkronkan...";
      try {
        const resp = await fetch(`/api/report/${currentReport.report_id}/sync/google`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({})
        });
        const res = await resp.json();
        if (resp.ok && res.success) {
          const sheetsLink = document.getElementById("btnOpenGoogleSheets");
          if (sheetsLink && res.spreadsheet_url) {
            sheetsLink.href = res.spreadsheet_url;
            sheetsLink.setAttribute("aria-disabled", "false");
            sheetsLink.removeAttribute("title");
          }
          showToast("Laporan berhasil disinkronkan ke Google Sheets. Buka Slides dan perbarui objek yang sudah ditautkan.", "success");
        } else {
          showToast(`Gagal sinkron: ${res.detail || res.error || 'Terjadi kesalahan'}`, "danger");
        }
      } catch (err) {
        showToast(`Gagal: ${err.message}`, "danger");
      } finally {
        btnSyncDrive.disabled = false;
        btnSyncDrive.textContent = "☁️ Sinkronkan ke Google Sheets";
      }
    });
  }
});
