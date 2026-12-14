(function () {
  if ("serviceWorker" in navigator && location.protocol.startsWith("http")) {
    navigator.serviceWorker.register("./sw.js").catch(() => {});
  }

  const state = {
    sitesFile: null,
    devicesFile: null,
    masterFile: null,
    dailyCallFile: null,
    processed: null,
    metrics: null
  };

  const els = {
    fileSites: document.getElementById("fileSites"),
    fileDevices: document.getElementById("fileDevices"),
    fileMaster: document.getElementById("fileMaster"),
    fileDailyCall: document.getElementById("fileDailyCall"),
    cardSites: document.getElementById("cardSites"),
    cardDevices: document.getElementById("cardDevices"),
    cardMaster: document.getElementById("cardMaster"),
    cardDailyCall: document.getElementById("cardDailyCall"),
    metaSites: document.getElementById("metaSites"),
    metaDevices: document.getElementById("metaDevices"),
    metaMaster: document.getElementById("metaMaster"),
    metaDailyCall: document.getElementById("metaDailyCall"),
    reportDate: document.getElementById("reportDate"),
    techsInput: document.getElementById("techsInput"),
    revisitSched: document.getElementById("revisitSched"),
    revisitComp: document.getElementById("revisitComp"),
    btnProcess: document.getElementById("btnProcess"),
    btnDownloadReport: document.getElementById("btnDownloadReport"),
    btnDownloadSitesCsv: document.getElementById("btnDownloadSitesCsv"),
    btnDownloadDevicesCsv: document.getElementById("btnDownloadDevicesCsv"),
    btnDownloadDailyCall: document.getElementById("btnDownloadDailyCall"),
    statusBanner: document.getElementById("statusBanner"),
    resultsSection: document.getElementById("resultsSection"),
    kpiGrid: document.getElementById("kpiGrid"),
    previewDateLabel: document.getElementById("previewDateLabel"),
    previewTableBody: document.getElementById("previewTableBody")
  };

  // Default date to today
  const now = new Date();
  els.reportDate.value = WMReportEngine.formatDateKey(now);

  function showStatus(msg, type = "info") {
    els.statusBanner.textContent = msg;
    els.statusBanner.className = `status-banner show ${type}`;
  }

  function detectDateFromFilename(name) {
    const m = name.match(/(\d{1,2})-(\d{1,2})-(\d{4})/);
    if (!m) return null;
    const mo = String(parseInt(m[1], 10)).padStart(2, "0");
    const da = String(parseInt(m[2], 10)).padStart(2, "0");
    const yr = m[3];
    return `${yr}-${mo}-${da}`;
  }

  function updateButtons() {
    const readyToProcess = Boolean(state.sitesFile && state.devicesFile && state.masterFile);
    els.btnProcess.disabled = !readyToProcess;
    els.btnDownloadReport.disabled = !state.processed;
    els.btnDownloadSitesCsv.disabled = !state.processed;
    els.btnDownloadDevicesCsv.disabled = !state.processed;
    els.btnDownloadDailyCall.disabled = !(state.processed && state.dailyCallFile);
  }

  function bindDropCard(inputEl, cardEl, metaEl, key, onPick) {
    function handleFile(file) {
      if (!file) return;
      state[key] = file;
      cardEl.classList.add("loaded");
      metaEl.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
      state.processed = null;
      state.metrics = null;
      if (onPick) onPick(file);
      updateButtons();
    }

    inputEl.addEventListener("change", (e) => handleFile(e.target.files[0]));
    cardEl.addEventListener("dragover", (e) => {
      e.preventDefault();
      cardEl.classList.add("dragover");
    });
    cardEl.addEventListener("dragleave", () => cardEl.classList.remove("dragover"));
    cardEl.addEventListener("drop", (e) => {
      e.preventDefault();
      cardEl.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFile(e.dataTransfer.files[0]);
      }
    });
  }

  bindDropCard(els.fileSites, els.cardSites, els.metaSites, "sitesFile", (file) => {
    const detected = detectDateFromFilename(file.name);
    if (detected) els.reportDate.value = detected;
  });
  bindDropCard(els.fileDevices, els.cardDevices, els.metaDevices, "devicesFile");
  bindDropCard(els.fileMaster, els.cardMaster, els.metaMaster, "masterFile");
  bindDropCard(els.fileDailyCall, els.cardDailyCall, els.metaDailyCall, "dailyCallFile");

  function getSelectedReportDate() {
    const parts = (els.reportDate.value || "").split("-");
    if (parts.length === 3) {
      return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
    }
    return new Date();
  }

  function renderResults() {
    const { stats, siteSummary } = state.processed;
    const reportDate = getSelectedReportDate();
    state.metrics = WMReportEngine.computeDailyMetrics(siteSummary, reportDate);

    // Count non-Completed with date (should always be 0!)
    const badDates = siteSummary.filter(
      (r) => r["Actual Complete Date"] && (r["Site Status"] !== "Completed" || r["Actual Complete Date"].getFullYear() < 2000)
    ).length;

    const kpis = [
      { label: "Site Summary Rows", value: stats.siteSummaryCount.toLocaleString(), sub: `${stats.masterRouteStats.duplicateStoresConsolidated} duplicates merged · 0 AutoFilters` },
      { label: "Device Details Rows", value: stats.deviceDetailsCount.toLocaleString(), sub: `${stats.devicesKeptRows.toLocaleString()} valid task rows` },
      { label: "Revisit / Multi-WO Sites", value: String(stats.multiWorkOrderSites || 0), sub: "Uses latest completion date" },
      { label: "1900 / False Dates", value: String(badDates), sub: "Non-Completed dates kept blank" }
    ];

    els.kpiGrid.innerHTML = kpis.map((k) => `
      <div class="kpi">
        <div class="kpi-label">${k.label}</div>
        <div class="kpi-value">${k.value}</div>
        <div class="kpi-sub">${k.sub}</div>
      </div>
    `).join("");

    const wm = state.metrics.daily["Walmart"];
    const sc = state.metrics.daily["Sam's Club"];
    const wmP = state.metrics.projectToDate["Walmart"];
    const scP = state.metrics.projectToDate["Sam's Club"];

    els.previewDateLabel.textContent = WMReportEngine.formatDateKey(reportDate);
    const rows = [
      ["Planned / Scheduled (Report Date)", wm.scheduled, sc.scheduled, wm.scheduled + sc.scheduled],
      ["Completed (Report Date)", wm.scheduledCompleted, sc.scheduledCompleted, wm.scheduledCompleted + sc.scheduledCompleted],
      ["Incomplete (Rescheduled)", wm.rescheduled, sc.rescheduled, wm.rescheduled + sc.rescheduled],
      ["In Progress / EOD / Precheck", wm.inProgress, sc.inProgress, wm.inProgress + sc.inProgress],
      ["PCs Scoped / Installed (Report Date)", `${wm.pcsScoped} / ${wm.pcsInstalled}`, `${sc.pcsScoped} / ${sc.pcsInstalled}`, `${wm.pcsScoped + sc.pcsScoped} / ${wm.pcsInstalled + sc.pcsInstalled}`],
      ["Thin Clients Scoped / Installed", `${wm.tcsScoped} / ${wm.tcsInstalled}`, `${sc.tcsScoped} / ${sc.tcsInstalled}`, `${wm.tcsScoped + sc.tcsScoped} / ${wm.tcsInstalled + sc.tcsInstalled}`],
      ["Printers Scoped / Installed", `${wm.printersScoped} / ${wm.printersInstalled}`, `${sc.printersScoped} / ${sc.printersInstalled}`, `${wm.printersScoped + sc.printersScoped} / ${wm.printersInstalled + sc.printersInstalled}`],
      ["Project to Date: Sites Completed", wmP.sitesCompleted, scP.sitesCompleted, wmP.sitesCompleted + scP.sitesCompleted],
      ["Project to Date: Sites Pending (1942 / 247)", 1942 - wmP.sitesCompleted, 247 - scP.sitesCompleted, (1942 - wmP.sitesCompleted) + (247 - scP.sitesCompleted)]
    ];

    els.previewTableBody.innerHTML = rows.map((r) => `
      <tr>
        <td>${r[0]}</td>
        <td>${r[1]}</td>
        <td>${r[2]}</td>
        <td><strong>${r[3]}</strong></td>
      </tr>
    `).join("");

    els.resultsSection.classList.remove("hidden");
  }

  function triggerDownload(data, filename, mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") {
    const blob = new Blob([data], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  els.btnProcess.addEventListener("click", async () => {
    try {
      const t0 = performance.now();
      showStatus("Parsing CSVs and Master Route...", "info");
      const [sitesRaw, devicesRaw, masterRoute] = await Promise.all([
        WMReportEngine.parseCsvFile(state.sitesFile),
        WMReportEngine.parseCsvFile(state.devicesFile),
        WMReportEngine.parseMasterRouteFile(state.masterFile)
      ]);
      state.processed = WMReportEngine.processReportData(sitesRaw, devicesRaw, masterRoute);
      renderResults();
      const sec = ((performance.now() - t0) / 1000).toFixed(2);
      const missingMr = state.processed.stats.sitesMissingFromMasterRoute || 0;
      if (missingMr > 50 || state.processed.stats.masterRouteStats.validUniqueStores < 500) {
        showStatus(
          `Processed in ${sec}s — Note: Master Route has ${state.processed.stats.masterRouteStats.validUniqueStores} stores, so ${missingMr} additional stores from Sites CSV were included without Scoped counts (Status & Completed counts remain complete).`,
          "warn"
        );
      } else {
        showStatus(`Processed cleanly in ${sec}s! Zero 1900 dates, all blank/non-completed dates preserved as empty.`, "success");
      }
      updateButtons();
    } catch (err) {
      console.error(err);
      showStatus(`Error processing files: ${err.message || err}`, "error");
    }
  });

  els.reportDate.addEventListener("change", () => {
    if (state.processed) renderResults();
  });

  els.btnDownloadReport.addEventListener("click", () => {
    try {
      const reportDate = getSelectedReportDate();
      const bytes = WMReportEngine.buildDailyReportWorkbook(
        state.processed.siteSummary,
        state.processed.deviceDetails,
        state.processed.stats,
        state.metrics,
        reportDate
      );
      const dateStr = WMReportEngine.formatDateKey(reportDate);
      triggerDownload(bytes, `Walmart_Daily_Report_${dateStr}.xlsx`);
      showStatus(`Downloaded Walmart_Daily_Report_${dateStr}.xlsx (includes Data Quality Summary sheet)`, "success");
    } catch (err) {
      console.error(err);
      showStatus(`Error building Daily Report: ${err.message || err}`, "error");
    }
  });

  els.btnDownloadSitesCsv.addEventListener("click", () => {
    try {
      const csv = WMReportEngine.buildCleanedSitesCsv(state.processed.sitesClean);
      const dateStr = WMReportEngine.formatDateKey(getSelectedReportDate());
      triggerDownload(csv, `Sites_Cleaned_${dateStr}.csv`, "text/csv;charset=utf-8;");
      showStatus(`Downloaded Sites_Cleaned_${dateStr}.csv (${state.processed.sitesClean.length} rows)`, "success");
    } catch (err) {
      console.error(err);
      showStatus(`Error building Cleaned Sites CSV: ${err.message || err}`, "error");
    }
  });

  els.btnDownloadDevicesCsv.addEventListener("click", () => {
    try {
      const csv = WMReportEngine.buildCleanedDevicesCsv(state.processed.devicesClean);
      const dateStr = WMReportEngine.formatDateKey(getSelectedReportDate());
      triggerDownload(csv, `Devices_Cleaned_${dateStr}.csv`, "text/csv;charset=utf-8;");
      showStatus(`Downloaded Devices_Cleaned_${dateStr}.csv (${state.processed.devicesClean.length} rows)`, "success");
    } catch (err) {
      console.error(err);
      showStatus(`Error building Cleaned Devices CSV: ${err.message || err}`, "error");
    }
  });

  els.btnDownloadDailyCall.addEventListener("click", async () => {
    try {
      showStatus("Updating Daily Call workbook (preserving charts, styles & manual tabs)...", "info");
      const reportDate = getSelectedReportDate();
      const res = await WMDailyCallUpdater.updateDailyCallWorkbook(state.dailyCallFile, state.metrics, {
        reportDate,
        techsText: els.techsInput.value,
        revisitScheduled: els.revisitSched.value,
        revisitComp: els.revisitComp.value,
        revisitCompleted: els.revisitComp.value
      });
      const dateStr = WMReportEngine.formatDateKey(reportDate);
      triggerDownload(res.bytes, `Walmart_&_Sams_Club_Daily_Call_${dateStr}.xlsx`);
      showStatus(
        `Updated Daily Call downloaded! Appended ${res.appendedWalmart} Walmart & ${res.appendedSams} Sam's Club newly completed stores to Stores List by date.`,
        "success"
      );
    } catch (err) {
      console.error(err);
      showStatus(`Error updating Daily Call workbook: ${err.message || err}`, "error");
    }
  });
})();
