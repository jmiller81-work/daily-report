// Pure client-side ETL engine matching the verified Power Query + Office Script rules
// Zero 10/21/1900 dates: blank / non-Completed Actual Complete Date stays null.

(function (global) {
  const ALLOWED_TASKS = new Set([
    "new thin client mac address",
    "new thin client ip address",
    "new thin client host name",
    "new thin client device model",
    "legacy serial number (thin client)",
    "legacy serial number (pc)",
    "legacy thin client mac address",
    "new pc serial number",
    "new pc device model",
    "new pc host name",
    "new pc ip address",
    "legacy printer mac address",
    "legacy serial number (printer)",
    "new printer serial number",
    "new printer host name",
    "new printer ip address",
    "new printer mac address",
    "new printer device model",
    "new pc mac address",
    "new thin client serial number"
  ]);

  const BLOCKED_PHRASES = [
    "liquor - printer",
    "reverted to legacy",
    "asset protection - printer"
  ];

  const PRINTER_MODELS = new Set([
    "MS826 - 100660392",
    "MX722 - 100642469",
    "MX632 - 100696400",
    "MS632 - 100696218",
    "CX735 - 100689788",
    "CX635 - 100710805",
    "MX632 - 100696218",
    "CS531 - 100732042"
  ]);

  const THIN_CLIENT_MODELS = new Set([
    "Thin Client only T655 - 100742503",
    "Thin Client only Lenovo - 100742408",
    "CBL Thin Client Lenovo - 100742408",
    "CBL Thin Client T655 - 100742503"
  ]);

  const PC_MODELS = new Set([
    "Dell Pro Slim Plus QBS1250  RX image - 100728485",
    "Dell Pro Mico Plus  SMPT image - 100728121",
    "Dell Pro Slim Plus QBS1250  MPC image - 100728485",
    "Lenovo Think Station  DVR image - 100742318"
  ]);

  function toText(v) {
    if (v === null || v === undefined) return null;
    const s = String(v).trim();
    return s === "" ? null : s;
  }

  function toInt(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === "number") return Number.isFinite(v) ? Math.trunc(v) : null;
    const s = String(v).trim();
    if (!s) return null;
    // Strict integer check so text notes like "Completed prior to..." become null
    if (!/^-?\d+(\.0+)?$/.test(s)) return null;
    const n = parseInt(s, 10);
    return Number.isFinite(n) ? n : null;
  }

  function excelSerialToDate(serial) {
    // Excel epoch: 1899-12-30 UTC (handles Excel's 1900 leap year bug for dates >= 1900-03-01)
    const ms = Math.round((serial - 25569) * 86400 * 1000);
    const d = new Date(ms);
    if (isNaN(d.getTime())) return null;
    // Convert UTC components to local Date so display matches spreadsheet wall-clock time
    return new Date(
      d.getUTCFullYear(),
      d.getUTCMonth(),
      d.getUTCDate(),
      d.getUTCHours(),
      d.getUTCMinutes(),
      d.getUTCSeconds()
    );
  }

  function dateToExcelSerial(d) {
    if (!(d instanceof Date) || isNaN(d.getTime())) return null;
    const utcMs = Date.UTC(
      d.getFullYear(),
      d.getMonth(),
      d.getDate(),
      d.getHours(),
      d.getMinutes(),
      d.getSeconds()
    );
    return utcMs / 86400000 + 25569;
  }

  function toDateTime(v) {
    if (v === null || v === undefined) return null;
    if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
    if (typeof v === "number") {
      if (!Number.isFinite(v) || v < 1) return null;
      return excelSerialToDate(v);
    }
    const s = String(v).trim();
    if (!s) return null;
    // Numeric Excel serial as string
    if (/^\d+(\.\d+)?$/.test(s)) {
      const num = parseFloat(s);
      if (num >= 1) return excelSerialToDate(num);
      return null;
    }
    // M/d/yy(yy) [H:mm[:ss] [AM|PM]]
    const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?$/i);
    if (m) {
      let yr = parseInt(m[3], 10);
      if (yr < 100) yr += 2000;
      const mo = parseInt(m[1], 10) - 1;
      const da = parseInt(m[2], 10);
      let hr = m[4] ? parseInt(m[4], 10) : 0;
      const mn = m[5] ? parseInt(m[5], 10) : 0;
      const sc = m[6] ? parseInt(m[6], 10) : 0;
      const ampm = m[7] ? m[7].toUpperCase() : null;
      if (ampm === "PM" && hr < 12) hr += 12;
      if (ampm === "AM" && hr === 12) hr = 0;
      const dt = new Date(yr, mo, da, hr, mn, sc);
      return isNaN(dt.getTime()) ? null : dt;
    }
    // ISO yyyy-mm-dd...
    const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (iso) {
      const dt = new Date(
        parseInt(iso[1], 10),
        parseInt(iso[2], 10) - 1,
        parseInt(iso[3], 10),
        iso[4] ? parseInt(iso[4], 10) : 0,
        iso[5] ? parseInt(iso[5], 10) : 0,
        iso[6] ? parseInt(iso[6], 10) : 0
      );
      return isNaN(dt.getTime()) ? null : dt;
    }
    const parsed = new Date(s);
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  function toDateOnly(v) {
    const dt = toDateTime(v);
    if (!dt) return null;
    return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  }

  function sameDay(a, b) {
    if (!a || !b) return false;
    return a.getFullYear() === b.getFullYear() &&
      a.getMonth() === b.getMonth() &&
      a.getDate() === b.getDate();
  }

  function formatDateKey(d) {
    if (!d) return "";
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function normalizeStoreBrand(storeType) {
    const s = (storeType || "").toLowerCase();
    if (s.includes("sam")) return "Sam's Club";
    if (s.includes("walmart")) return "Walmart"; // Groups Walmart, Walmart NHM, Walmart SC
    return "Other";
  }

  function parseCsvFile(file) {
    return new Promise((resolve, reject) => {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (res) => resolve(res.data || []),
        error: (err) => reject(err)
      });
    });
  }

  async function parseMasterRouteFile(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array", cellDates: true });
    const sheetName = wb.SheetNames.includes("Master_Route")
      ? "Master_Route"
      : wb.SheetNames.includes("Site data")
        ? "Site data"
        : wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const rawRows = XLSX.utils.sheet_to_json(ws, { defval: null });

    const byStore = new Map();
    let droppedBlankOrNote = 0;
    let duplicateCount = 0;

    for (const r of rawRows) {
      const storeNum = toInt(r["Store Number"]);
      if (storeNum === null) {
        droppedBlankOrNote++;
        continue;
      }
      const row = {
        "Store Number": storeNum,
        "Store type": toText(r["Store type"]),
        "Tentative Date": toDateOnly(r["Tentative install date"]),
        "Scoped Printers": toInt(r["Total printers"]),
        "Scoped PCs": toInt(r["Total PCs"]),
        "Scoped Thin Clients": toInt(r["Total Thin Clients"]),
        "Total Scoped Count": toInt(r["Total Devices on Site"]),
        "Planned Start Date": toDateOnly(r["Updated Install Date"]),
        _raw: r
      };

      if (!byStore.has(storeNum)) {
        byStore.set(storeNum, row);
      } else {
        duplicateCount++;
        const existing = byStore.get(storeNum);
        if (!existing["Store type"] && row["Store type"]) existing["Store type"] = row["Store type"];
        if (row["Tentative Date"] && (!existing["Tentative Date"] || row["Tentative Date"] < existing["Tentative Date"])) {
          existing["Tentative Date"] = row["Tentative Date"];
        }
        if (row["Planned Start Date"] && (!existing["Planned Start Date"] || row["Planned Start Date"] < existing["Planned Start Date"])) {
          existing["Planned Start Date"] = row["Planned Start Date"];
        }
        for (const k of ["Scoped Printers", "Scoped PCs", "Scoped Thin Clients", "Total Scoped Count"]) {
          if (row[k] !== null && (existing[k] === null || row[k] > existing[k])) existing[k] = row[k];
        }
      }
    }

    return {
      rows: Array.from(byStore.values()),
      rawSheetName: sheetName,
      rawRows,
      stats: {
        totalRawRows: rawRows.length,
        validUniqueStores: byStore.size,
        droppedBlankOrNote,
        duplicateStoresConsolidated: duplicateCount
      }
    };
  }

  function processReportData(sitesRaw, devicesRaw, masterRoute) {
    // 1. Clean Sites
    const sitesClean = [];
    const siteTypeByStore = new Map();
    let sitesSkipped = 0;

    for (const r of sitesRaw) {
      const siteName = toInt(r["Site Name"]);
      if (siteName === null) {
        sitesSkipped++;
        continue;
      }
      const st = toText(r["Site Type"]);
      if (st && !siteTypeByStore.has(siteName)) siteTypeByStore.set(siteName, st);
      sitesClean.push({
        "Site Name": siteName,
        "Work Order Name": toText(r["Work Order Name"]),
        "Scheduled On": toDateOnly(r["Scheduled On"]),
        "Work Hours Estimate": r["Work Hours Estimate"] !== undefined && r["Work Hours Estimate"] !== "" ? Number(r["Work Hours Estimate"]) : null,
        "Work Order Status": toText(r["Work Order Status"]),
        "Completed On": toDateTime(r["Completed On"]),
        "Site Type": st,
        "Start On": toDateTime(r["Start On"]),
        "Rework Status": toText(r["Rework Status"])
      });
    }

    // 2. Clean & Filter Devices (Office Script rules, NO 1900-10-21 replacement)
    const groupStats = new Map();
    let devicesBlankSkipped = 0;

    const candidateRows = [];
    for (const r of devicesRaw) {
      const siteStr = toText(r["Site Name"]);
      const deliv = toText(r["Work Order Deliverable"]);
      if (!siteStr || !deliv) {
        devicesBlankSkipped++;
        continue;
      }
      const wo = toText(r["Work Order"]) || "";
      const task = toText(r["Work Order Task"]) || "";
      const res = toText(r["Result"]) || "";
      const taskLower = task.toLowerCase();
      const isValid = taskLower !== "" && ALLOWED_TASKS.has(taskLower);
      const combined = `${deliv} ${task} ${res}`.toLowerCase();
      const isBlocked = BLOCKED_PHRASES.some((p) => combined.includes(p));

      const gKey = `${wo}||${deliv}`;
      let gs = groupStats.get(gKey);
      if (!gs) {
        gs = { validCount: 0, anyBlocked: false };
        groupStats.set(gKey, gs);
      }
      if (isBlocked) gs.anyBlocked = true;
      if (isValid) gs.validCount++;

      candidateRows.push({ r, gKey, isValid });
    }

    const deviceOrigRows = [];
    let blockedOrShortGroupsRemoved = 0;
    for (const item of candidateRows) {
      const gs = groupStats.get(item.gKey);
      if (!gs || gs.anyBlocked || gs.validCount < 5 || !item.isValid) {
        blockedOrShortGroupsRemoved++;
        continue;
      }
      const siteName = toInt(item.r["Site Name"]);
      if (siteName === null) {
        devicesBlankSkipped++;
        continue;
      }
      deviceOrigRows.push({
        "Site Name": siteName,
        "Work Order": toText(item.r["Work Order"]),
        "Work Order Completed On": toDateTime(item.r["Work Order Completed On"]), // null if blank!
        "Work Order Deliverable": toText(item.r["Work Order Deliverable"]),
        "Work Order Task": toText(item.r["Work Order Task"]),
        "Result": toText(item.r["Result"]),
        "Site Type": toText(item.r["Site Type"]),
        "Completed On": toDateTime(item.r["Completed On"])
      });
    }

    // 3. Build Device Details (grouped by Site Name + deliverable#)
    const devGroups = new Map();
    for (const row of deviceOrigRows) {
      const d = row["Work Order Deliverable"] || "";
      const dotIdx = d.indexOf(".");
      const dNum = dotIdx >= 0 ? toInt(d.slice(0, dotIdx).trim()) : null;
      const afterDot = dotIdx >= 0 ? d.slice(dotIdx + 1).trim() : d;
      const dashIdx = afterDot.lastIndexOf("-");
      const loc = dashIdx >= 0 ? afterDot.slice(0, dashIdx).trim() : afterDot;
      const afterDash = dashIdx >= 0 ? afterDot.slice(dashIdx + 1).trim() : "";
      const hashIdx = afterDash.indexOf("#");
      const devType = afterDash === "" ? null : (hashIdx >= 0 ? afterDash.slice(0, hashIdx).trim() : afterDash);

      const key = `${row["Site Name"]}||${dNum === null ? "" : dNum}`;
      let list = devGroups.get(key);
      if (!list) {
        list = { siteName: row["Site Name"], delivNum: dNum, rows: [] };
        devGroups.set(key, list);
      }
      list.rows.push({ ...row, _loc: loc, _devType: devType });
    }

    const pickFrom = (rows, names) => {
      for (const r of rows) {
        if (r["Work Order Task"] && r["Result"] && names.includes(r["Work Order Task"])) {
          return r["Result"];
        }
      }
      return null;
    };
    const firstNonEmpty = (rows, field) => {
      for (const r of rows) {
        if (r[field] !== null && r[field] !== undefined && r[field] !== "") return r[field];
      }
      return null;
    };

    const deviceDetails = [];
    for (const grp of devGroups.values()) {
      const rows = grp.rows;
      const mRaw = pickFrom(rows, ["New Printer Device Model", "New PC Device Model", "New Thin Client Device Model"]);
      const m = mRaw ? mRaw.trim() : "";
      const sepIdx = m.indexOf(" - ");
      const mName = m === "" ? null : (sepIdx >= 0 ? m.slice(0, sepIdx).trim() : m);
      const mArt = sepIdx >= 0 ? toInt(m.slice(sepIdx + 3).trim()) : null;

      let st = firstNonEmpty(rows, "Site Type");
      if (!st) st = siteTypeByStore.get(grp.siteName) || null;

      deviceDetails.push({
        "Site Name": grp.siteName,
        "Host Name": pickFrom(rows, ["New PC Host Name", "New Thin Client Host Name", "New Printer Host Name"]),
        "Device Type": firstNonEmpty(rows, "_devType"),
        "Location installed": firstNonEmpty(rows, "_loc"),
        "New Serial": pickFrom(rows, ["New PC Serial Number", "New Printer Serial Number", "New Thin Client Serial Number"]),
        "New Article Number": mArt,
        "New Model": mName,
        "Legacy Serial": pickFrom(rows, ["Legacy Serial Number (Printer)", "Legacy Serial Number (PC)", "Legacy Serial Number (Thin Client)"]),
        "Completed On": firstNonEmpty(rows, "Completed On"),
        "New MAC Address": pickFrom(rows, ["New Thin Client Mac Address", "New PC Mac Address", "New Printer Mac Address"]),
        "IP Address": pickFrom(rows, ["New Thin Client IP address", "New Printer IP address", "New PC IP address"]),
        "Work Order Completed On": firstNonEmpty(rows, "Work Order Completed On"),
        "Work Order": firstNonEmpty(rows, "Work Order"),
        "deliverable#": grp.delivNum,
        "model and article.2": mArt,
        "model and article.1": mName,
        "Site Type": st
      });
    }

    // 4. Build Staging Site Summary Data (Site Name + Work Order + Work Order Completed On)
    const siteSummaryDataMap = new Map();
    for (const row of deviceOrigRows) {
      const wo = row["Work Order"] || "";
      const deliv = row["Work Order Deliverable"] || "";
      const key = `${row["Site Name"]}||${wo}||${deliv}`;
      let list = siteSummaryDataMap.get(key);
      if (!list) {
        list = { siteName: row["Site Name"], wo, rows: [] };
        siteSummaryDataMap.set(key, list);
      }
      list.rows.push(row);
    }

    const stagingInstallMap = new Map(); // key: SiteName||WO
    for (const grp of siteSummaryDataMap.values()) {
      const modelAndArticle = pickFrom(grp.rows, ["New Printer Device Model", "New PC Device Model", "New Thin Client Device Model"]);
      const newSerial = pickFrom(grp.rows, ["New PC Serial Number", "New Printer Serial Number", "New Thin Client Serial Number"]);
      if (!modelAndArticle || !newSerial) continue;
      const woCompletedOn = firstNonEmpty(grp.rows, "Work Order Completed On");
      const k = `${grp.siteName}||${grp.wo}`;
      let agg = stagingInstallMap.get(k);
      if (!agg) {
        agg = {
          workOrderCompletedOn: woCompletedOn,
          installedPrinters: 0,
          installedThinClients: 0,
          installedPCs: 0
        };
        stagingInstallMap.set(k, agg);
      } else if (!agg.workOrderCompletedOn && woCompletedOn) {
        agg.workOrderCompletedOn = woCompletedOn;
      }
      if (PRINTER_MODELS.has(modelAndArticle)) agg.installedPrinters++;
      if (THIN_CLIENT_MODELS.has(modelAndArticle)) agg.installedThinClients++;
      if (PC_MODELS.has(modelAndArticle)) agg.installedPCs++;
    }

    // 5. Build Site Summary (Master_Route LEFT JOIN Sites LEFT JOIN Staging Site Summary)
    const sitesByStore = new Map();
    for (const s of sitesClean) {
      const arr = sitesByStore.get(s["Site Name"]) || [];
      arr.push(s);
      sitesByStore.set(s["Site Name"], arr);
    }

    const siteSummary = [];
    let multiWorkOrderSites = 0;
    for (const mr of masterRoute.rows) {
      const store = mr["Store Number"];
      const matchedSites = sitesByStore.get(store) || [null];
      const seenOrders = new Set();
      const orderRows = [];

      for (const s of matchedSites) {
        const woName = s ? s["Work Order Name"] : null;
        const orderKey = `${store}||${woName || ""}`;
        if (seenOrders.has(orderKey)) continue;
        seenOrders.add(orderKey);

        const inst = woName ? stagingInstallMap.get(`${store}||${woName}`) : null;
        const actualComplete = (inst && inst.workOrderCompletedOn) ? inst.workOrderCompletedOn : (s ? s["Completed On"] : null);
        const plannedStart = mr["Planned Start Date"];
        const plannedComplete = plannedStart ? new Date(plannedStart.getFullYear(), plannedStart.getMonth(), plannedStart.getDate() + 2) : null;

        orderRows.push({
          plannedStart,
          plannedComplete,
          actualStart: s ? s["Start On"] : null,
          actualComplete,
          status: (s && s["Work Order Status"]) ? s["Work Order Status"] : "Pending",
          scopedTotal: mr["Total Scoped Count"],
          installedTotal: inst ? (inst.installedPrinters + inst.installedThinClients + inst.installedPCs) : 0,
          scopedPCs: mr["Scoped PCs"],
          installedPCs: inst ? inst.installedPCs : 0,
          scopedTCs: mr["Scoped Thin Clients"],
          installedTCs: inst ? inst.installedThinClients : 0,
          scopedPrinters: mr["Scoped Printers"],
          installedPrinters: inst ? inst.installedPrinters : 0,
          woName,
          scheduledOn: s ? s["Scheduled On"] : null,
          tentativeDate: mr["Tentative Date"],
          storeType: mr["Store type"]
        });
      }

      if (orderRows.length > 1) multiWorkOrderSites++;
      const statuses = orderRows.map((o) => o.status).filter(Boolean);
      const finalStatus = statuses.includes("Completed") ? "Completed" : (statuses[0] || "Pending");
      const maxDate = (arr) => arr.reduce((a, b) => (!a || (b && b > a)) ? b : a, null);
      const minDate = (arr) => arr.reduce((a, b) => (!a || (b && b < a)) ? b : a, null);
      const maxNum = (arr) => arr.reduce((a, b) => (b !== null && (a === null || b > a)) ? b : a, null);
      const sumNum = (arr) => arr.reduce((a, b) => a + (b || 0), 0);

      // CRITICAL FIX: Only keep Actual Complete Date if Site Status === "Completed"
      const rawCompleteDate = maxDate(orderRows.map((o) => o.actualComplete).filter(Boolean));
      const finalCompleteDate = finalStatus === "Completed" ? rawCompleteDate : null;

      siteSummary.push({
        "Site": store,
        "Planned Start Date": minDate(orderRows.map((o) => o.plannedStart).filter(Boolean)),
        "Planned Complete Date": maxDate(orderRows.map((o) => o.plannedComplete).filter(Boolean)),
        "Actual Start Date": minDate(orderRows.map((o) => o.actualStart).filter(Boolean)),
        "Actual Complete Date": finalCompleteDate,
        "Site Status": finalStatus,
        "Total Scoped Count": maxNum(orderRows.map((o) => o.scopedTotal)),
        "Total Installed Count": sumNum(orderRows.map((o) => o.installedTotal)),
        "Scoped PCs": maxNum(orderRows.map((o) => o.scopedPCs)),
        "Installed PC's": sumNum(orderRows.map((o) => o.installedPCs)),
        "Scoped Thin Clients": maxNum(orderRows.map((o) => o.scopedTCs)),
        "Installed Thin Clients": sumNum(orderRows.map((o) => o.installedTCs)),
        "Scoped Printers": maxNum(orderRows.map((o) => o.scopedPrinters)),
        "Installed Printers": sumNum(orderRows.map((o) => o.installedPrinters)),
        "Work Order Name": Array.from(new Set(orderRows.map((o) => o.woName).filter(Boolean))).join(", "),
        "Scheduled On": minDate(orderRows.map((o) => o.scheduledOn).filter(Boolean)),
        "Tentative Date": minDate(orderRows.map((o) => o.tentativeDate).filter(Boolean)),
        "Store type": orderRows.map((o) => o.storeType).find(Boolean) || null
      });
    }

    siteSummary.sort((a, b) => a["Site"] - b["Site"]);

    const mrStoreSet = new Set(masterRoute.rows.map((m) => m["Store Number"]));
    const missingFromMaster = new Set();
    for (const [store, matchedSites] of sitesByStore.entries()) {
      if (mrStoreSet.has(store)) continue;
      missingFromMaster.add(store);

      const seenOrders = new Set();
      const orderRows = [];
      for (const s of matchedSites) {
        const woName = s["Work Order Name"] || null;
        const orderKey = `${store}||${woName || ""}`;
        if (seenOrders.has(orderKey)) continue;
        seenOrders.add(orderKey);

        const inst = woName ? stagingInstallMap.get(`${store}||${woName}`) : null;
        const actualComplete = (inst && inst.workOrderCompletedOn) ? inst.workOrderCompletedOn : s["Completed On"];
        const plannedStart = s["Scheduled On"];
        const plannedComplete = plannedStart ? new Date(plannedStart.getFullYear(), plannedStart.getMonth(), plannedStart.getDate() + 2) : null;

        orderRows.push({
          plannedStart,
          plannedComplete,
          actualStart: s["Start On"],
          actualComplete,
          status: s["Work Order Status"] || "Pending",
          installedTotal: inst ? (inst.installedPrinters + inst.installedThinClients + inst.installedPCs) : 0,
          installedPCs: inst ? inst.installedPCs : 0,
          installedTCs: inst ? inst.installedThinClients : 0,
          installedPrinters: inst ? inst.installedPrinters : 0,
          woName,
          scheduledOn: s["Scheduled On"],
          storeType: s["Site Type"]
        });
      }

      if (orderRows.length > 1) multiWorkOrderSites++;
      const statuses = orderRows.map((o) => o.status).filter(Boolean);
      const finalStatus = statuses.includes("Completed") ? "Completed" : (statuses[0] || "Pending");
      const maxDate = (arr) => arr.reduce((a, b) => (!a || (b && b > a)) ? b : a, null);
      const minDate = (arr) => arr.reduce((a, b) => (!a || (b && b < a)) ? b : a, null);
      const sumNum = (arr) => arr.reduce((a, b) => a + (b || 0), 0);
      const rawCompleteDate = maxDate(orderRows.map((o) => o.actualComplete).filter(Boolean));
      const finalCompleteDate = finalStatus === "Completed" ? rawCompleteDate : null;

      siteSummary.push({
        "Site": store,
        "Planned Start Date": minDate(orderRows.map((o) => o.plannedStart).filter(Boolean)),
        "Planned Complete Date": maxDate(orderRows.map((o) => o.plannedComplete).filter(Boolean)),
        "Actual Start Date": minDate(orderRows.map((o) => o.actualStart).filter(Boolean)),
        "Actual Complete Date": finalCompleteDate,
        "Site Status": finalStatus,
        "Total Scoped Count": null,
        "Total Installed Count": sumNum(orderRows.map((o) => o.installedTotal)),
        "Scoped PCs": null,
        "Installed PC's": sumNum(orderRows.map((o) => o.installedPCs)),
        "Scoped Thin Clients": null,
        "Installed Thin Clients": sumNum(orderRows.map((o) => o.installedTCs)),
        "Scoped Printers": null,
        "Installed Printers": sumNum(orderRows.map((o) => o.installedPrinters)),
        "Work Order Name": Array.from(new Set(orderRows.map((o) => o.woName).filter(Boolean))).join(", "),
        "Scheduled On": minDate(orderRows.map((o) => o.scheduledOn).filter(Boolean)),
        "Tentative Date": null,
        "Store type": orderRows.map((o) => o.storeType).find(Boolean) || null
      });
    }

    siteSummary.sort((a, b) => a["Site"] - b["Site"]);

    return {
      siteSummary,
      deviceDetails,
      sitesClean,
      devicesClean: deviceOrigRows,
      stats: {
        sitesRows: sitesClean.length,
        sitesSkipped,
        devicesKeptRows: deviceOrigRows.length,
        devicesBlankSkipped,
        blockedOrShortGroupsRemoved,
        deviceDetailsCount: deviceDetails.length,
        siteSummaryCount: siteSummary.length,
        multiWorkOrderSites,
        sitesMissingFromMasterRoute: missingFromMaster.size,
        masterRouteStats: masterRoute.stats
      }
    };
  }

  function computeDailyMetrics(siteSummary, reportDate) {
    const brands = ["Walmart", "Sam's Club"];
    const daily = {};
    const projectToDate = {};

    for (const b of brands) {
      daily[b] = {
        scheduled: 0,
        scheduledCompleted: 0,
        rescheduled: 0,
        rescheduledCompleted: 0,
        inProgress: 0,
        pcsScoped: 0,
        pcsInstalled: 0,
        tcsScoped: 0,
        tcsInstalled: 0,
        printersScoped: 0,
        printersInstalled: 0
      };
      projectToDate[b] = {
        sitesScheduledToDate: 0,
        sitesCompleted: 0,
        pcsScoped: 0,
        pcsInstalled: 0,
        tcsScoped: 0,
        tcsInstalled: 0,
        printersScoped: 0,
        printersInstalled: 0
      };
    }

    const completedSites = [];

    for (const row of siteSummary) {
      const brand = normalizeStoreBrand(row["Store type"]);
      if (brand !== "Walmart" && brand !== "Sam's Club") continue;
      const p = projectToDate[brand];
      const d = daily[brand];

      if (row["Scheduled On"] || row["Planned Start Date"]) {
        p.sitesScheduledToDate++;
      }
      if (row["Site Status"] === "Completed") {
        p.sitesCompleted++;
        completedSites.push({
          store: row["Site"],
          brand,
          completedDate: row["Actual Complete Date"]
        });
      }
      p.pcsScoped += row["Scoped PCs"] || 0;
      p.pcsInstalled += row["Installed PC's"] || 0;
      p.tcsScoped += row["Scoped Thin Clients"] || 0;
      p.tcsInstalled += row["Installed Thin Clients"] || 0;
      p.printersScoped += row["Scoped Printers"] || 0;
      p.printersInstalled += row["Installed Printers"] || 0;

      // Daily metrics for reportDate
      const isPlannedToday = sameDay(row["Planned Start Date"], reportDate);
      const isCompletedToday = row["Site Status"] === "Completed" && sameDay(row["Actual Complete Date"], reportDate);
      const isIncomplete = row["Site Status"] === "Incomplete" &&
        (isPlannedToday || sameDay(row["Actual Start Date"], reportDate));
      const isInProgress = row["Site Status"] === "In Progress" || row["Site Status"] === "End of Day" || row["Site Status"] === "Precheck Complete" || row["Site Status"] === "Paperwork";

      if (isPlannedToday) d.scheduled++;
      if (isCompletedToday) d.scheduledCompleted++;
      if (isIncomplete) d.rescheduled++;
      if (isInProgress && (isPlannedToday || sameDay(row["Actual Start Date"], reportDate))) d.inProgress++;

      if (isPlannedToday || isCompletedToday) {
        d.pcsScoped += row["Scoped PCs"] || 0;
        d.pcsInstalled += row["Installed PC's"] || 0;
        d.tcsScoped += row["Scoped Thin Clients"] || 0;
        d.tcsInstalled += row["Installed Thin Clients"] || 0;
        d.printersScoped += row["Scoped Printers"] || 0;
        d.printersInstalled += row["Installed Printers"] || 0;
      }
    }

    return { daily, projectToDate, completedSites };
  }

  function formatDateTimeCsv(d) {
    if (!(d instanceof Date) || isNaN(d.getTime())) return "";
    const m = d.getMonth() + 1;
    const day = d.getDate();
    const y = d.getFullYear();
    const hr = d.getHours();
    const mn = String(d.getMinutes()).padStart(2, "0");
    return `${m}/${day}/${y} ${hr}:${mn}`;
  }

  function buildCleanedSitesCsv(sitesClean) {
    const cols = [
      "Site Name", "Work Order Name", "Scheduled On", "Work Hours Estimate",
      "Work Order Status", "Completed On", "Site Type", "Start On", "Rework Status"
    ];
    const data = sitesClean.map((r) => [
      r["Site Name"],
      r["Work Order Name"] ?? "",
      formatDateTimeCsv(r["Scheduled On"]),
      r["Work Hours Estimate"] ?? "",
      r["Work Order Status"] ?? "",
      formatDateTimeCsv(r["Completed On"]),
      r["Site Type"] ?? "",
      formatDateTimeCsv(r["Start On"]),
      r["Rework Status"] ?? ""
    ]);
    return Papa.unparse({ fields: cols, data });
  }

  function buildCleanedDevicesCsv(devicesClean) {
    const cols = [
      "Site Name", "Work Order", "Work Order Completed On",
      "Work Order Deliverable", "Work Order Task", "Result",
      "Site Type", "Completed On"
    ];
    const data = devicesClean.map((r) => [
      r["Site Name"],
      r["Work Order"] ?? "",
      formatDateTimeCsv(r["Work Order Completed On"]),
      r["Work Order Deliverable"] ?? "",
      r["Work Order Task"] ?? "",
      r["Result"] ?? "",
      r["Site Type"] ?? "",
      formatDateTimeCsv(r["Completed On"])
    ]);
    return Papa.unparse({ fields: cols, data });
  }

  function buildDailyReportWorkbook(siteSummary, deviceDetails, stats, metrics, reportDate) {
    const wb = XLSX.utils.book_new();
    const wsSite = XLSX.utils.json_to_sheet(siteSummary);
    const wsDev = XLSX.utils.json_to_sheet(deviceDetails);

    // Format date columns cleanly
    wsSite["!cols"] = [
      { wch: 8 }, { wch: 14 }, { wch: 16 }, { wch: 18 }, { wch: 18 }, { wch: 16 },
      { wch: 12 }, { wch: 12 }, { wch: 10 }, { wch: 12 }, { wch: 14 }, { wch: 14 },
      { wch: 12 }, { wch: 14 }, { wch: 16 }, { wch: 13 }, { wch: 13 }, { wch: 14 }
    ];
    wsDev["!cols"] = [
      { wch: 10 }, { wch: 18 }, { wch: 14 }, { wch: 24 }, { wch: 18 }, { wch: 14 },
      { wch: 26 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 16 }, { wch: 18 },
      { wch: 14 }, { wch: 12 }, { wch: 14 }, { wch: 26 }, { wch: 14 }
    ];

    XLSX.utils.book_append_sheet(wb, wsSite, "Site Summary");
    XLSX.utils.book_append_sheet(wb, wsDev, "Device Details");

    if (stats && metrics) {
      const badDates = siteSummary.filter(
        (r) => r["Actual Complete Date"] && (r["Site Status"] !== "Completed" || r["Actual Complete Date"].getFullYear() < 2000)
      ).length;
      const wm = metrics.daily["Walmart"];
      const sc = metrics.daily["Sam's Club"];
      const wmP = metrics.projectToDate["Walmart"];
      const scP = metrics.projectToDate["Sam's Club"];
      const dateStr = reportDate ? formatDateKey(reportDate) : "";

      const summaryAoa = [
        ["Data Cleaning & Quality Summary", "Value", "Notes", ""],
        ["Site Summary Rows", stats.siteSummaryCount, `${stats.masterRouteStats.duplicateStoresConsolidated} duplicates merged; 0 AutoFilters`, ""],
        ["Device Details Rows", stats.deviceDetailsCount, `${stats.devicesKeptRows} valid task rows kept`, ""],
        ["Revisit / Multi-WO Sites", stats.multiWorkOrderSites || 0, "Uses latest completion date", ""],
        ["1900 / False Dates", badDates, "Non-Completed dates kept blank", ""],
        ["Master Route Unique Stores", stats.masterRouteStats.validUniqueStores, `${stats.masterRouteStats.droppedBlankOrNote} blank/note rows removed`, ""],
        ["Sites Missing from Master Route", stats.sitesMissingFromMasterRoute || 0, "Included from Sites CSV without Scoped counts", ""],
        ["", "", "", ""],
        [`Daily Call Preview (${dateStr})`, "Walmart", "Sam's Club", "Combined"],
        ["Planned / Scheduled (Report Date)", wm.scheduled, sc.scheduled, wm.scheduled + sc.scheduled],
        ["Completed (Report Date)", wm.scheduledCompleted, sc.scheduledCompleted, wm.scheduledCompleted + sc.scheduledCompleted],
        ["Incomplete (Rescheduled)", wm.rescheduled, sc.rescheduled, wm.rescheduled + sc.rescheduled],
        ["In Progress / EOD / Precheck", wm.inProgress, sc.inProgress, wm.inProgress + sc.inProgress],
        ["PCs Scoped (Report Date)", wm.pcsScoped, sc.pcsScoped, wm.pcsScoped + sc.pcsScoped],
        ["PCs Installed (Report Date)", wm.pcsInstalled, sc.pcsInstalled, wm.pcsInstalled + sc.pcsInstalled],
        ["Thin Clients Scoped (Report Date)", wm.tcsScoped, sc.tcsScoped, wm.tcsScoped + sc.tcsScoped],
        ["Thin Clients Installed (Report Date)", wm.tcsInstalled, sc.tcsInstalled, wm.tcsInstalled + sc.tcsInstalled],
        ["Printers Scoped (Report Date)", wm.printersScoped, sc.printersScoped, wm.printersScoped + sc.printersScoped],
        ["Printers Installed (Report Date)", wm.printersInstalled, sc.printersInstalled, wm.printersInstalled + sc.printersInstalled],
        ["Project to Date: Sites Completed", wmP.sitesCompleted, scP.sitesCompleted, wmP.sitesCompleted + scP.sitesCompleted],
        ["Project to Date: Sites Pending (1942 / 247)", 1942 - wmP.sitesCompleted, 247 - scP.sitesCompleted, (1942 - wmP.sitesCompleted) + (247 - scP.sitesCompleted)]
      ];
      const wsQuality = XLSX.utils.aoa_to_sheet(summaryAoa);
      wsQuality["!cols"] = [{ wch: 42 }, { wch: 16 }, { wch: 46 }, { wch: 14 }];
      XLSX.utils.book_append_sheet(wb, wsQuality, "Data Quality Summary");
    }

    return XLSX.write(wb, { bookType: "xlsx", type: "array", cellDates: true });
  }

  global.WMReportEngine = {
    parseCsvFile,
    parseMasterRouteFile,
    processReportData,
    computeDailyMetrics,
    buildDailyReportWorkbook,
    buildCleanedSitesCsv,
    buildCleanedDevicesCsv,
    dateToExcelSerial,
    formatDateKey,
    sameDay
  };
})(window);
