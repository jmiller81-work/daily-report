// Surgical OpenXML updater for "Walmart & Sam's Club Daily Call.xlsx"
// Preserves 100% of charts, styles, conditional formatting, and manual operational tabs.

(function (global) {
  const XML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

  function parseXml(str) {
    return new DOMParser().parseFromString(str, "application/xml");
  }

  function serializeXml(doc) {
    return new XMLSerializer().serializeToString(doc);
  }

  function colToIndex(col) {
    let n = 0;
    for (let i = 0; i < col.length; i++) {
      n = n * 26 + (col.charCodeAt(i) - 64);
    }
    return n;
  }

  function splitRef(ref) {
    const m = ref.match(/^([A-Z]+)(\d+)$/);
    return { col: m[1], row: parseInt(m[2], 10) };
  }

  function getOrCreateRow(sheetDoc, rowNum) {
    const sheetData = sheetDoc.getElementsByTagNameNS(XML_NS, "sheetData")[0];
    const rows = Array.from(sheetData.getElementsByTagNameNS(XML_NS, "row"));
    for (const r of rows) {
      if (parseInt(r.getAttribute("r"), 10) === rowNum) return r;
    }
    const newRow = sheetDoc.createElementNS(XML_NS, "row");
    newRow.setAttribute("r", String(rowNum));
    const after = rows.find((r) => parseInt(r.getAttribute("r"), 10) > rowNum);
    if (after) sheetData.insertBefore(newRow, after);
    else sheetData.appendChild(newRow);
    return newRow;
  }

  function getOrCreateCell(sheetDoc, ref) {
    const { col, row } = splitRef(ref);
    const rowEl = getOrCreateRow(sheetDoc, row);
    const cells = Array.from(rowEl.getElementsByTagNameNS(XML_NS, "c"));
    for (const c of cells) {
      if (c.getAttribute("r") === ref) return c;
    }
    const newCell = sheetDoc.createElementNS(XML_NS, "c");
    newCell.setAttribute("r", ref);
    const targetIdx = colToIndex(col);
    const after = cells.find((c) => colToIndex(splitRef(c.getAttribute("r")).col) > targetIdx);
    if (after) rowEl.insertBefore(newCell, after);
    else rowEl.appendChild(newCell);
    return newCell;
  }

  function setNumericCell(sheetDoc, ref, numVal) {
    const cell = getOrCreateCell(sheetDoc, ref);
    // Remove formula if overwriting a hardcoded/value cell, preserve style `s`
    const existingF = cell.getElementsByTagNameNS(XML_NS, "f")[0];
    if (existingF) cell.removeChild(existingF);
    cell.removeAttribute("t");
    let vEl = cell.getElementsByTagNameNS(XML_NS, "v")[0];
    if (!vEl) {
      vEl = sheetDoc.createElementNS(XML_NS, "v");
      cell.appendChild(vEl);
    }
    vEl.textContent = String(numVal);
  }

  function setInlineStringCell(sheetDoc, ref, textVal) {
    const cell = getOrCreateCell(sheetDoc, ref);
    const existingF = cell.getElementsByTagNameNS(XML_NS, "f")[0];
    if (existingF) cell.removeChild(existingF);
    const existingV = cell.getElementsByTagNameNS(XML_NS, "v")[0];
    if (existingV) cell.removeChild(existingV);
    const existingIs = cell.getElementsByTagNameNS(XML_NS, "is")[0];
    if (existingIs) cell.removeChild(existingIs);

    cell.setAttribute("t", "inlineStr");
    const isEl = sheetDoc.createElementNS(XML_NS, "is");
    const tEl = sheetDoc.createElementNS(XML_NS, "t");
    tEl.textContent = textVal;
    isEl.appendChild(tEl);
    cell.appendChild(isEl);
  }

  function readSharedStrings(ssXmlStr) {
    if (!ssXmlStr) return [];
    const doc = parseXml(ssXmlStr);
    const sis = Array.from(doc.getElementsByTagNameNS(XML_NS, "si"));
    return sis.map((si) => {
      const ts = Array.from(si.getElementsByTagNameNS(XML_NS, "t"));
      return ts.map((t) => t.textContent || "").join("");
    });
  }

  function getCellValue(cell, sharedStrings) {
    if (!cell) return null;
    const t = cell.getAttribute("t");
    if (t === "inlineStr") {
      const tEl = cell.getElementsByTagNameNS(XML_NS, "t")[0];
      return tEl ? tEl.textContent : null;
    }
    const vEl = cell.getElementsByTagNameNS(XML_NS, "v")[0];
    if (!vEl) return null;
    const raw = vEl.textContent;
    if (t === "s") return sharedStrings[parseInt(raw, 10)] ?? null;
    if (t === "str" || t === "e") return raw;
    const n = Number(raw);
    return Number.isFinite(n) ? n : raw;
  }

  function getSheetPathMap(wbXmlStr, relsXmlStr) {
    const wbDoc = parseXml(wbXmlStr);
    const relsDoc = parseXml(relsXmlStr);
    const relMap = new Map();
    for (const rel of Array.from(relsDoc.getElementsByTagName("Relationship"))) {
      relMap.set(rel.getAttribute("Id"), rel.getAttribute("Target"));
    }
    const sheetMap = new Map();
    for (const s of Array.from(wbDoc.getElementsByTagNameNS(XML_NS, "sheet"))) {
      const name = s.getAttribute("name");
      const rid = s.getAttribute("r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      let target = relMap.get(rid) || "";
      target = target.replace(/^\/?xl\//, "");
      sheetMap.set(name, "xl/" + target);
    }
    return sheetMap;
  }

  async function updateDailyCallWorkbook(dailyCallFile, metrics, options) {
    const { reportDate, techsText, revisitScheduled, revisitCompleted } = options;
    const buf = await dailyCallFile.arrayBuffer();
    const zip = await JSZip.loadAsync(buf);

    const wbXmlStr = await zip.file("xl/workbook.xml").async("string");
    const relsXmlStr = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const ssFile = zip.file("xl/sharedStrings.xml");
    const sharedStrings = ssFile ? readSharedStrings(await ssFile.async("string")) : [];
    const sheetMap = getSheetPathMap(wbXmlStr, relsXmlStr);

    const reportSerial = Math.floor(global.WMReportEngine.dateToExcelSerial(reportDate));
    const dateLabel = `${reportDate.getMonth() + 1}/${reportDate.getDate()}`;
    const wm = metrics.daily["Walmart"];
    const sc = metrics.daily["Sam's Club"];
    const wmPtd = metrics.projectToDate["Walmart"];
    const scPtd = metrics.projectToDate["Sam's Club"];

    // 1. Update "Daily counts"
    const dcPath = sheetMap.get("Daily counts");
    if (dcPath && zip.file(dcPath)) {
      const dcDoc = parseXml(await zip.file(dcPath).async("string"));
      setNumericCell(dcDoc, "A2", reportSerial);
      setNumericCell(dcDoc, "A14", reportSerial);
      setNumericCell(dcDoc, "A25", reportSerial);

      setNumericCell(dcDoc, "B4", wm.scheduled);
      setNumericCell(dcDoc, "C4", sc.scheduled);
      setNumericCell(dcDoc, "B5", wm.scheduledCompleted);
      setNumericCell(dcDoc, "C5", sc.scheduledCompleted);
      setNumericCell(dcDoc, "B6", wm.rescheduled);
      setNumericCell(dcDoc, "C6", sc.rescheduled);
      setNumericCell(dcDoc, "B10", wm.inProgress);
      setNumericCell(dcDoc, "C10", sc.inProgress);

      if (revisitScheduled !== null && revisitScheduled !== undefined && revisitScheduled !== "") {
        setNumericCell(dcDoc, "B8", Number(revisitScheduled) || 0);
      }
      if (revisitCompleted !== null && revisitCompleted !== undefined && revisitCompleted !== "") {
        setNumericCell(dcDoc, "B9", Number(revisitCompleted) || 0);
      }
      if (techsText && techsText.trim() !== "") {
        setInlineStringCell(dcDoc, "B11", techsText.trim());
      }

      const revSchedTotal = (Number(revisitScheduled) || 0);
      const revCompTotal = (Number(revisitCompleted) || 0);
      const overallSched = wm.scheduled + sc.scheduled + wm.rescheduled + sc.rescheduled + revSchedTotal;
      const overallComp = wm.scheduledCompleted + sc.scheduledCompleted + revCompTotal;
      setNumericCell(dcDoc, "D4", overallSched);
      setNumericCell(dcDoc, "D6", overallComp);

      // Walmart Device Overview (B16:B21)
      setNumericCell(dcDoc, "B16", wm.pcsScoped);
      setNumericCell(dcDoc, "B17", wm.pcsInstalled);
      setNumericCell(dcDoc, "B18", wm.tcsScoped);
      setNumericCell(dcDoc, "B19", wm.tcsInstalled);
      setNumericCell(dcDoc, "B20", wm.printersScoped);
      setNumericCell(dcDoc, "B21", wm.printersInstalled);

      // Sam's Club Device Overview (B27:B32)
      setNumericCell(dcDoc, "B27", sc.pcsScoped);
      setNumericCell(dcDoc, "B28", sc.pcsInstalled);
      setNumericCell(dcDoc, "B29", sc.tcsScoped);
      setNumericCell(dcDoc, "B30", sc.tcsInstalled);
      setNumericCell(dcDoc, "B31", sc.printersScoped);
      setNumericCell(dcDoc, "B32", sc.printersInstalled);

      zip.file(dcPath, serializeXml(dcDoc));
    }

    // 2. Update "Wed-Tue Weekly counts" (Project to Date section, keeping Sites Scoped fixed at 1942 / 247)
    const wtPath = sheetMap.get("Wed-Tue Weekly counts");
    if (wtPath && zip.file(wtPath)) {
      const wtDoc = parseXml(await zip.file(wtPath).async("string"));
      setInlineStringCell(wtDoc, "F1", `R&R Site Project to Date ${dateLabel}`);
      setInlineStringCell(wtDoc, "F9", `Device Overview Project to date ${dateLabel}`);

      // Keep G3 = 1942, H3 = 247 fixed as confirmed by user
      setNumericCell(wtDoc, "G4", wmPtd.sitesScheduledToDate);
      setNumericCell(wtDoc, "H4", scPtd.sitesScheduledToDate);
      setNumericCell(wtDoc, "G5", Math.max(0, 1942 - wmPtd.sitesCompleted));
      setNumericCell(wtDoc, "H5", Math.max(0, 247 - scPtd.sitesCompleted));
      setNumericCell(wtDoc, "G6", wmPtd.sitesCompleted);
      setNumericCell(wtDoc, "H6", scPtd.sitesCompleted);

      setNumericCell(wtDoc, "G11", wmPtd.pcsScoped);
      setNumericCell(wtDoc, "H11", scPtd.pcsScoped);
      setNumericCell(wtDoc, "G12", wmPtd.pcsInstalled);
      setNumericCell(wtDoc, "H12", scPtd.pcsInstalled);
      setNumericCell(wtDoc, "G13", wmPtd.tcsScoped);
      setNumericCell(wtDoc, "H13", scPtd.tcsScoped);
      setNumericCell(wtDoc, "G14", wmPtd.tcsInstalled);
      setNumericCell(wtDoc, "H14", scPtd.tcsInstalled);
      setNumericCell(wtDoc, "G15", wmPtd.printersScoped);
      setNumericCell(wtDoc, "H15", scPtd.printersScoped);
      setNumericCell(wtDoc, "G16", wmPtd.printersInstalled);
      setNumericCell(wtDoc, "H16", scPtd.printersInstalled);

      zip.file(wtPath, serializeXml(wtDoc));
    }

    // 3. Update "Stores List by date" (append newly completed stores without overwriting existing is_valid 0/1 flags)
    const slPath = sheetMap.get("Stores List by date");
    let appendedWalmart = 0;
    let appendedSams = 0;
    if (slPath && zip.file(slPath)) {
      const slDoc = parseXml(await zip.file(slPath).async("string"));
      const existingWm = new Set();
      const existingSc = new Set();
      let maxWmRow = 3;
      let maxScRow = 3;

      const rows = Array.from(slDoc.getElementsByTagNameNS(XML_NS, "row"));
      for (const r of rows) {
        const rNum = parseInt(r.getAttribute("r"), 10);
        if (rNum < 4) continue;
        for (const c of Array.from(r.getElementsByTagNameNS(XML_NS, "c"))) {
          const ref = c.getAttribute("r");
          if (ref === `B${rNum}`) {
            const v = getCellValue(c, sharedStrings);
            if (typeof v === "number") {
              existingWm.add(Math.trunc(v));
              if (rNum > maxWmRow) maxWmRow = rNum;
            }
          } else if (ref === `G${rNum}`) {
            const v = getCellValue(c, sharedStrings);
            if (typeof v === "number") {
              existingSc.add(Math.trunc(v));
              if (rNum > maxScRow) maxScRow = rNum;
            }
          }
        }
      }

      const newWm = metrics.completedSites
        .filter((s) => s.brand === "Walmart" && s.completedDate && !existingWm.has(s.store))
        .sort((a, b) => a.completedDate - b.completedDate);
      const newSc = metrics.completedSites
        .filter((s) => s.brand === "Sam's Club" && s.completedDate && !existingSc.has(s.store))
        .sort((a, b) => a.completedDate - b.completedDate);

      let nextWmRow = maxWmRow + 1;
      for (const s of newWm) {
        setNumericCell(slDoc, `B${nextWmRow}`, s.store);
        setNumericCell(slDoc, `C${nextWmRow}`, global.WMReportEngine.dateToExcelSerial(s.completedDate));
        setNumericCell(slDoc, `D${nextWmRow}`, 1);
        nextWmRow++;
        appendedWalmart++;
      }

      let nextScRow = maxScRow + 1;
      for (const s of newSc) {
        setNumericCell(slDoc, `G${nextScRow}`, s.store);
        setNumericCell(slDoc, `H${nextScRow}`, global.WMReportEngine.dateToExcelSerial(s.completedDate));
        setNumericCell(slDoc, `I${nextScRow}`, 1);
        nextScRow++;
        appendedSams++;
      }

      zip.file(slPath, serializeXml(slDoc));
    }

    // Force Excel to recalculate formulas on open
    const calcChain = zip.file("xl/calcChain.xml");
    if (calcChain) zip.remove("xl/calcChain.xml");

    const outBlob = await zip.generateAsync({ type: "uint8array" });
    return {
      bytes: outBlob,
      appendedWalmart,
      appendedSams
    };
  }

  global.WMDailyCallUpdater = {
    updateDailyCallWorkbook
  };
})(window);
