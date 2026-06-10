import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import { SUBSTATIONS, SHIFTS, BLANK_FEEDER } from "./constants";
import { calcPF, calcUnbalance } from "./utils";

const n = (v) => (v === "" || v === null || v === undefined ? "" : isNaN(Number(v)) ? v : Number(v));

// Blue header style
const H = {
  fill: { patternType: "solid", fgColor: { rgb: "0D47A1" } },
  font: { bold: true, color: { rgb: "FFFFFF" }, sz: 11 },
  alignment: { horizontal: "center", vertical: "center", wrapText: true },
  border: {
    bottom: { style: "medium", color: { rgb: "FFFFFF" } },
  },
};
// Warning red cell
const W = {
  fill: { patternType: "solid", fgColor: { rgb: "FFCDD2" } },
  font: { bold: true, color: { rgb: "B71C1C" } },
  alignment: { horizontal: "center" },
};
// Normal centered
const NRM = { alignment: { horizontal: "center" } };

function applyH(ws, cols) {
  for (let c = 0; c < cols; c++) {
    const a = XLSX.utils.encode_cell({ r: 0, c });
    if (ws[a]) ws[a].s = H;
  }
}

function setCell(ws, r, c, warn) {
  const a = XLSX.utils.encode_cell({ r, c });
  if (ws[a]) ws[a].s = warn ? W : NRM;
}

// ── EXPORT ────────────────────────────────────────────────────────────────────
export function exportToExcel(records, ssId, filename) {
  // Always export per substation only
  const recs = records
    .filter(r => r.substationId === ssId)
    .sort((a, b) => b.date.localeCompare(a.date) || b.shift - a.shift);

  if (!recs.length) {
    alert(`No records found for ${ssId}.`);
    return;
  }

  const wb = XLSX.utils.book_new();

  // ── Sheet 1: Summary ──────────────────────────────────────────────────────
  const SH = [
    "Date", "Shift", "Substation", "Operator", "OLTC",
    "HV (kV)", "LV (kV)", "MW", "MVAR", "PF (%)",
    "NGCP kWh", "NGCP kVArh",
    "Oil Temp Top (°C)", "Oil Temp Bot (°C)",
    "Oil Level Main (%)", "Oil Level OLTC (%)",
    "SF6 Pressure (bar)",
    "SA Counter A", "SA Counter B", "SA Counter C",
    "Remarks – Tripping", "Remarks – Supply", "Remarks – General",
  ];

  const sRows = recs.map(r => [
    r.date,
    SHIFTS[r.shift]?.range || "",
    r.substationId,
    r.operator,
    r.oltc,
    n(r.kvPrimary), n(r.kvSecondary),
    n(r.mw), n(r.mvar),
    calcPF(r.mw, r.mvar) ?? "",
    n(r.ngcpKwh), n(r.ngcpKvarh),
    n(r.oilTempTop), n(r.oilTempBot),
    n(r.oilLevelMain), n(r.oilLevelOltc),
    n(r.sf6Pressure),
    n(r.saCounterA), n(r.saCounterB), n(r.saCounterC),
    r.remarkTripping || "", r.remarkSupply || "", r.remarkGeneral || "",
  ]);

  const sWS = XLSX.utils.aoa_to_sheet([SH, ...sRows]);
  sWS["!cols"] = [11,15,10,15,6,8,8,8,8,8,11,11,15,15,15,15,15,12,12,12,22,22,22].map(w => ({ wch: w }));
  sWS["!rows"] = [{ hpt: 38 }];
  applyH(sWS, SH.length);
  // Highlight PF < 85 in column index 9
  sRows.forEach((row, i) => {
    const pf = row[9];
    setCell(sWS, i + 1, 9, typeof pf === "number" && pf < 85);
    setCell(sWS, i + 1, 7, false); // MW
    setCell(sWS, i + 1, 8, false); // MVAR
  });
  XLSX.utils.book_append_sheet(wb, sWS, "Summary");

  // ── Sheet 2: Feeder Details ───────────────────────────────────────────────
  const substationsInRecs = [...new Set(recs.map(r => r.substationId))];
  substationsInRecs.forEach(sid => {
    const ss = SUBSTATIONS.find(s => s.id === sid);
    if (!ss) return;
    const ssRecs = recs.filter(r => r.substationId === sid);

    const fHdr = ["Date", "Shift", "Operator"];
    ss.feeders.forEach(f => {
      fHdr.push(`${f} kW`, `${f} kVAR`, `${f} IA(A)`, `${f} IB(A)`, `${f} IC(A)`, `${f} Unbal%`);
    });

    const fRows = ssRecs.map(r => {
      const row = [r.date, SHIFTS[r.shift]?.range || "", r.operator];
      ss.feeders.forEach(f => {
        const fv = r.feeders?.[f] || {};
        const unb = calcUnbalance(fv.ia, fv.ib, fv.ic);
        row.push(n(fv.kw), n(fv.kvar), n(fv.ia), n(fv.ib), n(fv.ic), unb ?? "");
      });
      return row;
    });

    const fWS = XLSX.utils.aoa_to_sheet([fHdr, ...fRows]);
    fWS["!cols"] = fHdr.map(() => ({ wch: 11 }));
    fWS["!rows"] = [{ hpt: 38 }];
    applyH(fWS, fHdr.length);

    // Highlight unbalance > 10%
    const unbalCols = ss.feeders.map((_, i) => 3 + i * 6 + 5);
    fRows.forEach((_, ri) => {
      unbalCols.forEach(c => {
        const a = XLSX.utils.encode_cell({ r: ri + 1, c });
        if (fWS[a] && typeof fWS[a].v === "number" && fWS[a].v > 10)
          fWS[a].s = W;
      });
    });

    XLSX.utils.book_append_sheet(wb, fWS, `${sid}-Feeders`);
  });

  // ── Sheet 3: PF & Loading Analysis ───────────────────────────────────────
  const AH = [
    "Date", "Shift", "Substation", "OLTC",
    "MW", "MVAR", "PF (%)", "MVA Rating", "Loading (%)",
    "PF Status", "Loading Status",
  ];
  const aRows = recs.map(r => {
    const ss = SUBSTATIONS.find(s => s.id === r.substationId);
    const pf = calcPF(r.mw, r.mvar);
    const ld = ss
      ? Math.round(((parseFloat(r.mw) || 0) / (ss.mva * 1000)) * 1000) / 10
      : "";
    return [
      r.date, SHIFTS[r.shift]?.range || "", r.substationId, r.oltc,
      n(r.mw), n(r.mvar), pf ?? "", ss?.mva || "", ld,
      pf !== null ? (pf < 85 ? "LOW PF  ⚠" : "OK") : "",
      ld !== "" ? (ld > 100 ? "OVERLOAD ⚠" : ld > 80 ? "HIGH" : "Normal") : "",
    ];
  });
  const aWS = XLSX.utils.aoa_to_sheet([AH, ...aRows]);
  aWS["!cols"] = AH.map(() => ({ wch: 13 }));
  aWS["!rows"] = [{ hpt: 38 }];
  applyH(aWS, AH.length);
  aRows.forEach((row, i) => {
    setCell(aWS, i + 1, 6,  typeof row[6] === "number" && row[6] < 85);
    setCell(aWS, i + 1, 8,  typeof row[8] === "number" && row[8] > 100);
    setCell(aWS, i + 1, 9,  String(row[9]).includes("⚠"));
    setCell(aWS, i + 1, 10, String(row[10]).includes("⚠"));
  });
  XLSX.utils.book_append_sheet(wb, aWS, "PF-Loading");

  // ── Sheet 4: Surge Arrester Log ───────────────────────────────────────────
  const SAH = [
    "Date", "Shift", "Substation",
    "SA-A", "SA-B", "SA-C",
    "Prev A", "Prev B", "Prev C",
    "A Alert", "B Alert", "C Alert",
  ];
  const saRows = [];
  const chk = (cur, prv) => {
    const c = parseFloat(cur), p = parseFloat(prv);
    return !isNaN(c) && !isNaN(p) && c < p ? "DECREASED ⚠" : "";
  };
  substationsInRecs.forEach(sid => {
    const ssRecs = recs.filter(r => r.substationId === sid)
      .sort((a, b) => new Date(a.savedAt) - new Date(b.savedAt));
    ssRecs.forEach((r, i) => {
      const p = i > 0 ? ssRecs[i - 1] : null;
      saRows.push([
        r.date, SHIFTS[r.shift]?.range || "", r.substationId,
        n(r.saCounterA), n(r.saCounterB), n(r.saCounterC),
        p ? n(p.saCounterA) : "", p ? n(p.saCounterB) : "", p ? n(p.saCounterC) : "",
        chk(r.saCounterA, p?.saCounterA),
        chk(r.saCounterB, p?.saCounterB),
        chk(r.saCounterC, p?.saCounterC),
      ]);
    });
  });
  const saWS = XLSX.utils.aoa_to_sheet([SAH, ...saRows]);
  saWS["!cols"] = SAH.map(() => ({ wch: 14 }));
  saWS["!rows"] = [{ hpt: 38 }];
  applyH(saWS, SAH.length);
  saRows.forEach((row, i) => {
    [9, 10, 11].forEach(c => {
      const a = XLSX.utils.encode_cell({ r: i + 1, c });
      if (saWS[a] && String(saWS[a].v).includes("⚠")) saWS[a].s = W;
    });
  });
  XLSX.utils.book_append_sheet(wb, saWS, "Surge Arrester");

  // ── Write ─────────────────────────────────────────────────────────────────
  const ssInfo = SUBSTATIONS.find(s => s.id === ssId);
  const label  = ssInfo ? `${ssId}_${ssInfo.name.replace(/\s+/g, "")}` : "Unknown";
  const today  = new Date().toISOString().slice(0, 10);
  const out    = XLSX.write(wb, { bookType: "xlsx", type: "array", cellStyles: true });
  saveAs(
    new Blob([out], { type: "application/octet-stream" }),
    filename || `LEYECO4_${label}_${today}.xlsx`
  );
}

// ── IMPORT ────────────────────────────────────────────────────────────────────
export function importFromExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array", cellDates: true });
        const ws = wb.Sheets["Summary"];
        if (!ws) throw new Error('No "Summary" sheet found. Please import a file exported from this app.');

        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        if (rows.length < 2) throw new Error("No data rows found in the Summary sheet.");

        const hdrs = rows[0].map(h => String(h).trim());
        const get  = (row, col) => { const i = hdrs.indexOf(col); return i >= 0 ? String(row[i] ?? "").trim() : ""; };

        const parseDate = (raw) => {
          if (raw instanceof Date) return raw.toISOString().split("T")[0];
          if (typeof raw === "number") {
            try {
              const d = XLSX.SSF.parse_date_code(raw);
              return `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
            } catch { return ""; }
          }
          return String(raw).trim();
        };

        const records = [];

        for (let i = 1; i < rows.length; i++) {
          const row = rows[i];
          if (!row[0] && !row[2]) continue;

          const dateStr    = parseDate(row[hdrs.indexOf("Date")]);
          const shiftRange = get(row, "Shift");
          const shiftIdx   = SHIFTS.findIndex(s =>
            s.range === shiftRange ||
            s.range.replace("–", "-") === shiftRange.replace("–", "-")
          );
          const ssId = get(row, "Substation");
          const ss   = SUBSTATIONS.find(s => s.id === ssId);
          if (!ss) continue;

          // Rebuild feeders from per-substation sheet if available
          const feeders = {};
          ss.feeders.forEach(f => { feeders[f] = BLANK_FEEDER(); });

          const ssWS = wb.Sheets[`${ssId}-Feeders`];
          if (ssWS) {
            const ssRows = XLSX.utils.sheet_to_json(ssWS, { header: 1, defval: "" });
            const ssHdrs = (ssRows[0] || []).map(h => String(h).trim());
            const mRow   = ssRows.slice(1).find(r =>
              parseDate(r[0]) === dateStr &&
              String(r[1]).trim() === shiftRange
            );
            if (mRow) {
              ss.feeders.forEach(f => {
                const g = col => { const idx = ssHdrs.indexOf(col); return idx >= 0 ? String(mRow[idx] ?? "").trim() : ""; };
                feeders[f] = {
                  kw:   g(`${f} kW`),
                  kvar: g(`${f} kVAR`),
                  ia:   g(`${f} IA(A)`),
                  ib:   g(`${f} IB(A)`),
                  ic:   g(`${f} IC(A)`),
                };
              });
            }
          }

          records.push({
            substationId: ssId,
            date:         dateStr,
            shift:        shiftIdx >= 0 ? shiftIdx : 0,
            operator:     get(row, "Operator"),
            oltc:         get(row, "OLTC"),
            kvPrimary:    get(row, "HV (kV)"),
            kvSecondary:  get(row, "LV (kV)"),
            mw:           get(row, "MW"),
            mvar:         get(row, "MVAR"),
            ngcpKwh:      get(row, "NGCP kWh"),
            ngcpKvarh:    get(row, "NGCP kVArh"),
            oilTempTop:   get(row, "Oil Temp Top (°C)"),
            oilTempBot:   get(row, "Oil Temp Bot (°C)"),
            oilLevelMain: get(row, "Oil Level Main (%)"),
            oilLevelOltc: get(row, "Oil Level OLTC (%)"),
            sf6Pressure:  get(row, "SF6 Pressure (bar)"),
            saCounterA:   get(row, "SA Counter A"),
            saCounterB:   get(row, "SA Counter B"),
            saCounterC:   get(row, "SA Counter C"),
            feeders,
            remarkTripping: get(row, "Remarks – Tripping"),
            remarkSupply:   get(row, "Remarks – Supply"),
            remarkGeneral:  get(row, "Remarks – General"),
            savedAt: new Date().toISOString(),
          });
        }

        if (!records.length) throw new Error("No valid records found. Make sure the file was exported from this app.");
        resolve(records);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error("Failed to read the file."));
    reader.readAsArrayBuffer(file);
  });
}
