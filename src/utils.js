// ── Number formatting ─────────────────────────────────────────────────────────
export const fmt = (v, d = 2) => {
  if (v === "" || v === null || v === undefined) return "—";
  const n = Number(v);
  return isNaN(n) ? "—" : n.toFixed(d);
};

// ── Power factor from MW and MVAR ─────────────────────────────────────────────
export const calcPF = (mw, mvar) => {
  const w = parseFloat(mw);
  const q = parseFloat(mvar);
  if (isNaN(w) || isNaN(q)) return null;
  const s = Math.sqrt(w * w + q * q);
  if (s === 0) return 100;
  return Math.round((Math.abs(w) / s) * 1000) / 10;
};

// ── Current unbalance % ───────────────────────────────────────────────────────
export const calcUnbalance = (ia, ib, ic) => {
  const vals = [ia, ib, ic].map(parseFloat).filter(v => !isNaN(v));
  if (vals.length < 3) return null;
  const avg = vals.reduce((a, b) => a + b, 0) / 3;
  if (avg === 0) return 0;
  const maxDev = Math.max(...vals.map(v => Math.abs(v - avg)));
  return Math.round((maxDev / avg) * 1000) / 10;
};

// ── Transformer loading % ─────────────────────────────────────────────────────
export const loadingPct = (mw, mva) => {
  if (!mva || mw === "" || mw === null) return null;
  return Math.round(((parseFloat(mw) || 0) / (mva * 1000)) * 1000) / 10;
};

// ── Local storage ─────────────────────────────────────────────────────────────
const STORAGE_KEY = "leyeco4_records_v3";

export const loadRecords = () => {
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]"); }
  catch { return []; }
};

export const saveRecords = (records) => {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(records)); }
  catch (e) { console.error("Storage full:", e); }
};
