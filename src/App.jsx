import { useState, useEffect, useRef, useCallback } from "react";
import { SUBSTATIONS, SHIFTS, BLANK_READING } from "./constants";
import { calcPF, calcUnbalance, loadingPct, fmt, loadRecords, saveRecords } from "./utils";
import { exportToExcel, importFromExcel } from "./excel";

// ── Colours ───────────────────────────────────────────────────────────────────
const C = {
  navy:    "#0d47a1",
  blue:    "#1565c0",
  blueL:   "#e3f2fd",
  blueM:   "#90caf9",
  green:   "#2e7d32",
  greenL:  "#e8f5e9",
  red:     "#c62828",
  redL:    "#ffebee",
  amber:   "#e65100",
  amberL:  "#fff3e0",
  bg:      "#f0f4f8",
  card:    "#ffffff",
  border:  "#e2e8f0",
  textD:   "#1a2332",
  textM:   "#475569",
  textL:   "#94a3b8",
};

// ── Small primitives ──────────────────────────────────────────────────────────

const Card = ({ children, style }) => (
  <div style={{
    background: C.card, borderRadius: 12,
    border: `1px solid ${C.border}`,
    padding: "14px 14px",
    boxShadow: "0 1px 4px rgba(0,0,0,0.07)",
    ...style,
  }}>
    {children}
  </div>
);

const SecHead = ({ icon, title, color = C.blue }) => (
  <div style={{
    display: "flex", alignItems: "center", gap: 7,
    marginBottom: 10, paddingBottom: 6,
    borderBottom: `2px solid ${color}25`,
  }}>
    <span style={{ fontSize: 15 }}>{icon}</span>
    <span style={{
      fontWeight: 700, color, fontSize: 11,
      letterSpacing: "0.06em", textTransform: "uppercase",
    }}>
      {title}
    </span>
  </div>
);

const DispRow = ({ label, value, unit, warn, ok }) => (
  <div style={{
    display: "flex", justifyContent: "space-between",
    alignItems: "center", padding: "5px 0",
    borderBottom: `1px solid ${C.border}`,
  }}>
    <span style={{ fontSize: 12, color: C.textM, flex: 1 }}>{label}</span>
    <span style={{
      fontSize: 13, fontWeight: 600,
      color: warn ? C.red : ok ? C.green : C.textD,
    }}>
      {value}
      {unit && <span style={{ fontSize: 11, fontWeight: 400, color: C.textL, marginLeft: 3 }}>{unit}</span>}
    </span>
  </div>
);

function Inp({ label, value, onChange, type = "text", unit, required,
  hint, maxLength, inputMode, min, max, step, mono, placeholder }) {
  return (
    <div style={{ marginBottom: 11 }}>
      <label style={{
        display: "block", fontSize: 10, color: C.textM,
        fontWeight: 600, marginBottom: 3,
        textTransform: "uppercase", letterSpacing: "0.06em",
      }}>
        {label}
        {required && <span style={{ color: C.red }}>*</span>}
        {hint && <span style={{ fontWeight: 400, textTransform: "none", color: C.textL, marginLeft: 5 }}>{hint}</span>}
      </label>
      <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
        <input
          type={type} value={value} onChange={e => onChange(e.target.value)}
          required={required} maxLength={maxLength} inputMode={inputMode}
          min={min} max={max} step={step} placeholder={placeholder}
          style={{
            flex: 1, border: `1px solid ${C.border}`, borderRadius: 7,
            padding: "9px 11px", fontSize: 14, outline: "none",
            background: C.card, color: C.textD, minWidth: 0,
            fontFamily: mono ? "monospace" : "inherit",
            letterSpacing: mono ? "0.1em" : undefined,
          }}
        />
        {unit && <span style={{ fontSize: 12, color: C.textL, whiteSpace: "nowrap" }}>{unit}</span>}
      </div>
    </div>
  );
}

function Txt({ label, value, onChange, placeholder }) {
  return (
    <div style={{ marginBottom: 11 }}>
      <label style={{
        display: "block", fontSize: 10, color: C.textM,
        fontWeight: 600, marginBottom: 3,
        textTransform: "uppercase", letterSpacing: "0.06em",
      }}>
        {label}
      </label>
      <textarea
        value={value} onChange={e => onChange(e.target.value)}
        placeholder={placeholder} rows={2}
        style={{
          width: "100%", border: `1px solid ${C.border}`, borderRadius: 7,
          padding: "9px 11px", fontSize: 13, outline: "none",
          resize: "vertical", background: C.card, color: C.textD,
          fontFamily: "inherit", boxSizing: "border-box",
        }}
      />
    </div>
  );
}

function PrimaryBtn({ children, onClick, disabled, color = C.blue }) {
  return (
    <button onClick={onClick} disabled={disabled} style={{
      width: "100%", padding: "13px", borderRadius: 9,
      background: disabled ? "#ccc" : color,
      color: "#fff", border: "none",
      fontWeight: 700, fontSize: 15, cursor: disabled ? "not-allowed" : "pointer",
      letterSpacing: "0.02em", opacity: disabled ? 0.6 : 1,
    }}>
      {children}
    </button>
  );
}

function OutlineBtn({ children, onClick, color = C.blue, sm }) {
  return (
    <button onClick={onClick} style={{
      padding: sm ? "7px 13px" : "10px 16px",
      border: `1.5px solid ${color}`,
      borderRadius: 8, background: "transparent",
      color, fontWeight: 600,
      fontSize: sm ? 12 : 13, cursor: "pointer",
    }}>
      {children}
    </button>
  );
}

// ── Alert banners ─────────────────────────────────────────────────────────────

function Alerts({ list, onDismiss }) {
  if (!list.length) return null;
  return (
    <div style={{
      position: "fixed", top: 0, left: "50%", transform: "translateX(-50%)",
      width: "100%", maxWidth: 480,
      zIndex: 9999, display: "flex", flexDirection: "column",
      gap: 4, padding: "6px 8px 0",
    }}>
      {list.map((a, i) => (
        <div key={i} style={{
          background: a.level === "danger" ? C.red : C.amber,
          color: "#fff", borderRadius: 9, padding: "10px 14px",
          display: "flex", alignItems: "flex-start", gap: 10,
          fontSize: 12, fontWeight: 500,
          boxShadow: "0 3px 12px rgba(0,0,0,0.3)",
        }}>
          <span style={{ flex: 1 }}>
            {a.level === "danger" ? "⚠️" : "🔔"} {a.msg}
          </span>
          <button onClick={() => onDismiss(i)} style={{
            background: "rgba(255,255,255,0.25)",
            border: "none", color: "#fff",
            borderRadius: 4, padding: "1px 8px",
            cursor: "pointer", fontSize: 12,
          }}>✕</button>
        </div>
      ))}
    </div>
  );
}

// ── OLTC field ────────────────────────────────────────────────────────────────

function OLTCField({ value, onChange }) {
  const [err, setErr] = useState("");
  const handle = v => {
    const clean = v.toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, 2);
    setErr(v !== clean && v.length > 0 ? "Alphanumeric only, max 2 characters" : "");
    onChange(clean);
  };
  return (
    <div style={{ marginBottom: 11 }}>
      <label style={{
        display: "block", fontSize: 10, color: C.textM,
        fontWeight: 600, marginBottom: 3,
        textTransform: "uppercase", letterSpacing: "0.06em",
      }}>
        OLTC Tap Position<span style={{ color: C.red }}>*</span>
        <span style={{ fontWeight: 400, textTransform: "none", color: C.textL, marginLeft: 5 }}>
          max 2 chars (e.g. 4A, 5B, 12, N)
        </span>
      </label>
      <input
        type="text" value={value}
        onChange={e => handle(e.target.value)}
        maxLength={2} placeholder="e.g. 4A"
        style={{
          width: "100%", borderRadius: 7, padding: "10px 12px",
          fontSize: 18, outline: "none", boxSizing: "border-box",
          border: `1.5px solid ${err ? C.red : value ? C.green : C.border}`,
          background: C.card, color: C.textD,
          fontFamily: "monospace", textTransform: "uppercase",
          letterSpacing: "0.18em", fontWeight: 700,
        }}
      />
      {err
        ? <p style={{ margin: "3px 0 0", fontSize: 11, color: C.red }}>{err}</p>
        : value && <p style={{ margin: "3px 0 0", fontSize: 11, color: C.green }}>✓ Tap position: <strong>{value}</strong></p>
      }
    </div>
  );
}

// ── Shift selector ────────────────────────────────────────────────────────────

function ShiftSelect({ value, onChange }) {
  return (
    <div style={{ marginBottom: 11 }}>
      <label style={{
        display: "block", fontSize: 10, color: C.textM,
        fontWeight: 600, marginBottom: 6,
        textTransform: "uppercase", letterSpacing: "0.06em",
      }}>
        Shift Period<span style={{ color: C.red }}>*</span>
      </label>
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {SHIFTS.map((s, i) => (
          <button key={i} onClick={() => onChange(i)} style={{
            display: "flex", alignItems: "center",
            justifyContent: "space-between",
            padding: "11px 14px", borderRadius: 9,
            border: `1.5px solid ${value === i ? C.blue : C.border}`,
            background: value === i ? C.blueL : C.card,
            color: value === i ? C.blue : C.textM,
            fontWeight: value === i ? 700 : 400,
            fontSize: 13, cursor: "pointer",
          }}>
            <span>{s.label}</span>
            <span style={{ fontFamily: "monospace", fontSize: 13, letterSpacing: "0.04em" }}>
              {s.range}
            </span>
          </button>
        ))}
      </div>
    </div>
  );
}

// ── Surge arrester input ──────────────────────────────────────────────────────

function SurgeInput({ values, onChange, prev }) {
  const keys  = ["saCounterA", "saCounterB", "saCounterC"];
  const phase = ["A", "B", "C"];
  return (
    <div style={{ marginBottom: 11 }}>
      <label style={{
        display: "block", fontSize: 10, color: C.textM,
        fontWeight: 600, marginBottom: 6,
        textTransform: "uppercase", letterSpacing: "0.06em",
      }}>
        Surge Arrester Counters
      </label>
      <div style={{ display: "flex", gap: 8 }}>
        {phase.map((ph, i) => {
          const val = parseFloat(values[keys[i]]);
          const prv = prev ? parseFloat(prev[keys[i]]) : NaN;
          const dec = !isNaN(val) && !isNaN(prv) && val < prv;
          return (
            <div key={ph} style={{ flex: 1 }}>
              <div style={{
                fontSize: 11, textAlign: "center",
                marginBottom: 4, fontWeight: 700, color: C.textM,
              }}>
                Phase {ph}
              </div>
              <input
                type="number" value={values[keys[i]]}
                min={0} step={1} placeholder="0"
                onChange={e => onChange(keys[i], e.target.value)}
                style={{
                  width: "100%", borderRadius: 7,
                  padding: "9px 4px", fontSize: 14,
                  textAlign: "center", outline: "none",
                  border: `1.5px solid ${dec ? C.red : C.border}`,
                  background: dec ? C.redL : C.card,
                  color: C.textD, fontFamily: "monospace",
                  boxSizing: "border-box",
                }}
              />
              {dec
                ? <div style={{ fontSize: 10, color: C.red, textAlign: "center", marginTop: 2 }}>
                    ↓ prev: {prv}
                  </div>
                : !isNaN(prv) && values[keys[i]] !== "" &&
                  <div style={{ fontSize: 10, color: C.textL, textAlign: "center", marginTop: 2 }}>
                    prev: {prv}
                  </div>
              }
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ── PF live badge ─────────────────────────────────────────────────────────────

function PFBadge({ mw, mvar }) {
  const pf = calcPF(mw, mvar);
  if (pf === null) return null;
  const low = pf < 85;
  return (
    <div style={{
      padding: "9px 13px", borderRadius: 8, marginBottom: 10,
      background: low ? C.amberL : C.greenL,
      border: `1px solid ${low ? "#ffb74d" : "#a5d6a7"}`,
      display: "flex", justifyContent: "space-between", alignItems: "center",
    }}>
      <span style={{ fontSize: 12, color: "#555" }}>Computed Power Factor:</span>
      <span style={{ fontSize: 18, fontWeight: 700, color: low ? C.red : C.green }}>
        {pf.toFixed(1)}% {low && "⚠"}
      </span>
    </div>
  );
}

// ── Feeder section ────────────────────────────────────────────────────────────

function FeederSection({ feeders, values, onChange }) {
  const upd = (fid, field, val) =>
    onChange({ ...values, [fid]: { ...(values[fid] || {}), [field]: val } });

  return (
    <div>
      {feeders.map(fid => {
        const fv  = values[fid] || {};
        const unb = calcUnbalance(fv.ia, fv.ib, fv.ic);
        const hi  = unb !== null && unb > 10;
        return (
          <div key={fid} style={{
            background: "#f8fafc", borderRadius: 9,
            padding: "11px 12px", marginBottom: 9,
            border: `1px solid ${hi ? C.red : C.border}`,
          }}>
            <div style={{
              fontWeight: 700, color: C.blue, fontSize: 13,
              marginBottom: 9, display: "flex",
              justifyContent: "space-between", alignItems: "center",
            }}>
              <span>Feeder {fid}</span>
              {hi && (
                <span style={{
                  background: C.amberL, color: C.amber,
                  fontSize: 10, padding: "2px 9px",
                  borderRadius: 10, fontWeight: 600,
                }}>
                  ⚠ UNBAL {unb.toFixed(1)}%
                </span>
              )}
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(5,1fr)", gap: 6 }}>
              {[["kW","kw"],["kVAR","kvar"],["IA","ia"],["IB","ib"],["IC","ic"]].map(([lbl, key]) => (
                <div key={key}>
                  <div style={{ fontSize: 10, color: C.textL, textAlign: "center", marginBottom: 3 }}>
                    {lbl}
                  </div>
                  <input
                    type="number" value={fv[key] || ""}
                    step="0.1" placeholder="0"
                    onChange={e => upd(fid, key, e.target.value)}
                    style={{
                      width: "100%", border: `1px solid ${C.border}`,
                      borderRadius: 6, padding: "7px 3px",
                      fontSize: 13, textAlign: "center",
                      background: C.card, color: C.textD,
                      outline: "none", boxSizing: "border-box",
                    }}
                  />
                </div>
              ))}
            </div>
            {unb !== null && (
              <div style={{
                fontSize: 11, textAlign: "right", marginTop: 5,
                color: hi ? C.red : C.green, fontWeight: 600,
              }}>
                Unbalance: {unb.toFixed(1)}%  {hi ? "⚠ HIGH" : "✓ OK"}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ── Summary (read-only display) ───────────────────────────────────────────────

function Summary({ r, ssId }) {
  const ss  = SUBSTATIONS.find(s => s.id === ssId);
  const pf  = calcPF(r.mw, r.mvar);
  const ld  = loadingPct(r.mw, ss?.mva);
  const pfW = pf !== null && pf < 85;

  return (
    <div>
      {/* Identity */}
      <div style={{
        background: C.blueL, borderRadius: 9,
        padding: "10px 12px", marginBottom: 12,
        display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 4,
      }}>
        <div>
          <div style={{ fontWeight: 700, color: C.blue, fontSize: 14 }}>
            {ssId} — {ss?.name}
          </div>
          <div style={{ fontSize: 12, color: C.textM }}>
            {r.date} &nbsp;|&nbsp; {SHIFTS[r.shift]?.range}
          </div>
        </div>
        <div style={{ textAlign: "right" }}>
          <div style={{ fontWeight: 700, color: C.textD, fontSize: 13 }}>
            OLTC: <span style={{ fontFamily: "monospace", letterSpacing: "0.12em" }}>{r.oltc || "—"}</span>
          </div>
          <div style={{ fontSize: 12, color: C.textM }}>Operator: {r.operator || "—"}</div>
        </div>
      </div>

      <SecHead icon="⚡" title="Power Transformer" color={C.blue} />
      <DispRow label="HV Voltage"      value={fmt(r.kvPrimary)}   unit="kV" />
      <DispRow label="LV Voltage"      value={fmt(r.kvSecondary)} unit="kV" />
      <DispRow label="Active Power"    value={fmt(r.mw)}          unit="MW" />
      <DispRow label="Reactive Power"  value={fmt(r.mvar)}        unit="MVAR" />
      <DispRow
        label="Power Factor"
        value={pf !== null ? pf.toFixed(1) + "%" : "—"}
        warn={pfW} ok={!pfW && pf !== null}
      />
      {pfW && (
        <div style={{
          background: C.amberL, border: `1px solid #ffb74d`,
          borderRadius: 7, padding: "7px 12px",
          fontSize: 11, color: C.amber, margin: "5px 0 8px",
        }}>
          ⚠ PF below 85% — check reactive power / capacitor banks
        </div>
      )}
      {ld !== null && (
        <>
          <DispRow
            label="Transformer Loading"
            value={ld.toFixed(1) + "%"}
            warn={ld > 100} ok={ld <= 80}
          />
          <div style={{
            margin: "4px 0 8px", height: 8,
            borderRadius: 4, background: "#e0e0e0", overflow: "hidden",
          }}>
            <div style={{
              height: "100%", width: Math.min(ld, 100) + "%", borderRadius: 4,
              background: ld > 100 ? C.red : ld > 80 ? "#f57c00" : C.green,
              transition: "width 0.4s",
            }} />
          </div>
        </>
      )}

      <div style={{ marginTop: 12 }}>
        <SecHead icon="📡" title="NGCP Revenue Meter" color="#6a1b9a" />
        <DispRow label="kWh Reading"        value={fmt(r.ngcpKwh,  0)} unit="kWh"  />
        <DispRow label="kVArh Reading"      value={fmt(r.ngcpKvarh,0)} unit="kVArh"/>
      </div>

      <div style={{ marginTop: 12 }}>
        <SecHead icon="🌡️" title="Oil / SF₆" color="#00695c" />
        <DispRow label="Oil Temp (Top)"     value={fmt(r.oilTempTop,  1)} unit="°C"  warn={parseFloat(r.oilTempTop)  > 80} />
        <DispRow label="Oil Temp (Bottom)"  value={fmt(r.oilTempBot,  1)} unit="°C"  />
        <DispRow label="Oil Level (Main)"   value={fmt(r.oilLevelMain,0)} unit="%"   warn={parseFloat(r.oilLevelMain) < 20} />
        <DispRow label="Oil Level (OLTC)"   value={fmt(r.oilLevelOltc,0)} unit="%"   warn={parseFloat(r.oilLevelOltc) < 20} />
        <DispRow label="SF₆ Pressure"       value={fmt(r.sf6Pressure, 2)} unit="bar" warn={parseFloat(r.sf6Pressure)  < 4}  />
      </div>

      <div style={{ marginTop: 12 }}>
        <SecHead icon="⚡" title="Surge Arrester Counters" color="#bf360c" />
        <DispRow label="Phase A" value={r.saCounterA || "—"} />
        <DispRow label="Phase B" value={r.saCounterB || "—"} />
        <DispRow label="Phase C" value={r.saCounterC || "—"} />
      </div>

      {(ss?.feeders || []).map(fid => {
        const fv  = r.feeders?.[fid] || {};
        const unb = calcUnbalance(fv.ia, fv.ib, fv.ic);
        return (
          <div key={fid} style={{ marginTop: 12 }}>
            <SecHead icon="🔌" title={`Feeder ${fid}`} color="#283593" />
            <DispRow label="Active Power"    value={fmt(fv.kw)}   unit="kW"   />
            <DispRow label="Reactive Power"  value={fmt(fv.kvar)} unit="kVAR" />
            <DispRow label="IA / IB / IC"    value={`${fmt(fv.ia,1)} / ${fmt(fv.ib,1)} / ${fmt(fv.ic,1)}`} unit="A" />
            {unb !== null && <DispRow label="Unbalance" value={unb.toFixed(1)+"%"} warn={unb>10} ok={unb<=10} />}
          </div>
        );
      })}

      {(r.remarkTripping || r.remarkSupply || r.remarkGeneral) && (
        <div style={{ marginTop: 12 }}>
          <SecHead icon="📝" title="Remarks" color="#37474f" />
          {r.remarkTripping && <DispRow label="Feeder Tripping" value={r.remarkTripping} />}
          {r.remarkSupply   && <DispRow label="Supply Tripping" value={r.remarkSupply}   />}
          {r.remarkGeneral  && <DispRow label="General Obs."    value={r.remarkGeneral}  />}
        </div>
      )}
    </div>
  );
}

// ── Entry form ────────────────────────────────────────────────────────────────

function EntryForm({ ssId, prevReading, onSave }) {
  const ss = SUBSTATIONS.find(s => s.id === ssId);
  const [form,   setForm]   = useState(() => BLANK_READING(ssId));
  const [page,   setPage]   = useState(0);
  const [alerts, setAlerts] = useState([]);

  useEffect(() => { setForm(BLANK_READING(ssId)); setPage(0); }, [ssId]);

  const set  = useCallback((k, v) => setForm(f => ({ ...f, [k]: v })), []);
  const setF = useCallback(v => setForm(f => ({ ...f, feeders: v })), []);

  // Live alert checks
  useEffect(() => {
    const next = [];
    const pf = calcPF(form.mw, form.mvar);
    if (pf !== null && pf < 85)
      next.push({ level: "warn", msg: `Power Factor is ${pf.toFixed(1)}% — below 85%! Check reactive compensation.` });

    if (prevReading) {
      [["saCounterA","Phase A"],["saCounterB","Phase B"],["saCounterC","Phase C"]]
        .forEach(([k, lbl]) => {
          const c = parseFloat(form[k]), p = parseFloat(prevReading[k]);
          if (!isNaN(c) && !isNaN(p) && c < p)
            next.push({ level: "danger", msg: `Surge Arrester ${lbl} counter (${c}) is LESS than previous reading (${p})! Please verify.` });
        });
    }
    setAlerts(next);
  }, [form.mw, form.mvar, form.saCounterA, form.saCounterB, form.saCounterC, prevReading]);

  const handleSave = () => {
    if (!form.oltc.trim())     { alert("OLTC tap position is required.");  return; }
    if (!form.operator.trim()) { alert("Operator name is required.");       return; }
    onSave({ ...form, substationId: ssId, savedAt: new Date().toISOString() });
    setForm(BLANK_READING(ssId));
    setPage(0);
  };

  const PAGES = [
    {
      icon: "📋", label: "Info",
      body: (
        <>
          <Inp label="Date" value={form.date} onChange={v => set("date",v)} type="date" required />
          <ShiftSelect value={form.shift} onChange={v => set("shift",v)} />
          <Inp label="Operator Name" value={form.operator} onChange={v => set("operator",v)} required placeholder="Full name" />
          <OLTCField value={form.oltc} onChange={v => set("oltc",v)} />
        </>
      ),
    },
    {
      icon: "⚡", label: "Txfmr",
      body: (
        <>
          <SecHead icon="⚡" title="Voltages & Power" color={C.blue} />
          <div style={{ display:"flex", gap:8 }}>
            <div style={{flex:1}}><Inp label="HV (kV)" value={form.kvPrimary}   onChange={v=>set("kvPrimary",v)}   type="number" inputMode="decimal" step="0.1"  /></div>
            <div style={{flex:1}}><Inp label="LV (kV)" value={form.kvSecondary} onChange={v=>set("kvSecondary",v)} type="number" inputMode="decimal" step="0.01" /></div>
          </div>
          <div style={{ display:"flex", gap:8 }}>
            <div style={{flex:1}}><Inp label="MW"   value={form.mw}   onChange={v=>set("mw",v)}   type="number" inputMode="decimal" step="0.01" /></div>
            <div style={{flex:1}}><Inp label="MVAR" value={form.mvar} onChange={v=>set("mvar",v)} type="number" inputMode="decimal" step="0.01" /></div>
          </div>
          <PFBadge mw={form.mw} mvar={form.mvar} />

          <div style={{marginTop:4}}>
            <SecHead icon="📡" title="NGCP Revenue Meter" color="#6a1b9a" />
            <div style={{ display:"flex", gap:8 }}>
              <div style={{flex:1}}><Inp label="kWh"   value={form.ngcpKwh}   onChange={v=>set("ngcpKwh",v)}   type="number" inputMode="decimal" /></div>
              <div style={{flex:1}}><Inp label="kVArh" value={form.ngcpKvarh} onChange={v=>set("ngcpKvarh",v)} type="number" inputMode="decimal" /></div>
            </div>
          </div>

          <div style={{marginTop:4}}>
            <SecHead icon="🌡️" title="Oil / SF₆" color="#00695c" />
            <div style={{ display:"flex", gap:8 }}>
              <div style={{flex:1}}><Inp label="Oil Temp Top (°C)" value={form.oilTempTop} onChange={v=>set("oilTempTop",v)} type="number" step="0.1" /></div>
              <div style={{flex:1}}><Inp label="Oil Temp Bot (°C)" value={form.oilTempBot} onChange={v=>set("oilTempBot",v)} type="number" step="0.1" /></div>
            </div>
            <div style={{ display:"flex", gap:8 }}>
              <div style={{flex:1}}><Inp label="Oil Level Main (%)" value={form.oilLevelMain} onChange={v=>set("oilLevelMain",v)} type="number" step="1" min={0} max={100} /></div>
              <div style={{flex:1}}><Inp label="Oil Level OLTC (%)" value={form.oilLevelOltc} onChange={v=>set("oilLevelOltc",v)} type="number" step="1" min={0} max={100} /></div>
            </div>
            <Inp label="SF₆ Pressure (bar)" value={form.sf6Pressure} onChange={v=>set("sf6Pressure",v)} type="number" step="0.01" />
          </div>

          <div style={{marginTop:4}}>
            <SecHead icon="⚡" title="Surge Arrester Counters" color="#bf360c" />
            <SurgeInput values={form} onChange={(k,v)=>set(k,v)} prev={prevReading} />
          </div>
        </>
      ),
    },
    {
      icon: "🔌", label: "Feeders",
      body: (
        <>
          <SecHead icon="🔌" title={`Feeder Readings — ${ssId}`} color="#283593" />
          <FeederSection feeders={ss?.feeders||[]} values={form.feeders} onChange={setF} />
        </>
      ),
    },
    {
      icon: "📝", label: "Remarks",
      body: (
        <>
          <SecHead icon="📝" title="Remarks & Observations" color="#37474f" />
          <Txt label="Feeder Tripping"     value={form.remarkTripping} onChange={v=>set("remarkTripping",v)} placeholder="Feeder, time, cause of trip..." />
          <Txt label="Supply Tripping"     value={form.remarkSupply}   onChange={v=>set("remarkSupply",v)}   placeholder="Supply interruption details..." />
          <Txt label="General Observation" value={form.remarkGeneral}  onChange={v=>set("remarkGeneral",v)}  placeholder="Equipment condition, abnormalities..." />
        </>
      ),
    },
    {
      icon: "💾", label: "Review",
      body: (
        <>
          <SecHead icon="👁" title="Review — Confirm Before Saving" color={C.blue} />
          <Card style={{ marginBottom: 14 }}>
            <Summary r={form} ssId={ssId} />
          </Card>
          <PrimaryBtn onClick={handleSave} color={C.green}>
            ✓ Save Shift Reading
          </PrimaryBtn>
        </>
      ),
    },
  ];

  return (
    <div>
      <Alerts list={alerts} onDismiss={i => setAlerts(a => a.filter((_,j) => j !== i))} />

      {/* Page tabs */}
      <div style={{ display:"flex", gap:3, marginBottom:12 }}>
        {PAGES.map((p, i) => (
          <button key={i} onClick={() => setPage(i)} style={{
            flex: 1, padding: "7px 2px", borderRadius: 8, cursor: "pointer",
            border: `1.5px solid ${page===i ? C.blue : C.border}`,
            background: page===i ? C.blue : C.card,
            color: page===i ? "#fff" : C.textM,
            fontWeight: page===i ? 700 : 400, fontSize: 10,
            display: "flex", flexDirection: "column", alignItems: "center", gap: 2,
          }}>
            <span style={{ fontSize: 16 }}>{p.icon}</span>
            {p.label}
          </button>
        ))}
      </div>

      <Card>{PAGES[page].body}</Card>

      {page < PAGES.length - 1 && (
        <button onClick={() => setPage(page + 1)} style={{
          width: "100%", marginTop: 10, padding: "11px",
          borderRadius: 9, background: C.blueL,
          color: C.blue, border: `1px solid ${C.blueM}`,
          fontSize: 13, fontWeight: 600, cursor: "pointer",
        }}>
          Next → {PAGES[page + 1].label}
        </button>
      )}
    </div>
  );
}

// ── History screen ────────────────────────────────────────────────────────────

function HistoryScreen({ records, ssId, onDelete, onExportShift }) {
  const list = records
    .filter(r => r.substationId === ssId)
    .sort((a, b) => b.date.localeCompare(a.date) || b.shift - a.shift);
  const [expanded, setExpanded] = useState(null);

  if (!list.length) return (
    <Card>
      <div style={{ textAlign:"center", color:C.textL, padding:"36px 0", fontSize:13 }}>
        No records for {ssId} yet.
      </div>
    </Card>
  );

  return (
    <div>
      {list.map((r, i) => {
        const pf   = calcPF(r.mw, r.mvar);
        const ss   = SUBSTATIONS.find(s => s.id === r.substationId);
        const ld   = loadingPct(r.mw, ss?.mva);
        const open = expanded === i;
        return (
          <Card key={i} style={{
            marginBottom: 9,
            border: `1px solid ${pf!==null&&pf<85 ? C.amber : C.border}`,
          }}>
            <div style={{ display:"flex", alignItems:"flex-start" }}>
              <div style={{ flex:1, cursor:"pointer" }} onClick={() => setExpanded(open ? null : i)}>
                <div style={{ display:"flex", alignItems:"center", gap:7, marginBottom:4, flexWrap:"wrap" }}>
                  <span style={{ fontWeight:700, fontSize:14, color:C.blue }}>{r.date}</span>
                  <span style={{
                    fontSize:11, background:C.blueL, color:C.blue,
                    padding:"2px 9px", borderRadius:10,
                  }}>
                    {SHIFTS[r.shift]?.range}
                  </span>
                  <span style={{
                    fontSize:11, background:"#f0f0f0", color:"#555",
                    padding:"2px 9px", borderRadius:10, fontFamily:"monospace",
                  }}>
                    OLTC: {r.oltc || "—"}
                  </span>
                </div>
                <div style={{ display:"flex", gap:12, fontSize:12, color:C.textM, flexWrap:"wrap" }}>
                  <span>⚡ {fmt(r.mw)} MW</span>
                  <span>〰 {fmt(r.mvar)} MVAR</span>
                  {pf  !== null && <span style={{ color:pf<85?C.red:C.green, fontWeight:600 }}>PF: {pf.toFixed(1)}%</span>}
                  {ld  !== null && <span style={{ color:ld>100?C.red:ld>80?C.amber:C.green }}>Load: {ld.toFixed(0)}%</span>}
                </div>
                <div style={{ fontSize:11, color:C.textL, marginTop:3 }}>
                  {r.operator} &nbsp;·&nbsp;
                  {r.savedAt ? new Date(r.savedAt).toLocaleString("en-PH", {
                    month:"short", day:"numeric", hour:"2-digit", minute:"2-digit",
                  }) : ""}
                </div>
              </div>

              {/* Action buttons */}
              <div style={{ display:"flex", flexDirection:"column", gap:5, marginLeft:8 }}>
                <button onClick={() => setExpanded(open ? null : i)}
                  style={{ background:C.blueL, color:C.blue, border:"none",
                    borderRadius:6, padding:"5px 10px", fontSize:12, cursor:"pointer" }}>
                  {open ? "▲" : "▼"}
                </button>
                <button onClick={() => onExportShift(r)}
                  title="Export this shift to Excel"
                  style={{ background:C.greenL, color:C.green, border:"none",
                    borderRadius:6, padding:"5px 10px", fontSize:12, cursor:"pointer" }}>
                  📊
                </button>
                <button onClick={() => { if (window.confirm("Delete this record?")) onDelete(r.savedAt); }}
                  style={{ background:C.redL, color:C.red, border:"none",
                    borderRadius:6, padding:"5px 10px", fontSize:12, cursor:"pointer" }}>
                  🗑
                </button>
              </div>
            </div>

            {open && (
              <div style={{ marginTop:12, paddingTop:12, borderTop:`1px solid ${C.border}` }}>
                <Summary r={r} ssId={r.substationId} />
              </div>
            )}
          </Card>
        );
      })}
    </div>
  );
}

// ── Overview screen ───────────────────────────────────────────────────────────

function OverviewScreen({ records }) {
  return (
    <div>
      <SecHead icon="🗺️" title="Network Overview — All Substations" color="#1a237e" />
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:9 }}>
        {SUBSTATIONS.map(ss => {
          const latest = records
            .filter(r => r.substationId === ss.id)
            .sort((a,b) => new Date(b.savedAt) - new Date(a.savedAt))[0];
          const pf = latest ? calcPF(latest.mw, latest.mvar) : null;
          const ld = latest ? loadingPct(latest.mw, ss.mva)  : null;
          return (
            <Card key={ss.id} style={{
              border:`1px solid ${pf!==null&&pf<85 ? C.amber : C.border}`,
            }}>
              <div style={{ fontWeight:700, color:C.blue, fontSize:15 }}>{ss.id}</div>
              <div style={{ fontSize:12, color:C.textM, marginBottom:7 }}>{ss.name}</div>
              {latest ? (
                <>
                  <div style={{ fontSize:12, color:C.textD, marginBottom:2 }}>
                    ⚡ {fmt(latest.mw)} MW
                  </div>
                  <div style={{ fontSize:13, fontWeight:700, color: pf!==null&&pf<85?C.red:C.green, marginBottom:2 }}>
                    PF: {pf !== null ? pf.toFixed(1)+"%" : "—"}
                  </div>
                  {ld !== null && (
                    <>
                      <div style={{ fontSize:11, color: ld>100?C.red:ld>80?C.amber:C.green }}>
                        Load: {ld.toFixed(0)}%
                      </div>
                      <div style={{ marginTop:5, height:6, borderRadius:3, background:"#e0e0e0", overflow:"hidden" }}>
                        <div style={{
                          height:"100%", width:Math.min(ld,100)+"%",
                          borderRadius:3, background:ld>100?C.red:ld>80?"#f57c00":C.green,
                        }}/>
                      </div>
                    </>
                  )}
                  <div style={{ fontSize:10, color:C.textL, marginTop:5 }}>
                    {latest.date} · {SHIFTS[latest.shift]?.range}
                  </div>
                </>
              ) : (
                <div style={{ fontSize:12, color:C.textL }}>No data yet</div>
              )}
            </Card>
          );
        })}
      </div>
    </div>
  );
}

// ── Excel toolbar ─────────────────────────────────────────────────────────────

function ExcelBar({ records, activeSSId, onImport }) {
  const [status, setStatus] = useState("");
  const [busy,   setBusy]   = useState(false);
  const fileRef = useRef();

  const toast = (msg, ms=4000) => {
    setStatus(msg);
    setTimeout(() => setStatus(""), ms);
  };

  const doExportSS = () => {
    const ss = SUBSTATIONS.find(s => s.id === activeSSId);
    const count = records.filter(r => r.substationId === activeSSId).length;
    if (!count) { toast(`No records for ${activeSSId} – ${ss?.name} yet.`); return; }
    try {
      exportToExcel(records, activeSSId);
      toast(`✓ Exported ${count} records for ${activeSSId} – ${ss?.name}`);
    } catch(e) { toast("⚠ " + e.message); }
  };

  const doImport = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true); toast("Importing…", 30000);
    try {
      const recs = await importFromExcel(file);
      onImport(recs);
      toast(`✓ Imported ${recs.length} records`);
    } catch(err) {
      toast("⚠ " + err.message, 7000);
    } finally {
      setBusy(false);
      e.target.value = "";
    }
  };

  return (
    <div style={{
      background: C.greenL,
      borderBottom: `1px solid #a5d6a7`,
      padding: "7px 12px",
    }}>
      <div style={{ display:"flex", gap:7, alignItems:"center", flexWrap:"wrap" }}>
        <span style={{ fontSize:11, fontWeight:700, color:C.green }}>📊 Excel</span>

        <button onClick={doExportSS} style={{
          background: C.green, color:"#fff", border:"none",
          borderRadius:7, padding:"6px 14px",
          fontSize:11, fontWeight:600, cursor:"pointer",
          display:"flex", alignItems:"center", gap:5,
        }}>
          ⬇ Export {activeSSId} Data
        </button>

        <button onClick={() => fileRef.current?.click()} disabled={busy} style={{
          background:"transparent", color:C.green,
          border:`1.5px solid ${C.green}`,
          borderRadius:7, padding:"6px 14px",
          fontSize:11, fontWeight:600,
          cursor: busy ? "not-allowed" : "pointer",
          opacity: busy ? 0.6 : 1,
        }}>
          ⬆ Import Excel
        </button>

        <input ref={fileRef} type="file" accept=".xlsx,.xls"
          onChange={doImport} style={{ display:"none" }} />

        {status && (
          <span style={{
            fontSize:11, color: status.includes("⚠") ? C.red : C.green,
            flex:1, minWidth:120,
          }}>
            {status}
          </span>
        )}
      </div>
    </div>
  );
}

// ── Root App ──────────────────────────────────────────────────────────────────

export default function App() {
  const [tab,     setTab]     = useState("entry");
  const [ssId,    setSsId]    = useState("SS01");
  const [records, setRecords] = useState(loadRecords);

  useEffect(() => saveRecords(records), [records]);

  const handleSave = useCallback(rec => {
    setRecords(prev => [rec, ...prev]);
    setTab("history");
    alert(`✓ Saved: ${rec.substationId} · ${rec.date} · ${SHIFTS[rec.shift]?.range}`);
  }, []);

  const handleDelete = useCallback(savedAt => {
    setRecords(prev => prev.filter(r => r.savedAt !== savedAt));
  }, []);

  const handleImport = useCallback(imported => {
    setRecords(prev => {
      const existing = new Set(prev.map(r => `${r.substationId}|${r.date}|${r.shift}`));
      const fresh = imported.filter(r => !existing.has(`${r.substationId}|${r.date}|${r.shift}`));
      return [...fresh, ...prev];
    });
  }, []);

  const handleExportShift = useCallback(record => {
    try {
      exportToExcel(
        [record],
        record.substationId,
        `LEYECO4_${record.substationId}_${record.date}_Shift${record.shift+1}.xlsx`
      );
    } catch(e) { alert("Export failed: " + e.message); }
  }, []);

  const prevReading = records
    .filter(r => r.substationId === ssId)
    .sort((a,b) => new Date(b.savedAt) - new Date(a.savedAt))[0] || null;

  const ss = SUBSTATIONS.find(s => s.id === ssId);

  return (
    <div style={{
      maxWidth: 480, margin: "0 auto", minHeight: "100vh",
      background: C.bg,
      fontFamily: "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif",
    }}>

      {/* ── Header ── */}
      <div style={{
        background: C.navy, color:"#fff",
        padding: "12px 14px 8px",
        position: "sticky", top: 0, zIndex: 100,
        boxShadow: "0 2px 12px rgba(0,0,0,0.3)",
      }}>
        <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:8 }}>
          <img
            src="./logo.png"
            alt="LEYECO IV"
            style={{ width:44, height:44, objectFit:"contain", borderRadius:6, flexShrink:0 }}
          />
          <div>
            <div style={{ fontWeight:800, fontSize:16, letterSpacing:"0.02em" }}>LEYECO IV</div>
            <div style={{ fontSize:10, opacity:0.75, letterSpacing:"0.08em" }}>
              SUBSTATION DAILY MONITORING
            </div>
          </div>
          <div style={{ marginLeft:"auto", textAlign:"right" }}>
            <div style={{ fontSize:12, fontWeight:600, opacity:0.9 }}>
              {new Date().toLocaleDateString("en-PH",{month:"short",day:"numeric",year:"numeric"})}
            </div>
            <div style={{ fontSize:11, opacity:0.65 }}>{ss?.name} Substation</div>
          </div>
        </div>

        {/* Substation tabs */}
        <div style={{ display:"flex", gap:3, overflowX:"auto", scrollbarWidth:"none" }}>
          {SUBSTATIONS.map(s => (
            <button key={s.id} onClick={() => setSsId(s.id)} style={{
              flex: "0 0 auto", padding: "5px 11px", borderRadius: 7,
              border: "none", cursor: "pointer", fontSize: 11, fontWeight: 600,
              background: ssId===s.id ? "rgba(255,255,255,0.95)" : "rgba(255,255,255,0.15)",
              color: ssId===s.id ? C.navy : "rgba(255,255,255,0.85)",
              transition: "all 0.15s",
            }}>
              {s.id}
              <div style={{ fontSize:9, fontWeight:400, opacity:0.8 }}>{s.name}</div>
            </button>
          ))}
        </div>
      </div>

      {/* ── Excel toolbar ── */}
      <ExcelBar records={records} activeSSId={ssId} onImport={handleImport} />

      {/* ── Main content ── */}
      <div style={{ padding:"12px 12px 90px" }}>
        {tab === "entry"    && <EntryForm    ssId={ssId} prevReading={prevReading} onSave={handleSave} />}
        {tab === "history"  && <HistoryScreen records={records} ssId={ssId} onDelete={handleDelete} onExportShift={handleExportShift} />}
        {tab === "overview" && <OverviewScreen records={records} />}
      </div>

      {/* ── Bottom navigation ── */}
      <div style={{
        position:"fixed", bottom:0,
        left:"50%", transform:"translateX(-50%)",
        width:"100%", maxWidth:480,
        background:C.card, borderTop:`1px solid ${C.border}`,
        display:"flex", zIndex:200,
        boxShadow:"0 -2px 12px rgba(0,0,0,0.09)",
      }}>
        {[
          { id:"entry",    icon:"📝", label:"Enter"    },
          { id:"history",  icon:"📋", label:"History"  },
          { id:"overview", icon:"🗺️", label:"Overview" },
        ].map(t => (
          <button key={t.id} onClick={() => setTab(t.id)} style={{
            flex:1, padding:"10px 4px 8px",
            border:"none", cursor:"pointer", background:"transparent",
            display:"flex", flexDirection:"column", alignItems:"center", gap:2,
            borderTop:`3px solid ${tab===t.id ? C.blue : "transparent"}`,
            color: tab===t.id ? C.blue : C.textL,
            fontWeight: tab===t.id ? 700 : 400,
          }}>
            <span style={{ fontSize:21 }}>{t.icon}</span>
            <span style={{ fontSize:10 }}>{t.label}</span>
          </button>
        ))}
      </div>
    </div>
  );
}
