export const SUBSTATIONS = [
  { id: "SS01", name: "Baybay",      feeders: ["F11","F12","F13"],         mva: 10 },
  { id: "SS02", name: "Hilongos",    feeders: ["F21","F22","F23"],         mva: 5  },
  { id: "SS03", name: "San Agustin", feeders: ["F31","F32","F33"],         mva: 5  },
  { id: "SS04", name: "Bato",        feeders: ["F41","F42","F43","F44"],   mva: 5  },
  { id: "SS05", name: "Candadam",    feeders: ["F51","F52","F53","F54"],   mva: 5  },
];

export const SHIFTS = [
  { label: "Shift 1", range: "0100H–0800H" },
  { label: "Shift 2", range: "0900H–1600H" },
  { label: "Shift 3", range: "1700H–2400H" },
];

export const BLANK_FEEDER = () => ({
  kw: "", kvar: "", ia: "", ib: "", ic: "",
});

export const BLANK_READING = (ssId) => {
  const ss = SUBSTATIONS.find(s => s.id === ssId);
  const feeders = {};
  (ss?.feeders || []).forEach(f => { feeders[f] = BLANK_FEEDER(); });
  return {
    substationId: ssId,
    date: new Date().toISOString().split("T")[0],
    shift: 0,
    operator: "",
    // Transformer
    oltc: "",
    kvPrimary: "",
    kvSecondary: "",
    mw: "",
    mvar: "",
    // NGCP Revenue Meter
    ngcpKwh: "",
    ngcpKvarh: "",
    // Oil & Temperature
    oilTempTop: "",
    oilTempBot: "",
    oilLevelMain: "",
    oilLevelOltc: "",
    // SF6
    sf6Pressure: "",
    // Surge Arresters
    saCounterA: "",
    saCounterB: "",
    saCounterC: "",
    // Feeders
    feeders,
    // Remarks
    remarkTripping: "",
    remarkSupply: "",
    remarkGeneral: "",
    savedAt: null,
  };
};
