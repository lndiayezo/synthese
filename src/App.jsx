import { useState, useEffect, useCallback, useRef } from "react";

// ─── DESIGN TOKENS ────────────────────────────────────────────────────────────
const T = {
  // Colors
  navyDark:   "#0f1f5c",
  navy:       "#1e3a8a",
  navyMid:    "#2d52b8",
  navyLight:  "#4f72d4",
  navyPale:   "#e8edf9",
  navyGhost:  "#f0f4fc",

  bgPage:     "#f0f2f7",
  bgCard:     "#ffffff",
  bgSidebar:  "#ffffff",

  textPrimary:   "#0f172a",
  textSecondary: "#475569",
  textMuted:     "#94a3b8",
  textLabel:     "#64748b",

  borderLight: "#e2e8f0",
  borderMed:   "#cbd5e1",
  borderStrong:"#94a3b8",

  // Status
  urgentText:   "#dc2626",
  urgentBg:     "#fef2f2",
  urgentBorder: "#fecaca",
  urgentStrip:  "#dc2626",

  attnText:     "#d97706",
  attnBg:       "#fffbeb",
  attnBorder:   "#fde68a",
  attnStrip:    "#d97706",

  okText:       "#059669",
  okBg:         "#ecfdf5",
  okBorder:     "#a7f3d0",
  okStrip:      "#059669",

  // Misc accent
  amber:   "#f59e0b",
  green:   "#10b981",
  red:     "#ef4444",
  blue:    "#3b82f6",

  // Spacing scale (px) – multiples of 4
  sp1: "4px",
  sp2: "8px",
  sp3: "12px",
  sp4: "16px",
  sp5: "20px",
  sp6: "24px",
  sp8: "32px",

  // Radii
  rSm:  "6px",
  rMd:  "8px",
  rLg:  "12px",
  rXl:  "16px",
  rFull:"9999px",

  // Typography
  fontXs:   "11px",
  fontSm:   "12px",
  fontBase: "13px",
  fontMd:   "14px",
  fontLg:   "16px",
  fontXl:   "18px",
  font2xl:  "22px",
};

// ─── STORAGE ──────────────────────────────────────────────────────────────────
async function storageGet(key) {
  try {
    if (window.storage) {
      const r = await window.storage.get(key);
      return r?.value ? JSON.parse(r.value) : null;
    }
  } catch (_) {}
  try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : null; }
  catch (_) {}
  return null;
}

async function storageSet(key, value) {
  try {
    if (window.storage) { await window.storage.set(key, JSON.stringify(value)); return; }
  } catch (_) {}
  try { localStorage.setItem(key, JSON.stringify(value)); } catch (_) {}
}

function useStoredState(key, defaultVal) {
  const [val, setVal] = useState(defaultVal);
  const [loaded, setLoaded] = useState(false);
  const valRef = useRef(defaultVal);

  useEffect(() => {
    (async () => {
      const v = await storageGet(key);
      if (v !== null) { setVal(v); valRef.current = v; }
      setLoaded(true);
    })();
  }, [key]);

  useEffect(() => { valRef.current = val; }, [val]);

  const set = useCallback(async (v) => {
    const next = typeof v === "function" ? v(valRef.current) : v;
    valRef.current = next;
    setVal(next);
    await storageSet(key, next);
    return next;
  }, [key]);

  return [val, set, loaded];
}

// ─── DYNAMIC LIBRARY LOADING ──────────────────────────────────────────────────
async function loadLib(src, globalKey) {
  if (window[globalKey]) return window[globalKey];
  return new Promise((resolve, reject) => {
    const sc = document.createElement("script");
    sc.src = src;
    sc.onload = () => resolve(window[globalKey]);
    sc.onerror = reject;
    document.head.appendChild(sc);
  });
}

// ─── FILE EXTRACTORS ──────────────────────────────────────────────────────────
async function extractPDF(file) {
  await loadLib("https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js", "pdfjsLib");
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
  const ab  = await file.arrayBuffer();
  const pdf = await window.pdfjsLib.getDocument({ data: ab }).promise;
  let text = "";
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const tc   = await page.getTextContent();
    text += tc.items.map(s => s.str).join(" ") + "\n";
  }
  return text.trim();
}

async function extractDOCX(file) {
  await loadLib("https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js", "mammoth");
  const ab  = await file.arrayBuffer();
  const res = await window.mammoth.extractRawText({ arrayBuffer: ab });
  return res.value.trim();
}

async function extractExcel(file) {
  await loadLib("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js", "XLSX");
  const ab = await file.arrayBuffer();
  const wb = window.XLSX.read(ab, { type: "array" });
  let text = `[Fichier Excel : ${file.name}]\n\n`;
  wb.SheetNames.forEach(name => {
    const csv = window.XLSX.utils.sheet_to_csv(wb.Sheets[name], { blankrows: false });
    if (csv.trim()) text += `=== ${name} ===\n${csv}\n\n`;
  });
  return text.trim();
}

async function extractFile(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  if (ext === "pdf")                   return extractPDF(file);
  if (ext === "docx" || ext === "doc") return extractDOCX(file);
  if (ext === "xlsx" || ext === "xls") return extractExcel(file);
  if (ext === "csv")  return `[CSV : ${file.name}]\n\n${await file.text()}`;
  return file.text();
}

// ─── CLAUDE API ───────────────────────────────────────────────────────────────
async function callClaude(apiKey, text, typeHint) {
  const typeInstruction =
    typeHint === "auto"
      ? "Détecte automatiquement le type de document."
      : `Le document est de type : ${typeHint}.`;

  const response = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-api-key": apiKey,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true",
    },
    body: JSON.stringify({
      model: "claude-sonnet-4-20250514",
      max_tokens: 1500,
      system:
        "Tu es l'assistant IA du Directeur Commercial d'une société d'assurance. Tu analyses les comptes rendus de visite, de réunion et rapports d'activité. Tu réponds UNIQUEMENT en JSON valide, sans texte avant ni après, sans markdown, sans backticks.",
      messages: [
        {
          role: "user",
          content: `${typeInstruction}\n\nAnalyse ce document et retourne UN objet JSON avec EXACTEMENT cette structure :\n{\n  "type_document": "CR_VISITE | CR_REUNION | RAPPORT | AUTRE",\n  "commercial": "Prénom Nom",\n  "client": {"nom": "...", "interlocuteur": "...", "poste": "..."},\n  "date": "JJ/MM/AAAA",\n  "lieu": "...",\n  "contexte": "RENOUVELLEMENT | PROSPECTION | SINISTRE | RECLAMATION | SUIVI | INTERNE | AUTRE",\n  "points_cles": ["point 1", "point 2", "point 3"],\n  "objections": ["objection 1"],\n  "opportunites": ["opportunite 1"],\n  "actions_requises": [{"action": "...", "responsable": "...", "deadline": "...", "priorite": 1}],\n  "niveau_priorite": "URGENT | ATTENTION | OK",\n  "raison_priorite": "1 phrase max",\n  "score_qualite_cr": 7,\n  "resume_executif": "2-3 phrases max pour le directeur."\n}\nDOCUMENT :\n---\n${text.substring(0, 8000)}\n---`,
        },
      ],
    }),
  });

  if (!response.ok) {
    const err = await response.json().catch(() => ({}));
    throw new Error(err.error?.message || `HTTP ${response.status}`);
  }
  const data    = await response.json();
  const raw     = data.content.find(b => b.type === "text")?.text || "";
  const cleaned = raw.replace(/```json/g, "").replace(/```/g, "").trim();
  try { return JSON.parse(cleaned); }
  catch {
    const m = cleaned.match(/\{[\s\S]*\}/);
    if (m) return JSON.parse(m[0]);
    throw new Error("Réponse JSON invalide");
  }
}

// ─── PPT EXPORT ───────────────────────────────────────────────────────────────
async function exportPPT(documents) {
  const notify = msg => {
    const el = Object.assign(document.createElement("div"), { textContent: msg });
    Object.assign(el.style, {
      position: "fixed", top: "20px", right: "20px",
      background: "linear-gradient(135deg,#2d52b8,#1e3a8a)",
      color: "#fff", padding: "12px 20px", borderRadius: "10px",
      zIndex: "9999", fontSize: "13px", fontWeight: "700",
      boxShadow: "0 8px 32px rgba(46,82,184,.4)",
      fontFamily: "'Inter',system-ui,sans-serif",
    });
    document.body.appendChild(el);
    setTimeout(() => el.remove(), 3000);
  };

  if (!window.PptxGenJS) {
    notify("Chargement de la librairie PPT…");
    await new Promise((resolve, reject) => {
      const sc = document.createElement("script");
      sc.src = "https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js";
      sc.onload = resolve; sc.onerror = reject;
      document.head.appendChild(sc);
    });
  }

  const pres = new window.PptxGenJS();
  pres.layout = "LAYOUT_WIDE";

  const CC = {
    bg: "080E1A", card: "0F172A", navy: "1E3A8A", navyMid: "2D52B8",
    text: "E2E8F0", sub: "94A3B8", muted: "64748B",
    green: "34D399", red: "F87171", amber: "FBBF24", blue: "60A5FA", white: "FFFFFF",
  };

  // Slide 1 – Couverture
  {
    const s = pres.addSlide();
    s.background = { color: CC.bg };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.08, h: 5.625, fill: { color: CC.navyMid } });
    s.addShape(pres.shapes.OVAL, { x: 9, y: -1, w: 5, h: 5, fill: { color: CC.navyMid, transparency: 92 } });
    s.addText("SYNTHÈSE AI — RAPPORTS COMMERCIAUX", {
      x: 0.4, y: 1.4, w: 12, h: 0.4, fontSize: 11, color: CC.navyMid, bold: true, charSpacing: 5,
    });
    s.addText(`${documents.length} document(s) analysé(s)`, {
      x: 0.4, y: 1.9, w: 10, h: 1.4, fontSize: 38, color: CC.white, bold: true,
    });
    s.addText(`Généré le ${new Date().toLocaleDateString("fr-FR")} — Société d'Assurance`, {
      x: 0.4, y: 3.5, w: 10, h: 0.4, fontSize: 13, color: CC.sub,
    });

    const urgents    = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "URGENT").length;
    const attentions = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "ATTENTION").length;
    const actions    = documents.reduce((s, d) => s + (d.actions_requises || []).length, 0);
    [
      { label: "Documents", value: String(documents.length), color: CC.blue },
      { label: "Urgents",   value: String(urgents),          color: CC.red  },
      { label: "Attention", value: String(attentions),       color: CC.amber},
      { label: "Actions P1",value: String(actions),          color: CC.green},
    ].forEach((k, i) => {
      const x = 0.4 + i * 3.25;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 4.1, w: 3.0, h: 1.2, fill: { color: CC.card } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 4.1, w: 3.0, h: 0.05, fill: { color: k.color } });
      s.addText(k.value,  { x, y: 4.25, w: 3.0, h: 0.5,  fontSize: 28, color: k.color, bold: true, align: "center" });
      s.addText(k.label,  { x, y: 4.78, w: 3.0, h: 0.3,  fontSize: 9,  color: CC.sub,  align: "center" });
    });
  }

  documents.forEach((doc, idx) => {
    const s = pres.addSlide();
    s.background = { color: CC.bg };
    const prio      = (doc.niveau_priorite || "OK").toUpperCase();
    const prioColor = prio === "URGENT" ? CC.red : prio === "ATTENTION" ? CC.amber : CC.green;

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.7, fill: { color: CC.card } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.06, h: 0.7, fill: { color: prioColor } });
    s.addText(
      `${idx + 1}/${documents.length} · ${doc.type_document?.replace("_", " ") || "Document"} · ${doc.commercial || "—"} · ${doc.date || "—"} · ${doc.lieu || "—"}`,
      { x: 0.25, y: 0.13, w: 10, h: 0.45, fontSize: 11, color: CC.text, bold: true }
    );
    s.addText(`● ${prio}`, { x: 11.5, y: 0.13, w: 1.7, h: 0.45, fontSize: 10, color: prioColor, bold: true, align: "right" });

    s.addText("INFORMATIONS", { x: 0.2, y: 0.85, w: 4, h: 0.28, fontSize: 8, color: CC.sub, bold: true, charSpacing: 2 });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.2, y: 1.18, w: 4, h: 3.35, fill: { color: CC.card } });
    const infoLines = [
      `Client : ${doc.client?.nom || "—"}`,
      `Contact : ${doc.client?.interlocuteur || "—"}`,
      doc.client?.poste ? `Poste : ${doc.client.poste}` : null,
      `Contexte : ${(doc.contexte || "").replace("_", " ")}`,
      "",
      "Points clés :",
      ...(doc.points_cles || []).map(p => `· ${p}`),
    ].filter(l => l !== null).join("\n");
    s.addText(infoLines, { x: 0.35, y: 1.28, w: 3.7, h: 3.1, fontSize: 8.5, color: CC.text, lineSpacingMultiple: 1.45 });

    s.addText("RISQUES & OPPORTUNITÉS", { x: 4.5, y: 0.85, w: 4.2, h: 0.28, fontSize: 8, color: CC.sub, bold: true, charSpacing: 2 });
    s.addShape(pres.shapes.RECTANGLE, { x: 4.5, y: 1.18, w: 4.2, h: 3.35, fill: { color: CC.card } });
    const riskLines = [
      "Objections :",
      ...(doc.objections || []).filter(Boolean).map(o => `· ${o}`),
      (doc.objections || []).filter(Boolean).length === 0 ? "· Aucune objection" : null,
      "",
      "Opportunités :",
      ...(doc.opportunites || []).filter(Boolean).map(o => `· ${o}`),
      (doc.opportunites || []).filter(Boolean).length === 0 ? "· Aucune opportunité" : null,
    ].filter(l => l !== null).join("\n");
    s.addText(riskLines, { x: 4.65, y: 1.28, w: 3.9, h: 3.1, fontSize: 8.5, color: CC.text, lineSpacingMultiple: 1.45 });

    s.addText("ACTIONS REQUISES", { x: 8.95, y: 0.85, w: 4.1, h: 0.28, fontSize: 8, color: CC.sub, bold: true, charSpacing: 2 });
    s.addShape(pres.shapes.RECTANGLE, { x: 8.95, y: 1.18, w: 4.1, h: 3.35, fill: { color: CC.card } });
    const actLines = (doc.actions_requises || []).length === 0
      ? "Aucune action requise."
      : (doc.actions_requises || []).flatMap(a => [`P${a.priorite || 3} · ${a.responsable || "—"}`, `→ ${a.action || ""}`, `${a.deadline || "—"}`, ""]).join("\n");
    s.addText(actLines, { x: 9.1, y: 1.28, w: 3.8, h: 3.1, fontSize: 8.5, color: CC.text, lineSpacingMultiple: 1.45 });

    s.addShape(pres.shapes.RECTANGLE, { x: 0.2, y: 4.75, w: 12.93, h: 0.65, fill: { color: CC.card } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.2, y: 4.75, w: 0.04, h: 0.65, fill: { color: CC.navyMid } });
    s.addText(`${doc.resume_executif || "—"}`, {
      x: 0.38, y: 4.83, w: 12.7, h: 0.5, fontSize: 9, color: CC.sub, italic: true,
    });
  });

  const p1Actions = documents.flatMap(d =>
    (d.actions_requises || []).filter(a => a.priorite === 1).map(a => ({ ...a, commercial: d.commercial || "—", filename: d.filename || "" }))
  );
  if (p1Actions.length > 0) {
    const s = pres.addSlide();
    s.background = { color: CC.bg };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.7, fill: { color: CC.card } });
    s.addText("ACTIONS PRIORITÉ 1 — TRAITEMENT IMMÉDIAT", {
      x: 0.3, y: 0.13, w: 12, h: 0.45, fontSize: 13, color: CC.text, bold: true,
    });
    const headers = ["Commercial", "Action", "Responsable", "Deadline"];
    const rows = [
      headers.map(h => ({ text: h, options: { bold: true, color: CC.white, fill: { color: CC.navyMid }, align: "center", fontSize: 9 } })),
      ...p1Actions.slice(0, 10).map((a, i) => {
        const fill = i % 2 === 0 ? CC.card : "0D1B2F";
        return [
          { text: a.commercial,     options: { color: CC.text,  fill: { color: fill }, fontSize: 9           } },
          { text: a.action || "",   options: { color: CC.text,  fill: { color: fill }, fontSize: 8.5         } },
          { text: a.responsable || "—", options: { color: CC.sub,   fill: { color: fill }, fontSize: 9, align: "center" } },
          { text: a.deadline || "?",options: { color: CC.amber, fill: { color: fill }, fontSize: 9, align: "center", bold: true } },
        ];
      }),
    ];
    s.addTable(rows, {
      x: 0.2, y: 0.85, w: 12.93, rowH: 0.52,
      border: { pt: 0.5, color: "1E293B" },
      colW: [2.2, 6.2, 2.2, 2.33],
    });
  }

  await pres.writeFile({ fileName: `SynthèseAI_${new Date().toLocaleDateString("fr-FR").replace(/\//g, "-")}.pptx` });
  notify("Export PowerPoint réussi !");
}

// ─── CONSTANTS ────────────────────────────────────────────────────────────────
const DOC_TYPES = [
  { id: "auto",       icon: "✦", label: "Détection auto" },
  { id: "cr-visite",  icon: "◉", label: "CR Visite"      },
  { id: "cr-reunion", icon: "◈", label: "CR Réunion"     },
  { id: "rapport",    icon: "▤",  label: "Rapport"        },
  { id: "autre",      icon: "◻", label: "Autre"          },
];

const FILE_TYPE_LABELS = {
  pdf:  { label: "PDF",  color: "#ef4444", bg: "#fef2f2" },
  docx: { label: "DOCX", color: "#3b82f6", bg: "#eff6ff" },
  doc:  { label: "DOC",  color: "#3b82f6", bg: "#eff6ff" },
  txt:  { label: "TXT",  color: "#64748b", bg: "#f8fafc" },
  xlsx: { label: "XLSX", color: "#10b981", bg: "#ecfdf5" },
  xls:  { label: "XLS",  color: "#10b981", bg: "#ecfdf5" },
  csv:  { label: "CSV",  color: "#f59e0b", bg: "#fffbeb" },
};

const PRIO_STYLE = {
  URGENT:    { color: T.urgentText, strip: T.urgentStrip, badge: T.urgentBg, border: T.urgentBorder, label: "URGENT"    },
  ATTENTION: { color: T.attnText,   strip: T.attnStrip,   badge: T.attnBg,   border: T.attnBorder,   label: "ATTENTION" },
  OK:        { color: T.okText,     strip: T.okStrip,     badge: T.okBg,     border: T.okBorder,     label: "OK"        },
};

// ─── SHARED STYLES ────────────────────────────────────────────────────────────
const S = {
  labelCaps: {
    fontSize: T.fontXs,
    letterSpacing: "0.1em",
    textTransform: "uppercase",
    fontWeight: 700,
    color: T.textLabel,
  },
  card: {
    background: T.bgCard,
    borderRadius: T.rLg,
    border: `1px solid ${T.borderLight}`,
    boxShadow: "0 1px 4px rgba(15,23,42,.06), 0 4px 16px rgba(15,23,42,.04)",
  },
  btnBase: {
    border: "none",
    borderRadius: T.rMd,
    fontFamily: "inherit",
    fontWeight: 600,
    cursor: "pointer",
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    gap: T.sp2,
    transition: "all 0.2s",
    whiteSpace: "nowrap",
  },
};

// ─── MICRO COMPONENTS ─────────────────────────────────────────────────────────

function TypeBtn({ type, selected, onSelect }) {
  return (
    <button
      onClick={() => onSelect(type.id)}
      aria-pressed={selected}
      style={{
        ...S.btnBase,
        background: selected ? T.navyPale : "#f8fafc",
        border: `1.5px solid ${selected ? T.navyMid : T.borderLight}`,
        borderRadius: T.rMd,
        padding: "10px 8px",
        flexDirection: "column",
        gap: "6px",
        cursor: "pointer",
        textAlign: "center",
        transition: "all 0.2s",
        width: "100%",
      }}
    >
      <span style={{ fontSize: 15, lineHeight: 1, color: selected ? T.navyMid : T.textMuted, fontWeight: 700 }}>
        {type.icon}
      </span>
      <span style={{ fontSize: 10.5, color: selected ? T.navyMid : T.textSecondary, fontWeight: 600, lineHeight: 1.2 }}>
        {type.label}
      </span>
    </button>
  );
}

function FileTypePill({ ext }) {
  const info = FILE_TYPE_LABELS[ext] || { label: ext?.toUpperCase() || "?", color: T.textMuted, bg: "#f8fafc" };
  return (
    <span style={{
      fontSize: 10, fontWeight: 700, padding: "2px 7px", borderRadius: T.rSm,
      color: info.color, background: info.bg, letterSpacing: "0.04em",
      border: `1px solid ${info.color}22`,
    }}>
      {info.label}
    </span>
  );
}

function PrioBadge({ prio }) {
  const ps = PRIO_STYLE[prio] || PRIO_STYLE.OK;
  return (
    <span style={{
      fontSize: 10.5, fontWeight: 700,
      color: ps.color,
      padding: "3px 10px",
      borderRadius: T.rFull,
      border: `1px solid ${ps.border}`,
      background: ps.badge,
      letterSpacing: "0.06em",
      flexShrink: 0,
    }}>
      {prio === "URGENT" ? "● URGENT" : prio === "ATTENTION" ? "◐ ATTENTION" : "✓ OK"}
    </span>
  );
}

function SectionLabel({ children, color }) {
  return (
    <div style={{ ...S.labelCaps, color: color || T.textLabel, marginBottom: T.sp2, fontSize: 10 }}>
      {children}
    </div>
  );
}

function BulletRow({ color, children }) {
  return (
    <div style={{ display: "flex", gap: 8, marginBottom: 5, alignItems: "flex-start" }}>
      <span style={{
        width: 6, height: 6, borderRadius: "50%",
        background: color, flexShrink: 0, marginTop: 5,
      }} />
      <span style={{ fontSize: 12, color: T.textPrimary, lineHeight: 1.6 }}>{children}</span>
    </div>
  );
}

function ActionCard({ action }) {
  const pc = action.priorite === 1 ? T.urgentText : action.priorite === 2 ? T.attnText : T.okText;
  const pb = action.priorite === 1 ? T.urgentBg   : action.priorite === 2 ? T.attnBg   : T.okBg;
  return (
    <div style={{
      marginBottom: 8, padding: "10px 12px",
      background: "#f8fafc",
      borderRadius: T.rMd,
      border: `1px solid ${T.borderLight}`,
    }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6, gap: 8, flexWrap: "wrap" }}>
        <span style={{ fontSize: 11, color: T.textSecondary, fontWeight: 600 }}>
          {action.responsable || "—"}
        </span>
        <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
          <span style={{
            fontSize: 10, fontWeight: 700,
            color: pc, padding: "2px 8px",
            borderRadius: T.rFull, border: `1px solid ${pc}44`, background: pb,
          }}>
            P{action.priorite || 3}
          </span>
          <span style={{ fontSize: 10.5, color: T.textMuted }}>
            {action.deadline || "—"}
          </span>
        </div>
      </div>
      <div style={{ fontSize: 12, color: T.textPrimary, lineHeight: 1.6 }}>{action.action || ""}</div>
    </div>
  );
}

function ScoreBar({ score }) {
  const pct  = Math.min(100, Math.max(0, (score || 5) * 10));
  const color = pct >= 70 ? T.okText : pct >= 40 ? T.attnText : T.urgentText;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 10, marginTop: 12, padding: "10px 12px", background: "#f8fafc", borderRadius: T.rMd, border: `1px solid ${T.borderLight}` }}>
      <span style={{ ...S.labelCaps, flexShrink: 0, fontSize: 9.5 }}>Qualité CR</span>
      <div style={{ flex: 1, height: 5, background: T.borderLight, borderRadius: T.rFull, overflow: "hidden" }}>
        <div style={{
          width: `${pct}%`, height: "100%",
          background: `linear-gradient(90deg, ${T.navyLight}, ${T.navyMid})`,
          borderRadius: T.rFull, transition: "width 0.6s ease",
        }} />
      </div>
      <span style={{ fontSize: 12, fontWeight: 700, color, flexShrink: 0 }}>
        {score || 5}/10
      </span>
    </div>
  );
}

// ─── DOC CARD ─────────────────────────────────────────────────────────────────
function DocCard({ doc, onRemove }) {
  const [expanded, setExpanded] = useState(true);
  const prio = (doc.niveau_priorite || "OK").toUpperCase();
  const ps   = PRIO_STYLE[prio] || PRIO_STYLE.OK;

  const typeLabel = (doc.type_document || "Document").replace(/_/g, " ");

  return (
    <article
      style={{
        ...S.card,
        overflow: "hidden",
        marginBottom: 16,
        transition: "box-shadow 0.2s",
        animation: "fadeIn 0.25s ease",
      }}
    >
      {/* Header */}
      <div
        onClick={() => setExpanded(e => !e)}
        role="button"
        aria-expanded={expanded}
        tabIndex={0}
        onKeyDown={e => (e.key === "Enter" || e.key === " ") && setExpanded(v => !v)}
        style={{
          display: "flex", alignItems: "stretch",
          background: "#f8fafc",
          borderBottom: `1px solid ${T.borderLight}`,
          cursor: "pointer", userSelect: "none",
        }}
      >
        {/* Priority strip */}
        <div style={{ width: 4, background: ps.strip, flexShrink: 0 }} />

        {/* Main header content */}
        <div style={{ flex: 1, padding: "12px 16px", display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", minWidth: 0 }}>
          {/* Doc type tag */}
          <span style={{
            fontSize: 10, letterSpacing: "0.08em",
            padding: "3px 9px", borderRadius: T.rSm,
            fontWeight: 700, textTransform: "uppercase",
            border: `1px solid ${T.borderMed}`, color: T.textSecondary,
            background: "#fff", flexShrink: 0,
          }}>
            {typeLabel}
          </span>

          {/* Commercial name */}
          <span style={{ fontSize: 13.5, fontWeight: 700, color: T.textPrimary }}>
            {doc.commercial || "Commercial"}
          </span>

          {/* Date & location */}
          <span style={{ fontSize: 11.5, color: T.textMuted }}>
            {doc.date || "—"}
            {doc.lieu ? ` · ${doc.lieu}` : ""}
          </span>

          {/* Priority badge */}
          <span style={{ marginLeft: "auto" }}>
            <PrioBadge prio={prio} />
          </span>
        </div>

        {/* Collapse chevron */}
        <div style={{
          padding: "12px 14px",
          borderLeft: `1px solid ${T.borderLight}`,
          display: "flex", alignItems: "center",
          color: T.textMuted, fontSize: 11,
          transition: "transform 0.25s",
          transform: expanded ? "none" : "rotate(-90deg)",
          flexShrink: 0,
        }}
          aria-hidden="true"
        >
          ▾
        </div>

        {/* Remove button */}
        <button
          onClick={e => { e.stopPropagation(); onRemove(); }}
          aria-label="Supprimer ce document"
          style={{
            ...S.btnBase,
            padding: "12px 14px",
            borderLeft: `1px solid ${T.borderLight}`,
            borderRadius: 0,
            background: "transparent",
            color: T.textMuted,
            fontSize: 13, fontWeight: 700,
            flexShrink: 0,
          }}
          onMouseEnter={e => { e.currentTarget.style.background = T.urgentBg; e.currentTarget.style.color = T.urgentText; }}
          onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.style.color = T.textMuted; }}
        >
          ✕
        </button>
      </div>

      {/* Collapsed preview */}
      {!expanded && doc.resume_executif && (
        <div style={{
          padding: "10px 20px", fontSize: 12,
          color: T.textMuted, fontStyle: "italic",
          borderBottom: `1px solid ${T.borderLight}`,
          background: "#fff",
        }}>
          {doc.resume_executif.substring(0, 150)}{doc.resume_executif.length > 150 ? "…" : ""}
        </div>
      )}

      {/* Expanded content */}
      {expanded && (
        <>
          {/* Executive summary bar */}
          <div style={{
            padding: "12px 20px",
            background: T.navyGhost,
            borderBottom: `1px solid ${T.borderLight}`,
            display: "flex", flexDirection: "column", gap: 6,
          }}>
            <div style={{ ...S.labelCaps, color: T.navyMid, fontSize: 9.5 }}>
              Résumé exécutif
            </div>
            <p style={{ margin: 0, fontSize: 13, color: T.textPrimary, lineHeight: 1.7 }}>
              {doc.resume_executif || "—"}
            </p>
            {doc.raison_priorite && (
              <p style={{ margin: 0, fontSize: 11.5, color: T.textSecondary, display: "flex", alignItems: "center", gap: 6 }}>
                <span style={{
                  width: 6, height: 6, borderRadius: "50%",
                  background: ps.strip, flexShrink: 0, display: "inline-block",
                }} />
                {doc.raison_priorite}
              </p>
            )}
          </div>

          {/* 3-column grid */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr" }}>

            {/* Col 1 – Key info */}
            <div style={{ padding: "16px", borderRight: `1px solid ${T.borderLight}` }}>
              <SectionLabel>Informations clés</SectionLabel>

              <div style={{ marginBottom: 12 }}>
                {[
                  ["Client",        doc.client?.nom],
                  ["Interlocuteur", doc.client?.interlocuteur],
                  ["Poste",         doc.client?.poste],
                  ["Contexte",      (doc.contexte || "").replace(/_/g, " ")],
                ].map(([label, value]) =>
                  value && value !== "N/A" && value !== "Non spécifié" ? (
                    <div key={label} style={{ display: "flex", gap: 8, marginBottom: 6 }}>
                      <span style={{ fontSize: 11.5, color: T.textMuted, width: 90, flexShrink: 0, paddingTop: 1 }}>
                        {label}
                      </span>
                      <span style={{ fontSize: 11.5, color: T.textPrimary, fontWeight: 600, lineHeight: 1.5 }}>
                        {value}
                      </span>
                    </div>
                  ) : null
                )}
              </div>

              <SectionLabel>Points clés</SectionLabel>
              {(doc.points_cles || []).map((p, i) => (
                <BulletRow key={i} color={T.attnText}>{p}</BulletRow>
              ))}
              {(doc.points_cles || []).length === 0 && (
                <p style={{ fontSize: 11.5, color: T.textMuted, fontStyle: "italic", margin: 0 }}>Aucun point clé</p>
              )}
            </div>

            {/* Col 2 – Risks & Opportunities */}
            <div style={{ padding: "16px", borderRight: `1px solid ${T.borderLight}` }}>
              <SectionLabel color={T.urgentText}>Objections / Risques</SectionLabel>
              {(doc.objections || []).filter(Boolean).length === 0
                ? <p style={{ fontSize: 11.5, color: T.textMuted, fontStyle: "italic", marginBottom: 12, marginTop: 0 }}>
                    Aucune objection détectée
                  </p>
                : (doc.objections || []).filter(Boolean).map((o, i) => (
                    <BulletRow key={i} color={T.urgentText}>{o}</BulletRow>
                  ))
              }

              <div style={{ marginTop: 14 }}>
                <SectionLabel color={T.okText}>Opportunités</SectionLabel>
                {(doc.opportunites || []).filter(Boolean).length === 0
                  ? <p style={{ fontSize: 11.5, color: T.textMuted, fontStyle: "italic", margin: 0 }}>
                      Aucune opportunité
                    </p>
                  : (doc.opportunites || []).filter(Boolean).map((o, i) => (
                      <BulletRow key={i} color={T.okText}>{o}</BulletRow>
                    ))
                }
              </div>
            </div>

            {/* Col 3 – Actions */}
            <div style={{ padding: "16px" }}>
              <SectionLabel color={T.navyMid}>Actions requises</SectionLabel>
              {(doc.actions_requises || []).length === 0
                ? <p style={{ fontSize: 11.5, color: T.textMuted, fontStyle: "italic", marginTop: 0 }}>
                    Aucune action requise
                  </p>
                : (doc.actions_requises || []).map((a, i) => <ActionCard key={i} action={a} />)
              }
              <ScoreBar score={doc.score_qualite_cr} />
              {doc.filename && (
                <div style={{ marginTop: 8, fontSize: 10.5, color: T.textMuted, display: "flex", alignItems: "center", gap: 6 }}>
                  <FileTypePill ext={doc.filename?.split(".").pop()?.toLowerCase()} />
                  <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{doc.filename}</span>
                </div>
              )}
            </div>
          </div>
        </>
      )}
    </article>
  );
}

// ─── API KEY MODAL ─────────────────────────────────────────────────────────────
function ApiModal({ onSave }) {
  const [val, setVal]       = useState("");
  const [err, setErr]       = useState("");
  const [show, setShow]     = useState(false);
  const inputRef            = useRef(null);

  useEffect(() => { inputRef.current?.focus(); }, []);

  const submit = () => {
    const trimmed = val.trim();
    if (!trimmed) { setErr("Veuillez saisir votre clé API Anthropic."); return; }
    if (!trimmed.startsWith("sk-ant-")) {
      setErr('Format invalide — la clé doit commencer par "sk-ant-".'); return;
    }
    onSave(trimmed);
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="modal-title"
      style={{
        position: "fixed", inset: 0, zIndex: 1000,
        background: "rgba(15,23,42,.7)",
        backdropFilter: "blur(6px)",
        display: "flex", alignItems: "center", justifyContent: "center",
        padding: 20,
      }}
    >
      <div style={{
        background: T.bgCard, borderRadius: T.rXl,
        width: "100%", maxWidth: 520, overflow: "hidden",
        boxShadow: "0 24px 64px rgba(0,0,0,.3)",
        animation: "fadeIn 0.2s ease",
      }}>
        {/* Modal header */}
        <div style={{
          background: `linear-gradient(135deg, ${T.navy}, ${T.navyDark})`,
          padding: "20px 24px",
          display: "flex", alignItems: "center", gap: 14,
        }}>
          <div style={{
            width: 40, height: 40,
            background: "rgba(255,255,255,.15)",
            borderRadius: T.rMd,
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: 18, flexShrink: 0,
          }}>
            ✦
          </div>
          <div>
            <h2 id="modal-title" style={{
              margin: 0, color: "#fff",
              fontWeight: 800, fontSize: 15, letterSpacing: "0.02em",
            }}>
              Configuration — SYNTHÈSE AI
            </h2>
            <p style={{ margin: "4px 0 0", color: "rgba(255,255,255,.55)", fontSize: 12 }}>
              Clé API Anthropic requise pour l'analyse IA
            </p>
          </div>
        </div>

        {/* Modal body */}
        <div style={{ padding: 24 }}>
          <label htmlFor="api-key-input" style={{ ...S.labelCaps, display: "block", marginBottom: 10 }}>
            Clé API Anthropic
          </label>

          <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
            <input
              ref={inputRef}
              id="api-key-input"
              type={show ? "text" : "password"}
              value={val}
              onChange={e => { setVal(e.target.value); setErr(""); }}
              onKeyDown={e => e.key === "Enter" && submit()}
              placeholder="sk-ant-api03-…"
              aria-invalid={!!err}
              aria-describedby={err ? "key-error" : undefined}
              style={{
                flex: 1, padding: "10px 14px",
                borderRadius: T.rMd,
                border: `1.5px solid ${err ? T.urgentText : T.borderMed}`,
                fontSize: 12, fontFamily: "monospace",
                outline: "none", color: T.textPrimary,
                transition: "border-color 0.2s",
                background: "#fff",
              }}
              onFocus={e => { e.target.style.borderColor = T.navyLight; }}
              onBlur={e => { e.target.style.borderColor = err ? T.urgentText : T.borderMed; }}
            />
            <button
              type="button"
              onClick={() => setShow(s => !s)}
              aria-label={show ? "Masquer la clé" : "Afficher la clé"}
              style={{
                ...S.btnBase,
                padding: "0 14px",
                background: "#f8fafc",
                border: `1.5px solid ${T.borderMed}`,
                borderRadius: T.rMd,
                color: T.textSecondary,
                fontSize: 13,
                flexShrink: 0,
              }}
            >
              {show ? "◎" : "○"}
            </button>
          </div>

          {err && (
            <p id="key-error" role="alert" style={{
              color: T.urgentText, fontSize: 11.5,
              marginBottom: 10, marginTop: 4,
              display: "flex", alignItems: "center", gap: 6,
            }}>
              <span aria-hidden="true">▲</span> {err}
            </p>
          )}

          {/* Notice */}
          <div style={{
            fontSize: 12, color: "#7c3f00",
            lineHeight: 1.7,
            background: "#fffbeb",
            border: "1px solid #fde68a",
            borderRadius: T.rMd,
            padding: "10px 14px",
            marginBottom: 16,
          }}>
            <strong>Sécurité :</strong> La clé reste en mémoire de session uniquement — elle n'est jamais stockée ni envoyée à nos serveurs. Coût estimé : ~0,003 € par document.
          </div>

          <div style={{ display: "flex", gap: 10, justifyContent: "space-between", alignItems: "center" }}>
            <a
              href="https://console.anthropic.com/settings/keys"
              target="_blank"
              rel="noreferrer"
              style={{ fontSize: 12, color: T.navyMid, fontWeight: 600 }}
            >
              Obtenir une clé ↗
            </a>
            <button
              onClick={submit}
              style={{
                ...S.btnBase,
                background: `linear-gradient(135deg, ${T.navyMid}, ${T.navy})`,
                color: "#fff",
                padding: "10px 24px",
                fontSize: 13, fontWeight: 700,
                borderRadius: T.rMd,
                boxShadow: "0 4px 14px rgba(30,58,138,.3)",
              }}
              onMouseEnter={e => { e.currentTarget.style.opacity = "0.88"; }}
              onMouseLeave={e => { e.currentTarget.style.opacity = "1"; }}
            >
              Valider →
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── TOPBAR BUTTON ────────────────────────────────────────────────────────────
function TopBtn({ onClick, disabled, children, variant = "ghost", title }) {
  const variants = {
    ghost:   { background: "rgba(255,255,255,.08)", border: "1px solid rgba(255,255,255,.15)", color: "rgba(255,255,255,.75)" },
    primary: { background: "rgba(46,82,184,.3)",    border: "1px solid rgba(99,130,255,.35)", color: "#93c5fd"               },
    success: { background: "rgba(52,211,153,.12)",  border: "1px solid rgba(52,211,153,.3)",  color: "#6ee7b7"               },
    warning: { background: "rgba(251,191,36,.1)",   border: "1px solid rgba(251,191,36,.3)",  color: "#fde68a"               },
    danger:  { background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.12)", color: "rgba(255,255,255,.5)" },
  };
  const v = variants[variant] || variants.ghost;
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      title={title}
      aria-label={title}
      style={{
        ...S.btnBase,
        ...v,
        fontSize: 12, padding: "6px 13px",
        borderRadius: T.rMd,
        opacity: disabled ? 0.45 : 1,
        cursor: disabled ? "not-allowed" : "pointer",
      }}
      onMouseEnter={e => { if (!disabled) e.currentTarget.style.opacity = "0.8"; }}
      onMouseLeave={e => { if (!disabled) e.currentTarget.style.opacity = "1"; }}
    >
      {children}
    </button>
  );
}

// ─── EMPTY STATE ──────────────────────────────────────────────────────────────
function EmptyState() {
  return (
    <div style={{
      display: "flex", flexDirection: "column",
      alignItems: "center", justifyContent: "center",
      height: "100%", gap: 16, padding: 40, textAlign: "center",
    }}>
      <div style={{
        width: 80, height: 80, borderRadius: "50%",
        background: T.navyGhost, border: `2px dashed ${T.borderMed}`,
        display: "flex", alignItems: "center", justifyContent: "center",
        fontSize: 32, opacity: 0.6,
      }}>
        ✦
      </div>
      <h2 style={{ margin: 0, fontSize: 18, fontWeight: 700, color: T.textSecondary }}>
        Aucun document analysé
      </h2>
      <p style={{ margin: 0, fontSize: 13.5, lineHeight: 1.8, maxWidth: 420, color: T.textMuted }}>
        Importez vos comptes rendus de visite, rapports ou réunions dans la barre latérale.
        L'IA extraira automatiquement les informations clés, les risques, les opportunités et les actions à mener.
      </p>
      <div style={{
        display: "flex", gap: 12, marginTop: 8, flexWrap: "wrap", justifyContent: "center",
      }}>
        {["PDF", "DOCX", "TXT", "XLSX", "CSV"].map(f => (
          <span key={f} style={{
            background: T.bgCard, border: `1px solid ${T.borderMed}`,
            borderRadius: T.rSm, padding: "4px 12px",
            fontSize: 11.5, color: T.textSecondary, fontWeight: 600,
          }}>
            {f}
          </span>
        ))}
      </div>
    </div>
  );
}

// ─── STATS BAR ────────────────────────────────────────────────────────────────
function StatsBar({ documents }) {
  const urgents    = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "URGENT").length;
  const attentions = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "ATTENTION").length;
  const oks        = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "OK" || !d.niveau_priorite).length;
  const p1actions  = documents.reduce((s, d) => s + (d.actions_requises || []).filter(a => a.priorite === 1).length, 0);

  const stats = [
    { label: "Documents",    value: documents.length, color: T.navyMid,    bg: T.navyPale    },
    { label: "Urgents",      value: urgents,           color: T.urgentText,  bg: T.urgentBg    },
    { label: "Attention",    value: attentions,        color: T.attnText,    bg: T.attnBg      },
    { label: "OK",           value: oks,               color: T.okText,      bg: T.okBg        },
    { label: "Actions P1",   value: p1actions,         color: T.urgentText,  bg: T.urgentBg    },
  ];

  return (
    <div style={{
      display: "flex", gap: 8, marginBottom: 20, flexWrap: "wrap",
    }}>
      {stats.map(s => (
        <div key={s.label} style={{
          display: "flex", flexDirection: "column", alignItems: "center",
          background: s.value > 0 ? s.bg : T.bgCard,
          border: `1px solid ${s.value > 0 ? s.color + "44" : T.borderLight}`,
          borderRadius: T.rMd,
          padding: "8px 16px",
          minWidth: 64, flex: "1 1 0",
          transition: "all 0.2s",
        }}>
          <span style={{ fontSize: 20, fontWeight: 800, color: s.value > 0 ? s.color : T.textMuted, lineHeight: 1.2 }}>
            {s.value}
          </span>
          <span style={{ fontSize: 10, color: T.textMuted, fontWeight: 600, letterSpacing: "0.05em", textTransform: "uppercase", marginTop: 2 }}>
            {s.label}
          </span>
        </div>
      ))}
    </div>
  );
}

// ─── APP ROOT ─────────────────────────────────────────────────────────────────
export default function App() {
  const [apiKey,    setApiKey]    = useState(null);
  const [showModal, setShowModal] = useState(false);
  const [docType,   setDocType]   = useState("auto");
  const [fileQueue, setFileQueue] = useState([]);
  const [documents, setDocuments, docsLoaded] = useStoredState("syntheseai_v4_docs", []);
  const [analyzing, setAnalyzing] = useState(false);
  const [errorMsg,  setErrorMsg]  = useState("");
  const [textInput, setTextInput] = useState("");
  const [saved,     setSaved]     = useState(false);
  const [exporting, setExporting] = useState(false);
  const [progress,  setProgress]  = useState("");
  const [dragOver,  setDragOver]  = useState(false);
  const fileRef = useRef();

  const handleFiles = async files => {
    setErrorMsg("");
    const allowed = ["pdf", "docx", "doc", "txt", "xlsx", "xls", "csv"];
    const newFiles = [];
    for (const file of Array.from(files)) {
      const ext = file.name.split(".").pop().toLowerCase();
      if (!allowed.includes(ext)) {
        setErrorMsg(`Format non supporté : .${ext} — formats acceptés : PDF, DOCX, TXT, XLSX, CSV`);
        continue;
      }
      try {
        const text = await extractFile(file);
        newFiles.push({ id: Date.now() + Math.random(), name: file.name, text, size: file.size, ext, status: "pending" });
      } catch (e) {
        setErrorMsg(`Impossible de lire "${file.name}" : ${e.message}`);
      }
    }
    setFileQueue(q => [...q, ...newFiles]);
    if (fileRef.current) fileRef.current.value = "";
  };

  const analyzeAll = async () => {
    if (analyzing) return;
    setErrorMsg("");
    const pending  = fileQueue.filter(f => f.status === "pending");
    const hasFiles = pending.length > 0;
    const hasText  = textInput.trim().length > 0;

    if (!hasFiles && !hasText) {
      setErrorMsg("Importez un fichier ou collez du texte avant de lancer l'analyse.");
      return;
    }
    if (!apiKey) { setShowModal(true); return; }
    setAnalyzing(true);

    if (hasFiles) {
      for (let i = 0; i < pending.length; i++) {
        const fItem = pending[i];
        setProgress(`Analyse ${i + 1} / ${pending.length}…`);
        setFileQueue(q => q.map(f => f.id === fItem.id ? { ...f, status: "processing" } : f));
        try {
          const result = await callClaude(apiKey, fItem.text, docType);
          await setDocuments(d => [{ ...result, filename: fItem.name }, ...d]);
          setFileQueue(q => q.map(f => f.id === fItem.id ? { ...f, status: "done" } : f));
        } catch (e) {
          setErrorMsg(`Erreur sur "${fItem.name}" : ${e.message}`);
          setFileQueue(q => q.map(f => f.id === fItem.id ? { ...f, status: "pending" } : f));
        }
      }
      setTimeout(() => setFileQueue(q => q.filter(f => f.status !== "done")), 1500);
    } else {
      if (textInput.trim().length < 30) {
        setErrorMsg("Contenu trop court — minimum 30 caractères requis.");
        setAnalyzing(false);
        return;
      }
      setProgress("Analyse en cours…");
      try {
        const result = await callClaude(apiKey, textInput, docType);
        await setDocuments(d => [{ ...result, filename: "Document collé" }, ...d]);
        setTextInput("");
      } catch (e) { setErrorMsg("Erreur : " + e.message); }
    }

    setAnalyzing(false);
    setProgress("");
  };

  const handleSave = async () => {
    await storageSet("syntheseai_v4_docs", documents);
    setSaved(true);
    setTimeout(() => setSaved(false), 2000);
  };

  const handleExport = async () => {
    if (documents.length === 0) { setErrorMsg("Aucun document à exporter."); return; }
    setExporting(true);
    try { await exportPPT(documents); }
    catch (e) { setErrorMsg("Erreur export PPT : " + e.message); }
    finally { setExporting(false); }
  };

  const urgents    = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "URGENT").length;
  const attentions = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "ATTENTION").length;
  const pendingCount = fileQueue.filter(f => f.status === "pending").length;

  return (
    <div style={{
      minHeight: "100vh",
      background: T.bgPage,
      fontFamily: "'Inter','Segoe UI',system-ui,sans-serif",
      display: "grid",
      gridTemplateRows: "56px 1fr",
      gridTemplateColumns: "320px 1fr",
    }}>

      {showModal && <ApiModal onSave={key => { setApiKey(key); setShowModal(false); }} />}

      {/* ── TOPBAR ─────────────────────────────────────────────────────────── */}
      <header style={{
        gridColumn: "1 / -1",
        background: `linear-gradient(135deg, ${T.navy} 0%, ${T.navyDark} 100%)`,
        padding: "0 20px",
        height: 56,
        display: "flex", alignItems: "center", justifyContent: "space-between",
        boxShadow: "0 2px 16px rgba(15,23,42,.35)",
        position: "sticky", top: 0, zIndex: 100,
        gap: 12,
      }}>
        {/* Logo */}
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexShrink: 0 }}>
          <div style={{
            width: 32, height: 32,
            background: "rgba(255,255,255,.12)",
            border: "1px solid rgba(255,255,255,.2)",
            borderRadius: T.rMd,
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: 14, color: "#93c5fd",
          }}>
            ✦
          </div>
          <div>
            <span style={{ color: "#fff", fontWeight: 800, fontSize: 15, letterSpacing: "0.04em" }}>
              SYNTHÈSE<span style={{ color: "#93c5fd" }}>AI</span>
            </span>
            <span style={{ color: "rgba(255,255,255,.3)", fontSize: 10, marginLeft: 8, letterSpacing: "0.05em" }}>
              v4 — Rapports Commerciaux
            </span>
          </div>
        </div>

        {/* Center — doc stats */}
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
          {!docsLoaded && (
            <span style={{ color: T.amber, fontSize: 11, opacity: 0.8 }}>⏳</span>
          )}
          <div style={{
            fontSize: 12,
            background: "rgba(255,255,255,.08)",
            border: "1px solid rgba(255,255,255,.15)",
            borderRadius: T.rFull,
            padding: "4px 14px",
            color: "rgba(255,255,255,.7)",
            display: "flex", gap: 8, alignItems: "center",
          }}>
            <span><b style={{ color: "#fff" }}>{documents.length}</b> doc{documents.length !== 1 ? "s" : ""}</span>
            {urgents > 0 && (
              <span style={{ color: "#fca5a5" }}>· <b>{urgents}</b> urgent{urgents > 1 ? "s" : ""}</span>
            )}
            {attentions > 0 && (
              <span style={{ color: "#fde68a" }}>· <b>{attentions}</b> attention</span>
            )}
          </div>
        </div>

        {/* Right — actions */}
        <div style={{ display: "flex", alignItems: "center", gap: 6, flexShrink: 0 }}>
          <TopBtn
            onClick={() => setShowModal(true)}
            variant={apiKey ? "success" : "warning"}
            title={apiKey ? "Clé API active — cliquer pour modifier" : "Configurer la clé API Anthropic"}
          >
            {apiKey ? "✓ Clé active" : "⚠ Clé API requise"}
          </TopBtn>

          <TopBtn
            onClick={handleSave}
            variant={saved ? "success" : "ghost"}
            title="Sauvegarder les documents dans le stockage local"
          >
            {saved ? "✓ Sauvegardé" : "Sauvegarder"}
          </TopBtn>

          <TopBtn
            onClick={handleExport}
            disabled={exporting || documents.length === 0}
            variant="primary"
            title="Exporter en PowerPoint"
          >
            {exporting ? "Export…" : "Export PPT"}
          </TopBtn>

          <TopBtn
            onClick={async () => { await setDocuments([]); setFileQueue([]); setTextInput(""); setErrorMsg(""); }}
            variant="danger"
            title="Effacer tous les documents analysés"
          >
            Tout effacer
          </TopBtn>
        </div>
      </header>

      {/* ── SIDEBAR ────────────────────────────────────────────────────────── */}
      <aside style={{
        background: T.bgSidebar,
        borderRight: `1px solid ${T.borderLight}`,
        padding: "20px 16px",
        display: "flex", flexDirection: "column", gap: 20,
        overflowY: "auto",
        height: "calc(100vh - 56px)",
        position: "sticky", top: 56,
      }}>

        {/* Import zone */}
        <section aria-labelledby="import-label">
          <div id="import-label" style={{ ...S.labelCaps, marginBottom: 10 }}>
            Import de documents
          </div>

          {/* Drop zone */}
          <div
            role="button"
            tabIndex={0}
            aria-label="Zone de glisser-déposer ou cliquer pour sélectionner des fichiers"
            onDragOver={e => { e.preventDefault(); setDragOver(true); }}
            onDragLeave={() => setDragOver(false)}
            onDrop={e => { e.preventDefault(); setDragOver(false); handleFiles(e.dataTransfer.files); }}
            onClick={() => fileRef.current?.click()}
            onKeyDown={e => (e.key === "Enter" || e.key === " ") && fileRef.current?.click()}
            style={{
              border: `2px dashed ${dragOver ? T.navyMid : T.borderMed}`,
              borderRadius: T.rLg,
              padding: "20px 12px",
              textAlign: "center",
              cursor: "pointer",
              background: dragOver ? T.navyPale : "#fafbfd",
              transition: "all 0.2s",
            }}
          >
            <input
              ref={fileRef}
              type="file"
              multiple
              accept=".pdf,.docx,.doc,.txt,.xlsx,.xls,.csv"
              style={{ display: "none" }}
              onChange={e => handleFiles(e.target.files)}
            />
            <div style={{ fontSize: 22, marginBottom: 8, opacity: 0.6 }}>⬆</div>
            <p style={{ margin: "0 0 4px", fontSize: 12.5, color: T.navyMid, fontWeight: 700 }}>
              Glisser-déposer ou cliquer
            </p>
            <p style={{ margin: "0 0 10px", fontSize: 11.5, color: T.textMuted, lineHeight: 1.6 }}>
              Déposez vos fichiers ici pour les ajouter
            </p>
            <div style={{ display: "flex", gap: 4, justifyContent: "center", flexWrap: "wrap" }}>
              {["PDF", "DOCX", "TXT", "XLSX", "CSV"].map(f => {
                const info = Object.values(FILE_TYPE_LABELS).find(v => v.label === f);
                return (
                  <span key={f} style={{
                    background: "#fff", border: `1px solid ${T.borderMed}`,
                    borderRadius: T.rSm, padding: "2px 8px",
                    fontSize: 10, color: info?.color || T.textSecondary, fontWeight: 700,
                  }}>
                    {f}
                  </span>
                );
              })}
            </div>
          </div>

          {/* File queue */}
          {fileQueue.length > 0 && (
            <div style={{ marginTop: 10 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                <span style={{
                  fontSize: 11, color: T.navyMid, fontWeight: 700,
                  background: T.navyPale, border: `1px solid ${T.navyMid}33`,
                  borderRadius: T.rFull, padding: "2px 10px",
                }}>
                  {fileQueue.length} fichier{fileQueue.length > 1 ? "s" : ""}
                </span>
                <button
                  onClick={() => setFileQueue([])}
                  style={{
                    ...S.btnBase,
                    fontSize: 11, color: T.textMuted,
                    background: "none", padding: "2px 6px",
                    border: "none",
                  }}
                  onMouseEnter={e => { e.currentTarget.style.color = T.urgentText; }}
                  onMouseLeave={e => { e.currentTarget.style.color = T.textMuted; }}
                >
                  Tout vider
                </button>
              </div>

              {fileQueue.map(f => {
                const statusColors = {
                  done:       { bg: T.okBg,      border: T.okBorder     },
                  processing: { bg: T.navyPale,  border: T.navyMid+"44" },
                  pending:    { bg: "#f8fafc",    border: T.borderLight  },
                };
                const sc = statusColors[f.status] || statusColors.pending;
                return (
                  <div key={f.id} style={{
                    display: "flex", alignItems: "center", gap: 8,
                    padding: "7px 10px",
                    background: sc.bg, border: `1px solid ${sc.border}`,
                    borderRadius: T.rMd, marginBottom: 5,
                    fontSize: 11.5, animation: "fadeIn 0.2s",
                    transition: "all 0.2s",
                  }}>
                    <FileTypePill ext={f.ext} />
                    <span style={{
                      flex: 1, color: T.textPrimary, fontWeight: 600,
                      overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                    }}>
                      {f.name}
                    </span>
                    <span style={{ color: T.textMuted, fontSize: 10, flexShrink: 0 }}>
                      {(f.size / 1024).toFixed(0)} KB
                    </span>
                    {f.status === "processing" && (
                      <span style={{ color: T.navyMid, fontSize: 13, fontWeight: 700, flexShrink: 0 }}>⟳</span>
                    )}
                    {f.status === "done" && (
                      <span style={{ color: T.okText, fontWeight: 700, flexShrink: 0 }}>✓</span>
                    )}
                    {f.status === "pending" && (
                      <button
                        onClick={() => setFileQueue(q => q.filter(x => x.id !== f.id))}
                        aria-label={`Retirer ${f.name}`}
                        style={{
                          ...S.btnBase, padding: "2px 5px",
                          background: "transparent", border: "none",
                          color: T.textMuted, fontSize: 12, flexShrink: 0,
                        }}
                        onMouseEnter={e => { e.currentTarget.style.color = T.urgentText; }}
                        onMouseLeave={e => { e.currentTarget.style.color = T.textMuted; }}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </section>

        {/* Text paste zone */}
        <section aria-labelledby="text-label">
          <label htmlFor="text-paste" id="text-label" style={{ ...S.labelCaps, display: "block", marginBottom: 8 }}>
            Ou coller du texte
          </label>
          <textarea
            id="text-paste"
            value={textInput}
            onChange={e => setTextInput(e.target.value)}
            placeholder="Collez ici le contenu de votre CR, rapport ou e-mail…"
            rows={5}
            style={{
              width: "100%", padding: "10px 12px",
              background: "#fafbfd",
              border: `1.5px solid ${T.borderMed}`,
              borderRadius: T.rMd,
              color: T.textPrimary, fontSize: 12, lineHeight: 1.7,
              resize: "vertical", outline: "none",
              fontFamily: "inherit",
              boxSizing: "border-box",
              transition: "border-color 0.2s",
            }}
            onFocus={e => { e.target.style.borderColor = T.navyLight; e.target.style.background = "#fff"; }}
            onBlur={e => { e.target.style.borderColor = T.borderMed; e.target.style.background = "#fafbfd"; }}
          />
        </section>

        {/* Document type selector */}
        <section aria-labelledby="type-label">
          <div id="type-label" style={{ ...S.labelCaps, marginBottom: 10 }}>
            Type de document
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6 }}>
            {DOC_TYPES.map(t => (
              <TypeBtn key={t.id} type={t} selected={docType === t.id} onSelect={setDocType} />
            ))}
          </div>
        </section>

        {/* Error message */}
        {errorMsg && (
          <div
            role="alert"
            style={{
              background: T.urgentBg,
              border: `1px solid ${T.urgentBorder}`,
              borderRadius: T.rMd,
              padding: "10px 14px",
              fontSize: 12, color: T.urgentText, fontWeight: 500, lineHeight: 1.65,
              display: "flex", gap: 8, alignItems: "flex-start",
            }}
          >
            <span style={{ flexShrink: 0, marginTop: 1 }}>▲</span>
            <span>{errorMsg}</span>
          </div>
        )}

        {/* Spacer to push CTA to bottom */}
        <div style={{ flex: 1 }} />

        {/* Analyze CTA */}
        <button
          onClick={analyzeAll}
          disabled={analyzing}
          aria-busy={analyzing}
          style={{
            ...S.btnBase,
            background: analyzing
              ? `${T.navyMid}88`
              : `linear-gradient(135deg, ${T.navyMid}, ${T.navy})`,
            color: "#fff",
            fontSize: 14, fontWeight: 700,
            padding: "13px 20px", width: "100%",
            borderRadius: T.rMd,
            boxShadow: analyzing ? "none" : "0 4px 16px rgba(30,58,138,.3)",
            cursor: analyzing ? "not-allowed" : "pointer",
            transition: "all 0.25s",
            border: "none",
          }}
          onMouseEnter={e => { if (!analyzing) e.currentTarget.style.opacity = "0.88"; }}
          onMouseLeave={e => { if (!analyzing) e.currentTarget.style.opacity = "1"; }}
        >
          {analyzing ? (
            <span>{progress || "Analyse en cours…"}</span>
          ) : (
            <span>
              ⚡ Analyser{pendingCount > 0 ? ` ${pendingCount} fichier${pendingCount > 1 ? "s" : ""}` : ""}
            </span>
          )}
        </button>
      </aside>

      {/* ── MAIN ───────────────────────────────────────────────────────────── */}
      <main style={{
        padding: 24,
        overflowY: "auto",
        height: "calc(100vh - 56px)",
      }}>
        {documents.length === 0 ? (
          <EmptyState />
        ) : (
          <>
            <StatsBar documents={documents} />
            {documents.map((doc, idx) => (
              <DocCard
                key={idx}
                doc={doc}
                onRemove={() => setDocuments(d => d.filter((_, i) => i !== idx))}
              />
            ))}
          </>
        )}
      </main>

    </div>
  );
}
