import { useState, useEffect, useCallback, useRef } from "react";

// ─── STORAGE (window.storage Cowork + localStorage fallback) ──────────────────
async function storageGet(key) {
  try {
    if (window.storage) { const r = await window.storage.get(key); return r?.value ? JSON.parse(r.value) : null; }
  } catch (_) {}
  try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : null; } catch (_) {}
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
  if (ext === "pdf")                  return extractPDF(file);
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
      position: "fixed", top: "20px", right: "20px", background: "#2d52b8", color: "#fff",
      padding: "12px 20px", borderRadius: "10px", zIndex: "9999", fontSize: "13px",
      fontWeight: "700", boxShadow: "0 8px 32px rgba(46,82,184,.4)",
    });
    document.body.appendChild(el);
    setTimeout(() => el.remove(), 3000);
  };

  if (!window.PptxGenJS) {
    notify("⏳ Chargement de la librairie PPT...");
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

    // KPI boxes
    const urgents = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "URGENT").length;
    const attentions = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "ATTENTION").length;
    const actions = documents.reduce((s, d) => s + (d.actions_requises || []).length, 0);
    [
      { label: "Documents", value: String(documents.length), color: CC.blue },
      { label: "Urgents", value: String(urgents), color: CC.red },
      { label: "Attention", value: String(attentions), color: CC.amber },
      { label: "Actions P1", value: String(actions), color: CC.green },
    ].forEach((k, i) => {
      const x = 0.4 + i * 3.25;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 4.1, w: 3.0, h: 1.2, fill: { color: CC.card } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 4.1, w: 3.0, h: 0.05, fill: { color: k.color } });
      s.addText(k.value, { x, y: 4.25, w: 3.0, h: 0.5, fontSize: 28, color: k.color, bold: true, align: "center" });
      s.addText(k.label, { x, y: 4.78, w: 3.0, h: 0.3, fontSize: 9, color: CC.sub, align: "center" });
    });
  }

  // Une slide par document
  documents.forEach((doc, idx) => {
    const s = pres.addSlide();
    s.background = { color: CC.bg };
    const prio = (doc.niveau_priorite || "OK").toUpperCase();
    const prioColor = prio === "URGENT" ? CC.red : prio === "ATTENTION" ? CC.amber : CC.green;

    // Header
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.7, fill: { color: CC.card } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.06, h: 0.7, fill: { color: prioColor } });
    s.addText(
      `${idx + 1}/${documents.length} · ${doc.type_document?.replace("_", " ") || "Document"} · ${doc.commercial || "—"} · ${doc.date || "—"} · ${doc.lieu || "—"}`,
      { x: 0.25, y: 0.13, w: 10, h: 0.45, fontSize: 11, color: CC.text, bold: true }
    );
    s.addText(`● ${prio}`, { x: 11.5, y: 0.13, w: 1.7, h: 0.45, fontSize: 10, color: prioColor, bold: true, align: "right" });

    // Col 1 – Informations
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

    // Col 2 – Risques & Opportunités
    s.addText("RISQUES & OPPORTUNITÉS", { x: 4.5, y: 0.85, w: 4.2, h: 0.28, fontSize: 8, color: CC.sub, bold: true, charSpacing: 2 });
    s.addShape(pres.shapes.RECTANGLE, { x: 4.5, y: 1.18, w: 4.2, h: 3.35, fill: { color: CC.card } });
    const riskLines = [
      "⚠ Objections :",
      ...(doc.objections || []).filter(Boolean).map(o => `· ${o}`),
      (doc.objections || []).filter(Boolean).length === 0 ? "· Aucune objection" : null,
      "",
      "✓ Opportunités :",
      ...(doc.opportunites || []).filter(Boolean).map(o => `· ${o}`),
      (doc.opportunites || []).filter(Boolean).length === 0 ? "· Aucune opportunité" : null,
    ].filter(l => l !== null).join("\n");
    s.addText(riskLines, { x: 4.65, y: 1.28, w: 3.9, h: 3.1, fontSize: 8.5, color: CC.text, lineSpacingMultiple: 1.45 });

    // Col 3 – Actions
    s.addText("ACTIONS REQUISES", { x: 8.95, y: 0.85, w: 4.1, h: 0.28, fontSize: 8, color: CC.sub, bold: true, charSpacing: 2 });
    s.addShape(pres.shapes.RECTANGLE, { x: 8.95, y: 1.18, w: 4.1, h: 3.35, fill: { color: CC.card } });
    const actLines = (doc.actions_requises || []).length === 0
      ? "Aucune action requise."
      : (doc.actions_requises || []).flatMap(a => [`P${a.priorite || 3} · ${a.responsable || "—"}`, `→ ${a.action || ""}`, `📅 ${a.deadline || "—"}`, ""]).join("\n");
    s.addText(actLines, { x: 9.1, y: 1.28, w: 3.8, h: 3.1, fontSize: 8.5, color: CC.text, lineSpacingMultiple: 1.45 });

    // Résumé footer
    s.addShape(pres.shapes.RECTANGLE, { x: 0.2, y: 4.75, w: 12.93, h: 0.65, fill: { color: CC.card } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.2, y: 4.75, w: 0.04, h: 0.65, fill: { color: CC.navyMid } });
    s.addText(`▶ ${doc.resume_executif || "—"}`, {
      x: 0.38, y: 4.83, w: 12.7, h: 0.5, fontSize: 9, color: CC.sub, italic: true,
    });
  });

  // Slide consolidée – Actions P1
  const p1Actions = documents.flatMap(d =>
    (d.actions_requises || []).filter(a => a.priorite === 1).map(a => ({ ...a, commercial: d.commercial || "—", filename: d.filename || "" }))
  );
  if (p1Actions.length > 0) {
    const s = pres.addSlide();
    s.background = { color: CC.bg };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.7, fill: { color: CC.card } });
    s.addText("🔴  ACTIONS PRIORITÉ 1 — TRAITEMENT IMMÉDIAT", {
      x: 0.3, y: 0.13, w: 12, h: 0.45, fontSize: 13, color: CC.text, bold: true,
    });
    const headers = ["Commercial", "Action", "Responsable", "Deadline"];
    const rows = [
      headers.map(h => ({ text: h, options: { bold: true, color: CC.white, fill: { color: CC.navyMid }, align: "center", fontSize: 9 } })),
      ...p1Actions.slice(0, 10).map((a, i) => {
        const fill = i % 2 === 0 ? CC.card : "0D1B2F";
        return [
          { text: a.commercial, options: { color: CC.text, fill: { color: fill }, fontSize: 9 } },
          { text: a.action || "", options: { color: CC.text, fill: { color: fill }, fontSize: 8.5 } },
          { text: a.responsable || "—", options: { color: CC.sub, fill: { color: fill }, fontSize: 9, align: "center" } },
          { text: a.deadline || "?", options: { color: CC.amber, fill: { color: fill }, fontSize: 9, align: "center", bold: true } },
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
  notify("✅ PowerPoint exporté !");
}

// ─── CONSTANTS ────────────────────────────────────────────────────────────────
const DOC_TYPES = [
  { id: "auto",       icon: "🤖", label: "Détection auto" },
  { id: "cr-visite",  icon: "👤", label: "CR Visite" },
  { id: "cr-reunion", icon: "🏢", label: "CR Réunion" },
  { id: "rapport",    icon: "📊", label: "Rapport" },
  { id: "autre",      icon: "📄", label: "Autre" },
];
const FILE_ICONS = { pdf: "📕", docx: "📘", doc: "📘", txt: "📄", xlsx: "📊", xls: "📊", csv: "📋" };
const PRIO_STYLE = {
  URGENT:    { color: "#f87171", strip: "#dc2626", badge: "#fef2f2", border: "#fecaca" },
  ATTENTION: { color: "#fbbf24", strip: "#d97706", badge: "#fffbeb", border: "#fde68a" },
  OK:        { color: "#34d399", strip: "#059669", badge: "#ecfdf5", border: "#a7f3d0" },
};

// ─── MICRO COMPONENTS ─────────────────────────────────────────────────────────
function TypeBtn({ type, selected, onSelect }) {
  return (
    <div onClick={() => onSelect(type.id)} style={{
      background: selected ? "rgba(46,82,184,.18)" : "#f7f8fc",
      border: `1.5px solid ${selected ? "#2d52b8" : "#dde1ed"}`,
      borderRadius: 9, padding: "10px 6px", cursor: "pointer", textAlign: "center", transition: "all .2s",
    }}>
      <div style={{ fontSize: 18, marginBottom: 4 }}>{type.icon}</div>
      <div style={{ fontSize: 10, color: selected ? "#2d52b8" : "#6b7696", fontWeight: 700 }}>{type.label}</div>
    </div>
  );
}

function DocCard({ doc, onRemove }) {
  const [expanded, setExpanded] = useState(true);
  const prio  = (doc.niveau_priorite || "OK").toUpperCase();
  const ps    = PRIO_STYLE[prio] || PRIO_STYLE.OK;
  const label = prio === "URGENT" ? "🔴 URGENT" : prio === "ATTENTION" ? "🟡 ATTENTION" : "🟢 OK";

  return (
    <div style={{ background: "#fff", borderRadius: 12, overflow: "hidden", boxShadow: "0 4px 16px rgba(26,32,53,.08)", border: "1px solid #dde1ed", marginBottom: 14, transition: "box-shadow .2s" }}>
      {/* Header */}
      <div onClick={() => setExpanded(e => !e)} style={{ display: "flex", alignItems: "center", background: "#f7f8fc", cursor: "pointer", borderBottom: "1px solid #dde1ed", userSelect: "none" }}>
        <div style={{ width: 5, alignSelf: "stretch", background: ps.strip, flexShrink: 0 }} />
        <div style={{ flex: 1, padding: "12px 16px", display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <span style={{ fontSize: 10, letterSpacing: "1.5px", padding: "3px 9px", borderRadius: 4, fontWeight: 700, textTransform: "uppercase", border: "1px solid #c8cedf", color: "#3d4a6b", background: "#fff" }}>
            {(doc.type_document || "Document").replace("_", " ")}
          </span>
          <span style={{ fontSize: 14, fontWeight: 700, color: "#1a2035" }}>{doc.commercial || "Commercial"}</span>
          <span style={{ fontSize: 11, color: "#6b7696" }}>📅 {doc.date || "—"} · {doc.lieu || "—"}</span>
          <span style={{ marginLeft: "auto", fontSize: 11, fontWeight: 700, color: ps.color, padding: "4px 12px", borderRadius: 20, border: `1px solid ${ps.border}`, background: ps.badge }}>{label}</span>
        </div>
        <div style={{ padding: "12px 14px", borderLeft: "1px solid #dde1ed", fontSize: 12, color: "#6b7696", display: "inline-block", transition: "transform .3s", transform: expanded ? "rotate(0)" : "rotate(-90deg)" }}>▼</div>
        <div style={{ padding: "12px 14px", borderLeft: "1px solid #dde1ed" }} onClick={e => { e.stopPropagation(); onRemove(); }}>
          <span style={{ cursor: "pointer", color: "#9aa3bc", fontSize: 14, fontWeight: 700, lineHeight: 1 }}>✕</span>
        </div>
      </div>

      {/* Preview (replié) */}
      {!expanded && (
        <div style={{ padding: "9px 18px", fontSize: 12, color: "#6b7696", fontStyle: "italic", borderBottom: "1px solid #f0f2f7" }}>
          {(doc.resume_executif || "").substring(0, 130)}{(doc.resume_executif || "").length > 130 ? "…" : ""}
        </div>
      )}

      {/* Contenu complet */}
      {expanded && (
        <>
          <div style={{ padding: "10px 16px", background: "#e8edf9", borderBottom: "1px solid #dde1ed", fontSize: 13, color: "#1a2035", lineHeight: 1.8 }}>
            <span style={{ fontSize: 10, letterSpacing: "2px", color: "#2d52b8", textTransform: "uppercase", marginRight: 8, fontWeight: 700 }}>▶ Résumé exécutif</span>
            {doc.resume_executif || "—"}
            {doc.raison_priorite && <span style={{ display: "block", fontSize: 11, color: "#6b7696", marginTop: 4 }}>⚡ {doc.raison_priorite}</span>}
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr" }}>
            {/* Col 1 – Info */}
            <div style={{ padding: "14px 16px", borderRight: "1px solid #edf0f7" }}>
              <div style={{ fontSize: 10, letterSpacing: "2px", color: "#6b7696", textTransform: "uppercase", fontWeight: 700, marginBottom: 8 }}>Informations clés</div>
              {[["Client", doc.client?.nom], ["Interlocuteur", doc.client?.interlocuteur], ["Poste", doc.client?.poste], ["Contexte", (doc.contexte || "").replace("_", " ")]].map(([l, v]) =>
                v && v !== "N/A" && v !== "Non spécifié" ? (
                  <div key={l} style={{ display: "flex", gap: 8, marginBottom: 5, fontSize: 11 }}>
                    <span style={{ color: "#6b7696", width: 80, flexShrink: 0 }}>{l}</span>
                    <span style={{ color: "#1a2035", fontWeight: 600 }}>{v}</span>
                  </div>
                ) : null
              )}
              <div style={{ marginTop: 12, fontSize: 10, letterSpacing: "2px", color: "#6b7696", textTransform: "uppercase", fontWeight: 700, marginBottom: 8 }}>Points clés</div>
              {(doc.points_cles || []).map((p, i) => (
                <div key={i} style={{ display: "flex", gap: 7, marginBottom: 5, fontSize: 11, color: "#3d4a6b" }}>
                  <span style={{ width: 7, height: 7, borderRadius: "50%", background: "#d97706", flexShrink: 0, marginTop: 4 }} />
                  {p}
                </div>
              ))}
            </div>

            {/* Col 2 – Risques */}
            <div style={{ padding: "14px 16px", borderRight: "1px solid #edf0f7" }}>
              <div style={{ fontSize: 10, letterSpacing: "2px", color: "#dc2626", textTransform: "uppercase", fontWeight: 700, marginBottom: 8 }}>Objections / Risques</div>
              {(doc.objections || []).filter(Boolean).length === 0
                ? <div style={{ fontSize: 11, color: "#9aa3bc", fontStyle: "italic" }}>Aucune objection détectée</div>
                : (doc.objections || []).filter(Boolean).map((o, i) => (
                  <div key={i} style={{ display: "flex", gap: 7, marginBottom: 5, fontSize: 11, color: "#3d4a6b" }}>
                    <span style={{ width: 7, height: 7, borderRadius: "50%", background: "#dc2626", flexShrink: 0, marginTop: 4 }} />{o}
                  </div>
                ))}
              <div style={{ marginTop: 12, fontSize: 10, letterSpacing: "2px", color: "#059669", textTransform: "uppercase", fontWeight: 700, marginBottom: 8 }}>Opportunités</div>
              {(doc.opportunites || []).filter(Boolean).length === 0
                ? <div style={{ fontSize: 11, color: "#9aa3bc", fontStyle: "italic" }}>Aucune opportunité</div>
                : (doc.opportunites || []).filter(Boolean).map((o, i) => (
                  <div key={i} style={{ display: "flex", gap: 7, marginBottom: 5, fontSize: 11, color: "#3d4a6b" }}>
                    <span style={{ width: 7, height: 7, borderRadius: "50%", background: "#059669", flexShrink: 0, marginTop: 4 }} />{o}
                  </div>
                ))}
            </div>

            {/* Col 3 – Actions */}
            <div style={{ padding: "14px 16px" }}>
              <div style={{ fontSize: 10, letterSpacing: "2px", color: "#2d52b8", textTransform: "uppercase", fontWeight: 700, marginBottom: 8 }}>Actions requises</div>
              {(doc.actions_requises || []).length === 0
                ? <div style={{ fontSize: 11, color: "#9aa3bc", fontStyle: "italic" }}>Aucune action requise</div>
                : (doc.actions_requises || []).map((a, i) => {
                  const pc = a.priorite === 1 ? "#dc2626" : a.priorite === 2 ? "#d97706" : "#059669";
                  const pb = a.priorite === 1 ? "#fef2f2" : a.priorite === 2 ? "#fffbeb" : "#ecfdf5";
                  return (
                    <div key={i} style={{ marginBottom: 9, padding: 9, background: "#f7f8fc", borderRadius: 7, border: "1px solid #edf0f7" }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                        <span style={{ fontSize: 10, color: "#6b7696", fontWeight: 600 }}>{a.responsable || "—"}</span>
                        <div style={{ display: "flex", gap: 5 }}>
                          <span style={{ fontSize: 10, fontWeight: 700, color: pc, padding: "2px 7px", borderRadius: 10, border: `1px solid ${pc}`, background: pb }}>P{a.priorite || 3}</span>
                          <span style={{ fontSize: 10, color: "#6b7696" }}>📅 {a.deadline || "?"}</span>
                        </div>
                      </div>
                      <div style={{ fontSize: 11, color: "#1a2035", lineHeight: 1.6 }}>{a.action || ""}</div>
                    </div>
                  );
                })}
              <div style={{ marginTop: 10, display: "flex", alignItems: "center", gap: 8 }}>
                <span style={{ fontSize: 10, color: "#6b7696", fontWeight: 600, flexShrink: 0 }}>QUALITÉ CR</span>
                <div style={{ flex: 1, height: 5, background: "#e8ebf2", borderRadius: 10, overflow: "hidden" }}>
                  <div style={{ width: `${(doc.score_qualite_cr || 5) * 10}%`, height: "100%", background: "linear-gradient(90deg,#2d52b8,#4f72d4)", borderRadius: 10 }} />
                </div>
                <span style={{ fontSize: 11, fontWeight: 700, color: "#2d52b8" }}>{doc.score_qualite_cr || 5}/10</span>
                <span style={{ fontSize: 10, color: "#9aa3bc" }}>{doc.filename || ""}</span>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

// ─── API KEY MODAL ─────────────────────────────────────────────────────────────
function ApiModal({ onSave }) {
  const [val, setVal] = useState("");
  const [err, setErr] = useState("");
  const submit = () => {
    if (!val.trim()) { setErr("Veuillez saisir une clé API."); return; }
    if (!val.trim().startsWith("sk-ant-")) { setErr('Format invalide. La clé doit commencer par "sk-ant-".'); return; }
    onSave(val.trim());
  };
  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 999, background: "rgba(0,0,0,.65)", backdropFilter: "blur(8px)", display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div style={{ background: "#fff", borderRadius: 14, width: "100%", maxWidth: 520, overflow: "hidden", boxShadow: "0 20px 60px rgba(0,0,0,.25)" }}>
        <div style={{ background: "#1e3a8a", padding: "18px 24px", display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 38, height: 38, background: "rgba(255,255,255,.15)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>🧠</div>
          <div>
            <div style={{ color: "#fff", fontWeight: 800, fontSize: 15 }}>SYNTHÈSE AI — Configuration</div>
            <div style={{ color: "rgba(255,255,255,.6)", fontSize: 11, marginTop: 2 }}>Clé API Anthropic requise pour l'analyse IA</div>
          </div>
        </div>
        <div style={{ padding: 24 }}>
          <div style={{ fontSize: 11, letterSpacing: "2px", color: "#6b7696", textTransform: "uppercase", fontWeight: 700, marginBottom: 10 }}>Clé API Anthropic</div>
          <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
            <input type="password" value={val} onChange={e => setVal(e.target.value)} onKeyDown={e => e.key === "Enter" && submit()}
              placeholder="sk-ant-api03-XXXXXXXXXX..."
              style={{ flex: 1, padding: "10px 14px", borderRadius: 8, border: "1.5px solid #dde1ed", fontSize: 12, fontFamily: "monospace", outline: "none", color: "#1a2035" }} />
            <button onClick={submit} style={{ background: "linear-gradient(135deg,#2d52b8,#1e3a8a)", color: "#fff", border: "none", borderRadius: 8, padding: "0 20px", fontWeight: 700, fontSize: 13, cursor: "pointer", whiteSpace: "nowrap" }}>VALIDER →</button>
          </div>
          {err && <div style={{ color: "#dc2626", fontSize: 11, marginBottom: 8 }}>{err}</div>}
          <div style={{ fontSize: 11, color: "#3d4a6b", lineHeight: 1.8, background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 8, padding: "10px 14px" }}>
            🔒 La clé reste en mémoire de session uniquement. Elle n'est jamais stockée. Coût estimé : ~0,003 € par document.
          </div>
          <div style={{ marginTop: 12, fontSize: 11, color: "#6b7696" }}>
            Obtenir une clé : <a href="https://console.anthropic.com/settings/keys" target="_blank" rel="noreferrer" style={{ color: "#2d52b8", fontWeight: 600 }}>console.anthropic.com</a>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── APP ROOT ─────────────────────────────────────────────────────────────────
export default function App() {
  const [apiKey,     setApiKey]     = useState(null);
  const [showModal,  setShowModal]  = useState(false);
  const [docType,    setDocType]    = useState("auto");
  const [fileQueue,  setFileQueue]  = useState([]);
  const [documents,  setDocuments,  docsLoaded] = useStoredState("syntheseai_v4_docs", []);
  const [analyzing,  setAnalyzing]  = useState(false);
  const [errorMsg,   setErrorMsg]   = useState("");
  const [textInput,  setTextInput]  = useState("");
  const [saved,      setSaved]      = useState(false);
  const [exporting,  setExporting]  = useState(false);
  const [progress,   setProgress]   = useState("");
  const fileRef = useRef();

  const handleFiles = async files => {
    setErrorMsg("");
    const allowed = ["pdf", "docx", "doc", "txt", "xlsx", "xls", "csv"];
    const newFiles = [];
    for (const file of Array.from(files)) {
      const ext = file.name.split(".").pop().toLowerCase();
      if (!allowed.includes(ext)) { setErrorMsg(`Format non supporté : .${ext}`); continue; }
      try {
        const text = await extractFile(file);
        newFiles.push({ id: Date.now() + Math.random(), name: file.name, text, size: file.size, ext, status: "pending" });
      } catch (e) { setErrorMsg(`Impossible de lire "${file.name}" : ${e.message}`); }
    }
    setFileQueue(q => [...q, ...newFiles]);
    if (fileRef.current) fileRef.current.value = "";
  };

  const analyzeAll = async () => {
    if (analyzing) return;
    setErrorMsg("");
    const pending = fileQueue.filter(f => f.status === "pending");
    const hasFiles = pending.length > 0;
    const hasText  = textInput.trim().length > 0;
    if (!hasFiles && !hasText) { setErrorMsg("Importez un fichier ou collez du texte."); return; }
    if (!apiKey) { setShowModal(true); return; }
    setAnalyzing(true);

    if (hasFiles) {
      for (let i = 0; i < pending.length; i++) {
        const fItem = pending[i];
        setProgress(`${i + 1}/${pending.length} en cours…`);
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
      if (textInput.trim().length < 30) { setErrorMsg("Contenu trop court (min 30 caractères)."); setAnalyzing(false); return; }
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
    catch (e) { setErrorMsg("Erreur PPT : " + e.message); }
    finally { setExporting(false); }
  };

  const urgents    = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "URGENT").length;
  const attentions = documents.filter(d => (d.niveau_priorite || "").toUpperCase() === "ATTENTION").length;

  return (
    <div style={{ minHeight: "100vh", background: "#f0f2f7", fontFamily: "'Segoe UI',system-ui,sans-serif", display: "grid", gridTemplateRows: "auto 1fr", gridTemplateColumns: "360px 1fr" }}>

      {showModal && <ApiModal onSave={key => { setApiKey(key); setShowModal(false); }} />}

      {/* ── TOPBAR ── */}
      <div style={{ gridColumn: "1/-1", background: "#1e3a8a", padding: "0 24px", height: 56, display: "flex", alignItems: "center", justifyContent: "space-between", boxShadow: "0 2px 12px rgba(30,58,138,.4)", position: "sticky", top: 0, zIndex: 100 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 11 }}>
          <div style={{ width: 32, height: 32, background: "rgba(255,255,255,.15)", borderRadius: 7, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15 }}>🧠</div>
          <div>
            <span style={{ color: "#fff", fontWeight: 800, fontSize: 14, letterSpacing: ".5px" }}>SYNTHÈSE<span style={{ color: "#93c5fd" }}>AI</span></span>
            <span style={{ color: "rgba(255,255,255,.35)", fontSize: 9, letterSpacing: "1px", marginLeft: 8 }}>v4 — Rapports Commerciaux</span>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          {!docsLoaded && <span style={{ color: "#fbbf24", fontSize: 11 }}>⏳</span>}
          <div style={{ fontSize: 12, background: "rgba(255,255,255,.1)", border: "1px solid rgba(255,255,255,.2)", borderRadius: 20, padding: "4px 12px", color: "rgba(255,255,255,.75)" }}>
            <b style={{ color: "#fff" }}>{documents.length}</b> doc(s)
            {urgents > 0 && <span style={{ marginLeft: 8, color: "#fca5a5" }}>· <b>{urgents}</b> urgent(s)</span>}
            {attentions > 0 && <span style={{ marginLeft: 6, color: "#fde68a" }}>· <b>{attentions}</b> attention</span>}
          </div>
          <button onClick={() => setShowModal(true)} style={{ fontSize: 11, padding: "5px 12px", borderRadius: 20, border: "1px solid rgba(255,255,255,.3)", background: apiKey ? "rgba(52,211,153,.15)" : "rgba(251,191,36,.1)", color: apiKey ? "#6ee7b7" : "#fde68a", cursor: "pointer", fontWeight: 600 }}>
            {apiKey ? "🔑 Clé active" : "⚠️ Clé API requise"}
          </button>
          <button onClick={handleSave} style={{ fontSize: 11, padding: "5px 13px", borderRadius: 6, border: `1px solid ${saved ? "rgba(52,211,153,.3)" : "rgba(255,255,255,.2)"}`, background: saved ? "rgba(52,211,153,.15)" : "rgba(255,255,255,.08)", color: saved ? "#6ee7b7" : "rgba(255,255,255,.7)", cursor: "pointer", fontWeight: 600, transition: "all .3s" }}>
            {saved ? "✅ Sauvegardé" : "💾 Sauvegarder"}
          </button>
          <button onClick={handleExport} disabled={exporting || documents.length === 0} style={{ fontSize: 11, padding: "5px 13px", borderRadius: 6, border: "1px solid rgba(99,102,241,.3)", background: "rgba(46,82,184,.2)", color: "#93c5fd", cursor: exporting ? "wait" : "pointer", fontWeight: 600, opacity: exporting || documents.length === 0 ? 0.5 : 1 }}>
            {exporting ? "⏳ Export…" : "📊 Export PPT"}
          </button>
          <button onClick={async () => { await setDocuments([]); setFileQueue([]); setTextInput(""); setErrorMsg(""); }} style={{ fontSize: 11, padding: "5px 13px", borderRadius: 6, border: "1px solid rgba(255,255,255,.15)", background: "rgba(255,255,255,.07)", color: "rgba(255,255,255,.6)", cursor: "pointer", fontWeight: 600 }}>✕ Effacer tout</button>
        </div>
      </div>

      {/* ── SIDEBAR ── */}
      <div style={{ background: "#fff", borderRight: "1px solid #dde1ed", padding: "20px 16px", display: "flex", flexDirection: "column", gap: 16, overflowY: "auto", height: "calc(100vh - 56px)", position: "sticky", top: 56 }}>

        <div>
          <div style={{ fontSize: 10, letterSpacing: "2.5px", textTransform: "uppercase", color: "#6b7696", fontWeight: 700, marginBottom: 8 }}>IMPORT DOCUMENTS</div>
          <div
            onDragOver={e => { e.preventDefault(); e.currentTarget.style.borderColor = "#4f72d4"; e.currentTarget.style.background = "#e8edf9"; }}
            onDragLeave={e => { e.currentTarget.style.borderColor = "#c8cedf"; e.currentTarget.style.background = "#f7f8fc"; }}
            onDrop={e => { e.preventDefault(); e.currentTarget.style.borderColor = "#c8cedf"; e.currentTarget.style.background = "#f7f8fc"; handleFiles(e.dataTransfer.files); }}
            onClick={() => fileRef.current?.click()}
            style={{ border: "2px dashed #c8cedf", borderRadius: 10, padding: "18px 12px", textAlign: "center", cursor: "pointer", background: "#f7f8fc", transition: "all .25s" }}>
            <input ref={fileRef} type="file" multiple accept=".pdf,.docx,.doc,.txt,.xlsx,.xls,.csv" style={{ display: "none" }} onChange={e => handleFiles(e.target.files)} />
            <div style={{ fontSize: 24, marginBottom: 6 }}>📂</div>
            <div style={{ fontSize: 12, color: "#6b7696", lineHeight: 1.7 }}>
              <strong style={{ color: "#2d52b8", display: "block", marginBottom: 2 }}>Glisser-déposer ou cliquer</strong>
              PDF, DOCX, TXT, Excel, CSV
            </div>
            <div style={{ display: "flex", gap: 4, justifyContent: "center", flexWrap: "wrap", marginTop: 8 }}>
              {["PDF", "DOCX", "TXT", "XLSX", "CSV"].map(f => (
                <span key={f} style={{ background: "#fff", border: "1px solid #dde1ed", borderRadius: 3, padding: "2px 7px", fontSize: 10, color: "#3d4a6b", fontWeight: 600 }}>{f}</span>
              ))}
            </div>
          </div>

          {fileQueue.length > 0 && (
            <div style={{ marginTop: 8 }}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                <span style={{ fontSize: 11, color: "#2d52b8", fontWeight: 700, background: "#e8edf9", border: "1px solid rgba(46,82,184,.2)", borderRadius: 20, padding: "2px 9px" }}>{fileQueue.length} fichier(s)</span>
                <button onClick={() => setFileQueue([])} style={{ fontSize: 10, color: "#6b7696", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>Tout vider</button>
              </div>
              {fileQueue.map(f => (
                <div key={f.id} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 10px", background: f.status === "done" ? "#ecfdf5" : f.status === "processing" ? "#dde7f9" : "#e8edf9", border: `1px solid ${f.status === "done" ? "rgba(5,150,105,.35)" : f.status === "processing" ? "rgba(46,82,184,.5)" : "rgba(46,82,184,.2)"}`, borderRadius: 7, marginBottom: 4, fontSize: 11, animation: "fadeIn .2s" }}>
                  <span style={{ fontSize: 14 }}>{FILE_ICONS[f.ext] || "📄"}</span>
                  <span style={{ flex: 1, color: "#1e3a8a", fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.name}</span>
                  <span style={{ color: "#6b7696", fontSize: 10 }}>{(f.size / 1024).toFixed(0)}KB</span>
                  {f.status === "processing" && <span style={{ color: "#2d52b8", fontWeight: 700 }}>⏳</span>}
                  {f.status === "done"       && <span style={{ color: "#059669", fontWeight: 700 }}>✓</span>}
                  {f.status === "pending"    && <button onClick={() => setFileQueue(q => q.filter(x => x.id !== f.id))} style={{ color: "#6b7696", background: "none", border: "none", cursor: "pointer", fontWeight: 700, fontSize: 13 }}>✕</button>}
                </div>
              ))}
            </div>
          )}
        </div>

        <div>
          <div style={{ fontSize: 10, letterSpacing: "2.5px", textTransform: "uppercase", color: "#6b7696", fontWeight: 700, marginBottom: 8 }}>OU COLLER DU TEXTE</div>
          <textarea value={textInput} onChange={e => setTextInput(e.target.value)} placeholder="Collez ici le contenu de votre CR, rapport ou e-mail…"
            style={{ width: "100%", minHeight: 100, padding: "10px 12px", background: "#f7f8fc", border: "1.5px solid #dde1ed", borderRadius: 8, color: "#1a2035", fontSize: 12, lineHeight: 1.7, resize: "vertical", outline: "none", fontFamily: "inherit", boxSizing: "border-box" }} />
        </div>

        <div>
          <div style={{ fontSize: 10, letterSpacing: "2.5px", textTransform: "uppercase", color: "#6b7696", fontWeight: 700, marginBottom: 8 }}>TYPE DE DOCUMENT</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6 }}>
            {DOC_TYPES.map(t => <TypeBtn key={t.id} type={t} selected={docType === t.id} onSelect={setDocType} />)}
          </div>
        </div>

        {errorMsg && (
          <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 7, padding: "9px 12px", fontSize: 11, color: "#dc2626", fontWeight: 500, lineHeight: 1.65 }}>{errorMsg}</div>
        )}

        <button onClick={analyzeAll} disabled={analyzing}
          style={{ background: "linear-gradient(135deg,#2d52b8,#1e3a8a)", border: "none", borderRadius: 8, color: "#fff", fontFamily: "inherit", fontSize: 14, fontWeight: 700, padding: 13, cursor: analyzing ? "not-allowed" : "pointer", width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, opacity: analyzing ? 0.65 : 1, boxShadow: "0 4px 14px rgba(30,58,138,.35)", transition: "all .25s" }}>
          {analyzing
            ? <><span style={{ fontSize: 16 }}>⏳</span> <span>{progress || "Analyse en cours…"}</span></>
            : <><span style={{ fontSize: 16 }}>⚡</span> <span>Analyser {fileQueue.filter(f => f.status === "pending").length > 0 ? `${fileQueue.filter(f => f.status === "pending").length} fichier(s)` : ""}</span></>}
        </button>
      </div>

      {/* ── MAIN ── */}
      <div style={{ padding: 24, overflowY: "auto", height: "calc(100vh - 56px)" }}>
        {documents.length === 0 ? (
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", height: "100%", gap: 14, color: "#6b7696", textAlign: "center" }}>
            <div style={{ fontSize: 56, opacity: 0.2 }}>🧠</div>
            <div style={{ fontSize: 18, fontWeight: 700, color: "#3d4a6b" }}>Aucun document analysé</div>
            <div style={{ fontSize: 13, lineHeight: 1.9, maxWidth: 400, color: "#6b7696" }}>
              Importez vos comptes rendus de visite, rapports ou réunions dans la barre latérale.<br />
              L'IA extraira les informations clés, les risques, opportunités et actions à mener.
            </div>
          </div>
        ) : (
          documents.map((doc, idx) => (
            <DocCard key={idx} doc={doc} onRemove={() => setDocuments(d => d.filter((_, i) => i !== idx))} />
          ))
        )}
      </div>

    </div>
  );
}
