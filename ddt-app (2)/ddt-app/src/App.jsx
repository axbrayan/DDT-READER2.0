import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

// ── AI Providers ──────────────────────────────────────────────────
const AI_PROVIDERS = {
  anthropic: {
    label: "Claude (Anthropic)",
    placeholder: "sk-ant-api03-...",
    color: "#c8a96e",
    models: ["claude-sonnet-4-20250514", "claude-haiku-4-5-20251001"],
    defaultModel: "claude-sonnet-4-20250514",
  },
  openai: {
    label: "GPT-4o (OpenAI)",
    placeholder: "sk-...",
    color: "#7abf9e",
    models: ["gpt-4o", "gpt-4o-mini"],
    defaultModel: "gpt-4o",
  },
  gemini: {
    label: "Gemini (Google)",
    placeholder: "AIza...",
    color: "#6eafc8",
    models: ["gemini-1.5-pro", "gemini-1.5-flash"],
    defaultModel: "gemini-1.5-pro",
  },
};

const SYSTEM_PROMPT = `Sei un assistente specializzato nella lettura di documenti commerciali italiani (DDT, fatture, fatture accompagnatorie, bolle di consegna) per un'attività di ristorazione/hospitality.
Analizza il documento e estrai TUTTI gli articoli/prodotti presenti.
Rispondi SOLO con un oggetto JSON valido (nessun testo prima o dopo, nessun markdown):
{
  "fornitore": "ragione sociale fornitore o null",
  "data": "data nel formato DD/MM/YYYY o null",
  "numero_ddt": "numero documento o null",
  "articoli": [
    { "descrizione": "nome articolo", "quantita": numero, "unita": "kg/pz/lt/conf/bt/ct", "prezzo_unitario": numero o null, "totale": numero o null }
  ]
}
Regole: includi TUTTI gli articoli. Quantità e prezzi come numeri (es. 4.45 non "4,45"). null se non presente.
Per fatture: PREZZO = prezzo unitario, IMPORTO = totale riga.`;

const MATCH_PROMPT = (desc, diz) =>
  `Dizionario mapping:\n${JSON.stringify(diz)}\n\nArticolo: "${desc}"\n\nSe trovi corrispondenza certa restituisci SOLO il valore Seltz. Altrimenti SOLO "".`;

// ── Call AI (multi-provider) ──────────────────────────────────────
async function callAI(messages, system, provider, apiKey, model) {
  if (provider === "anthropic") {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
      },
      body: JSON.stringify({ model, max_tokens: 2000, system, messages }),
    });
    const data = await res.json();
    if (data.error) throw new Error(data.error.message);
    return data.content?.map((b) => b.text || "").join("") || "";
  }

  if (provider === "openai") {
    const res = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${apiKey}` },
      body: JSON.stringify({
        model,
        max_tokens: 2000,
        messages: [{ role: "system", content: system }, ...messages.map((m) => ({
          role: m.role,
          content: Array.isArray(m.content)
            ? m.content.map((c) => {
                if (c.type === "text") return { type: "text", text: c.text };
                if (c.type === "image") return { type: "image_url", image_url: { url: `data:${c.source.media_type};base64,${c.source.data}` } };
                if (c.type === "document") return { type: "text", text: "[PDF allegato — estrai gli articoli]" };
                return c;
              })
            : m.content,
        })),
        ],
      }),
    });
    const data = await res.json();
    if (data.error) throw new Error(data.error.message);
    return data.choices?.[0]?.message?.content || "";
  }

  if (provider === "gemini") {
    const parts = [];
    for (const m of messages) {
      if (Array.isArray(m.content)) {
        for (const c of m.content) {
          if (c.type === "text") parts.push({ text: c.text });
          else if (c.type === "image") parts.push({ inline_data: { mime_type: c.source.media_type, data: c.source.data } });
          else if (c.type === "document") parts.push({ inline_data: { mime_type: "application/pdf", data: c.source.data } });
        }
      } else {
        parts.push({ text: m.content });
      }
    }
    const res = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          system_instruction: { parts: [{ text: system }] },
          contents: [{ role: "user", parts }],
        }),
      }
    );
    const data = await res.json();
    if (data.error) throw new Error(data.error.message);
    return data.candidates?.[0]?.content?.parts?.map((p) => p.text || "").join("") || "";
  }
}

// ── 21HOS Excel parser ────────────────────────────────────────────
const evalFormula = (v) => {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return v === 0 ? null : v;
  if (typeof v === "string") {
    const expr = v.startsWith("=") ? v.slice(1) : v;
    if (/^[\d\s+\-*/().]+$/.test(expr)) {
      try { const r = Function(`"use strict"; return (${expr})`)(); return typeof r === "number" && isFinite(r) && r !== 0 ? Math.round(r * 10000) / 10000 : null; } catch { return null; }
    }
    const n = parseFloat(String(v).replace(",", "."));
    return isNaN(n) || n === 0 ? null : n;
  }
  return null;
};

const is21HOSOrder = (rows) => {
  const flat = rows.slice(0, 10).flat().map((c) => String(c || "").toLowerCase());
  return flat.some((c) => c.includes("21 wol") || c.includes("ordine richiesto") || c.includes("consegna prevista"));
};

const parse21HOSOrder = (rows) => {
  let fornitore = null;
  const row7 = rows[6] || [];
  const fIdx = row7.findIndex((c) => String(c || "").toLowerCase().includes("fornitore"));
  if (fIdx >= 0) { for (let i = fIdx + 1; i < row7.length; i++) { const v = String(row7[i] || "").trim(); if (v) { fornitore = v; break; } } }

  let headerIdx = -1;
  for (let i = 0; i < Math.min(rows.length, 20); i++) {
    const r = rows[i].map((c) => String(c || "").toLowerCase().replace(/\n/g, " "));
    if (r.some((c) => c.includes("descrizione")) && r.some((c) => c.includes("quantit"))) { headerIdx = i; break; }
  }
  if (headerIdx < 0) throw new Error("Intestazione colonne non trovata.");

  const headers = rows[headerIdx].map((c) => String(c || "").toLowerCase().replace(/\n/g, " ").trim());
  const descCol = headers.findIndex((h) => h.includes("descrizione") || h.includes("articol"));
  const qtaOrdCol = headers.findIndex((h) => h.includes("quantit") && (h.includes("ordin") || h.includes("da ordin")));
  const umCol = headers.findIndex((h) => (h.includes("unit") && h.includes("misura")) || h === "u.m." || h === "um");
  const costoCol = headers.findIndex((h) => h.includes("costo") || (h.includes("prezzo") && !h.includes("totale")));
  const totaleCol = headers.findIndex((h) => h.includes("totale") || h.includes("importo"));
  let costoEff = costoCol;
  if (costoEff < 0 && totaleCol > 0) costoEff = totaleCol - 1;

  const articoli = [];
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row?.some((c) => c !== null && c !== undefined && c !== "")) continue;
    const desc = descCol >= 0 ? String(row[descCol] || "").trim() : "";
    if (!desc || desc.length < 2 || desc.toLowerCase() === "totale") break;
    const qta = qtaOrdCol >= 0 ? evalFormula(row[qtaOrdCol]) : null;
    const um = umCol >= 0 ? String(row[umCol] || "").trim() || "pz" : "pz";
    const costo = costoEff >= 0 ? evalFormula(row[costoEff]) : null;
    let totale = totaleCol >= 0 ? evalFormula(row[totaleCol]) : null;
    if (totale === null && costo !== null && qta !== null) totale = Math.round(costo * qta * 100) / 100;
    articoli.push({ descrizione: desc, quantita: qta ?? 0, unita: um, prezzo_unitario: costo, totale });
  }
  if (articoli.length === 0) throw new Error("Nessun articolo estratto.");
  return { fornitore, data: null, numero_ddt: null, articoli, _source: "order" };
};

const FILE_TYPES = {
  pdf:   { label: "PDF",           color: "#6eafc8", bg: "#001a2a", border: "#003a4a" },
  image: { label: "Foto",          color: "#c87abf", bg: "#1a001a", border: "#3a003a" },
  excel: { label: "Excel / CSV",   color: "#c8a96e", bg: "#2a1e00", border: "#3a2a00" },
  order: { label: "Ordine 21HOS",  color: "#9ec86e", bg: "#1a2a00", border: "#2a3a00" },
};

// ── Storage (localStorage fallback) ──────────────────────────────
const store = {
  get: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch {} },
};

export default function App() {
  const [file, setFile] = useState(null);
  const [fileType, setFileType] = useState(null);
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState(null);
  const [error, setError] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const [copied, setCopied] = useState(false);
  const [vociSeltz, setVociSeltz] = useState({});
  const [dizionario, setDizionario] = useState({});
  const [savedCount, setSavedCount] = useState(0);
  const [view, setView] = useState("reader");
  const [editingKey, setEditingKey] = useState(null);
  const [matchingIdx, setMatchingIdx] = useState(null);
  const [preview, setPreview] = useState(null);
  // AI config
  const [provider, setProvider] = useState("anthropic");
  const [apiKey, setApiKey] = useState("");
  const [model, setModel] = useState(AI_PROVIDERS.anthropic.defaultModel);
  const [apiKeySaved, setApiKeySaved] = useState(false);
  const [showApiSetup, setShowApiSetup] = useState(false);
  // Export/Import modals
  const [showExportModal, setShowExportModal] = useState(false);
  const [exportCopied, setExportCopied] = useState(false);
  const [showImportModal, setShowImportModal] = useState(false);
  const [importText, setImportText] = useState("");
  const [importError, setImportError] = useState("");

  const fileInputRef = useRef(null);

  useEffect(() => {
    const diz = store.get("seltz-dizionario");
    if (diz) setDizionario(JSON.parse(diz));
    const key = store.get("seltz-api-key");
    if (key) setApiKey(key);
    const prov = store.get("seltz-provider");
    if (prov && AI_PROVIDERS[prov]) {
      setProvider(prov);
      const m = store.get("seltz-model");
      if (m) setModel(m);
      else setModel(AI_PROVIDERS[prov].defaultModel);
    }
  }, []);

  const persistDizionario = (newDiz) => {
    store.set("seltz-dizionario", JSON.stringify(newDiz));
    setDizionario(newDiz);
  };

  const saveApiConfig = (prov, key, mdl) => {
    store.set("seltz-provider", prov);
    store.set("seltz-api-key", key);
    store.set("seltz-model", mdl);
    setProvider(prov); setApiKey(key); setModel(mdl);
    setApiKeySaved(true); setTimeout(() => setApiKeySaved(false), 2000);
  };

  const toBase64 = (f) => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result.split(",")[1]);
    r.onerror = rej;
    r.readAsDataURL(f);
  });

  const aiCall = (messages) => callAI(messages, SYSTEM_PROMPT, provider, apiKey, model);

  const parsePDF = async (f) => {
    const base64 = await toBase64(f);
    const text = await aiCall([{ role: "user", content: [
      { type: "document", source: { type: "base64", media_type: "application/pdf", data: base64 } },
      { type: "text", text: `Estrai tutti gli articoli. Il file si chiama "${f.name}".` },
    ]}]);
    return JSON.parse(text.replace(/```json|```/g, "").trim());
  };

  const parseImage = async (f) => {
    const base64 = await toBase64(f);
    let mt = f.type || "image/jpeg";
    if (!["image/jpeg", "image/png", "image/gif", "image/webp"].includes(mt)) mt = "image/jpeg";
    const text = await aiCall([{ role: "user", content: [
      { type: "image", source: { type: "base64", media_type: mt, data: base64 } },
      { type: "text", text: `Foto di un DDT. File: "${f.name}". Estrai tutti gli articoli visibili.` },
    ]}]);
    return JSON.parse(text.replace(/```json|```/g, "").trim());
  };

  const parseExcelFile = async (f) => new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array", raw: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
        if (is21HOSOrder(rows)) { resolve(parse21HOSOrder(rows)); return; }
        // Generic fallback
        const keywords = ["descrizione", "articolo", "prodotto", "quantit", "prezzo", "totale"];
        let hi = 0;
        for (let i = 0; i < Math.min(rows.length, 10); i++) {
          if (keywords.some((k) => rows[i].map((c) => String(c || "").toLowerCase()).some((c) => c.includes(k)))) { hi = i; break; }
        }
        const headers = rows[hi].map((h) => String(h || "").toLowerCase().trim());
        const fc = (...keys) => headers.findIndex((h) => keys.some((k) => h.includes(k)));
        const dCol = fc("descri", "articol", "prodot"); const qCol = fc("quant", "qta"); const uCol = fc("u.m.", "unità", "um"); const pCol = fc("prezzo unit", "costo"); const tCol = fc("totale", "importo");
        const pn = (row, col) => { if (col < 0) return null; const v = String(row[col] || "").replace(",", ".").replace(/[^\d.]/g, ""); return v ? parseFloat(v) : null; };
        const articoli = rows.slice(hi + 1).filter((r) => r?.some((c) => c !== null)).map((row) => {
          const desc = dCol >= 0 ? String(row[dCol] || "").trim() : "";
          if (!desc || desc.length < 2) return null;
          return { descrizione: desc, quantita: pn(row, qCol) ?? 1, unita: uCol >= 0 ? String(row[uCol] || "").trim() || "pz" : "pz", prezzo_unitario: pn(row, pCol), totale: pn(row, tCol) };
        }).filter(Boolean);
        if (articoli.length === 0) throw new Error("Nessun articolo trovato.");
        resolve({ fornitore: null, data: null, numero_ddt: null, articoli, _source: "excel" });
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(f);
  });

  const detectType = (f) => {
    if (f.type === "application/pdf") return "pdf";
    if (f.type.startsWith("image/") || f.name.match(/\.(jpg|jpeg|png|gif|webp|heic|heif)$/i)) return "image";
    if (f.name.match(/\.(xlsx|xls|csv)$/i)) return "excel";
    return null;
  };

  const processFile = async (f) => {
    const type = detectType(f);
    if (!type) { setError("Formato non supportato."); return; }
    if ((type === "pdf" || type === "image") && !apiKey) {
      setError("Inserisci una API key nella tab Impostazioni per leggere PDF e foto."); return;
    }
    setFile(f); setFileType(type); setResult(null); setError(null); setVociSeltz({}); setLoading(true);
    setPreview(type === "image" ? URL.createObjectURL(f) : null);
    try {
      let parsed;
      if (type === "pdf") parsed = await parsePDF(f);
      else if (type === "image") parsed = await parseImage(f);
      else parsed = await parseExcelFile(f);
      if (parsed._source === "order") setFileType("order");
      setResult(parsed); setLoading(false);
      if (Object.keys(dizionario).length > 0) await autoMatch(parsed.articoli, dizionario);
    } catch (err) { setError(err.message || "Errore nell'elaborazione."); setLoading(false); }
  };

  const autoMatch = async (articoli, diz) => {
    if (!apiKey) { return; }
    const newVoci = {};
    for (let i = 0; i < articoli.length; i++) {
      const desc = articoli[i].descrizione; setMatchingIdx(i);
      const exactKey = Object.keys(diz).find((k) => k.toLowerCase() === desc.toLowerCase());
      if (exactKey) { newVoci[i] = diz[exactKey]; continue; }
      try {
        const text = await callAI([{ role: "user", content: MATCH_PROMPT(desc, diz) }], SYSTEM_PROMPT, provider, apiKey, model);
        const s = text.trim();
        if (s) newVoci[i] = s;
      } catch (_) {}
    }
    setMatchingIdx(null); setVociSeltz(newVoci);
  };

  const salvaMapping = () => {
    const newDiz = { ...dizionario }; let count = 0;
    result?.articoli.forEach((art, i) => { if (vociSeltz[i]?.trim()) { newDiz[art.descrizione] = vociSeltz[i].trim(); count++; } });
    persistDizionario(newDiz); setSavedCount(count); setTimeout(() => setSavedCount(0), 3000);
  };

  const eliminaMapping = (key) => { const n = { ...dizionario }; delete n[key]; persistDizionario(n); };
  const aggiornaMapping = (key, val) => { persistDizionario({ ...dizionario, [key]: val }); setEditingKey(null); };

  const importFromText = () => {
    try {
      const p = JSON.parse(importText);
      if (typeof p !== "object" || Array.isArray(p)) throw new Error();
      persistDizionario({ ...dizionario, ...p });
      setSavedCount(Object.keys(p).length); setTimeout(() => setSavedCount(0), 3000);
      setShowImportModal(false); setImportText(""); setImportError("");
    } catch { setImportError("JSON non valido. Controlla di aver incollato tutto il testo."); }
  };

  const copyAsCSV = () => {
    if (!result) return;
    const rows = result.articoli.map((a, i) => `"${a.descrizione}","${vociSeltz[i] || ""}",${a.quantita},${a.unita},${a.prezzo_unitario ?? ""},${a.totale ?? ""}`);
    navigator.clipboard.writeText(["Descrizione,Voce Seltz,Qtà,UM,€/u,Totale", ...rows].join("\n"));
    setCopied(true); setTimeout(() => setCopied(false), 2000);
  };

  const totale = result?.articoli?.reduce((s, a) => s + (a.totale || 0), 0).toFixed(2);
  const mappedCount = Object.values(vociSeltz).filter(Boolean).length;
  const dizKeys = Object.keys(dizionario);
  const ft = fileType ? FILE_TYPES[fileType] : null;
  const provInfo = AI_PROVIDERS[provider];

  const Btn = ({ onClick, children, style = {} }) => (
    <button onClick={onClick} style={{ cursor: "pointer", border: "none", transition: "all 0.18s", fontFamily: "'DM Mono',monospace", ...style }}>{children}</button>
  );

  return (
    <div style={{ minHeight: "100vh", background: "#0f0f0f", fontFamily: "'DM Mono','Courier New',monospace", color: "#e8e0d0", padding: "28px 20px" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@300;400;500&family=Playfair+Display:wght@700&display=swap');
        *{box-sizing:border-box}
        body{margin:0}
        ::-webkit-scrollbar{width:5px}::-webkit-scrollbar-track{background:#1a1a1a}::-webkit-scrollbar-thumb{background:#333;border-radius:3px}
        .fi{animation:fadeIn 0.35s ease forwards}
        @keyframes fadeIn{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:translateY(0)}}
        .rh:hover td{background:#181818!important}
        .dz{transition:all 0.2s;cursor:pointer}.dz:hover{border-color:#c8a96e!important;background:#161410!important}
        .vi{background:#181818;border:1px solid #252525;color:#7abf9e;border-radius:4px;padding:5px 9px;font-family:'DM Mono',monospace;font-size:12px;width:100%;transition:border 0.15s;outline:none}
        .vi:focus{border-color:#4a8a6a}.vi::placeholder{color:#333}
        .tb{cursor:pointer;padding:7px 14px;font-size:10px;letter-spacing:0.1em;text-transform:uppercase;border-radius:5px;transition:all 0.15s;border:none;font-family:'DM Mono',monospace}
        .ef{background:#1e1e1e;border:1px solid #3a3a3a;color:#e8e0d0;border-radius:4px;padding:4px 8px;font-family:'DM Mono',monospace;font-size:12px;outline:none;width:200px}
        .ic{display:inline-block;padding:2px 7px;border-radius:3px;font-size:9px;font-weight:500;letter-spacing:0.1em;text-transform:uppercase}
        .sel{background:#111;border:1px solid #252525;color:#aaa;border-radius:4px;padding:6px 10px;font-family:'DM Mono',monospace;font-size:11px;outline:none;transition:border 0.15s}
        .sel:focus{border-color:#c8a96e}
        .inp{background:#0d0d0d;border:1px solid #2a2a2a;color:#aaa;border-radius:4px;padding:7px 10px;font-family:'DM Mono',monospace;font-size:11px;outline:none;width:100%}
        .inp:focus{border-color:#c8a96e}
        @keyframes spin{to{transform:rotate(360deg)}}
        .sp{width:28px;height:28px;border:2px solid #1e1e1e;border-top:2px solid #c8a96e;border-radius:50%;animation:spin 0.8s linear infinite;margin:0 auto 12px}
        .modal-bg{position:fixed;inset:0;background:rgba(0,0,0,0.85);display:flex;align-items:center;justify-content:center;z-index:100;padding:20px}
        .modal{background:#141414;border:1px solid #2a2a2a;border-radius:10px;padding:24px;width:100%;max-width:520px}
      `}</style>

      {/* Header */}
      <div style={{ maxWidth: 940, margin: "0 auto 22px" }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
          <div>
            <div style={{ display: "flex", alignItems: "baseline", gap: 10 }}>
              <span style={{ fontFamily: "'Playfair Display',serif", fontSize: 25, fontWeight: 700, color: "#c8a96e" }}>Lettore DDT</span>
              <span style={{ fontSize: 10, color: "#3a3a3a", letterSpacing: "0.14em", textTransform: "uppercase" }}>21 House of Stories</span>
            </div>
            <div style={{ display: "flex", gap: 6, marginTop: 5, alignItems: "center", flexWrap: "wrap" }}>
              {Object.entries(FILE_TYPES).map(([k, v]) => (
                <span key={k} className="ic" style={{ background: v.bg, color: v.color, border: `1px solid ${v.border}` }}>{v.label}</span>
              ))}
              {apiKey
                ? <span className="ic" style={{ background: "#0a1a0a", color: provInfo.color, border: `1px solid #1a2a1a` }}>🔑 {provInfo.label}</span>
                : <span className="ic" style={{ background: "#2a1010", color: "#c87a7a", border: "1px solid #4a2020", cursor: "pointer" }} onClick={() => setView("settings")}>🔑 Configura AI</span>
              }
            </div>
          </div>
          <div style={{ display: "flex", gap: 6 }}>
            {[["reader", "📄 DDT"], ["dizionario", `📚 Dizionario (${dizKeys.length})`], ["settings", "⚙ Impostazioni"]].map(([v, label]) => (
              <button key={v} className="tb" onClick={() => setView(v)} style={{ background: view === v ? "#c8a96e" : "#161616", color: view === v ? "#0f0f0f" : "#555", border: `1px solid ${view === v ? "#c8a96e" : "#222"}` }}>{label}</button>
            ))}
          </div>
        </div>
      </div>

      <div style={{ maxWidth: 940, margin: "0 auto" }}>

        {/* ── READER ── */}
        {view === "reader" && (
          <>
            <div className="dz"
              onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
              onDragLeave={() => setDragOver(false)}
              onDrop={(e) => { e.preventDefault(); setDragOver(false); const f = e.dataTransfer.files[0]; if (f) processFile(f); }}
              onClick={() => fileInputRef.current?.click()}
              style={{ border: `1.5px dashed ${dragOver ? "#c8a96e" : "#222"}`, borderRadius: 8, padding: "28px 20px", textAlign: "center", background: dragOver ? "#161410" : "#111", marginBottom: 18 }}>
              <input ref={fileInputRef} type="file" accept=".pdf,.xlsx,.xls,.csv,.jpg,.jpeg,.png,.gif,.webp,.heic" onChange={(e) => e.target.files[0] && processFile(e.target.files[0])} style={{ display: "none" }} />
              {preview ? (
                <div style={{ display: "flex", alignItems: "center", gap: 16, justifyContent: "center" }}>
                  <img src={preview} alt="" style={{ maxHeight: 80, maxWidth: 120, objectFit: "contain", borderRadius: 4, border: "1px solid #2a2a2a" }} />
                  <div style={{ textAlign: "left" }}>
                    <p style={{ margin: "0 0 3px", fontSize: 13, color: "#888" }}>{file?.name}</p>
                    <p style={{ margin: 0, fontSize: 10, color: "#c87abf" }}>📷 Foto DDT</p>
                  </div>
                </div>
              ) : (
                <>
                  <div style={{ fontSize: 26, marginBottom: 7 }}>📂</div>
                  <p style={{ margin: "0 0 3px", fontSize: 13, color: "#777" }}>{file ? file.name : "Trascina il file o clicca per selezionarlo"}</p>
                  <p style={{ margin: 0, fontSize: 9, color: "#383838", letterSpacing: "0.08em" }}>DDT · FATTURE · FOTO · EXCEL (moduli 21HOS) · CSV</p>
                </>
              )}
            </div>

            {error && <div className="fi" style={{ background: "#1a0e0e", border: "1px solid #3a1a1a", borderRadius: 8, padding: "13px 16px", marginBottom: 14 }}><p style={{ margin: 0, fontSize: 12, color: "#e07070" }}>⚠ {error}</p></div>}

            {(loading || matchingIdx !== null) && (
              <div className="fi" style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, padding: "26px", textAlign: "center" }}>
                <div className="sp" />
                <p style={{ margin: 0, fontSize: 11, color: "#555" }}>
                  {matchingIdx !== null ? `Matching Seltz — ${matchingIdx + 1} di ${result?.articoli?.length}...`
                    : fileType === "image" ? "Lettura foto con AI..." : fileType === "pdf" ? "Lettura PDF con AI..." : "Lettura Excel..."}
                </p>
              </div>
            )}

            {result && !loading && matchingIdx === null && (
              <div className="fi">
                <div style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, padding: "13px 16px", marginBottom: 12, display: "flex", flexWrap: "wrap", gap: 20, alignItems: "center" }}>
                  <div>
                    <p style={{ margin: "0 0 2px", fontSize: 9, color: "#444", letterSpacing: "0.1em", textTransform: "uppercase" }}>Fornitore</p>
                    <input value={result.fornitore || ""} onChange={(e) => setResult((r) => ({ ...r, fornitore: e.target.value }))} placeholder="non rilevato — scrivi qui" style={{ background: "none", border: "none", borderBottom: "1px solid #2a2a2a", color: result.fornitore ? "#e8e0d0" : "#555", fontSize: 13, fontFamily: "'DM Mono',monospace", outline: "none", padding: "1px 0", width: 180 }} />
                  </div>
                  {result.numero_ddt && <div><p style={{ margin: "0 0 2px", fontSize: 9, color: "#444", letterSpacing: "0.1em", textTransform: "uppercase" }}>N° Doc</p><p style={{ margin: 0, fontSize: 13 }}>{result.numero_ddt}</p></div>}
                  {result.data && <div><p style={{ margin: "0 0 2px", fontSize: 9, color: "#444", letterSpacing: "0.1em", textTransform: "uppercase" }}>Data</p><p style={{ margin: 0, fontSize: 13 }}>{result.data}</p></div>}
                  {ft && <span className="ic" style={{ background: ft.bg, color: ft.color, border: `1px solid ${ft.border}` }}>{ft.label}</span>}
                  <div style={{ marginLeft: "auto", display: "flex", gap: 8, alignItems: "center" }}>
                    {savedCount > 0 && <span style={{ fontSize: 11, color: "#7abf9e" }}>✓ {savedCount} voci salvate</span>}
                    {mappedCount > 0 && <Btn onClick={salvaMapping} style={{ background: "#192e20", color: "#7abf9e", border: "1px solid #253e2d", borderRadius: 5, padding: "6px 12px", fontSize: 10, letterSpacing: "0.08em" }}>💾 SALVA ({mappedCount})</Btn>}
                    <Btn onClick={copyAsCSV} style={{ background: copied ? "#192e20" : "#161616", color: copied ? "#7abf9e" : "#555", border: `1px solid ${copied ? "#253e2d" : "#222"}`, borderRadius: 5, padding: "6px 12px", fontSize: 10, letterSpacing: "0.08em" }}>{copied ? "✓ CSV COPIATO" : "⎘ CSV"}</Btn>
                  </div>
                </div>

                {fileType === "order" && <div style={{ background: "#141a0e", border: "1px solid #2a3a1a", borderRadius: 6, padding: "8px 14px", marginBottom: 10, fontSize: 11, color: "#7aaa5a" }}>📋 Modulo ordine 21HOS — Qtà 0 = non ordinato</div>}

                <div style={{ display: "flex", gap: 14, marginBottom: 8 }}>
                  <span style={{ fontSize: 10, color: "#444" }}><span style={{ color: "#7abf9e" }}>●</span> Auto-suggerito</span>
                  <span style={{ fontSize: 10, color: "#444" }}><span style={{ color: "#333" }}>●</span> Da compilare</span>
                </div>

                <div style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, overflow: "auto" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 640 }}>
                    <thead>
                      <tr style={{ background: "#0d0d0d", borderBottom: "1px solid #1a1a1a" }}>
                        {["", "Descrizione", "→ Voce Seltz", "Qtà", "UM", "€/u", "Totale"].map((h, i) => (
                          <th key={i} style={{ padding: "9px 13px", textAlign: i > 2 ? "right" : "left", fontSize: 9, fontWeight: 500, letterSpacing: "0.12em", textTransform: "uppercase", color: "#3a3a3a", width: i === 0 ? 32 : i === 2 ? "24%" : "auto" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {result.articoli.map((art, i) => (
                        <tr key={i} className="rh" style={{ borderBottom: "1px solid #161616" }}>
                          <td style={{ padding: "9px 13px", fontSize: 10, color: "#2e2e2e" }}>{i + 1}</td>
                          <td style={{ padding: "9px 13px", fontSize: 12, color: "#b8b0a0" }}>{art.descrizione}</td>
                          <td style={{ padding: "7px 13px" }}><input className="vi" value={vociSeltz[i] || ""} onChange={(e) => setVociSeltz((p) => ({ ...p, [i]: e.target.value }))} placeholder="Voce Seltz..." /></td>
                          <td style={{ padding: "9px 13px", fontSize: 12, textAlign: "right", color: art.quantita > 0 ? "#c8a96e" : "#444", fontWeight: 500 }}>{art.quantita}</td>
                          <td style={{ padding: "9px 13px", fontSize: 10, textAlign: "right", color: "#444" }}>{art.unita}</td>
                          <td style={{ padding: "9px 13px", fontSize: 12, textAlign: "right", color: "#777" }}>{art.prezzo_unitario != null ? `€${Number(art.prezzo_unitario).toFixed(2)}` : <span style={{ color: "#222" }}>—</span>}</td>
                          <td style={{ padding: "9px 13px", fontSize: 12, textAlign: "right", fontWeight: 500 }}>{art.totale != null && art.totale > 0 ? `€${Number(art.totale).toFixed(2)}` : <span style={{ color: "#222" }}>—</span>}</td>
                        </tr>
                      ))}
                    </tbody>
                    {Number(totale) > 0 && (
                      <tfoot><tr style={{ background: "#0d0d0d", borderTop: "1px solid #222" }}>
                        <td colSpan={6} style={{ padding: "10px 13px", fontSize: 9, color: "#3a3a3a", letterSpacing: "0.1em", textTransform: "uppercase" }}>Totale</td>
                        <td style={{ padding: "10px 13px", textAlign: "right", fontSize: 14, fontWeight: 500, color: "#c8a96e" }}>€{totale}</td>
                      </tr></tfoot>
                    )}
                  </table>
                </div>
                <p style={{ fontSize: 10, color: "#2e2e2e", marginTop: 9, textAlign: "center" }}>{result.articoli.length} articoli</p>
              </div>
            )}
          </>
        )}

        {/* ── DIZIONARIO ── */}
        {view === "dizionario" && (
          <div className="fi">
            <div style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, padding: "14px 16px", marginBottom: 14, display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
              <span style={{ fontSize: 10, color: "#555", letterSpacing: "0.08em", textTransform: "uppercase" }}>Backup</span>
              <Btn onClick={() => setShowExportModal(true)} style={{ background: "#1a1a1a", color: "#c8a96e", border: "1px solid #2a2a00", borderRadius: 5, padding: "6px 12px", fontSize: 10 }}>⬇ Esporta JSON</Btn>
              <Btn onClick={() => setShowImportModal(true)} style={{ background: "#1a1a1a", color: "#aaa", border: "1px solid #222", borderRadius: 5, padding: "6px 12px", fontSize: 10 }}>⬆ Importa JSON</Btn>
              {savedCount > 0 && <span style={{ fontSize: 11, color: "#7abf9e" }}>✓ {savedCount} voci importate</span>}
            </div>

            <div style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, overflow: "hidden" }}>
              {dizKeys.length === 0 ? (
                <div style={{ padding: "48px", textAlign: "center" }}>
                  <p style={{ fontSize: 28, marginBottom: 10 }}>📚</p>
                  <p style={{ fontSize: 13, color: "#555", margin: "0 0 6px" }}>Dizionario vuoto.</p>
                  <p style={{ fontSize: 11, color: "#333" }}>Carica un file, compila le voci Seltz e salva.</p>
                </div>
              ) : (
                <table style={{ width: "100%", borderCollapse: "collapse" }}>
                  <thead>
                    <tr style={{ background: "#0d0d0d", borderBottom: "1px solid #1a1a1a" }}>
                      {["Descrizione DDT", "Voce Seltz", ""].map((h, i) => (
                        <th key={i} style={{ padding: "9px 16px", textAlign: "left", fontSize: 9, fontWeight: 500, letterSpacing: "0.12em", textTransform: "uppercase", color: "#3a3a3a" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {dizKeys.map((key) => (
                      <tr key={key} className="rh" style={{ borderBottom: "1px solid #161616" }}>
                        <td style={{ padding: "10px 16px", fontSize: 12, color: "#a8a098" }}>{key}</td>
                        <td style={{ padding: "10px 16px" }}>
                          {editingKey === key ? (
                            <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                              <input className="ef" defaultValue={dizionario[key]} id={`e-${key}`} autoFocus onKeyDown={(e) => { if (e.key === "Enter") aggiornaMapping(key, e.target.value); if (e.key === "Escape") setEditingKey(null); }} />
                              <Btn onClick={() => aggiornaMapping(key, document.getElementById(`e-${key}`).value)} style={{ background: "#192e20", color: "#7abf9e", border: "1px solid #253e2d", borderRadius: 4, padding: "4px 10px", fontSize: 10 }}>✓</Btn>
                              <Btn onClick={() => setEditingKey(null)} style={{ background: "#1a1a1a", color: "#555", border: "1px solid #222", borderRadius: 4, padding: "4px 10px", fontSize: 10 }}>✕</Btn>
                            </div>
                          ) : <span style={{ fontSize: 12, color: "#7abf9e" }}>{dizionario[key]}</span>}
                        </td>
                        <td style={{ padding: "10px 16px", textAlign: "right", whiteSpace: "nowrap" }}>
                          <Btn onClick={() => setEditingKey(key)} style={{ background: "none", color: "#444", fontSize: 11, padding: "3px 8px", borderRadius: 4, border: "1px solid #222", marginRight: 4 }}>✎</Btn>
                          <Btn onClick={() => eliminaMapping(key)} style={{ background: "none", color: "#5a2020", fontSize: 11, padding: "3px 8px", borderRadius: 4, border: "1px solid #2a1414" }}>✕</Btn>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            {dizKeys.length > 0 && <p style={{ fontSize: 10, color: "#2e2e2e", marginTop: 9, textAlign: "center" }}>{dizKeys.length} mapping salvati in localStorage</p>}
          </div>
        )}

        {/* ── IMPOSTAZIONI ── */}
        {view === "settings" && (
          <div className="fi">
            <div style={{ background: "#111", border: "1px solid #1e1e1e", borderRadius: 8, padding: "20px 24px", marginBottom: 16 }}>
              <p style={{ margin: "0 0 16px", fontSize: 13, color: "#c8a96e", fontFamily: "'Playfair Display',serif" }}>Configurazione AI</p>

              <div style={{ display: "grid", gap: 14 }}>
                <div>
                  <p style={{ margin: "0 0 6px", fontSize: 10, color: "#555", letterSpacing: "0.1em", textTransform: "uppercase" }}>Provider AI</p>
                  <select className="sel" value={provider} onChange={(e) => { setProvider(e.target.value); setModel(AI_PROVIDERS[e.target.value].defaultModel); }}>
                    {Object.entries(AI_PROVIDERS).map(([k, v]) => (
                      <option key={k} value={k}>{v.label}</option>
                    ))}
                  </select>
                </div>

                <div>
                  <p style={{ margin: "0 0 6px", fontSize: 10, color: "#555", letterSpacing: "0.1em", textTransform: "uppercase" }}>Modello</p>
                  <select className="sel" value={model} onChange={(e) => setModel(e.target.value)}>
                    {AI_PROVIDERS[provider].models.map((m) => (
                      <option key={m} value={m}>{m}</option>
                    ))}
                  </select>
                </div>

                <div>
                  <p style={{ margin: "0 0 6px", fontSize: 10, color: "#555", letterSpacing: "0.1em", textTransform: "uppercase" }}>API Key</p>
                  <input type="password" id="api-key-field" className="inp" defaultValue={apiKey} placeholder={provInfo.placeholder} />
                  <p style={{ margin: "6px 0 0", fontSize: 10, color: "#3a3a3a" }}>
                    {provider === "anthropic" && "→ console.anthropic.com → API Keys → Create Key"}
                    {provider === "openai" && "→ platform.openai.com → API Keys → Create new"}
                    {provider === "gemini" && "→ aistudio.google.com → Get API Key"}
                  </p>
                </div>

                <Btn onClick={() => { const k = document.getElementById("api-key-field").value.trim(); if (k) saveApiConfig(provider, k, model); }} style={{ background: apiKeySaved ? "#192e20" : "#c8a96e", color: apiKeySaved ? "#7abf9e" : "#0f0f0f", border: "none", borderRadius: 5, padding: "10px 20px", fontSize: 11, letterSpacing: "0.08em", width: "fit-content" }}>
                  {apiKeySaved ? "✓ Configurazione salvata" : "Salva configurazione"}
                </Btn>
              </div>

              <div style={{ marginTop: 20, padding: "14px 16px", background: "#0d0d0d", borderRadius: 6 }}>
                <p style={{ margin: "0 0 8px", fontSize: 11, color: "#666", fontWeight: 500 }}>Costi indicativi per DDT:</p>
                <p style={{ margin: "0 0 4px", fontSize: 10, color: "#555" }}>Claude Sonnet — ~€0,02–0,05 per documento</p>
                <p style={{ margin: "0 0 4px", fontSize: 10, color: "#555" }}>GPT-4o — ~€0,01–0,04 per documento</p>
                <p style={{ margin: "0 0 4px", fontSize: 10, color: "#555" }}>GPT-4o-mini — ~€0,001–0,005 per documento (meno preciso)</p>
                <p style={{ margin: "0 0 4px", fontSize: 10, color: "#555" }}>Gemini 1.5 Flash — gratuito fino a 1500 req/giorno</p>
                <p style={{ margin: "8px 0 0", fontSize: 10, color: "#3a3a3a" }}>⚡ Per i moduli Excel 21HOS non viene usata nessuna AI → gratuito sempre.</p>
              </div>
            </div>

            {apiKey && (
              <div style={{ background: "#0d1a0d", border: "1px solid #1a3a1a", borderRadius: 8, padding: "14px 18px" }}>
                <p style={{ margin: 0, fontSize: 11, color: "#7abf9e" }}>✓ Configurato: <strong>{provInfo.label}</strong> · modello <strong>{model}</strong></p>
              </div>
            )}
          </div>
        )}

        {/* ── EXPORT MODAL ── */}
        {showExportModal && (
          <div className="modal-bg">
            <div className="modal fi">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                <span style={{ fontSize: 13, color: "#c8a96e", fontFamily: "'Playfair Display',serif" }}>Esporta Dizionario</span>
                <Btn onClick={() => setShowExportModal(false)} style={{ background: "none", color: "#555", fontSize: 16, padding: "2px 8px", borderRadius: 4, border: "1px solid #2a2a2a" }}>✕</Btn>
              </div>
              <p style={{ fontSize: 11, color: "#666", margin: "0 0 10px" }}>Copia questo testo e salvalo in un file .txt — puoi reimportarlo con "Importa JSON".</p>
              <textarea readOnly value={JSON.stringify(dizionario, null, 2)} style={{ width: "100%", height: 200, background: "#0d0d0d", border: "1px solid #222", borderRadius: 6, color: "#7abf9e", fontSize: 10, fontFamily: "'DM Mono',monospace", padding: "10px 12px", outline: "none", resize: "vertical" }} />
              <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 12 }}>
                <Btn onClick={() => { navigator.clipboard.writeText(JSON.stringify(dizionario, null, 2)); setExportCopied(true); setTimeout(() => setExportCopied(false), 2000); }} style={{ background: exportCopied ? "#192e20" : "#1a1a1a", color: exportCopied ? "#7abf9e" : "#aaa", border: `1px solid ${exportCopied ? "#253e2d" : "#2a2a2a"}`, borderRadius: 5, padding: "8px 16px", fontSize: 11 }}>
                  {exportCopied ? "✓ COPIATO" : "📋 COPIA TUTTO"}
                </Btn>
              </div>
            </div>
          </div>
        )}

        {/* ── IMPORT MODAL ── */}
        {showImportModal && (
          <div className="modal-bg">
            <div className="modal fi">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                <span style={{ fontSize: 13, color: "#c8a96e", fontFamily: "'Playfair Display',serif" }}>Importa Dizionario</span>
                <Btn onClick={() => { setShowImportModal(false); setImportText(""); setImportError(""); }} style={{ background: "none", color: "#555", fontSize: 16, padding: "2px 8px", borderRadius: 4, border: "1px solid #2a2a2a" }}>✕</Btn>
              </div>
              <p style={{ fontSize: 11, color: "#666", margin: "0 0 10px" }}>Incolla il testo copiato con "Esporta JSON".</p>
              <textarea value={importText} onChange={(e) => setImportText(e.target.value)} placeholder='Incolla qui il JSON...' style={{ width: "100%", height: 180, background: "#0d0d0d", border: `1px solid ${importError ? "#3a1a1a" : "#222"}`, borderRadius: 6, color: "#aaa", fontSize: 10, fontFamily: "'DM Mono',monospace", padding: "10px 12px", outline: "none", resize: "vertical" }} />
              {importError && <p style={{ margin: "6px 0 0", fontSize: 11, color: "#e07070" }}>{importError}</p>}
              <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 12 }}>
                <Btn onClick={importFromText} style={{ background: "#192e20", color: "#7abf9e", border: "1px solid #253e2d", borderRadius: 5, padding: "8px 16px", fontSize: 11, opacity: importText.trim() ? 1 : 0.4 }}>⬆ IMPORTA</Btn>
              </div>
            </div>
          </div>
        )}

      </div>
    </div>
  );
}
