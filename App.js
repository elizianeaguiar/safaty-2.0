import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

const bg = "#0d1117";
const surface = "#161b22";
const surface2 = "#21262d";
const bdr = "#30363d";
const accent = "#f0a500";
const txt = "#e6edf3";
const muted = "#8b949e";

function exportToExcel(obs) {
  if (obs.length === 0) return;

  const rows = obs.map((o, i) => ({
    "#": i + 1,
    "Data/Hora": o.hora || "",
    "Tipo": o.tipo || "",
    "Área": o.area || "",
    "Situação": o.descricao || "",
    "Risco": o.risco || "",
    "Descrição do Risco": o.risco_descricao || "",
    "Recomendação": o.recomendacao || "",
    "Status": o.corrigido ? "Corrigido" : "Pendente",
  }));

  const ws = XLSX.utils.json_to_sheet(rows);

  // Column widths
  ws["!cols"] = [
    { wch: 4 }, { wch: 14 }, { wch: 22 }, { wch: 20 },
    { wch: 40 }, { wch: 10 }, { wch: 35 }, { wch: 40 }, { wch: 12 }
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Observações");
  XLSX.writeFile(wb, `observacoes_seguranca_${new Date().toISOString().slice(0,10)}.xlsx`);
}

export default function App() {
  const [msgs, setMsgs] = useState([]);
  const [obs, setObs] = useState([]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [step, setStep] = useState("idle");
  const [draft, setDraft] = useState(null);
  const bottomRef = useRef(null);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [msgs, loading]);

  function addMsg(role, payload) {
    setMsgs(prev => [...prev, { id: Date.now() + Math.random(), role, payload }]);
  }

  function startNew() {
    setMsgs([]);
    setDraft(null);
    setStep("idle");
    setTimeout(() => addMsg("ai", { type: "text", text: "Olá! Descreva a situação que você observou no campo." }), 50);
  }

  async function send(value) {
    const text = (value !== undefined ? value : input).trim();
    if (!text || loading) return;
    setInput("");
    addMsg("user", { type: "text", text });

    if (step === "area") {
      const updated = { ...draft, area: text };
      setDraft(updated);
      setStep("status");
      setTimeout(() => addMsg("ai", { type: "status_q" }), 300);
      return;
    }

    if (step === "status") {
      const lower = text.toLowerCase();
      const corrigido = lower.includes("corrigi") || lower.includes("sim") || lower.includes("já") || lower.includes("resolvid");
      const final = {
        ...draft,
        corrigido,
        id: Date.now(),
        hora: new Date().toLocaleString("pt-BR")
      };
      setDraft(null);
      setStep("idle");
      setObs(prev => [...prev, final]);
      setTimeout(() => addMsg("ai", { type: "final", obs: final }), 300);
      return;
    }

    setLoading(true);
    try {
      const apiKey = process.env.REACT_APP_ANTHROPIC_KEY || "";
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-api-key": apiKey, "anthropic-version": "2023-06-01", "anthropic-dangerous-direct-browser-access": "true" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 800,
          system: `Você é especialista em segurança do trabalho. Analise a observação e retorne APENAS JSON válido sem markdown.
Formato: {"tipo":"Comportamento Inseguro ou Condição Insegura","area":"local ou Não identificado","descricao":"descrição em 1-2 frases","risco":"Alto ou Médio ou Baixo","risco_descricao":"explicação breve","recomendacao":"ação corretiva"}`,
          messages: [{ role: "user", content: text }]
        })
      });
      const data = await res.json();
      const raw = (data.content?.[0]?.text || "{}").replace(/```json|```/g, "").trim();
      const analysis = JSON.parse(raw);
      setLoading(false);
      setDraft(analysis);
      addMsg("ai", { type: "analysis", analysis });
      const noArea = !analysis.area || analysis.area.toLowerCase().includes("não identificado");
      setTimeout(() => {
        if (noArea) { setStep("area"); addMsg("ai", { type: "area_q" }); }
        else { setStep("status"); addMsg("ai", { type: "status_q" }); }
      }, 400);
    } catch (e) {
      setLoading(false);
      addMsg("ai", { type: "text", text: "Erro ao processar. Tente novamente." });
    }
  }

  function Row({ label, value, color }) {
    return (
      <div style={{ display: "flex", gap: 10, marginBottom: 8, fontSize: 12 }}>
        <span style={{ color: muted, minWidth: 95, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.04em", paddingTop: 2, flexShrink: 0 }}>{label}</span>
        <span style={{ color: color || txt, flex: 1, lineHeight: 1.5 }}>{value || "—"}</span>
      </div>
    );
  }

  function renderPayload(p, role) {
    if (p.type === "text") {
      return (
        <div style={{ background: role === "user" ? "#1f3a5f" : surface2, border: role === "user" ? "none" : `1px solid ${bdr}`, borderRadius: 12, padding: "10px 14px", fontSize: 13, lineHeight: 1.6, maxWidth: 520, color: txt }}>
          {p.text}
        </div>
      );
    }

    if (p.type === "analysis") {
      const a = p.analysis;
      const isComp = (a.tipo || "").toLowerCase().includes("comportamento");
      const rk = (a.risco || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
      const rc = { alto: { bg: "#3a0d0d", color: "#ff7b72" }, medio: { bg: "#2a2007", color: "#d29922" }, baixo: { bg: "#0d2a14", color: "#3fb950" } }[rk] || { bg: "#2a2007", color: "#d29922" };
      return (
        <div style={{ border: `1px solid ${bdr}`, borderRadius: 12, overflow: "hidden", maxWidth: 520, background: surface }}>
          <div style={{ padding: "10px 14px", background: isComp ? "#0d2137" : "#2a0d0d", color: isComp ? "#58a6ff" : "#ff7b72", fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.06em" }}>
            {isComp ? "🧍 Comportamento Inseguro" : "🏗️ Condição Insegura"}
          </div>
          <div style={{ padding: "12px 14px" }}>
            <Row label="Área" value={a.area} />
            <Row label="Situação" value={a.descricao} />
            <Row label="Recomendação" value={a.recomendacao} color="#58a6ff" />
            <div style={{ display: "flex", gap: 10, fontSize: 12 }}>
              <span style={{ color: muted, minWidth: 95, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.04em", paddingTop: 2, flexShrink: 0 }}>Risco</span>
              <span>
                <span style={{ background: rc.bg, color: rc.color, padding: "3px 10px", borderRadius: 20, fontSize: 11, fontWeight: 700 }}>{a.risco}</span>
                <span style={{ color: muted, fontSize: 11, marginLeft: 8 }}>{a.risco_descricao}</span>
              </span>
            </div>
          </div>
        </div>
      );
    }

    if (p.type === "area_q") {
      return (
        <div style={{ background: surface2, border: `1px solid ${bdr}`, borderRadius: 10, padding: "12px 14px", maxWidth: 520, fontSize: 13, color: txt }}>
          <div style={{ color: accent, fontSize: 11, fontWeight: 700, marginBottom: 6 }}>🏭 LOCALIZAÇÃO NÃO IDENTIFICADA</div>
          Em qual <strong>área ou local</strong> foi observada essa situação?
          <div style={{ color: muted, fontSize: 11, marginTop: 4 }}>Ex: Almoxarifado, Linha de Produção, Refeitório, Pátio...</div>
        </div>
      );
    }

    if (p.type === "status_q") {
      return (
        <div style={{ background: surface2, border: `1px solid ${bdr}`, borderRadius: 10, padding: "12px 14px", maxWidth: 520, fontSize: 13, color: txt }}>
          <div style={{ color: accent, fontSize: 11, fontWeight: 700, marginBottom: 6 }}>🔧 STATUS DA OCORRÊNCIA</div>
          Esse item já foi <strong>corrigido</strong> ou ainda está <strong>pendente</strong>?
          <div style={{ display: "flex", gap: 8, marginTop: 10 }}>
            {["✅ Já foi corrigido", "⏳ Ainda está pendente"].map(opt => (
              <button key={opt} onClick={() => send(opt)} style={{ background: surface, border: `1px solid ${bdr}`, borderRadius: 20, padding: "6px 12px", fontSize: 12, color: txt, cursor: "pointer" }}>
                {opt}
              </button>
            ))}
          </div>
        </div>
      );
    }

    if (p.type === "final") {
      const o = p.obs;
      return (
        <div style={{ maxWidth: 520 }}>
          <div style={{ color: "#3fb950", fontSize: 13, marginBottom: 8 }}>✅ Observação registrada com sucesso!</div>
          <div style={{ border: `1px solid ${bdr}`, borderRadius: 12, overflow: "hidden", background: surface }}>
            <div style={{ padding: "10px 14px", background: "#0d2a14", color: "#3fb950", fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.06em" }}>📋 Registro Finalizado</div>
            <div style={{ padding: "12px 14px" }}>
              <Row label="Tipo" value={o.tipo} />
              <Row label="Área" value={o.area} />
              <Row label="Risco" value={o.risco} />
              <Row label="Status" value={o.corrigido ? "✅ Corrigido" : "⏳ Pendente"} />
            </div>
          </div>
          <button onClick={startNew} style={{ marginTop: 10, background: surface2, border: `1px solid ${bdr}`, borderRadius: 20, padding: "7px 14px", fontSize: 12, color: txt, cursor: "pointer" }}>
            ➕ Nova observação
          </button>
        </div>
      );
    }

    return null;
  }

  const hints = [
    "Operador usando esmerilhadeira sem óculos de proteção",
    "Piso molhado sem sinalização na entrada do refeitório",
    "Extintores com validade vencida no almoxarifado"
  ];

  const riskCount = (level) => obs.filter(o => (o.risco || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "") === level).length;

  return (
    <div style={{ fontFamily: "system-ui, sans-serif", background: bg, color: txt, height: "100vh", display: "flex", flexDirection: "column" }}>
      <style>{`@keyframes pulse{0%,100%{opacity:.3;transform:scale(.8)}50%{opacity:1;transform:scale(1.1)}} ::-webkit-scrollbar{width:4px} ::-webkit-scrollbar-thumb{background:${bdr};border-radius:2px} button:active{opacity:.7}`}</style>

      {/* Header */}
      <div style={{ background: surface, borderBottom: `1px solid ${bdr}`, padding: "11px 18px", display: "flex", alignItems: "center", gap: 10, flexShrink: 0 }}>
        <div style={{ width: 34, height: 34, background: "linear-gradient(135deg,#f0a500,#e05c2a)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 17 }}>⚠️</div>
        <div style={{ flex: 1 }}>
          <div style={{ fontWeight: 700, fontSize: 14 }}>Book de Observações de Segurança</div>
          <div style={{ fontSize: 11, color: muted }}>Análise comportamental via IA</div>
        </div>
        {/* Export button */}
        <button
          onClick={() => exportToExcel(obs)}
          disabled={obs.length === 0}
          title="Exportar para Excel"
          style={{
            display: "flex", alignItems: "center", gap: 6,
            background: obs.length === 0 ? surface2 : "#1a3a1a",
            border: `1px solid ${obs.length === 0 ? bdr : "#238636"}`,
            color: obs.length === 0 ? muted : "#3fb950",
            borderRadius: 8, padding: "7px 12px", fontSize: 12, fontWeight: 600,
            cursor: obs.length === 0 ? "default" : "pointer"
          }}
        >
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>
            <line x1="12" y1="18" x2="12" y2="12"/><polyline points="9 15 12 18 15 15"/>
          </svg>
          Exportar Excel {obs.length > 0 && `(${obs.length})`}
        </button>
      </div>

      <div style={{ display: "flex", flex: 1, overflow: "hidden" }}>
        {/* Sidebar */}
        <div style={{ width: 250, background: surface, borderRight: `1px solid ${bdr}`, display: "flex", flexDirection: "column", flexShrink: 0 }}>
          <div style={{ padding: "10px 12px 8px", borderBottom: `1px solid ${bdr}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.08em", color: muted }}>Registros</span>
            <span style={{ background: accent, color: "#000", fontSize: 10, fontWeight: 700, padding: "2px 6px", borderRadius: 10 }}>{obs.length}</span>
          </div>

          {/* Mini stats */}
          {obs.length > 0 && (
            <div style={{ padding: "8px 10px", borderBottom: `1px solid ${bdr}`, display: "flex", gap: 6 }}>
              {[["Alto", "#da3633", "#3a0d0d"], ["Médio", "#d29922", "#2a2007"], ["Baixo", "#3fb950", "#0d2a14"]].map(([label, color, bg2]) => (
                <div key={label} style={{ flex: 1, background: bg2, borderRadius: 6, padding: "5px 6px", textAlign: "center" }}>
                  <div style={{ color, fontSize: 14, fontWeight: 700 }}>{riskCount(label.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, ""))}</div>
                  <div style={{ color, fontSize: 9, opacity: 0.8 }}>{label}</div>
                </div>
              ))}
            </div>
          )}

          <div style={{ flex: 1, overflowY: "auto", padding: 8 }}>
            {obs.length === 0 ? (
              <div style={{ textAlign: "center", padding: "22px 10px", color: muted, fontSize: 11 }}>
                <div style={{ fontSize: 22, marginBottom: 6 }}>📋</div>
                Nenhuma observação ainda
              </div>
            ) : obs.slice().reverse().map(o => {
              const isC = (o.tipo || "").toLowerCase().includes("comportamento");
              const rk = (o.risco || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
              const dot = { alto: "#da3633", medio: "#d29922", baixo: "#238636" }[rk] || "#d29922";
              return (
                <div key={o.id} style={{ background: surface2, border: `1px solid ${bdr}`, borderRadius: 8, padding: 9, marginBottom: 6 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
                    <span style={{ fontSize: 9, fontWeight: 700, textTransform: "uppercase", padding: "2px 5px", borderRadius: 4, background: isC ? "#1a3a5c" : "#3a1a1a", color: isC ? "#58a6ff" : "#ff7b72" }}>
                      {isC ? "Comportamento" : "Condição"}
                    </span>
                    <span style={{ width: 7, height: 7, borderRadius: "50%", background: dot, display: "inline-block", boxShadow: `0 0 5px ${dot}` }} />
                  </div>
                  <div style={{ fontSize: 11, lineHeight: 1.4, marginBottom: 4, overflow: "hidden", display: "-webkit-box", WebkitLineClamp: 2, WebkitBoxOrient: "vertical" }}>
                    {o.descricao || "—"}
                  </div>
                  <div style={{ fontSize: 10, color: muted }}>📍 {o.area}  {o.corrigido ? "✅" : "⏳"}</div>
                </div>
              );
            })}
          </div>

          <div style={{ padding: "8px", borderTop: `1px solid ${bdr}`, display: "flex", flexDirection: "column", gap: 6 }}>
            <button onClick={startNew} style={{ padding: 9, background: "linear-gradient(135deg,#f0a500,#e05c2a)", color: "#000", border: "none", borderRadius: 8, fontSize: 11, fontWeight: 700, cursor: "pointer", textTransform: "uppercase", letterSpacing: "0.05em" }}>
              + Nova Observação
            </button>
            <button
              onClick={() => exportToExcel(obs)}
              disabled={obs.length === 0}
              style={{ padding: "8px", background: obs.length === 0 ? surface2 : "#1a3a1a", border: `1px solid ${obs.length === 0 ? bdr : "#238636"}`, color: obs.length === 0 ? muted : "#3fb950", borderRadius: 8, fontSize: 11, fontWeight: 600, cursor: obs.length === 0 ? "default" : "pointer" }}
            >
              📥 Baixar Planilha Excel
            </button>
          </div>
        </div>

        {/* Chat */}
        <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden" }}>
          <div style={{ flex: 1, overflowY: "auto", padding: "18px 20px", display: "flex", flexDirection: "column", gap: 12 }}>
            {msgs.length === 0 ? (
              <div style={{ textAlign: "center", margin: "auto", maxWidth: 400, padding: "40px 16px" }}>
                <div style={{ fontSize: 38, marginBottom: 10 }}>🦺</div>
                <div style={{ fontWeight: 700, fontSize: 17, marginBottom: 8 }}>Análise de Segurança com IA</div>
                <div style={{ color: muted, fontSize: 13, lineHeight: 1.7, marginBottom: 16 }}>
                  Descreva uma situação observada. A IA classifica, identifica riscos e registra no book. Exporte tudo para Excel quando quiser.
                </div>
                {hints.map(h => (
                  <div key={h} onClick={() => setInput(h)} style={{ background: surface, border: `1px solid ${bdr}`, borderRadius: 8, padding: "9px 12px", fontSize: 12, color: muted, textAlign: "left", cursor: "pointer", marginBottom: 6, lineHeight: 1.5 }}>
                    💬 "{h}"
                  </div>
                ))}
              </div>
            ) : msgs.map(m => (
              <div key={m.id} style={{ display: "flex", gap: 8, flexDirection: m.role === "user" ? "row-reverse" : "row", alignSelf: m.role === "user" ? "flex-end" : "flex-start", maxWidth: "90%" }}>
                <div style={{ width: 28, height: 28, borderRadius: 7, background: m.role === "user" ? "#1f3a5f" : "linear-gradient(135deg,#f0a500,#e05c2a)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, flexShrink: 0, marginTop: 2 }}>
                  {m.role === "user" ? "👤" : "🤖"}
                </div>
                <div style={{ flex: 1 }}>{renderPayload(m.payload, m.role)}</div>
              </div>
            ))}
            {loading && (
              <div style={{ display: "flex", gap: 8, alignSelf: "flex-start" }}>
                <div style={{ width: 28, height: 28, borderRadius: 7, background: "linear-gradient(135deg,#f0a500,#e05c2a)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13 }}>🤖</div>
                <div style={{ display: "flex", gap: 5, alignItems: "center", background: surface2, border: `1px solid ${bdr}`, borderRadius: 10, padding: "10px 13px" }}>
                  {[0, 150, 300].map((d, i) => (
                    <span key={i} style={{ width: 6, height: 6, background: muted, borderRadius: "50%", display: "inline-block", animation: `pulse 1s ${d}ms infinite` }} />
                  ))}
                </div>
              </div>
            )}
            <div ref={bottomRef} />
          </div>

          {/* Input */}
          <div style={{ padding: "12px 18px", borderTop: `1px solid ${bdr}`, background: surface, display: "flex", gap: 8, alignItems: "flex-end", flexShrink: 0 }}>
            <div style={{ flex: 1, background: surface2, border: `1px solid ${bdr}`, borderRadius: 10, padding: "9px 12px", display: "flex" }}>
              <textarea
                value={input}
                onChange={e => setInput(e.target.value)}
                onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); send(); } }}
                placeholder="Descreva a situação observada..."
                rows={1}
                style={{ flex: 1, background: "transparent", border: "none", outline: "none", color: txt, fontSize: 13, resize: "none", lineHeight: 1.5, fontFamily: "inherit" }}
                onInput={e => { e.target.style.height = "auto"; e.target.style.height = Math.min(e.target.scrollHeight, 100) + "px"; }}
              />
            </div>
            <button
              onClick={() => send()}
              disabled={loading || !input.trim()}
              style={{ width: 38, height: 38, background: loading || !input.trim() ? "#333" : "linear-gradient(135deg,#f0a500,#e05c2a)", border: "none", borderRadius: 8, cursor: loading || !input.trim() ? "default" : "pointer", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}
            >
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke={loading || !input.trim() ? muted : "#000"} strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
                <line x1="22" y1="2" x2="11" y2="13" />
                <polygon points="22 2 15 22 11 13 2 9 22 2" />
              </svg>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
