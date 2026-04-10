import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

const BATCH_SIZE = 25;
const MAX_RETRIES = 3;
const DELAY_MS = 1000;

const SYSTEM_PROMPT = `You are an Arabic linguistics expert. Given a list of Arabic words (lemmas), return a JSON array where each element has:
- "lemma": the original word exactly as given
- "tashkeel": the word with full tashkeel/diacritics
- "pos": one of "noun", "verb", "adj", "particle"
- "meaning": English meaning(s)

For nouns, also include:
- "gender": "Masculine" or "Feminine"
- "plural": the broken or sound plural form(s)

For adjectives, also include:
- "forms": feminine, plural, and comparative forms (e.g. "كَبِيرَة (f.) · كِبَار (pl.) · أَكْبَر (comp.)")

For verbs, also include:
- "past": past tense form with tashkeel
- "present": present tense form with tashkeel
- "masdar": verbal noun(s) in Arabic
- "masdarEn": English meaning of the masdar
- "prep": required preposition if any (e.g. "بِـ (in)"), or empty string

Respond with ONLY valid JSON — no markdown, no backticks, no explanation. Just the raw JSON array.`;

function buildBackHtml(info) {
  if (!info) return "<i>(no data)</i>";
  if (info.pos === "noun") {
    return `<b>Noun</b> · ${info.gender || "?"}<br><b>Meaning:</b> ${info.meaning}<br><b>Plural:</b> ${info.plural || "\u2014"}`;
  }
  if (info.pos === "adj") {
    return `<b>Adjective</b><br><b>Meaning:</b> ${info.meaning}<br><b>Forms:</b> ${info.forms || "\u2014"}`;
  }
  if (info.pos === "verb") {
    let s = `<b>Verb</b><br><b>Meaning:</b> ${info.meaning}<br><b>Past:</b> ${info.past || "?"} \u00B7 <b>Present:</b> ${info.present || "?"}`;
    if (info.masdar) s += `<br><b>Masdar:</b> ${info.masdar}`;
    if (info.masdarEn) s += ` <i>(${info.masdarEn})</i>`;
    if (info.prep) s += `<br><b>Prep:</b> ${info.prep}`;
    return s;
  }
  if (info.pos === "particle") {
    return `<b>Particle</b><br><b>Meaning:</b> ${info.meaning}`;
  }
  return `<b>Meaning:</b> ${info.meaning || "?"}`;
}

function buildBackText(info) {
  if (!info) return "(no data)";
  if (info.pos === "noun") {
    return `[Noun] Gender: ${info.gender || "?"}\nMeaning: ${info.meaning}\nPlural: ${info.plural || "\u2014"}`;
  }
  if (info.pos === "adj") {
    return `[Adjective] Meaning: ${info.meaning}\nForms: ${info.forms || "\u2014"}`;
  }
  if (info.pos === "verb") {
    let s = `[Verb] Meaning: ${info.meaning}\nPast: ${info.past || "?"}  |  Present: ${info.present || "?"}`;
    if (info.masdar) s += `\nMasdar: ${info.masdar}`;
    if (info.masdarEn) s += ` (${info.masdarEn})`;
    if (info.prep) s += `\nPreposition: ${info.prep}`;
    return s;
  }
  if (info.pos === "particle") {
    return `[Particle] Meaning: ${info.meaning}`;
  }
  return info.meaning || "";
}

async function sleep(ms) {
  return new Promise(r => setTimeout(r, ms));
}

// headers: {
//   "Content-Type": "application/json",
//   "x-api-key": "your-api-key-here",
//   "anthropic-version": "2023-06-01"
// }
async function enrichBatch(batch, retries) {
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      const resp = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 4000,
          system: SYSTEM_PROMPT,
          messages: [{ role: "user", content: "Enrich these Arabic lemmas:\n" + batch.join(", ") }]
        })
      });
      if (!resp.ok) {
        const errText = await resp.text();
        if (resp.status === 429 && attempt < retries) {
          await sleep(3000 * (attempt + 1));
          continue;
        }
        throw new Error("API " + resp.status + ": " + errText.substring(0, 200));
      }
      const data = await resp.json();
      const text = (data.content || []).map(b => b.text || "").join("");
      const clean = text.replace(/```json|```/g, "").trim();
      return JSON.parse(clean);
    } catch (err) {
      if (attempt < retries) {
        await sleep(2000 * (attempt + 1));
        continue;
      }
      throw err;
    }
  }
}

export default function App() {
  const [lemmas, setLemmas] = useState(null);
  const [enriched, setEnriched] = useState({});
  const [progress, setProgress] = useState({ done: 0, total: 0, running: false, log: [] });
  const [tab, setTab] = useState("preview");
  const [error, setError] = useState(null);
  const abortRef = useRef(false);
  const enrichedRef = useRef({});

  const handleFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const raw = new Uint8Array(evt.target.result);
        const wb = XLSX.read(raw, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const hdrs = Object.keys(json[0] || {});
        const col = hdrs.length > 1 ? hdrs[1] : null;
        if (!col) { setError("No second column found"); return; }
        const unique = [...new Set(json.map(r => String(r[col]).trim()).filter(Boolean))];
        setLemmas(unique);
        setEnriched({});
        enrichedRef.current = {};
        setError(null);
        setProgress({ done: 0, total: 0, running: false, log: [] });
      } catch (err) {
        setError(err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const startEnrichment = async () => {
    if (!lemmas) return;
    abortRef.current = false;
    const current = enrichedRef.current;
    const unenriched = lemmas.filter(l => !current[l]);
    if (unenriched.length === 0) return;

    const batches = [];
    for (let i = 0; i < unenriched.length; i += BATCH_SIZE) {
      batches.push(unenriched.slice(i, i + BATCH_SIZE));
    }

    setProgress({ done: 0, total: unenriched.length, running: true, log: [] });
    const logs = [];

    for (let i = 0; i < batches.length; i++) {
      if (abortRef.current) {
        logs.push("Stopped by user at batch " + (i + 1));
        break;
      }
      try {
        const results = await enrichBatch(batches[i], MAX_RETRIES);
        let matchCount = 0;
        for (const item of results) {
          if (item && item.lemma) {
            enrichedRef.current[item.lemma] = item;
            matchCount++;
          }
        }
        // Match back any originals that didn't get a direct hit
        for (const orig of batches[i]) {
          if (!enrichedRef.current[orig]) {
            const match = results.find(r => r && (r.tashkeel === orig || r.lemma === orig));
            if (match) {
              enrichedRef.current[orig] = match;
              matchCount++;
            }
          }
        }
        setEnriched({ ...enrichedRef.current });
        logs.push("Batch " + (i + 1) + "/" + batches.length + ": " + matchCount + " enriched");
      } catch (err) {
        logs.push("Batch " + (i + 1) + " FAILED: " + err.message);
      }
      setProgress(p => ({
        ...p,
        done: Math.min((i + 1) * BATCH_SIZE, unenriched.length),
        log: [...logs]
      }));

      if (i < batches.length - 1 && !abortRef.current) {
        await sleep(DELAY_MS);
      }
    }
    setProgress(p => ({ ...p, running: false, log: [...logs, "Done."] }));
  };

  const stopEnrichment = () => { abortRef.current = true; };

  const doDownload = useCallback((content, filename, mimeType) => {
    try {
      const bom = "\uFEFF";
      const blob = new Blob([bom + content], { type: mimeType });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (e) {
      console.error("Download error:", e);
    }
  }, []);

  const cards = (lemmas || []).map(l => {
    const info = enriched[l] || null;
    return { lemma: l, front: info ? (info.tashkeel || l) : l, backHtml: buildBackHtml(info), backText: buildBackText(info), info, matched: !!info };
  });

  const matchedCards = cards.filter(c => c.matched);
  const unmatchedCards = cards.filter(c => !c.matched);
  const ankiTsv = matchedCards.map(c => c.front + "\t" + c.backText.replace(/\n/g, "<br>")).join("\n");
  const quizletTsv = matchedCards.map(c => c.front + "\t" + c.backText.replace(/\n/g, " | ")).join("\n");
  const pct = progress.total > 0 ? Math.round((progress.done / progress.total) * 100) : 0;

  const tabStyle = (t) => ({
    padding: "10px 20px", border: "none", cursor: "pointer", fontWeight: 600, fontSize: 14,
    borderBottom: tab === t ? "3px solid #6366f1" : "3px solid transparent",
    background: "transparent", color: tab === t ? "#6366f1" : "#64748b",
  });

  return (
    <div style={{ fontFamily: "system-ui, sans-serif", minHeight: "100vh", background: "#f8fafc" }}>
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Amiri&display=swap');`}</style>

      <div style={{ background: "#fff", borderBottom: "1px solid #e2e8f0", padding: "20px 20px 0" }}>
        <h1 style={{ fontSize: 22, margin: "0 0 4px", color: "#1e293b" }}>Arabic Flashcard Generator</h1>
        <p style={{ color: "#94a3b8", fontSize: 13, margin: "0 0 12px" }}>Powered by Claude API</p>

        {!lemmas && (
          <div style={{ padding: "16px 0 20px" }}>
            <label style={{ display: "inline-block", padding: "12px 28px", borderRadius: 10, cursor: "pointer", background: "#6366f1", color: "#fff", fontSize: 15, fontWeight: 600 }}>
              Upload Excel File
              <input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
            </label>
          </div>
        )}

        {error && <p style={{ color: "#dc2626", fontSize: 14 }}>Error: {error}</p>}

        {lemmas && (
          <>
            <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", marginBottom: 12 }}>
              <span style={{ color: "#64748b", fontSize: 14 }}>
                {lemmas.length} lemmas \u00B7 {matchedCards.length} enriched \u00B7 {unmatchedCards.length} remaining
              </span>
              {!progress.running && unmatchedCards.length > 0 && (
                <button onClick={startEnrichment} style={{ padding: "8px 20px", borderRadius: 8, border: "none", cursor: "pointer", background: "#10b981", color: "#fff", fontSize: 14, fontWeight: 600 }}>
                  {matchedCards.length > 0 ? "Continue Enriching" : "Start Enriching"}
                </button>
              )}
              {progress.running && (
                <button onClick={stopEnrichment} style={{ padding: "8px 20px", borderRadius: 8, border: "none", cursor: "pointer", background: "#ef4444", color: "#fff", fontSize: 14, fontWeight: 600 }}>
                  Stop
                </button>
              )}
              <label style={{ fontSize: 12, color: "#94a3b8", cursor: "pointer", textDecoration: "underline" }}>
                Different file <input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
              </label>
            </div>

            {(progress.running || progress.done > 0) && (
              <div style={{ marginBottom: 12 }}>
                <div style={{ background: "#e2e8f0", borderRadius: 8, height: 8, overflow: "hidden" }}>
                  <div style={{ background: "#6366f1", height: "100%", width: pct + "%", transition: "width 0.3s", borderRadius: 8 }} />
                </div>
                <p style={{ fontSize: 12, color: "#64748b", marginTop: 4 }}>
                  {progress.running ? "Processing..." : "Complete."} {progress.done}/{progress.total} ({pct}%)
                </p>
              </div>
            )}

            <div style={{ display: "flex", gap: 0, flexWrap: "wrap" }}>
              <button style={tabStyle("preview")} onClick={() => setTab("preview")}>Preview ({matchedCards.length})</button>
              <button style={tabStyle("anki")} onClick={() => setTab("anki")}>Anki</button>
              <button style={tabStyle("quizlet")} onClick={() => setTab("quizlet")}>Quizlet</button>
              <button style={tabStyle("json")} onClick={() => setTab("json")}>JSON</button>
              <button style={tabStyle("log")} onClick={() => setTab("log")}>Log</button>
              <button style={tabStyle("remaining")} onClick={() => setTab("remaining")}>Remaining ({unmatchedCards.length})</button>
            </div>
          </>
        )}
      </div>

      {lemmas && (
        <div style={{ padding: 20, maxWidth: 960, margin: "0 auto" }}>

          {tab === "preview" && (
            matchedCards.length > 0 ? (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: 16 }}>
                {matchedCards.slice(0, 200).map((c, i) => {
                  const clr = c.info?.pos === "verb" ? "#34d399" : c.info?.pos === "noun" ? "#60a5fa" : c.info?.pos === "adj" ? "#a78bfa" : "#94a3b8";
                  return (
                    <div key={i} style={{ background: "#fff", borderRadius: 14, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", borderLeft: "4px solid " + clr }}>
                      <div style={{ fontSize: 32, fontFamily: "'Amiri', serif", textAlign: "center", marginBottom: 8, color: "#1e293b", lineHeight: 1.5 }}>{c.front}</div>
                      <div style={{ fontSize: 13, color: "#475569", lineHeight: 1.7 }} dangerouslySetInnerHTML={{ __html: c.backHtml }} />
                    </div>
                  );
                })}
                {matchedCards.length > 200 && (
                  <div style={{ gridColumn: "1/-1", textAlign: "center", padding: 20, color: "#94a3b8", fontSize: 14 }}>
                    Showing first 200 of {matchedCards.length} cards. Download Anki/Quizlet/JSON for the full set.
                  </div>
                )}
              </div>
            ) : (
              <div style={{ textAlign: "center", padding: 60, color: "#94a3b8" }}>
                Click "Start Enriching" to process your lemmas.
              </div>
            )
          )}

          {tab === "remaining" && (
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, direction: "rtl" }}>
              {unmatchedCards.slice(0, 500).map((c, i) => (
                <span key={i} style={{ background: "#fff", padding: "4px 12px", borderRadius: 8, fontSize: 16, fontFamily: "'Amiri', serif", border: "1px solid #e2e8f0" }}>{c.lemma}</span>
              ))}
              {unmatchedCards.length === 0 && (
                <div style={{ width: "100%", textAlign: "center", padding: 40, color: "#10b981", fontWeight: 600, direction: "ltr" }}>All lemmas enriched!</div>
              )}
              {unmatchedCards.length > 500 && (
                <div style={{ width: "100%", textAlign: "center", padding: 12, color: "#94a3b8", fontSize: 13, direction: "ltr" }}>Showing 500 of {unmatchedCards.length}</div>
              )}
            </div>
          )}

          {tab === "anki" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>{matchedCards.length} cards ready.</p>
              <button onClick={() => doDownload(ankiTsv, "arabic_anki_cards.txt", "text/plain;charset=utf-8")} style={{
                padding: "12px 28px", borderRadius: 10, border: "none", cursor: "pointer",
                background: "#6366f1", color: "#fff", fontSize: 15, fontWeight: 600, marginBottom: 20
              }}>Download Anki (.txt)</button>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 500, overflow: "auto" }}>
                <pre style={{ color: "#e2e8f0", fontSize: 12, whiteSpace: "pre-wrap", margin: 0 }}>{ankiTsv.substring(0, 5000) || "(enrich first)"}{ankiTsv.length > 5000 ? "\n\n... (truncated preview)" : ""}</pre>
              </div>
              <p style={{ color: "#94a3b8", fontSize: 12, marginTop: 12 }}>Import: File \u2192 Import \u2192 Tab separator \u2192 "Allow HTML in fields"</p>
            </div>
          )}

          {tab === "quizlet" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>{matchedCards.length} cards ready.</p>
              <button onClick={() => doDownload(quizletTsv, "arabic_quizlet_cards.txt", "text/plain;charset=utf-8")} style={{
                padding: "12px 28px", borderRadius: 10, border: "none", cursor: "pointer",
                background: "#8b5cf6", color: "#fff", fontSize: 15, fontWeight: 600, marginBottom: 20
              }}>Download Quizlet (.txt)</button>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 500, overflow: "auto" }}>
                <pre style={{ color: "#e2e8f0", fontSize: 12, whiteSpace: "pre-wrap", margin: 0 }}>{quizletTsv.substring(0, 5000) || "(enrich first)"}{quizletTsv.length > 5000 ? "\n\n... (truncated preview)" : ""}</pre>
              </div>
              <p style={{ color: "#94a3b8", fontSize: 12, marginTop: 12 }}>Import: Create set \u2192 Import \u2192 Tab / New line</p>
            </div>
          )}

          {tab === "json" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>{matchedCards.length} enriched entries.</p>
              <button onClick={() => {
                try {
                  const j = JSON.stringify(enriched, null, 2);
                  doDownload(j, "arabic_enrichment.json", "application/json;charset=utf-8");
                } catch(e) { console.error(e); }
              }} style={{
                padding: "12px 28px", borderRadius: 10, border: "none", cursor: "pointer",
                background: "#f59e0b", color: "#fff", fontSize: 15, fontWeight: 600, marginBottom: 20
              }}>Download JSON</button>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 500, overflow: "auto" }}>
                <pre style={{ color: "#e2e8f0", fontSize: 11, whiteSpace: "pre-wrap", margin: 0 }}>
                  {JSON.stringify(enriched, null, 2).substring(0, 5000)}{Object.keys(enriched).length > 20 ? "\n\n... (truncated preview)" : ""}
                </pre>
              </div>
            </div>
          )}

          {tab === "log" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>Processing log:</p>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 600, overflow: "auto" }}>
                {progress.log.length > 0 ? progress.log.map((line, i) => (
                  <div key={i} style={{ color: line.includes("FAILED") ? "#f87171" : "#e2e8f0", fontSize: 12, fontFamily: "monospace", marginBottom: 4 }}>{line}</div>
                )) : (
                  <div style={{ color: "#94a3b8", fontSize: 13 }}>No log entries yet.</div>
                )}
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
}