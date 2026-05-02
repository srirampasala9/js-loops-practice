import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

const SUPPORTED = {
  ".xlsx": "Excel",
  ".xls": "Excel",
  ".csv": "CSV (re-format)",
  ".tsv": "TSV",
  ".json": "JSON",
  ".xml": "XML",
  ".txt": "Plain Text",
};

function jsonToCSV(data) {
  if (!Array.isArray(data)) {
    if (typeof data === "object" && data !== null) {
      const key = Object.keys(data).find((k) => Array.isArray(data[k]));
      data = key ? data[key] : [data];
    } else {
      throw new Error("JSON must contain an array or object with an array property.");
    }
  }
  if (data.length === 0) return "";
  const flatObj = (obj, prefix = "") => {
    const rows = {};
    for (const [k, v] of Object.entries(obj)) {
      const key = prefix ? `${prefix}.${k}` : k;
      if (v !== null && typeof v === "object" && !Array.isArray(v)) {
        Object.assign(rows, flatObj(v, key));
      } else {
        rows[key] = Array.isArray(v) ? JSON.stringify(v) : v;
      }
    }
    return rows;
  };
  const flat = data.map((d) => (typeof d === "object" && d !== null ? flatObj(d) : { value: d }));
  const headers = [...new Set(flat.flatMap(Object.keys))];
  const escape = (v) => {
    if (v === null || v === undefined) return "";
    const s = String(v);
    return s.includes(",") || s.includes('"') || s.includes("\n")
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  };
  return [
    headers.map(escape).join(","),
    ...flat.map((row) => headers.map((h) => escape(row[h] ?? "")).join(",")),
  ].join("\n");
}

function xmlToCSV(xmlText) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, "text/xml");
  const root = doc.documentElement;
  const children = [...root.children];
  if (children.length === 0) throw new Error("No child elements found in XML root.");
  const records = children.map((el) => {
    const obj = {};
    [...el.children].forEach((child) => {
      obj[child.tagName] = child.textContent.trim();
    });
    [...el.attributes].forEach((attr) => {
      obj[`@${attr.name}`] = attr.value;
    });
    if ([...el.children].length === 0) obj[el.tagName] = el.textContent.trim();
    return obj;
  });
  return jsonToCSV(records);
}

function tsvToCSV(text) {
  return text
    .split("\n")
    .map((line) =>
      line
        .split("\t")
        .map((cell) => {
          const s = cell.trim();
          return s.includes(",") || s.includes('"') ? `"${s.replace(/"/g, '""')}"` : s;
        })
        .join(",")
    )
    .join("\n");
}

function txtToCSV(text) {
  const lines = text.split("\n").filter((l) => l.trim());
  const delimiters = ["|", ";", "\t", ","];
  let best = ",";
  let bestScore = 0;
  for (const d of delimiters) {
    const counts = lines.map((l) => l.split(d).length);
    const consistent = counts.every((c) => c === counts[0] && c > 1);
    if (consistent && counts[0] > bestScore) {
      bestScore = counts[0];
      best = d;
    }
  }
  if (best === ",") return text;
  return lines
    .map((line) =>
      line
        .split(best)
        .map((c) => {
          const s = c.trim();
          return s.includes(",") || s.includes('"') ? `"${s.replace(/"/g, '""')}"` : s;
        })
        .join(",")
    )
    .join("\n");
}

function excelToCSV(buffer) {
  const wb = XLSX.read(buffer, { type: "array" });
  const results = {};
  wb.SheetNames.forEach((name) => {
    results[name] = XLSX.utils.sheet_to_csv(wb.Sheets[name]);
  });
  return results;
}

export default function App() {
  const [file, setFile] = useState(null);
  const [status, setStatus] = useState("idle"); // idle | processing | done | error
  const [csvSheets, setCsvSheets] = useState({}); // { sheetName: csvString }
  const [activeSheet, setActiveSheet] = useState("");
  const [error, setError] = useState("");
  const [dragging, setDragging] = useState(false);
  const [rowCount, setRowCount] = useState(0);
  const inputRef = useRef();

  const processFile = useCallback((f) => {
    if (!f) return;
    setFile(f);
    setStatus("processing");
    setError("");
    setCsvSheets({});

    const ext = "." + f.name.split(".").pop().toLowerCase();
    const reader = new FileReader();

    reader.onerror = () => {
      setStatus("error");
      setError("Failed to read the file.");
    };

    reader.onload = (e) => {
      try {
        let sheets = {};

        if (ext === ".xlsx" || ext === ".xls") {
          const arr = new Uint8Array(e.target.result);
          sheets = excelToCSV(arr);
        } else if (ext === ".json") {
          const json = JSON.parse(e.target.result);
          sheets = { Sheet1: jsonToCSV(json) };
        } else if (ext === ".xml") {
          sheets = { Sheet1: xmlToCSV(e.target.result) };
        } else if (ext === ".tsv") {
          sheets = { Sheet1: tsvToCSV(e.target.result) };
        } else if (ext === ".txt") {
          sheets = { Sheet1: txtToCSV(e.target.result) };
        } else if (ext === ".csv") {
          sheets = { Sheet1: e.target.result };
        } else {
          throw new Error(`Unsupported file type: ${ext}`);
        }

        const firstSheet = Object.keys(sheets)[0];
        const lines = sheets[firstSheet].split("\n").filter(Boolean);
        setRowCount(lines.length - 1);
        setCsvSheets(sheets);
        setActiveSheet(firstSheet);
        setStatus("done");
      } catch (err) {
        setStatus("error");
        setError(err.message || "Conversion failed.");
      }
    };

    if (ext === ".xlsx" || ext === ".xls") {
      reader.readAsArrayBuffer(f);
    } else {
      reader.readAsText(f);
    }
  }, []);

  const handleDrop = (e) => {
    e.preventDefault();
    setDragging(false);
    const f = e.dataTransfer.files[0];
    if (f) processFile(f);
  };

  const downloadCSV = (name) => {
    const csv = csvSheets[name];
    const blob = new Blob([csv], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${file.name.replace(/\.[^.]+$/, "")}_${name}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const downloadAll = () => {
    Object.keys(csvSheets).forEach((name) => downloadCSV(name));
  };

  const reset = () => {
    setFile(null);
    setStatus("idle");
    setCsvSheets({});
    setActiveSheet("");
    setError("");
    setRowCount(0);
  };

  const preview = activeSheet && csvSheets[activeSheet]
    ? csvSheets[activeSheet].split("\n").slice(0, 6).map((r) => r.split(","))
    : [];

  return (
    <div style={{
      minHeight: "100vh",
      background: "#0a0a0f",
      fontFamily: "'Courier New', Courier, monospace",
      color: "#e0e0e0",
      display: "flex",
      flexDirection: "column",
      alignItems: "center",
      padding: "40px 20px",
    }}>
      {/* Header */}
      <div style={{ textAlign: "center", marginBottom: "40px" }}>
        <div style={{
          fontSize: "11px",
          letterSpacing: "6px",
          color: "#00ff88",
          textTransform: "uppercase",
          marginBottom: "10px",
          opacity: 0.8,
        }}>
          ◈ DATA UTILITY v1.0
        </div>
        <h1 style={{
          fontSize: "clamp(28px, 5vw, 48px)",
          fontWeight: "900",
          margin: 0,
          letterSpacing: "-2px",
          color: "#ffffff",
          textTransform: "uppercase",
        }}>
          FILE → CSV
        </h1>
        <p style={{ color: "#555", fontSize: "13px", marginTop: "8px", letterSpacing: "2px" }}>
          XLSX · XLS · JSON · XML · TSV · TXT
        </p>
      </div>

      {/* Drop Zone */}
      {status === "idle" && (
        <div
          onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={handleDrop}
          onClick={() => inputRef.current.click()}
          style={{
            width: "100%",
            maxWidth: "560px",
            border: `2px dashed ${dragging ? "#00ff88" : "#2a2a3a"}`,
            borderRadius: "4px",
            padding: "60px 40px",
            textAlign: "center",
            cursor: "pointer",
            background: dragging ? "rgba(0,255,136,0.03)" : "rgba(255,255,255,0.02)",
            transition: "all 0.2s ease",
            boxShadow: dragging ? "0 0 30px rgba(0,255,136,0.1)" : "none",
          }}
        >
          <div style={{ fontSize: "40px", marginBottom: "16px", opacity: 0.6 }}>⬆</div>
          <div style={{ fontSize: "16px", color: "#aaa", marginBottom: "8px" }}>
            Drop your file here
          </div>
          <div style={{ fontSize: "12px", color: "#444", letterSpacing: "1px" }}>
            OR CLICK TO BROWSE
          </div>
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xls,.csv,.tsv,.json,.xml,.txt"
            style={{ display: "none" }}
            onChange={(e) => processFile(e.target.files[0])}
          />
        </div>
      )}

      {/* Processing */}
      {status === "processing" && (
        <div style={{ textAlign: "center", padding: "60px" }}>
          <div style={{
            width: "40px", height: "40px",
            border: "3px solid #1a1a2a",
            borderTop: "3px solid #00ff88",
            borderRadius: "50%",
            animation: "spin 0.8s linear infinite",
            margin: "0 auto 20px",
          }} />
          <style>{`@keyframes spin { to { transform: rotate(360deg); } }`}</style>
          <div style={{ color: "#555", fontSize: "13px", letterSpacing: "3px" }}>
            CONVERTING...
          </div>
        </div>
      )}

      {/* Error */}
      {status === "error" && (
        <div style={{
          maxWidth: "560px", width: "100%",
          background: "rgba(255,50,50,0.05)",
          border: "1px solid rgba(255,50,50,0.3)",
          borderRadius: "4px", padding: "24px",
          textAlign: "center",
        }}>
          <div style={{ fontSize: "24px", marginBottom: "12px" }}>⚠</div>
          <div style={{ color: "#ff6060", fontSize: "14px", marginBottom: "20px" }}>{error}</div>
          <button onClick={reset} style={btnStyle("#ff6060")}>TRY AGAIN</button>
        </div>
      )}

      {/* Done */}
      {status === "done" && (
        <div style={{ width: "100%", maxWidth: "860px" }}>
          {/* File info bar */}
          <div style={{
            display: "flex", alignItems: "center", justifyContent: "space-between",
            background: "rgba(0,255,136,0.05)",
            border: "1px solid rgba(0,255,136,0.2)",
            borderRadius: "4px", padding: "14px 20px",
            marginBottom: "20px", flexWrap: "wrap", gap: "10px",
          }}>
            <div style={{ display: "flex", alignItems: "center", gap: "14px" }}>
              <span style={{ color: "#00ff88", fontSize: "18px" }}>✓</span>
              <div>
                <div style={{ fontSize: "13px", color: "#e0e0e0" }}>{file.name}</div>
                <div style={{ fontSize: "11px", color: "#555", letterSpacing: "1px" }}>
                  {rowCount.toLocaleString()} ROWS · {Object.keys(csvSheets).length} SHEET(S)
                </div>
              </div>
            </div>
            <div style={{ display: "flex", gap: "10px" }}>
              {Object.keys(csvSheets).length > 1 && (
                <button onClick={downloadAll} style={btnStyle("#00ff88")}>⬇ ALL SHEETS</button>
              )}
              <button onClick={() => downloadCSV(activeSheet)} style={btnStyle("#00ff88")}>
                ⬇ DOWNLOAD CSV
              </button>
              <button onClick={reset} style={btnStyle("#444", "#e0e0e0")}>RESET</button>
            </div>
          </div>

          {/* Sheet tabs */}
          {Object.keys(csvSheets).length > 1 && (
            <div style={{ display: "flex", gap: "6px", marginBottom: "16px", flexWrap: "wrap" }}>
              {Object.keys(csvSheets).map((name) => (
                <button
                  key={name}
                  onClick={() => {
                    setActiveSheet(name);
                    setRowCount(csvSheets[name].split("\n").filter(Boolean).length - 1);
                  }}
                  style={{
                    padding: "6px 14px", fontSize: "11px", letterSpacing: "1px",
                    background: activeSheet === name ? "#00ff88" : "transparent",
                    color: activeSheet === name ? "#000" : "#555",
                    border: `1px solid ${activeSheet === name ? "#00ff88" : "#2a2a3a"}`,
                    borderRadius: "3px", cursor: "pointer", fontFamily: "inherit",
                    transition: "all 0.15s",
                  }}
                >
                  {name}
                </button>
              ))}
            </div>
          )}

          {/* Preview table */}
          <div style={{
            border: "1px solid #1a1a2a",
            borderRadius: "4px", overflow: "hidden",
          }}>
            <div style={{
              background: "#0f0f18", padding: "10px 16px",
              borderBottom: "1px solid #1a1a2a",
              fontSize: "10px", color: "#444", letterSpacing: "3px",
            }}>
              PREVIEW — FIRST 5 ROWS
            </div>
            <div style={{ overflowX: "auto" }}>
              <table style={{
                width: "100%", borderCollapse: "collapse",
                fontSize: "12px", minWidth: "400px",
              }}>
                <thead>
                  {preview[0] && (
                    <tr>
                      {preview[0].map((h, i) => (
                        <th key={i} style={{
                          padding: "10px 14px", textAlign: "left",
                          background: "#111120",
                          color: "#00ff88", fontWeight: "700",
                          borderBottom: "1px solid #1a1a2a",
                          whiteSpace: "nowrap", fontSize: "11px",
                          letterSpacing: "0.5px",
                        }}>
                          {h.replace(/^"|"$/g, "") || `col_${i + 1}`}
                        </th>
                      ))}
                    </tr>
                  )}
                </thead>
                <tbody>
                  {preview.slice(1).map((row, ri) => (
                    <tr key={ri} style={{
                      background: ri % 2 === 0 ? "rgba(255,255,255,0.01)" : "transparent",
                    }}>
                      {row.map((cell, ci) => (
                        <td key={ci} style={{
                          padding: "9px 14px",
                          borderBottom: "1px solid #111120",
                          color: "#9090a0",
                          whiteSpace: "nowrap",
                          maxWidth: "220px",
                          overflow: "hidden",
                          textOverflow: "ellipsis",
                        }}>
                          {cell.replace(/^"|"$/g, "")}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Raw snippet */}
          <div style={{ marginTop: "16px" }}>
            <div style={{
              background: "#0a0a10", border: "1px solid #1a1a2a",
              borderRadius: "4px", padding: "16px",
              fontSize: "11px", color: "#3a6a4a", lineHeight: "1.7",
              maxHeight: "120px", overflowY: "auto",
              fontFamily: "monospace",
            }}>
              {csvSheets[activeSheet]?.split("\n").slice(0, 8).join("\n")}
            </div>
          </div>
        </div>
      )}

      {/* Footer */}
      <div style={{
        marginTop: "60px", fontSize: "11px",
        color: "#252535", letterSpacing: "2px", textAlign: "center",
      }}>
        ALL PROCESSING DONE LOCALLY · NO DATA UPLOADED
      </div>
    </div>
  );
}

function btnStyle(borderColor, textColor) {
  return {
    padding: "8px 16px",
    fontSize: "11px",
    letterSpacing: "1.5px",
    background: "transparent",
    color: textColor || borderColor,
    border: `1px solid ${borderColor}`,
    borderRadius: "3px",
    cursor: "pointer",
    fontFamily: "'Courier New', monospace",
    transition: "all 0.15s",
  };
}
