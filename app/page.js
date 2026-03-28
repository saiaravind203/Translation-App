"use client";
import React, { useState } from "react";
import * as XLSX from "xlsx";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { Download, Upload, FileJson, FileSpreadsheet, Copy, Check, Sparkles } from "lucide-react";

function FilePicker({ label, accept, onChange, fileName, icon: Icon }) {
  return (
    <div className="flex flex-col gap-2">
      <label className="font-semibold text-sm text-gray-700">{label}</label>
      <div className="flex items-center gap-3 border rounded-xl p-3 bg-white/80 backdrop-blur shadow-sm overflow-hidden">
        <div className="p-2 rounded-lg bg-indigo-50 text-indigo-600">
          <Icon size={18} />
        </div>
        <label className="cursor-pointer inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-indigo-600 text-white text-sm hover:bg-indigo-700 whitespace-nowrap flex-shrink-0">
          <Upload size={16} /> Choose file
          <input type="file" accept={accept} onChange={onChange} className="hidden" />
        </label>
        <div className="text-sm text-gray-600 truncate max-w-[120px] sm:max-w-[180px] md:max-w-[220px]">
          {fileName || "No file selected"}
        </div>
      </div>
    </div>
  );
}

function StickyFooter() {
  return (
    <footer
      style={{
        position: "fixed",
        bottom: 0,
        left: 0,
        right: 0,
        zIndex: 50,
        background:
          "linear-gradient(90deg, rgba(109,40,217,0.97) 0%, rgba(79,70,229,0.97) 50%, rgba(59,130,246,0.97) 100%)",
        backdropFilter: "blur(12px)",
        borderTop: "1px solid rgba(255,255,255,0.15)",
        boxShadow: "0 -4px 30px rgba(99,102,241,0.35)",
        padding: "10px 24px",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        gap: "10px",
      }}
    >
      <span
        style={{
          display: "block",
          height: "1px",
          width: "60px",
          background: "linear-gradient(90deg, transparent, rgba(255,255,255,0.5))",
          borderRadius: "999px",
        }}
      />
      <Sparkles size={14} style={{ color: "#c4b5fd", flexShrink: 0 }} />
      <p
        style={{
          margin: 0,
          fontSize: "13px",
          fontWeight: 500,
          letterSpacing: "0.04em",
          color: "rgba(255,255,255,0.75)",
          whiteSpace: "nowrap",
        }}
      >
        Developed by{" "}
        <span
          style={{
            fontWeight: 700,
            color: "#fff",
            letterSpacing: "0.06em",
            background: "linear-gradient(90deg, #e0c3fc, #8ec5fc)",
            WebkitBackgroundClip: "text",
            WebkitTextFillColor: "transparent",
          }}
        >
          SAI ARAVIND
        </span>
      </p>
      <Sparkles size={14} style={{ color: "#93c5fd", flexShrink: 0 }} />
      <span
        style={{
          display: "block",
          height: "1px",
          width: "60px",
          background: "linear-gradient(90deg, rgba(255,255,255,0.5), transparent)",
          borderRadius: "999px",
        }}
      />
    </footer>
  );
}

/**
 * Parse the Excel file and return:
 *  - englishToTranslation: Map<englishValue, translatedValue>
 *    built from the "English" column → chosen language column
 *  - availableLanguages: string[] — column headers that are candidate translation columns
 *
 * Excel structure observed:
 *   col0: (empty)
 *   col1: Heading   (section grouping, e.g. "nextBestActions")
 *   col2: Name      (leaf key, e.g. "title")
 *   col3: English   (English string value)
 *   col4: English wording to be adjusted  (optional notes)
 *   col5+: Translation language 1, Translation language 2, …
 */
function parseExcel(binaryData) {
  const workbook = XLSX.read(binaryData, { type: "binary" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  // sheet_to_json with header:1 gives us raw arrays (row 0 = header)
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });

  if (rows.length === 0) return { headers: [], translationColumns: [], rows: [] };

  const headerRow = rows[0];

  // Find the index of the "English" column
  const englishColIdx = headerRow.findIndex(
    (h) => h && String(h).trim().toLowerCase() === "english"
  );

  // Translation columns = all columns after "English" that have a non-empty header
  // EXCEPT "English wording to be adjusted" (we skip adjustment notes columns)
  const translationColumns = [];
  for (let i = englishColIdx + 1; i < headerRow.length; i++) {
    const h = headerRow[i];
    if (h && String(h).trim() && !String(h).toLowerCase().includes("wording")) {
      translationColumns.push({ label: String(h).trim(), index: i });
    }
  }

  return { englishColIdx, translationColumns, rows, headerRow };
}

/**
 * Build a Map<englishValue → translatedValue> for a given translation column index.
 * Rows where translation is null, empty, or exactly "oos" are skipped.
 */
function buildEnglishMap(rows, englishColIdx, translationColIdx) {
  const map = new Map();
  // skip header row (index 0)
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const eng = row[englishColIdx];
    const trans = row[translationColIdx];
    if (
      eng !== null &&
      eng !== undefined &&
      String(eng).trim() !== "" &&
      trans !== null &&
      trans !== undefined &&
      String(trans).trim() !== "" &&
      String(trans).trim().toLowerCase() !== "oos"
    ) {
      map.set(String(eng).trim(), String(trans).trim());
    }
  }
  return map;
}

/**
 * Recursively walk the JSON object.
 * For every string leaf, look up its value in englishMap.
 * Returns { translated: newObj, stats: { translated: number, unchanged: number } }
 */
function translateJson(obj, englishMap) {
  if (typeof obj === "string") {
    const trimmed = obj.trim();
    if (englishMap.has(trimmed)) {
      return { value: englishMap.get(trimmed), wasTranslated: true };
    }
    return { value: obj, wasTranslated: false };
  }
  if (Array.isArray(obj)) {
    const result = obj.map((item) => translateJson(item, englishMap));
    return { value: result.map((r) => r.value), wasTranslated: result.some((r) => r.wasTranslated) };
  }
  if (typeof obj === "object" && obj !== null) {
    const newObj = {};
    let anyTranslated = false;
    for (const key in obj) {
      const r = translateJson(obj[key], englishMap);
      newObj[key] = r.value;
      if (r.wasTranslated) anyTranslated = true;
    }
    return { value: newObj, wasTranslated: anyTranslated };
  }
  return { value: obj, wasTranslated: false };
}

/**
 * Build line-by-line diff tokens between original and translated JSON strings.
 * changed = true means the line was translated (show green), false = unchanged (show red).
 */
function buildDiffTokens(original, translated) {
  const origLines = original.split("\n");
  const transLines = translated.split("\n");
  const maxLen = Math.max(origLines.length, transLines.length);
  const tokens = [];
  for (let i = 0; i < maxLen; i++) {
    const oLine = origLines[i] ?? "";
    const tLine = transLines[i] ?? "";
    tokens.push({ value: tLine, changed: oLine !== tLine });
  }
  return tokens;
}

export default function TranslationApp() {
  const [jsonText, setJsonText] = useState(null);
  const [jsonName, setJsonName] = useState("");

  const [excelBinary, setExcelBinary] = useState(null);
  const [excelName, setExcelName] = useState("");
  const [parsedExcel, setParsedExcel] = useState(null); // { englishColIdx, translationColumns, rows }

  const [selectedLangIdx, setSelectedLangIdx] = useState(null); // index into translationColumns

  const [output, setOutput] = useState("");
  const [originalJson, setOriginalJson] = useState("");
  const [diffTokens, setDiffTokens] = useState([]);

  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);

  // ── JSON upload ──────────────────────────────────────────────────────────────
  const handleJsonUpload = (e) => {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.type !== "application/json" && !file.name.endsWith(".json")) {
      setError("❌ Please upload a valid JSON file");
      return;
    }
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        JSON.parse(ev.target.result); // validate
        setJsonText(ev.target.result);
        setJsonName(file.name);
      } catch {
        setError("❌ Invalid JSON format");
      }
    };
    reader.readAsText(file);
  };

  // ── Excel upload ─────────────────────────────────────────────────────────────
  const handleExcelUpload = (e) => {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    if (!file.name.endsWith(".xlsx") && !file.name.endsWith(".xls")) {
      setError("❌ Please upload a valid Excel file (.xlsx or .xls)");
      return;
    }
    setExcelName(file.name);

    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const binary = ev.target.result;
        const parsed = parseExcel(binary);

        if (parsed.englishColIdx === -1 || parsed.englishColIdx === undefined) {
          setError("❌ Excel must contain an 'English' column");
          return;
        }
        if (parsed.translationColumns.length === 0) {
          setError("❌ No translation language columns found after the 'English' column");
          return;
        }

        setExcelBinary(binary);
        setParsedExcel(parsed);
        setSelectedLangIdx(null);
      } catch {
        setError("❌ Failed to read Excel file");
      }
    };
    reader.readAsBinaryString(file);
  };

  // ── Translate ────────────────────────────────────────────────────────────────
  const processTranslation = () => {
    setError("");
    setOutput("");
    setOriginalJson("");
    setDiffTokens([]);

    if (!jsonText) { setError("❌ Please upload a JSON file"); return; }
    if (!parsedExcel) { setError("❌ Please upload an Excel file"); return; }
    if (selectedLangIdx === null) { setError("❌ Please select a translation language"); return; }

    try {
      const parsed = JSON.parse(jsonText);
      const { englishColIdx, translationColumns, rows } = parsedExcel;

      const colIdx = translationColumns[selectedLangIdx].index;
      const englishMap = buildEnglishMap(rows, englishColIdx, colIdx);

      const { value: translated } = translateJson(parsed, englishMap);

      const originalStr = JSON.stringify(parsed, null, 2);
      const translatedStr = JSON.stringify(translated, null, 2);

      setOriginalJson(originalStr);
      setOutput(translatedStr);
      setDiffTokens(buildDiffTokens(originalStr, translatedStr));
    } catch {
      setError("❌ Error processing translation");
    }
  };

  // ── Download ─────────────────────────────────────────────────────────────────
  const downloadFile = () => {
    const blob = new Blob([output], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    const langLabel =
      parsedExcel && selectedLangIdx !== null
        ? parsedExcel.translationColumns[selectedLangIdx].label.replace(/\s+/g, "_")
        : "translated";
    a.download = `${langLabel}.json`;
    a.click();
  };

  // ── Copy ──────────────────────────────────────────────────────────────────────
  const handleCopy = () => {
    navigator.clipboard.writeText(output).then(() => {
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    });
  };

  const translationColumns = parsedExcel?.translationColumns ?? [];

  return (
    <>
      <div
        className="min-h-screen bg-gradient-to-br from-purple-600 via-blue-500 to-indigo-600 flex items-center justify-center p-6"
        style={{ paddingBottom: "64px" }}
      >
        <div className="w-full max-w-4xl">
          <h1 className="text-4xl font-bold text-white text-center mb-8">
            🌍 Translation Studio
          </h1>

          <Card className="shadow-2xl rounded-2xl">
            <CardContent className="p-6 space-y-6">
              {/* Upload Section */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <FilePicker
                  label="JSON File"
                  accept=".json"
                  onChange={handleJsonUpload}
                  fileName={jsonName}
                  icon={FileJson}
                />
                <FilePicker
                  label="Excel File"
                  accept=".xlsx,.xls"
                  onChange={handleExcelUpload}
                  fileName={excelName}
                  icon={FileSpreadsheet}
                />
              </div>

              {/* Language Selector */}
              {translationColumns.length > 0 && (
                <div>
                  <label className="font-semibold text-sm text-gray-700">
                    Select Language
                  </label>
                  <select
                    className="w-full mt-2 p-3 rounded-xl border focus:outline-none focus:ring-2 focus:ring-indigo-500"
                    value={selectedLangIdx ?? ""}
                    onChange={(e) =>
                      setSelectedLangIdx(e.target.value === "" ? null : Number(e.target.value))
                    }
                  >
                    <option value="">-- Select Language --</option>
                    {translationColumns.map((col, idx) => (
                      <option key={idx} value={idx}>
                        {col.label}
                      </option>
                    ))}
                  </select>
                </div>
              )}

              {/* Error */}
              {error && (
                <div className="bg-red-100 text-red-600 p-3 rounded-md text-sm">
                  {error}
                </div>
              )}

              {/* Translate Button */}
              <Button onClick={processTranslation} className="w-full text-lg">
                🚀 Translate
              </Button>
            </CardContent>
          </Card>

          {/* Result */}
          {output && (
            <Card className="mt-6 shadow-2xl rounded-2xl">
              <CardContent className="p-6">
                <div className="flex items-center justify-between mb-4">
                  <h2 className="text-xl font-semibold">Translated JSON</h2>
                  <button
                    onClick={handleCopy}
                    className="inline-flex items-center gap-2 px-3 py-1.5 rounded-lg bg-indigo-600 text-white text-sm hover:bg-indigo-700 transition-colors"
                  >
                    {copied ? <Check size={15} /> : <Copy size={15} />}
                    {copied ? "Copied!" : "Copy"}
                  </button>
                </div>

                {/* Diff-highlighted output */}
                <pre className="bg-black p-4 rounded-lg max-h-96 overflow-auto text-sm leading-6 whitespace-pre">
                  {diffTokens.map((token, idx) => (
                    <span
                      key={idx}
                      style={{
                        display: "block",
                        backgroundColor: token.changed
                          ? "rgba(34,197,94,0.18)"
                          : "rgba(239,68,68,0.12)",
                        color: token.changed ? "#4ade80" : "#f87171",
                      }}
                    >
                      {token.value}
                      {"\n"}
                    </span>
                  ))}
                </pre>

                {/* Legend */}
                <div className="flex items-center gap-6 mt-3 mb-2 text-xs text-gray-500">
                  <span className="flex items-center gap-1.5">
                    <span className="inline-block w-3 h-3 rounded-sm bg-green-500 opacity-70" />
                    Translated
                  </span>
                  <span className="flex items-center gap-1.5">
                    <span className="inline-block w-3 h-3 rounded-sm bg-red-500 opacity-70" />
                    Unchanged
                  </span>
                </div>

                <Button onClick={downloadFile} className="mt-2 w-full">
                  <Download size={16} /> Download File
                </Button>
              </CardContent>
            </Card>
          )}
        </div>
      </div>

      <StickyFooter />
    </>
  );
}