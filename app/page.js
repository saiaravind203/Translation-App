"use client";
import React, { useState } from "react";
import * as XLSX from "xlsx";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { Download, Upload, FileJson, FileSpreadsheet, Copy, Check } from "lucide-react";

function FilePicker({ label, accept, onChange, fileName, icon: Icon }) {
  return (
    <div className="flex flex-col gap-2">
      <label className="font-semibold text-sm text-gray-700">{label}</label>
      <div className="flex items-center gap-3 border rounded-xl p-3 bg-white/80 backdrop-blur shadow-sm">
        <div className="p-2 rounded-lg bg-indigo-50 text-indigo-600">
          <Icon size={18} />
        </div>
        <label className="cursor-pointer inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-indigo-600 text-white text-sm hover:bg-indigo-700">
          <Upload size={16} /> Choose file
          <input
            type="file"
            accept={accept}
            onChange={onChange}
            className="hidden"
          />
        </label>
        <div className="text-sm text-gray-600 truncate">
          {fileName || "No file selected"}
        </div>
      </div>
    </div>
  );
}

// Flatten JSON to get all string values with their key paths
function flattenJson(obj, prefix = "") {
  const result = {};
  if (typeof obj === "string") {
    result[prefix] = obj;
  } else if (Array.isArray(obj)) {
    obj.forEach((item, idx) => {
      Object.assign(result, flattenJson(item, prefix ? `${prefix}[${idx}]` : `[${idx}]`));
    });
  } else if (typeof obj === "object" && obj !== null) {
    for (const key in obj) {
      Object.assign(result, flattenJson(obj[key], prefix ? `${prefix}.${key}` : key));
    }
  }
  return result;
}

export default function TranslationApp() {
  const [jsonFile, setJsonFile] = useState(null);
  const [jsonName, setJsonName] = useState("");
  const [excelFile, setExcelFile] = useState(null);
  const [excelName, setExcelName] = useState("");
  const [output, setOutput] = useState("");
  const [originalJson, setOriginalJson] = useState("");
  const [languages, setLanguages] = useState([]);
  const [selectedLang, setSelectedLang] = useState("");
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);
  const [diffTokens, setDiffTokens] = useState([]);

  const handleJsonUpload = (e) => {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.type !== "application/json") {
      setError("❌ Please upload a valid JSON file");
      return;
    }
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        JSON.parse(event.target.result);
        setJsonFile(event.target.result);
        setJsonName(file.name);
      } catch {
        setError("❌ Invalid JSON format");
      }
    };
    reader.readAsText(file);
  };

  const handleExcelUpload = (e) => {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    if (!file.name.endsWith(".xlsx") && !file.name.endsWith(".xls")) {
      setError("❌ Please upload a valid Excel file (.xlsx or .xls)");
      return;
    }
    setExcelFile(file);
    setExcelName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target.result;
      const workbook = XLSX.read(data, { type: "binary" });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet);
      if (rows.length === 0) {
        setError("❌ Excel file is empty");
        return;
      }
      const cols = Object.keys(rows[0]);
      if (!cols.includes("English")) {
        setError("❌ Excel must contain 'English' column");
        return;
      }
      const langs = cols.filter((col) => col !== "English" && col !== "key");
      setLanguages(langs);
    };
    reader.readAsBinaryString(file);
  };

  const buildTranslationMap = async (file, language, jsonObj) => {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const data = evt.target.result;
        const workbook = XLSX.read(data, { type: "binary" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        const flatJson = flattenJson(jsonObj);
        const jsonKeys = new Set(Object.keys(flatJson));

        const englishMap = {};
        const keyMap = {};

        rows.forEach((row) => {
          const eng = row["English"];
          const trans = row[language];
          const excelKey = row["key"];

          if (eng && trans && trans !== "oos") {
            englishMap[eng.trim()] = trans.trim();
          }
          if (excelKey && trans && trans !== "oos" && jsonKeys.has(String(excelKey).trim())) {
            keyMap[String(excelKey).trim()] = trans.trim();
          }
        });

        if (Object.keys(keyMap).length === 0) {
          const cols = Object.keys(rows[0] || {});
          const candidateCol = cols.find(
            (col) =>
              col !== "English" &&
              col !== language &&
              rows.some((r) => jsonKeys.has(String(r[col] || "").trim()))
          );
          if (candidateCol) {
            rows.forEach((row) => {
              const k = String(row[candidateCol] || "").trim();
              const trans = row[language];
              if (k && trans && trans !== "oos" && jsonKeys.has(k)) {
                keyMap[k] = trans.trim();
              }
            });
          }
        }

        resolve({ englishMap, keyMap });
      };
      reader.readAsBinaryString(file);
    });
  };

  const translateJson = (obj, englishMap, keyMap, currentPath = "") => {
    if (typeof obj === "string") {
      if (currentPath && keyMap[currentPath] !== undefined) return keyMap[currentPath];
      return englishMap[obj] || obj;
    }
    if (Array.isArray(obj)) {
      return obj.map((item, idx) => {
        const path = currentPath ? `${currentPath}[${idx}]` : `[${idx}]`;
        return translateJson(item, englishMap, keyMap, path);
      });
    }
    if (typeof obj === "object" && obj !== null) {
      const newObj = {};
      for (const key in obj) {
        const path = currentPath ? `${currentPath}.${key}` : key;
        newObj[key] = translateJson(obj[key], englishMap, keyMap, path);
      }
      return newObj;
    }
    return obj;
  };

  const buildDiffTokens = (original, translated) => {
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
  };

  const processTranslation = async () => {
    setError("");
    setOutput("");
    setOriginalJson("");
    setDiffTokens([]);
    if (!jsonFile || !excelFile || !selectedLang) {
      setError("❌ Please upload JSON, Excel and select language");
      return;
    }
    try {
      const parsed = JSON.parse(jsonFile);
      const { englishMap, keyMap } = await buildTranslationMap(excelFile, selectedLang, parsed);
      const translated = translateJson(parsed, englishMap, keyMap);
      const originalStr = JSON.stringify(parsed, null, 2);
      const translatedStr = JSON.stringify(translated, null, 2);
      setOriginalJson(originalStr);
      setOutput(translatedStr);
      setDiffTokens(buildDiffTokens(originalStr, translatedStr));
    } catch {
      setError("❌ Error processing translation");
    }
  };

  const downloadFile = () => {
    const blob = new Blob([output], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${selectedLang || "translated"}.json`;
    a.click();
  };

  const handleCopy = () => {
    navigator.clipboard.writeText(output).then(() => {
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    });
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-purple-600 via-blue-500 to-indigo-600 flex items-center justify-center p-6">
      <div className="w-full max-w-4xl">
        <h1 className="text-4xl font-bold text-white text-center mb-8">
          🌍 Translation Studio
        </h1>

        <Card className="shadow-2xl rounded-2xl">
          <CardContent className="p-6 space-y-6">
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

            {languages.length > 0 && (
              <div>
                <label className="font-semibold text-sm text-gray-700">Select Language</label>
                <select
                  className="w-full mt-2 p-3 rounded-xl border focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  onChange={(e) => setSelectedLang(e.target.value)}
                >
                  <option value="">-- Select Language --</option>
                  {languages.map((lang) => (
                    <option key={lang} value={lang}>
                      {lang}
                    </option>
                  ))}
                </select>
              </div>
            )}

            {error && (
              <div className="bg-red-100 text-red-600 p-3 rounded-md text-sm">
                {error}
              </div>
            )}

            <Button onClick={processTranslation} className="w-full text-lg">
              🚀 Translate
            </Button>
          </CardContent>
        </Card>

        {/* Output: Translated JSON only */}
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

              {/* Diff-highlighted translated JSON */}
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
  );
}