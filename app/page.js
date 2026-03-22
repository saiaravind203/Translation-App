"use client";

import React, { useState } from "react";
import * as XLSX from "xlsx";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { Download, Upload, FileJson, FileSpreadsheet } from "lucide-react";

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

export default function TranslationApp() {
  const [jsonFile, setJsonFile] = useState(null);
  const [jsonName, setJsonName] = useState("");
  const [excelFile, setExcelFile] = useState(null);
  const [excelName, setExcelName] = useState("");
  const [translationMap, setTranslationMap] = useState({});
  const [output, setOutput] = useState("");
  const [languages, setLanguages] = useState([]);
  const [selectedLang, setSelectedLang] = useState("");
  const [error, setError] = useState("");

  // JSON Upload with validation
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

  // Excel Upload + validation + language detection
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

  // Build translation map
  const buildTranslationMap = async (file, language) => {
    return new Promise((resolve) => {
      const reader = new FileReader();

      reader.onload = (evt) => {
        const data = evt.target.result;
        const workbook = XLSX.read(data, { type: "binary" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        const map = {};
        rows.forEach((row) => {
          const eng = row.English;
          const trans = row[language];
          if (eng && trans && trans !== "oos") {
            map[eng.trim()] = trans.trim();
          }
        });
        resolve(map);
      };

      reader.readAsBinaryString(file);
    });
  };

  // Recursive translation
  const translateJson = (obj, map) => {
    if (typeof obj === "string") return map[obj] || obj;
    if (Array.isArray(obj)) return obj.map((item) => translateJson(item, map));
    if (typeof obj === "object" && obj !== null) {
      const newObj = {};
      for (const key in obj) newObj[key] = translateJson(obj[key], map);
      return newObj;
    }
    return obj;
  };

  // Process Translation
  const processTranslation = async () => {
    setError("");

    if (!jsonFile || !excelFile || !selectedLang) {
      setError("❌ Please upload JSON, Excel and select language");
      return;
    }

    try {
      const parsed = JSON.parse(jsonFile);
      const map = await buildTranslationMap(excelFile, selectedLang);
      const translated = translateJson(parsed, map);
      setOutput(JSON.stringify(translated, null, 2));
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

  return (
    <div className="min-h-screen bg-gradient-to-br from-purple-600 via-blue-500 to-indigo-600 flex items-center justify-center p-6">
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

            {/* Error Message */}
            {error && (
              <div className="bg-red-100 text-red-600 p-3 rounded-md text-sm">
                {error}
              </div>
            )}

            {/* Action Button */}
            <Button onClick={processTranslation} className="w-full text-lg">
              🚀 Translate
            </Button>
          </CardContent>
        </Card>

        {/* Output */}
        {output && (
          <Card className="mt-6 shadow-2xl rounded-2xl">
            <CardContent className="p-6">
              <h2 className="text-xl font-semibold mb-4">Translated JSON</h2>
              <pre className="bg-black text-green-400 p-4 rounded-lg max-h-96 overflow-auto text-sm">
                {output}
              </pre>

              <Button onClick={downloadFile} className="mt-4 w-full">
                <Download size={16} /> Download File
              </Button>
            </CardContent>
          </Card>
        )}
      </div>
      <footer className="mt-10">
        <div className="max-w-4xl mx-auto backdrop-blur-md bg-white/10 border border-white/20 rounded-2xl p-4 text-center shadow-lg">
          <p className="text-sm text-white tracking-wide">
            © {new Date().getFullYear()} Developed by 
            <span className="font-semibold"> Sai Aravind</span>
          </p>
        </div>
      </footer>
    </div>
  );
}
