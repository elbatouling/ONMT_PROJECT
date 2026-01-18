import React, { useState } from "react";
import * as XLSX from "xlsx";

// Petite fonction: transforme les lignes -> format Nivo/Line (id + data[{x,y}])
function toMockLineData(rows, { yearKey, groupKey, valueKey }) {
  // Map: group -> Map(year -> value)
  const map = new Map();

  for (const r of rows) {
    const year = String(r[yearKey] ?? "").trim();
    const group = String(r[groupKey] ?? "").trim();
    const raw = r[valueKey];

    if (!year || !group) continue;

    // convertir "12,3" -> 12.3 si besoin
    const y =
      typeof raw === "string"
        ? Number(raw.replace(",", "."))
        : Number(raw);

    if (Number.isNaN(y)) continue;

    if (!map.has(group)) map.set(group, new Map());
    map.get(group).set(year, y);
  }

  // Construire le tableau final
  return Array.from(map.entries()).map(([id, yearMap]) => ({
    id,
    // color: tokens("dark").blueAccent[300], // tu peux gérer les couleurs après
    data: Array.from(yearMap.entries())
      .sort((a, b) => Number(a[0]) - Number(b[0]))
      .map(([x, y]) => ({ x, y })),
  }));
}

export default function ExcelToLineData() {
  const [json, setJson] = useState(null);

  const handleFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // 1ère feuille (ou remplace par workbook.SheetNames[0])
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // -> [{col1:..., col2:...}, ...]
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

    // IMPORTANT: adapte ces clés exactement aux noms de colonnes dans ton Excel
    // D’après le fichier, il y a "Annee" et "Milieu" et des indicateurs (ex: "Taux de chomage"). [file:1]
    const mockLineData = toMockLineData(rows, {
      yearKey: "Année",
      groupKey: "Milieu",
      valueKey: "Taux d’activité",
    });

    console.log("rows (sheet_to_json):", rows);
    console.log("mockLineData:", mockLineData);

    setJson(mockLineData);
  };

  return (
    <div>
      <input type="file" accept=".xlsx,.xls" onChange={handleFile} />
      {json && (
        <pre style={{ marginTop: 12 }}>
          {JSON.stringify(json, null, 2)}
        </pre>
      )}
    </div>
  );
}
