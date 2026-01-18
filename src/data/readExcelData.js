import * as XLSX from "xlsx";
import { tokens } from "../theme";

/**
 * Convertit un nombre Excel (date) en année
 * Excel stocke les dates comme nombre de jours depuis le 1er janvier 1900
 * @param {number|string} excelDate - Date Excel (nombre ou chaîne)
 * @returns {string} - Année au format "YYYY"
 */
function convertExcelDateToYear(excelDate) {
  // Si c'est déjà une chaîne qui ressemble à une année (4 chiffres)
  if (typeof excelDate === "string") {
    const trimmed = excelDate.trim();
    // Si c'est une année valide (4 chiffres entre 1900 et 2100)
    if (/^\d{4}$/.test(trimmed)) {
      const year = parseInt(trimmed, 10);
      if (year >= 1900 && year <= 2100) {
        return trimmed;
      }
    }
  }

  // Convertir en nombre
  const num = typeof excelDate === "number" ? excelDate : Number(excelDate);
  
  // Si c'est un nombre qui ressemble à une année (entre 1900 et 2100)
  if (!Number.isNaN(num) && num >= 1900 && num <= 2100) {
    return String(Math.floor(num));
  }

  // Si c'est un nombre Excel (date) - généralement > 1 (1 = 1er janvier 1900)
  if (!Number.isNaN(num) && num > 1) {
    // Excel compte les jours depuis le 1er janvier 1900
    // Mais il y a un bug Excel: il considère 1900 comme année bissextile
    // Donc on doit ajuster: num - 2 pour corriger
    const excelEpoch = new Date(1899, 11, 30); // 30 décembre 1899
    const date = new Date(excelEpoch.getTime() + num * 24 * 60 * 60 * 1000);
    const year = date.getFullYear();
    
    // Vérifier que c'est une année raisonnable
    if (year >= 1900 && year <= 2100) {
      return String(year);
    }
  }

  // Si aucune conversion n'a fonctionné, retourner la valeur originale comme string
  return String(excelDate);
}

/**
 * Lit le fichier Excel et le transforme au format mockLineData
 * @param {string} filePath - Chemin vers le fichier Excel
 * @param {string} milieu - Milieu (Urbain, Rural, National) - par défaut: null (tous les milieux)
 * @returns {Promise<Array>} - Données au format [{id, color, data: [{x, y}]}]
 */
export const getLineDataFromExcel = async (filePath = "/DB_HCP.xlsx", milieu = null) => {
  try {
    // Lire le fichier depuis le dossier public
    const response = await fetch(filePath);
    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // Prendre la première feuille
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // Convertir en JSON
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

    if (!rows || rows.length === 0) {
      console.warn("Aucune donnée trouvée dans le fichier Excel");
      return [];
    }

    // Afficher les premières lignes pour debug
    console.log("Premières lignes du fichier Excel:", rows.slice(0, 3));
    console.log("Colonnes disponibles:", Object.keys(rows[0] || {}));

    // Déterminer les colonnes (peut nécessiter un ajustement selon votre structure)
    // On cherche les colonnes qui pourraient être: Année, Milieu, et les valeurs
    const firstRow = rows[0];
    const columns = Object.keys(firstRow);

    // Chercher la colonne année (peut être "Année", "Annee", "Year", etc.)
    const yearColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("année") ||
        col.toLowerCase().includes("Année") ||
        col.toLowerCase().includes("year") ||
        col.toLowerCase().includes("an")
    );

    // Chercher la colonne milieu (peut être "Milieu", "Type", "Category", etc.)
    const groupColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("milieu") ||
        col.toLowerCase().includes("Milieu") ||
        col.toLowerCase().includes("category") ||
        col.toLowerCase().includes("groupe")
    );

    // Chercher les trois colonnes spécifiques: Taux d'activité H, Taux d'activité F, Taux d'activité
    const normalizeCol = (col = "") =>
      col.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();

    // D'abord chercher H et F spécifiquement
    let tauxActiviteHColumn = columns.find(col => {
      const c = normalizeCol(col);
      return (
        (c.includes("taux") && c.includes("activite") && (c.includes("h") || c.includes("homme") || c.includes("mascul"))) &&
        !c.includes("f") && !c.includes("femme") && !c.includes("feminin")
      );
    });

    let tauxActiviteFColumn = columns.find(col => {
      const c = normalizeCol(col);
      return (
        (c.includes("taux") && c.includes("activite") && (c.includes("f") || c.includes("femme") || c.includes("feminin"))) &&
        !c.includes("h") && !c.includes("homme") && !c.includes("mascul")
      );
    });

    // Chercher la colonne générale (sans H ni F)
    const tauxActiviteColumn = columns.find(col => {
      const c = normalizeCol(col);
      return (
        (c.includes("taux") && c.includes("activite")) &&
        !c.includes("h") &&
        !c.includes("f") &&
        !c.includes("homme") &&
        !c.includes("femme") &&
        !c.includes("mascul") &&
        !c.includes("feminin") &&
        !c.includes("chomage") &&
        col !== tauxActiviteHColumn && // Exclure explicitement les colonnes H et F trouvées
        col !== tauxActiviteFColumn
      );
    });

    console.log("📊 Colonnes trouvées:", {
      tauxActiviteHColumn,
      tauxActiviteFColumn,
      tauxActiviteColumn,
      yearColumn,
      allColumns: columns,
      "Vérification H": tauxActiviteHColumn ? `"${tauxActiviteHColumn}"` : "NON TROUVÉE",
      "Vérification F": tauxActiviteFColumn ? `"${tauxActiviteFColumn}"` : "NON TROUVÉE",
      "Sont identiques?": tauxActiviteHColumn === tauxActiviteFColumn
    });

    // Vérifier que H et F ne pointent pas vers la même colonne
    if (tauxActiviteHColumn && tauxActiviteFColumn && tauxActiviteHColumn === tauxActiviteFColumn) {
      console.error("⚠️ ERREUR: Les colonnes H et F pointent vers la même colonne:", tauxActiviteHColumn);
      // Essayer de trouver F différemment
      const tauxActiviteFColumnAlt = columns.find(col => {
        if (col === tauxActiviteHColumn) return false; // Exclure la colonne H
        const c = normalizeCol(col);
        return (
          (c.includes("taux") && c.includes("activite") && (c.includes("f") || c.includes("femme") || c.includes("feminin")))
        );
      });
      if (tauxActiviteFColumnAlt) {
        console.log("✅ Colonne F alternative trouvée:", tauxActiviteFColumnAlt);
        tauxActiviteFColumn = tauxActiviteFColumnAlt;
      }
    }

    // Si on a trouvé les trois colonnes de taux d'activité, utiliser cette structure
    if (yearColumn && (tauxActiviteHColumn || tauxActiviteFColumn || tauxActiviteColumn)) {
      // Protection finale : s'assurer que H et F ne sont pas identiques
      const finalH = tauxActiviteHColumn && tauxActiviteHColumn !== tauxActiviteFColumn ? tauxActiviteHColumn : null;
      const finalF = tauxActiviteFColumn && tauxActiviteFColumn !== tauxActiviteHColumn ? tauxActiviteFColumn : null;
      
      if (finalH === null && tauxActiviteHColumn) {
        console.warn("⚠️ Colonne H ignorée car identique à F");
      }
      if (finalF === null && tauxActiviteFColumn) {
        console.warn("⚠️ Colonne F ignorée car identique à H");
      }

      return transformTauxActiviteColumns(rows, yearColumn, {
        tauxActiviteH: finalH,
        tauxActiviteF: finalF,
        tauxActivite: tauxActiviteColumn,
      }, groupColumn, milieu);
    }

    // Chercher la colonne "Taux d'activité" ou similaire (ancienne logique)
    const activityRateColumn = columns.find(col => {
      const c = col.toLowerCase();
      return (
        c.includes("taux d'activité") ||
        c.includes("taux activite") ||
        c.includes("chômage") ||
        c.includes("chomage")
      );
    });

    console.log("activityRateColumn", activityRateColumn);
    // Les autres colonnes sont probablement les valeurs
    const valueColumns = columns.filter(
      (col) => col !== yearColumn && col !== groupColumn
    );

    // Si on a une structure avec Année, Milieu, et Taux d'activité
    if (yearColumn && groupColumn && activityRateColumn) {
      return transformByGroupAndYear(rows, yearColumn, groupColumn, activityRateColumn);
    }

    // Si on a une structure avec Année, Milieu, et valeurs (sans colonne spécifique)
    if (yearColumn && groupColumn) {
      return transformByGroupAndYear(rows, yearColumn, groupColumn, valueColumns[0] || valueColumns);
    }

    // Si on a une structure avec Année en colonnes et Milieu en lignes
    if (yearColumn && !groupColumn && valueColumns.length > 0) {
      // Structure transposée: première colonne = groupes, autres = années
      return transformTransposed(rows, columns);
    }

    // Structure par défaut: première colonne = année, autres = groupes
    return transformDefault(rows, columns);
  } catch (error) {
    console.error("Erreur lors de la lecture du fichier Excel:", error);
    return [];
  }
};

/**
 * Transforme les données avec les trois colonnes de taux d'activité (H, F, général)
 */
function transformTauxActiviteColumns(rows, yearKey, columns, groupKey = null, milieu = null) {
  const { tauxActiviteH, tauxActiviteF, tauxActivite } = columns;
  const colorMap = {
    "Taux d'activité H": tokens("dark").blueAccent[300],
    "Taux d'activité F": tokens("dark").greenAccent[500],
    "Taux d'activité": tokens("dark").blueAccent[700],
  };

  const series = [];

  // Filtrer les lignes par milieu si spécifié
  let filteredRows = rows;
  if (milieu && groupKey) {
    filteredRows = rows.filter((row) => {
      const rowMilieu = String(row[groupKey] || "").trim();
      return rowMilieu === milieu || rowMilieu.toLowerCase() === milieu.toLowerCase();
    });
    console.log(`📊 Filtrage par milieu "${milieu}": ${filteredRows.length} lignes trouvées`);
  }

  // Traiter chaque colonne de taux d'activité
  const columnMap = [
    { key: tauxActiviteH, label: "Taux d'activité H" },
    { key: tauxActiviteF, label: "Taux d'activité F" },
    { key: tauxActivite, label: "Taux d'activité" },
  ];

  columnMap.forEach(({ key, label }) => {
    if (!key) {
      console.log(`⚠️ Colonne "${label}" non trouvée, ignorée`);
      return; // Ignorer si la colonne n'existe pas
    }

    console.log(`📊 Traitement de la colonne "${label}" (colonne Excel: "${key}")`);

    const data = filteredRows
      .map((row) => {
        const yearRaw = row[yearKey];
        const raw = row[key];

        if (!yearRaw || raw === null || raw === undefined) return null;

        // Convertir la date Excel en année
        const year = convertExcelDateToYear(yearRaw);
        if (!year || !/^\d{4}$/.test(year)) return null;

        // Convertir la valeur (gérer les virgules et pourcentages)
        let cleaned = String(raw).trim();
        const hasPercent = cleaned.includes("%");
        cleaned = cleaned.replace(/\s/g, ""); // Supprimer les espaces
        cleaned = cleaned.replace(/%/g, ""); // Supprimer le %
        cleaned = cleaned.replace(",", "."); // Remplacer virgule par point

        let y = Number(cleaned);
        if (Number.isNaN(y)) return null;

        // Si la valeur contient un % ou si elle est > 1, c'est déjà en pourcentage
        // Sinon, c'est en décimal (0.45 = 45%)
        // On garde en décimal pour que le composant puisse multiplier par 100
        if (hasPercent || y > 1) {
          y = y / 100; // Convertir en décimal si c'est déjà en pourcentage
        }

        return { x: year, y };
      })
      .filter((item) => item !== null)
      .sort((a, b) => Number(a.x) - Number(b.x));

    console.log(`✅ Données extraites pour "${label}":`, data.map(d => `${d.x}: ${(d.y * 100).toFixed(1)}%`).join(", "));

    if (data.length > 0) {
      series.push({
        id: label,
        color: colorMap[label] || tokens("dark").blueAccent[500],
        data,
      });
    } else {
      console.warn(`⚠️ Aucune donnée valide trouvée pour "${label}"`);
    }
  });

  // Vérifier si H et F ont les mêmes données
  const hSeries = series.find(s => s.id === "Taux d'activité H");
  const fSeries = series.find(s => s.id === "Taux d'activité F");
  if (hSeries && fSeries) {
    const hValues = hSeries.data.map(d => d.y).join(",");
    const fValues = fSeries.data.map(d => d.y).join(",");
    if (hValues === fValues) {
      console.error("⚠️ ERREUR: Les séries H et F ont les mêmes valeurs!", {
        h: hSeries.data,
        f: fSeries.data
      });
    } else {
      console.log("✅ Les séries H et F sont distinctes");
    }
  }

  return series;
}

/**
 * Transforme les données avec structure: Année, Milieu, Valeur
 */
function transformByGroupAndYear(rows, yearKey, groupKey, valueKey) {
  const map = new Map();
  const colorMap = {
    Urbain: tokens("dark").blueAccent[300],
    Rural: tokens("dark").greenAccent[500],
    National: tokens("dark").blueAccent[700],
  };

  for (const row of rows) {
    const yearRaw = row[yearKey];
    const group = String(row[groupKey] ?? "").trim();
    const raw = row[valueKey];

    if (!yearRaw || !group) continue;

    // Convertir la date Excel en année
    const year = convertExcelDateToYear(yearRaw);

    // Convertir la valeur (gérer les virgules)
    const y =
      typeof raw === "string"
        ? Number(raw.replace(",", "."))
        : Number(raw);

    if (Number.isNaN(y)) continue;

    if (!map.has(group)) map.set(group, new Map());
    map.get(group).set(year, y);
  }

  // Construire le tableau final avec les couleurs
  return Array.from(map.entries())
    .map(([id, yearMap]) => ({
      id,
      color: colorMap[id] || tokens("dark").blueAccent[500],
      data: Array.from(yearMap.entries())
        .sort((a, b) => Number(a[0]) - Number(b[0]))
        .map(([x, y]) => ({ x: String(x), y })),
    }))
    .sort((a, b) => {
      // Trier: Urbain, Rural, National
      const order = { Urbain: 0, Rural: 1, National: 2 };
      return (order[a.id] ?? 99) - (order[b.id] ?? 99);
    });
}

/**
 * Transforme les données transposées (groupes en lignes, années en colonnes)
 */
function transformTransposed(rows, columns) {
  const yearColumn = columns[0];
  const yearColumns = columns.slice(1);
  const colorMap = {
    Urbain: tokens("dark").blueAccent[300],
    Rural: tokens("dark").greenAccent[500],
    National: tokens("dark").blueAccent[700],
  };

  return rows
    .map((row) => {
      const id = String(row[yearColumn] ?? "").trim();
      if (!id) return null;

      const data = yearColumns
        .map((col) => {
          const raw = row[col];
          if (raw === null || raw === undefined) return null;

          const y =
            typeof raw === "string"
              ? Number(raw.replace(",", "."))
              : Number(raw);

          if (Number.isNaN(y)) return null;

          return { x: String(col).trim(), y };
        })
        .filter((item) => item !== null)
        .sort((a, b) => Number(a.x) - Number(b.x));

      if (data.length === 0) return null;

      return {
        id,
        color: colorMap[id] || tokens("dark").blueAccent[500],
        data,
      };
    })
    .filter((item) => item !== null);
}

/**
 * Structure par défaut: première colonne = années, autres = groupes
 */
function transformDefault(rows, columns) {
  const yearColumn = columns[0];
  const groupColumns = columns.slice(1);
  const colorMap = {
    Urbain: tokens("dark").blueAccent[300],
    Rural: tokens("dark").greenAccent[500],
    National: tokens("dark").blueAccent[700],
  };

  return groupColumns.map((groupCol) => {
    const data = rows
      .map((row) => {
        const x = String(row[yearColumn] ?? "").trim();
        const raw = row[groupCol];

        if (!x || raw === null || raw === undefined) return null;

        const y =
          typeof raw === "string"
            ? Number(raw.replace(",", "."))
            : Number(raw);

        if (Number.isNaN(y)) return null;

        return { x, y };
      })
      .filter((item) => item !== null)
      .sort((a, b) => Number(a.x) - Number(b.x));

    return {
      id: groupCol,
      color: colorMap[groupCol] || tokens("dark").blueAccent[500],
      data,
    };
  });
}

/**
 * Extrait les statistiques du dashboard pour la dernière année disponible depuis le fichier Excel
 * @param {string} filePath - Chemin vers le fichier Excel
 * @param {string} year - Année (par défaut: dernière année disponible)
 * @param {string} milieu - Milieu (Urbain, Rural, National) - par défaut: National
 * @returns {Promise<Object>} - Objet avec les statistiques
 */
export const getDashboardStatsFromExcel = async (filePath = "/DB_HCP.xlsx", year = null, milieu = "National") => {
  try {
    // Lire le fichier depuis le dossier public
    const response = await fetch(filePath);
    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // Prendre la première feuille
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // Convertir en JSON
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

    if (!rows || rows.length === 0) {
      console.warn("Aucune donnée trouvée dans le fichier Excel");
      return null;
    }

    const columns = Object.keys(rows[0] || {});
    console.log("📊 Colonnes disponibles pour les stats:", columns);

    // Chercher les colonnes nécessaires
    const yearColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("année") ||
        col.toLowerCase().includes("annee") ||
        col.toLowerCase().includes("year") ||
        col.toLowerCase().includes("an")
    );

    if (!yearColumn) {
      console.warn("Colonne année non trouvée");
      return null;
    }

    // Extraire toutes les années disponibles
    const allYears = new Set();
    rows.forEach((row) => {
      const rowYear = convertExcelDateToYear(row[yearColumn]);
      if (rowYear && /^\d{4}$/.test(rowYear)) {
        allYears.add(parseInt(rowYear, 10));
      }
    });

    // Trouver la dernière année (la plus récente)
    const sortedYears = Array.from(allYears).sort((a, b) => b - a);
    const lastYear = year || (sortedYears.length > 0 ? sortedYears[0].toString() : null);

    if (!lastYear) {
      console.warn("Aucune année valide trouvée dans le fichier Excel");
      return null;
    }

    console.log("📊 Années disponibles:", sortedYears);
    console.log("📊 Utilisation de la dernière année:", lastYear);

    // Chercher la colonne milieu
    const milieuColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("milieu") ||
        col.toLowerCase().includes("Milieu") ||
        col.toLowerCase().includes("type") ||
        col.toLowerCase().includes("category")
    );

    // Chercher les colonnes de données
    const populationActiveColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("population active") ||
        col.toLowerCase().includes("Population active       (en milliers)")
    );

    const tauxChomageColumn = columns.find(
      (col) => {
        const colLower = col.toLowerCase();
        return (
          colLower.includes("taux de chômage") ||
          colLower.includes("taux de chomage") ||
          colLower.includes("taux") && colLower.includes("chômage") ||
          colLower.includes("taux") && colLower.includes("chomage")
        );
      }
    );

    const populationChomageColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("population active en chômage") ||
        col.toLowerCase().includes("Population active en chômage ( en milliers)") ||
        (col.toLowerCase().includes("chômage") && col.toLowerCase().includes("milliers"))
    );

    console.log("📊 Colonnes trouvées:", {
      yearColumn,
      milieuColumn,
      populationActiveColumn,
      tauxChomageColumn,
      populationChomageColumn,
    });
    
    // Log pour déboguer la détection de la colonne taux de chômage
    if (!tauxChomageColumn) {
      console.warn("⚠️ Colonne 'Taux de chômage' non trouvée!");
      console.log("📋 Toutes les colonnes disponibles:", columns);
      console.log("🔍 Recherche dans les colonnes:", columns.filter(col => 
        col.toLowerCase().includes("taux") || col.toLowerCase().includes("chômage") || col.toLowerCase().includes("chomage")
      ));
    } else {
      console.log("✅ Colonne 'Taux de chômage' trouvée:", tauxChomageColumn);
    }

    // Filtrer les lignes pour la dernière année et le milieu sélectionné
    const lastYearRows = rows.filter((row) => {
      const rowYear = convertExcelDateToYear(row[yearColumn]);
      const yearMatch = rowYear === lastYear;
      
      // Si une colonne milieu existe, filtrer aussi par milieu
      if (milieuColumn) {
        const rowMilieu = String(row[milieuColumn] || "").trim();
        const milieuMatch = rowMilieu === milieu || rowMilieu.toLowerCase() === milieu.toLowerCase();
        return yearMatch && milieuMatch;
      }
      
      return yearMatch;
    });

    if (lastYearRows.length === 0) {
      console.warn(`Aucune donnée trouvée pour l'année ${lastYear} et le milieu ${milieu}`);
      return null;
    }

    console.log(`📊 Données pour l'année ${lastYear} et le milieu ${milieu}:`, lastYearRows);

    // Extraire les valeurs (prendre la première ligne ou faire une moyenne selon le besoin)
    const row = lastYearRows[0]; // Prendre la première ligne trouvée

    // Fonction helper pour convertir une valeur en nombre
    // const getValue = (col, defaultValue = 0) => {
    //   if (!col || !row[col]) return defaultValue;
    //   const raw = row[col];
    //   const value =
    //     typeof raw === "string"
    //       ? Number(raw.replace(",", ".").replace(/\s/g, ""))
    //       : Number(raw);
    //   return Number.isNaN(value) ? defaultValue : value;
    // };
 
    const getValue = (col, defaultValue = 0, isPercentage = false) => {
      if (!col || row[col] === null || row[col] === undefined) {
        console.warn(`Colonne ${col} non trouvée ou valeur vide`);
        return defaultValue;
      }
      const raw = row[col];
      console.log(`📊 Valeur brute pour ${col}:`, raw, typeof raw);
    
      // Convertir en string et nettoyer
      let cleaned = String(raw).trim();
      
      // Supprimer les espaces
      cleaned = cleaned.replace(/\s/g, "");
      
      // Si c'est un pourcentage, supprimer le %
      if (isPercentage || cleaned.includes("%")) {
        cleaned = cleaned.replace(/%/g, "");
      }
      
      // Remplacer la virgule par un point pour les nombres décimaux
      cleaned = cleaned.replace(",", ".");
      
      const value = Number(cleaned);
      
      if (Number.isNaN(value)) {
        console.warn(`Impossible de convertir "${raw}" en nombre pour ${col}`);
        return defaultValue;
      }
      
      console.log(`📊 Valeur convertie pour ${col}:`, value);
      return value;
    };
    
    // Extraire les valeurs
    const populationActive = getValue(populationActiveColumn, 0); // en milliers
    const tauxChomage = getValue(tauxChomageColumn, 0, true); // en pourcentage (format "12,9%")
    const populationChomage = getValue(populationChomageColumn, 0); // en milliers

    console.log("📊 Valeurs extraites:", {
      populationActive,
      tauxChomage,
      populationChomage,
    });

    // Le taux de chômage est déjà en pourcentage (12,9% devient 12.9)
    // Pas besoin de multiplier par 100 si le format est déjà "12,9%"
    const tauxChomagePercent = tauxChomage;

    // Population occupée = Population active – Population active en chômage
    const populationOccupee = populationActive - populationChomage;

    // Demandeurs d'emploi = Population active en chômage (en milliers)
    const demandeursEmploi = populationChomage;

    const stats = {
      populationActive: populationActive,
      tauxChomage: tauxChomagePercent,
      populationOccupee: populationOccupee,
      demandeursEmploi: demandeursEmploi,
      year: lastYear,
      milieu: milieu,
    };

    console.log("📊 Statistiques extraites:", stats);

    return stats;
  } catch (error) {
    console.error("Erreur lors de l'extraction des statistiques Excel:", error);
    return null;
  }
};

/**
 * Lit les données de population active et population en âge d'activité depuis le fichier Excel
 * @param {string} filePath - Chemin vers le fichier Excel
 * @param {string} milieu - Milieu (Urbain, Rural, National) - par défaut: null (tous les milieux)
 * @returns {Promise<Array>} - Données au format [{année, "Population active": valeur, "Population en âge d'activité": valeur}]
 */
export const getBarDataFromExcel = async (filePath = "/DB_HCP.xlsx", milieu = null) => {
  try {
    // Lire le fichier depuis le dossier public
    const response = await fetch(filePath);
    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // Prendre la première feuille
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // Convertir en JSON
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

    if (!rows || rows.length === 0) {
      console.warn("Aucune donnée trouvée dans le fichier Excel");
      return [];
    }

    const columns = Object.keys(rows[0] || {});
    console.log("📊 Colonnes disponibles pour BarChart:", columns);

    // Chercher la colonne année
    const yearColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("année") ||
        col.toLowerCase().includes("annee") ||
        col.toLowerCase().includes("year") ||
        col.toLowerCase().includes("an")
    );

    // Chercher la colonne milieu
    const groupColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("milieu") ||
        col.toLowerCase().includes("Milieu") ||
        col.toLowerCase().includes("category") ||
        col.toLowerCase().includes("groupe")
    );

    // Chercher les colonnes de population
    const populationActiveColumn = columns.find(
      (col) => {
        const c = col.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, ""); // Supprimer les accents
        return (
          c.includes("population active") &&
          (c.includes("milliers") || c.includes("en milliers")) &&
          !c.includes("age") && // Exclure "population en âge d'activité"
          !c.includes("chomage") // Exclure "population active en chômage"
        );
      }
    );

    const populationAgeActifColumn = "Population en age d'actif ( en milliers)";

    console.log("📊 Colonnes trouvées pour BarChart:", {
      yearColumn,
      groupColumn,
      populationActiveColumn,
      populationAgeActifColumn,
      allColumns: columns
    });

    if (!yearColumn || !populationActiveColumn || !populationAgeActifColumn) {
      console.warn("Colonnes requises non trouvées pour BarChart");
      return [];
    }
   
    // Filtrer les lignes par milieu si spécifié
    let filteredRows = rows;
    if (milieu && groupColumn) {
      filteredRows = rows.filter((row) => {
        const rowMilieu = String(row[groupColumn] || "").trim();
        return rowMilieu === milieu || rowMilieu.toLowerCase() === milieu.toLowerCase();
      });
      console.log(`📊 Filtrage par milieu "${milieu}": ${filteredRows.length} lignes trouvées`);
    }

    // Transformer les données au format Nivo Bar Chart
    const barData = filteredRows
      .map((row) => {
        const yearRaw = row[yearColumn];
        const popActiveRaw = row[populationActiveColumn];
        const popAgeActifRaw = row[populationAgeActifColumn];

        if (!yearRaw || popActiveRaw === null || popActiveRaw === undefined || 
            popAgeActifRaw === null || popAgeActifRaw === undefined) {
          return null;
        }

        // Convertir la date Excel en année
        const year = convertExcelDateToYear(yearRaw);
        if (!year || !/^\d{4}$/.test(year)) return null;

        // Convertir les valeurs (gérer les virgules et espaces)
        const getValue = (raw) => {
          let cleaned = String(raw).trim();
          cleaned = cleaned.replace(/\s/g, ""); // Supprimer les espaces
          cleaned = cleaned.replace(",", "."); // Remplacer virgule par point
          const value = Number(cleaned);
          return Number.isNaN(value) ? null : value;
        };

        const popActive = getValue(popActiveRaw);
        const popAgeActif = getValue(popAgeActifRaw);

        if (popActive === null || popAgeActif === null) return null;

        return {
          année: year,
          "Population active": popActive ?? 0,
          "Population en âge d'activité": popAgeActif ?? 0,
        };
      })
      .filter((item) => item !== null)
      .sort((a, b) => Number(a.année) - Number(b.année));

    console.log("📊 Données BarChart transformées:", barData);

    return barData;
  } catch (error) {
    console.error("Erreur lors de la lecture des données BarChart Excel:", error);
    return [];
  }
};

/**
 * Lit les données de population active par sexe depuis le fichier Excel pour un diagramme en barres empilées
 * @param {string} filePath - Chemin vers le fichier Excel
 * @param {string} milieu - Milieu (Urbain, Rural, National) - par défaut: null (tous les milieux)
 * @returns {Promise<Array>} - Données au format [{category: "Population active", Femmes: 22.10, Hommes: 77.90}, ...]
 */
export const getStackedBarDataFromExcel = async (filePath = "/DB_HCP.xlsx", milieu = null) => {
  try {
    // Lire le fichier depuis le dossier public
    const response = await fetch(filePath);
    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // Prendre la première feuille
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // Convertir en JSON
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });

    if (!rows || rows.length === 0) {
      console.warn("Aucune donnée trouvée dans le fichier Excel");
      return null;
    }

    const columns = Object.keys(rows[0] || {});
    console.log("📊 Colonnes disponibles pour StackedBarChart:", columns);

    // Chercher les colonnes de population active par sexe
    const searchColumns = (patterns) => {
      return columns.find((col) => {
        const c = col.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return patterns.some((pattern) => c.includes(pattern));
      });
    };

    // Colonnes potentielles pour les données par sexe
    const popActiveFemmesColumn = searchColumns([
      "population active femmes",
      "pop active femmes",
      "population active f",
      "actif femmes",
    ]);

    const popActiveHommesColumn = searchColumns([
      "population active hommes",
      "pop active hommes",
      "population active h",
      "actif hommes",
    ]);

    const popAgeFemmesColumn = searchColumns([
      "population en age d'activite femmes",
      "population en age activite femmes",
      "age activite femmes",
      "en age d'activite f",
    ]);

    const popAgeHommesColumn = searchColumns([
      "population en age d'activite hommes",
      "population en age activite hommes",
      "age activite hommes",
      "en age d'activite h",
    ]);

    const popInactiveFemmesColumn = searchColumns([
      "population inactive femmes",
      "pop inactive femmes",
      "inactive femmes",
      "population inactive f",
    ]);

    const popInactiveHommesColumn = searchColumns([
      "population inactive hommes",
      "pop inactive hommes",
      "inactive hommes",
      "population inactive h",
    ]);

    console.log("📊 Colonnes trouvées pour StackedBarChart:", {
      popActiveFemmesColumn,
      popActiveHommesColumn,
      popAgeFemmesColumn,
      popAgeHommesColumn,
      popInactiveFemmesColumn,
      popInactiveHommesColumn,
    });

    // Si les colonnes ne sont pas trouvées, utiliser les valeurs par défaut (mock data)
    if (!popActiveFemmesColumn || !popActiveHommesColumn) {
      console.warn("Colonnes de population active par sexe non trouvées, utilisation des données par défaut");
      return null;
    }

    // Filtrer les lignes par milieu si spécifié
    const groupColumn = columns.find(
      (col) =>
        col.toLowerCase().includes("milieu") ||
        col.toLowerCase().includes("category") ||
        col.toLowerCase().includes("groupe")
    );

    let filteredRows = rows;
    if (milieu && groupColumn) {
      filteredRows = rows.filter((row) => {
        const rowMilieu = String(row[groupColumn] || "").trim();
        return rowMilieu === milieu || rowMilieu.toLowerCase() === milieu.toLowerCase();
      });
    }

    // Prendre la dernière ligne (données les plus récentes) ou calculer les moyennes
    const getValue = (raw) => {
      if (raw === null || raw === undefined) return null;
      let cleaned = String(raw).trim();
      cleaned = cleaned.replace(/\s/g, "");
      cleaned = cleaned.replace(",", ".");
      const value = Number(cleaned);
      return Number.isNaN(value) ? null : value;
    };

    // Calculer les pourcentages pour chaque catégorie
    const calculatePercentages = (femmesVal, hommesVal) => {
      const femmes = getValue(femmesVal);
      const hommes = getValue(hommesVal);
      if (femmes === null || hommes === null) return null;
      const total = femmes + hommes;
      if (total === 0) return { femmes: 0, hommes: 0 };
      return {
        femmes: (femmes / total) * 100,
        hommes: (hommes / total) * 100,
      };
    };

    // Prendre la dernière ligne valide avec toutes les données
    let lastRow = null;
    for (let i = filteredRows.length - 1; i >= 0; i--) {
      const row = filteredRows[i];
      if (
        row[popActiveFemmesColumn] &&
        row[popActiveHommesColumn] &&
        (!popAgeFemmesColumn || row[popAgeFemmesColumn]) &&
        (!popAgeHommesColumn || row[popAgeHommesColumn])
      ) {
        lastRow = row;
        break;
      }
    }

    if (!lastRow) {
      console.warn("Aucune ligne valide trouvée pour StackedBarChart");
      return null;
    }

    // Calculer les données pour chaque catégorie
    const data = [];

    // Population active
    const popActivePct = calculatePercentages(
      lastRow[popActiveFemmesColumn],
      lastRow[popActiveHommesColumn]
    );
    if (popActivePct) {
      data.push({
        category: "Population active",
        Femmes: parseFloat(popActivePct.femmes.toFixed(2)),
        Hommes: parseFloat(popActivePct.hommes.toFixed(2)),
      });
    }

    // Population en âge d'activité
    if (popAgeFemmesColumn && popAgeHommesColumn) {
      const popAgePct = calculatePercentages(
        lastRow[popAgeFemmesColumn],
        lastRow[popAgeHommesColumn]
      );
      if (popAgePct) {
        data.push({
          category: "Population en âge d'activité",
          Femmes: parseFloat(popAgePct.femmes.toFixed(2)),
          Hommes: parseFloat(popAgePct.hommes.toFixed(2)),
        });
      }
    }

    // Population inactive
    if (popInactiveFemmesColumn && popInactiveHommesColumn) {
      const popInactivePct = calculatePercentages(
        lastRow[popInactiveFemmesColumn],
        lastRow[popInactiveHommesColumn]
      );
      if (popInactivePct) {
        data.push({
          category: "Population inactive",
          Femmes: parseFloat(popInactivePct.femmes.toFixed(2)),
          Hommes: parseFloat(popInactivePct.hommes.toFixed(2)),
        });
      }
    }

    console.log("📊 Données StackedBarChart transformées:", data);
    return data.length > 0 ? data : null;
  } catch (error) {
    console.error("Erreur lors de la lecture des données StackedBarChart Excel:", error);
    return null;
  }
};

