import { useState, useEffect, useMemo } from "react";
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  PointElement,
  LineElement,
  Title,
  Tooltip,
  Legend,
  Filler,
} from "chart.js";
import { Line } from "react-chartjs-2";
import { useTheme } from "@mui/material";
import { Box, FormControl, InputLabel, MenuItem, Select } from "@mui/material";
import { tokens } from "../theme";
import { mockLineData } from "../data/mockData";
import { getLineDataFromExcel } from "../data/readExcelData";

// Enregistrer les composants Chart.js
ChartJS.register(
  CategoryScale,
  LinearScale,
  PointElement,
  LineElement,
  Title,
  Tooltip,
  Legend,
  Filler
);

// Plugin personnalisé pour afficher les valeurs sur les points
const datalabelsPlugin = {
  id: "datalabels",
  afterDatasetsDraw: (chart) => {
    const ctx = chart.ctx;
    chart.data.datasets.forEach((dataset, datasetIndex) => {
      const meta = chart.getDatasetMeta(datasetIndex);
      meta.data.forEach((point, index) => {
        const value = dataset.data[index];
        if (value !== null && value !== undefined) {
          const x = point.x;
          const y = point.y;
          const label = `${value.toFixed(1)} %`;
          
          ctx.save();
          // Utiliser la couleur de la ligne pour le texte
          ctx.fillStyle = dataset.borderColor || "#fff";
          ctx.font = `bold ${11}px Arial`;
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          // Afficher le texte au-dessus du point avec un petit décalage
          ctx.fillText(label, x, y - 10);
          ctx.restore();
        }
      });
    });
  },
};

ChartJS.register(datalabelsPlugin);

const LineChart = ({ isCustomLineColors = false, isDashboard = false, milieu = null }) => {
  const theme = useTheme();
  const colors = tokens(theme.palette.mode);
  const [excelData, setExcelData] = useState(mockLineData);
  const [isLoading, setIsLoading] = useState(true);
  const [selectedMilieu, setSelectedMilieu] = useState(milieu || "National");
  
  // Utiliser le milieu passé en prop ou l'état local
  const currentMilieu = milieu || selectedMilieu;

  useEffect(() => {
    // Charger les données depuis le fichier Excel
    const loadExcelData = async () => {
      try {
        setIsLoading(true);
        const data = await getLineDataFromExcel("/DB_HCP.xlsx", currentMilieu);
        if (data && data.length > 0) {
          setExcelData(data);
          console.log("📊 Données Excel chargées avec succès:", data);
          console.log("📊 Données Excel (format JSON):", JSON.stringify(data, null, 2));
        } else {
          console.warn("Aucune donnée trouvée dans le fichier Excel, utilisation des données mock");
          setExcelData(mockLineData);
        }
      } catch (error) {
        console.error("Erreur lors du chargement des données Excel:", error);
        setExcelData(mockLineData); // Fallback vers mockData en cas d'erreur
      } finally {
        setIsLoading(false);
      }
    };

    loadExcelData();
  }, [currentMilieu]);

  // Transformer les données au format Chart.js
  const chartData = useMemo(() => {
    if (!excelData || excelData.length === 0) {
      return {
        labels: [],
        datasets: [],
      };
    }

    // Extraire toutes les années uniques (labels pour l'axe X)
    const allYears = new Set();
    excelData.forEach((series) => {
      series.data.forEach((point) => {
        allYears.add(point.x);
      });
    });
    const labels = Array.from(allYears).sort((a, b) => Number(a) - Number(b));

    // Créer les datasets pour chaque série
    const datasets = excelData.map((series) => ({
      label: series.id,
      data: labels.map((year) => {
        const point = series.data.find((p) => p.x === year);
        return point ? point.y * 100 : null; // Multiplier par 100 pour convertir en pourcentage
      }),
      borderColor: series.color || colors.blueAccent[500],
      backgroundColor: series.color ? `${series.color}20` : `${colors.blueAccent[500]}20`, // Opacité 20%
      pointBackgroundColor: series.color || colors.blueAccent[500],
      // pointBorderColor: colors.primary[500],
      pointBorderWidth: 2,
      pointRadius: 6,
      pointHoverRadius: 8,
      tension: 0.4, // Courbe lisse
      fill: false,
    }));

    const chartDataResult = {
      labels,
      datasets,
    };

    console.log("📈 Données transformées pour Chart.js:", chartDataResult);
    console.log("📈 Labels (années):", labels);
    console.log("📈 Datasets:", datasets);

    return chartDataResult;
  }, [excelData, colors]);

  // Options du graphique
  const options = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: {
        position: isDashboard ? "top" : "right",
        labels: {
          color: colors.grey[100],
          usePointStyle: true,
          padding: 15,
          font: {
            size: 12,
          },
        },
      },
      title: {
        display: false,
      },
      tooltip: {
        backgroundColor: colors.primary[500],
        titleColor: colors.grey[100],
        bodyColor: colors.grey[100],
        borderColor: colors.grey[100],
        borderWidth: 1,
        callbacks: {
          label: function (context) {
            return `${context.dataset.label}: ${context.parsed.y?.toFixed(1)}%`;
          },
        },
      },
    },
    scales: {
      x: {
        title: {
          display: !isDashboard,
          text: "Année",
          color: colors.grey[100],
          font: {
            size: 14,
            weight: "bold",
          },
        },
        ticks: {
          color: colors.grey[100],
          font: {
            size: 11,
          },
        },
        grid: {
          display: false,
        },
      },
      y: {
        title: {
          display: !isDashboard,
          text: "Taux d'activité (%)",
          color: colors.grey[100],
          font: {
            size: 14,
            weight: "bold",
          },
        },
        ticks: {
          display: false, // Masquer les nombres sur l'axe Y
        },
        grid: {
          display: false,
          color: colors.grey[800],
        },
        beginAtZero: false,
      },
    },
  };

  if (isLoading) {
    return (
      <div style={{ color: colors.grey[100], height: "100%", display: "flex", alignItems: "center", justifyContent: "center" }}>
        Chargement des données...
      </div>
    );
  }

  return (
    <Box sx={{ height: "100%", width: "100%", display: "flex", flexDirection: "column" }}>
      {/* Filtre par milieu - affiché seulement si pas de prop milieu et pas en mode dashboard */}
      {!isDashboard && !milieu && (
        <Box sx={{ mb: 2, display: "flex", justifyContent: "flex-end" }}>
          <FormControl sx={{ minWidth: 200 }}>
            <InputLabel id="milieu-select-label" sx={{ color: colors.grey[100] }}>
              Milieu
            </InputLabel>
            <Select
              labelId="milieu-select-label"
              id="milieu-select"
              value={selectedMilieu}
              label="Milieu"
              onChange={(e) => setSelectedMilieu(e.target.value)}
              sx={{
                color: colors.grey[100],
                backgroundColor: colors.primary[400],
                "& .MuiOutlinedInput-notchedOutline": {
                  borderColor: colors.grey[100],
                },
                "&:hover .MuiOutlinedInput-notchedOutline": {
                  borderColor: colors.greenAccent[500],
                },
                "& .MuiSvgIcon-root": {
                  color: colors.grey[100],
                },
              }}
            >
              <MenuItem value="Urbain">Urbain</MenuItem>
              <MenuItem value="Rural">Rural</MenuItem>
              <MenuItem value="National">National</MenuItem>
            </Select>
          </FormControl>
        </Box>
      )}
      {/* Graphique */}
      <Box sx={{ flex: 1, position: "relative" }}>
        <Line data={chartData} options={options} />
      </Box>
    </Box>
  );
};

export default LineChart;
