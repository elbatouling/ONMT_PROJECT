import { useState, useEffect } from "react";
import { useTheme } from "@mui/material";
import { ResponsiveBar } from "@nivo/bar";
import { tokens } from "../theme";
import { getStackedBarDataFromExcel } from "../data/readExcelData";

// Données par défaut (mock data)
const defaultStackedBarData = [
  {
    category: "Population active",
    Femmes: 22.10,
    Hommes: 77.90,
  },
  {
    category: "Population en âge d'activité",
    Femmes: 50.68,
    Hommes: 49.32,
  },
  {
    category: "Population inactive",
    Femmes: 72.86,
    Hommes: 27.14,
  },
];

const ProgressCircleActive = ({ isDashboard = false, milieu = null }) => {
  const theme = useTheme();
  const colors = tokens(theme.palette.mode);
  const [data, setData] = useState(defaultStackedBarData);
  const [isLoading, setIsLoading] = useState(true);

  useEffect(() => {
    const loadExcelData = async () => {
      try {
        setIsLoading(true);
        const excelData = await getStackedBarDataFromExcel("/DB_HCP.xlsx", milieu);
        setData(excelData || defaultStackedBarData);
      } catch (error) {
        console.error("Erreur chargement Excel :", error);
        setData(defaultStackedBarData);
      } finally {
        setIsLoading(false);
      }
    };

    loadExcelData();
  }, [milieu]);

  if (isLoading) {
    return (
      <div
        style={{
          color: colors.grey[100],
          height: "100%",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
        }}
      >
        Chargement des données...
      </div>
    );
  }

  return (
    <ResponsiveBar
      data={data}
      keys={["Femmes", "Hommes"]}
      indexBy="category"
      margin={{ top: 80, right: 130, bottom: 60, left: 80 }}
      padding={0.3}
      groupMode="stacked"
      colors={["#ffb3d1", "#87ceeb"]}
      valueScale={{ type: "linear", min: 0, max: 100 }}
      indexScale={{ type: "band", round: true }}

      /* ❌ Désactivation des labels par défaut */
      enableLabel={false}

      axisBottom={{
        legend: isDashboard ? undefined : "Catégories",
        legendPosition: "middle",
        legendOffset: 40,
      }}
      axisLeft={{
        legend: "Pourcentage (%)",
        legendPosition: "middle",
        legendOffset: -60,
        format: (value) => `${value}%`,
      }}

      enableGridX={false}
      enableGridY={true}

      theme={{
        axis: {
          ticks: { text: { fill: colors.grey[100] } },
          legend: { text: { fill: colors.grey[100] } },
        },
        legends: {
          text: { fill: colors.grey[100] },
        },
        grid: {
          line: {
            stroke: colors.grey[800],
            strokeWidth: 1,
          },
        },
      }}

      /* ✅ Labels personnalisés à l'intérieur des barres avec symbole % */
      layers={[
        "grid",
        "axes",
        "bars",
        ({ bars }) =>
          bars.map((bar) => {
            // Afficher le label seulement si la valeur est suffisamment grande (> 5%)
            const shouldShowLabel = bar.height > 20;
            return shouldShowLabel ? (
              <text
                key={`${bar.id}-${bar.indexValue}`}
                x={bar.x + bar.width / 2}
                y={bar.y + bar.height / 2}
                textAnchor="middle"
                dominantBaseline="central"
                style={{
                  fill: bar.value > 50 ? "#ffffff" : colors.grey[900],
                  fontSize: 12,
                  fontWeight: 600,
                }}
              >
                {bar.value.toFixed(2)}%
              </text>
            ) : null;
          }),
        "markers",
        "legends",
      ]}

      legends={[
        {
          dataFrom: "keys",
          anchor: "top",
          direction: "row",
          translateY: -50,
          itemsSpacing: 40,
          itemWidth: 100,
          itemHeight: 20,
          symbolSize: 15,
        },
      ]}
    />
  );
};

export default ProgressCircleActive;
