import { useState, useEffect } from "react";
import { useTheme } from "@mui/material";
import { ResponsiveBar } from "@nivo/bar";
import { tokens } from "../theme";
import { mockBarData } from "../data/mockData";
import { getBarDataFromExcel } from "../data/readExcelData";

const BarChart = ({ isDashboard = false, milieu = null }) => {
  const theme = useTheme();
  const colors = tokens(theme.palette.mode);
  const [data, setData] = useState(mockBarData);
  const [isLoading, setIsLoading] = useState(true);

  useEffect(() => {
    // Charger les données depuis le fichier Excel
    const loadExcelData = async () => {
      try {
        setIsLoading(true);
        const excelData = await getBarDataFromExcel("/DB_HCP.xlsx", milieu);
        if (excelData && excelData.length > 0) {
          setData(excelData);
          console.log("📊 Données Excel BarChart chargées avec succès:", excelData);
        } else {
          console.warn("Aucune donnée trouvée dans le fichier Excel, utilisation des données mock");
          setData(mockBarData);
        }
      } catch (error) {
        console.error("Erreur lors du chargement des données Excel:", error);
        setData(mockBarData); // Fallback vers mockData en cas d'erreur
      } finally {
        setIsLoading(false);
      }
    };

    loadExcelData();
  }, [milieu]);

  if (isLoading) {
    return (
      <div style={{ color: colors.grey[100], height: "100%", display: "flex", alignItems: "center", justifyContent: "center" }}>
        Chargement des données...
      </div>
    );
  }

  return (
    <ResponsiveBar
      data={data}
      theme={{
        // added
        axis: {
          domain: {
            line: {
              stroke: colors.grey[100],
            },
          },
          legend: {
            text: {
              fill: colors.grey[100],
            },
          },
          ticks: {
            line: {
              stroke: colors.grey[100],
              strokeWidth: 1,
            },
            text: {
              fill: colors.grey[100],
            },
          },
        },
        legends: {
          text: {
            fill: colors.grey[100],
          },
        },
      }}
      keys={["Population active", "Population en âge d'activité"]}
      indexBy="année"
      margin={{ top: 80, right: 130, bottom: 60, left: 80 }}
      padding={0.3}
      groupMode="grouped"
      valueScale={{ type: "linear" }}
      indexScale={{ type: "band", round: true }}
      colors={[colors.greenAccent[600], colors.blueAccent[300]]}
      borderColor={{
        from: "color",
        modifiers: [["darker", 1.2]],
      }}
      borderWidth={1}
      axisTop={null}
      axisRight={null}
      axisBottom={{
        tickSize: 5,
        tickPadding: 5,
        tickRotation: 0,
        legend: isDashboard ? undefined : "Année",
        legendPosition: "middle",
        legendOffset: 40,
      }}
      // axisLeft={{
      //   tickSize: 5,
      //   tickPadding: 5,
      //   tickRotation: 0,
      //   legend: isDashboard ? undefined : "Population (en milliers)",
      //   legendPosition: "middle",
      //   legendOffset: -50,
      // }}
      axisLeft={null} 
      
      enableLabel={true}
      enableGridX={false}  // Supprime la grille verticale
      enableGridY={false}  // Supprime la grille horizontale
      labelSkipWidth={0}
      labelSkipHeight={0}
      labelTextColor={{
        from: "color",
        modifiers: [["darker", 1.6]],
      }}
      label={(d) => `${Math.round(d.value)}`}
      // je veut afficher ces labels à l'extérieur des barres
      // labelPosition="outside"
      layers={[
    "grid",
    "axes",
    "bars",
    ({ bars, xScale, yScale }) =>
      bars.map((bar, i) => (
        <text
          key={i}
          x={bar.x + bar.width / 2}
          y={bar.y - 5} // décalage au-dessus de la barre
          textAnchor="middle"
          dominantBaseline="middle"
          style={{
            fill: colors.grey[100],
            fontSize: 12,
            fontWeight: 600,
          }}
        >
          {Math.round(bar.value)}
        </text>
      )),
    "markers",
    "legends",
  ]}
      legends={[
        {
          dataFrom: "keys",
          anchor: "top",
          direction: "row",
          justify: false,
          translateX: 0,
          translateY: -50,
          itemsSpacing: 40,
          itemWidth: 150,
          itemHeight: 20,
          itemDirection: "left-to-right",
          itemOpacity: 0.85,
          symbolSize: 20,
          effects: [
            {
              on: "hover",
              style: {
                itemOpacity: 1,
              },
            },
          ],
        },
      ]}
      role="application"
      barAriaLabel={function (e) {
        return e.id + ": " + e.formattedValue + " in country: " + e.indexValue;
      }}
    />
  );
};

export default BarChart;
