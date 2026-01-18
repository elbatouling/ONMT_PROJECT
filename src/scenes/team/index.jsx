import { useState, useEffect } from "react";
import { Box, Button, IconButton, Typography, useTheme, MenuItem, Select, FormControl, InputLabel } from "@mui/material";
import { tokens } from "../../theme";
import { mockTransactions } from "../../data/mockData";
import DownloadOutlinedIcon from "@mui/icons-material/DownloadOutlined";
import EmailIcon from "@mui/icons-material/Email";
import PointOfSaleIcon from "@mui/icons-material/PointOfSale";
import PersonAddIcon from "@mui/icons-material/PersonAdd";
import TrafficIcon from "@mui/icons-material/Traffic";
import Header from "../../components/Header";
import LineChart from "../../components/LineChartActivite";
import GeographyChart from "../../components/GeographyChart";
import BarChart from "../../components/BarChartActivite";
import StatBox from "../../components/StatBox";
import ProgressCircle from "../../components/ProgressCircle";
import GroupsIcon from "@mui/icons-material/Groups";
import WorkOffIcon from "@mui/icons-material/WorkOff";
import WorkIcon from "@mui/icons-material/Work";
import PersonSearchIcon from "@mui/icons-material/PersonSearch";
import { getDashboardStatsFromExcel } from "../../data/readExcelData";


const Dashboard = () => {
  const theme = useTheme();
  const colors = tokens(theme.palette.mode);
  
  // État pour le filtre milieu
  const [selectedMilieu, setSelectedMilieu] = useState("National");
  
  // État pour les statistiques
  const [stats, setStats] = useState({
    populationActive: 0,
    tauxChomage: 0,
    populationOccupee: 0,
    demandeursEmploi: 0,
  });
  const [isLoadingStats, setIsLoadingStats] = useState(true);

  useEffect(() => {
    // Charger les statistiques depuis le fichier Excel
    const loadStats = async () => {
      try {
        setIsLoadingStats(true);
        const data = await getDashboardStatsFromExcel("/DB_HCP.xlsx", null, selectedMilieu);
        if (data) {
          setStats({
            populationActive: data.populationActive || 0,
            tauxChomage: data.tauxChomage || 0,
            populationOccupee: data.populationOccupee || 0,
            demandeursEmploi: data.demandeursEmploi || 0,
          });
        }
      } catch (error) {
        console.error("Erreur lors du chargement des statistiques:", error);
      } finally {
        setIsLoadingStats(false);
      }
    };

    loadStats();
  }, [selectedMilieu]);

  return (
    <Box m="20px">
      {/* HEADER */}
      <Box display="flex" justifyContent="space-between" alignItems="center" mb="20px">
        <Header title="ACTIVITÉ" />

        <Box display="flex" gap="20px" alignItems="center">
          {/* Filtre par milieu */}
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

          {/* <Button
            sx={{
              backgroundColor: colors.blueAccent[700],
              color: colors.grey[100],
              fontSize: "14px",
              fontWeight: "bold",
              padding: "10px 20px",
            }}
          >
            <DownloadOutlinedIcon sx={{ mr: "10px" }} />
            Télécharger les rapports
          </Button> */}
        </Box>
      </Box>

      {/* GRID & CHARTS */}
      <Box
        display="grid"
        gridTemplateColumns="repeat(12, 1fr)"
        gridAutoRows="140px"
        gap="20px"
      >
        {/* ROW 1 */}
        <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          <StatBox
            title={isLoadingStats ? "..." : stats.populationActive.toLocaleString('fr-FR')}
            subtitle="National"
            progress="0.14"
            increase="14 %"
            icon={
              <GroupsIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
        <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          <StatBox
            title={isLoadingStats ? "..." : `${stats.tauxChomage.toFixed(1)}%`}
            subtitle="Femmes"
            progress="0.11"
            increase="11,3 %"
            icon={
              <WorkOffIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
        <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          <StatBox
            title={isLoadingStats ? "..." : stats.populationOccupee.toLocaleString('fr-FR')}
            subtitle="jeunes 15-24"
            progress="0.05"
            increase="5 %"
            icon={
              <WorkIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
        
        <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          
          <StatBox
            title={isLoadingStats ? "..." : stats.demandeursEmploi.toLocaleString('fr-FR')}
            subtitle="Diplômes supérieurs"
            progress="0.43"
            increase="43 %"
            icon={
              <PersonSearchIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
        <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          
          <StatBox
            title={isLoadingStats ? "..." : stats.demandeursEmploi.toLocaleString('fr-FR')}
            subtitle="Diplômes moyens"
            progress="0.43"
            increase="43 %"
            icon={
              <PersonSearchIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
       <Box
          gridColumn="span 2"
          backgroundColor={colors.primary[400]}
          display="flex"
          alignItems="center"
          justifyContent="center"
        >
          
          <StatBox
            title={isLoadingStats ? "..." : stats.demandeursEmploi.toLocaleString('fr-FR')}
            subtitle="Sans diplôme"
            progress="0.43"
            increase="43 %"
            icon={
              <PersonSearchIcon
                sx={{ color: colors.greenAccent[600], fontSize: "26px" }}
              />
            }
          />
        </Box>
        {/* ROW 2 */}
        <Box
          gridColumn="span 8"
          gridRow="span 2"
          backgroundColor={colors.primary[400]}
        >
          <Box
            mt="25px"
            p="0 30px"
            display="flex "
            justifyContent="space-between"
            alignItems="center"
          >
            <Box>
              <Typography
                variant="h5"
                fontWeight="600"
                color={colors.grey[100]}
              >
                Taux d'activité selon le sexe
              </Typography>
              <Typography
                variant="h3"
                fontWeight="bold"
                color={colors.greenAccent[500]}
              >
                {/* $59,342.32 */}
              </Typography>
            </Box>
            <Box>
              <IconButton>
                <DownloadOutlinedIcon
                  sx={{ fontSize: "26px", color: colors.greenAccent[500] }}
                />
              </IconButton>
            </Box>
          </Box>
          <Box height="250px" m="-20px 0 0 0">
            <LineChart isDashboard={true} milieu={selectedMilieu} />
          </Box>
        </Box>
        <Box
          gridColumn="span 4"
          gridRow="span 2"
          backgroundColor={colors.primary[400]}
          overflow="auto"
        >
          <Box
            display="flex"
            justifyContent="space-between"
            alignItems="center"
            borderBottom={`4px solid ${colors.primary[500]}`}
            colors={colors.grey[100]}
            p="15px"
          >
            <Typography color={colors.grey[100]} variant="h5" fontWeight="600">
              Dernières publications de l’observatoire.
            </Typography>
          </Box>
          {mockTransactions.map((transaction, i) => (
            <Box
              key={`${transaction.txId}-${i}`}
              display="flex"
              justifyContent="space-between"
              alignItems="center"
              borderBottom={`4px solid ${colors.primary[500]}`}
              p="15px"
            >
              <Box>
                <Typography
                  color={colors.greenAccent[500]}
                  variant="h5"
                  fontWeight="600"
                >
                  {transaction.txId}
                </Typography>
                <Typography color={colors.grey[100]}>
                  {transaction.user}
                </Typography>
              </Box>
              <Box color={colors.grey[100]}>{transaction.date}</Box>
              <Box
                backgroundColor={colors.greenAccent[500]}
                p="5px 10px"
                borderRadius="4px"
              >
                ${transaction.cost}
              </Box>
            </Box>
          ))}
        </Box>

        {/* ROW 3 */}
        <Box
          gridColumn="span 6"
          gridRow="span 2"
          backgroundColor={colors.primary[400]}
          p="30px"
        >
          <Typography variant="h5" fontWeight="600">
            Population active selon le sexe
          </Typography>
          <Box
            display="flex"
            flexDirection="column"
            alignItems="center"
            mt="25px"
          >
            <ProgressCircle size="125" />
            <Typography
              variant="h5"
              color={colors.greenAccent[500]}
              sx={{ mt: "15px" }}
            >
              $48,352 revenue generated
            </Typography>
            {/* <Typography>Includes extra misc expenditures and costs</Typography> */}
          </Box>
        </Box>
        <Box
          gridColumn="span 6"
          gridRow="span 2"
          backgroundColor={colors.primary[400]}
        >
          <Typography
            variant="h5"
            fontWeight="600"
            sx={{ padding: "30px 30px 0 30px" }}
          >
            Évolution de la population active
          </Typography>
          <Box height="250px" mt="-20px">
            <BarChart isDashboard={true} milieu={selectedMilieu} />
          </Box>
        </Box>
        <Box
          gridColumn="span 4"
          gridRow="span 2"
          backgroundColor={colors.primary[400]}
          padding="30px"
        >
          <Typography
            variant="h5"
            fontWeight="600"
            sx={{ marginBottom: "15px" }}
          >
            Taux d’activité par région
          </Typography>
          <Box height="200px">
            <GeographyChart isDashboard={true} />
          </Box>
        </Box>
      </Box>
    </Box>
  );
};

export default Dashboard;
