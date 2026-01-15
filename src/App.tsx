import React, { useState, useEffect } from "react";
import {
  useMsal,
  AuthenticatedTemplate,
  UnauthenticatedTemplate,
} from "@azure/msal-react";
import { InteractionStatus } from "@azure/msal-browser";
import { loginRequest } from "./authConfig";
import {
  Box,
  Button,
  Card,
  CardContent,
  Grid,
  TextField,
  Typography,
  Container,
  Dialog,
  DialogTitle,
  DialogContent,
  DialogActions,
  Chip,
  CircularProgress,
  Divider,
  Stack,
} from "@mui/material";
import CheckCircleIcon from "@mui/icons-material/CheckCircle";
import ErrorIcon from "@mui/icons-material/Error";
import InfoIcon from "@mui/icons-material/Info";
import PersonIcon from "@mui/icons-material/Person";
import LocationOnIcon from "@mui/icons-material/LocationOn";
import AccessTimeIcon from "@mui/icons-material/AccessTime";
import ArrowBackIcon from "@mui/icons-material/ArrowBack";

const SITE_ID = "7326241b-3ff0-4513-ad18-64cfa81e1a60";
const LIST_ID = "4016477b-0fdf-4f68-b81b-79e296cb478d";

const colors = {
  brageRed: "#DA0D2B",
  brageDarkBlue: "#00002B",
  white: "#FFFFFF",
  gray: "#F5F5F5",
  textGray: "#666666",
  darkBackground: "#1a1a1a",
  success: "#4caf50",
};

interface Activity {
  name: string;
  image: string;
  description: string;
  detailedInfo: string;
  color: string;
  time: string;
  location: string;
  maxSpots: number | null;
  responsible: {
    name: string;
    phone?: string;
  };
  requirements?: string;
  extraInfo?: string[];
}

interface NotificationModal {
  open: boolean;
  type: "success" | "error" | "info";
  title: string;
  message: string;
}

export default function App() {
  const { instance, inProgress } = useMsal();
  const [phone, setPhone] = useState("");
  const [phoneLoaded, setPhoneLoaded] = useState(false);
  const [selectedActivity, setSelectedActivity] = useState<Activity | null>(
    null
  );
  const [openModal, setOpenModal] = useState(false);
  const [viewOnlyMode, setViewOnlyMode] = useState(false);
  const [registrations, setRegistrations] = useState<{ [key: string]: number }>(
    {}
  );
  const [userRegisteredActivity, setUserRegisteredActivity] = useState<
    string | null
  >(null);
  const [loadingSpots, setLoadingSpots] = useState(true);
  const [loadingPhone, setLoadingPhone] = useState(false);
  const [notification, setNotification] = useState<NotificationModal>({
    open: false,
    type: "info",
    title: "",
    message: "",
  });

  // 🔹 AUTOMATISK LOGIN
  useEffect(() => {
    const account = instance.getActiveAccount();
    if (!account && inProgress === InteractionStatus.None) {
      console.log("🔐 No active account, redirecting to login...");
      instance.loginRedirect(loginRequest);
    }
  }, [instance, inProgress]);

  // 🔹 ROBUST TOKEN ACQUISITION
  const acquireToken = async () => {
    const account = instance.getActiveAccount();

    if (!account) {
      console.error("❌ No active account");
      throw new Error("No active account");
    }

    try {
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account,
      });
      return response.accessToken;
    } catch (error: any) {
      console.warn("⚠️ Silent token acquisition failed:", error.errorCode);

      if (
        error.errorCode === "interaction_required" ||
        error.errorCode === "consent_required" ||
        error.errorCode === "login_required"
      ) {
        console.log("🔄 Triggering interactive login...");
        await instance.acquireTokenRedirect(loginRequest);
        return null;
      }

      throw error;
    }
  };

  const activities: Activity[] = [
    {
      name: "Badstu",
      image:
        "https://images.unsplash.com/photo-1583416750470-965b2707b355?w=800&q=80",
      description: "Svett deg klar til festen!",
      detailedInfo:
        "Vi har to tilgjengelige badstuer som er åpen fra klokken 16 til 17. De ligger innerst i Puddefjorden rett ved Moxy hotellet.",
      color: colors.brageDarkBlue,
      time: "16:00 - 17:00",
      location: "Puddefjorden ved Moxy",
      maxSpots: 24,
      responsible: { name: "Martin Sundal Aandahl" },
      extraInfo: [
        "To badstuer med plass til 12 personer hver",
        "Håndklær tilgjengelig på hotellrom",
        "Dusj- og omkledningsmuligheter på Moxy",
      ],
    },
    {
      name: "Løpegruppe",
      image:
        "https://images.unsplash.com/photo-1552674605-db6ffd4facb5?w=800&q=80",
      description: "Ta deg en rolig runde med en likesinnet kollega!",
      detailedInfo:
        "Vi tilbyr en rolig runde rundt Store Lungegårdsvann i «alle skal med» tempo! Noen er alltid en ivrig løper, andre finner joggeskoene frem en gang i skuddåret.",
      color: colors.brageDarkBlue,
      time: "15:30 - 18:30",
      location: "Start ved Moxy",
      maxSpots: null,
      responsible: { name: "Inger Søndervik" },
      extraInfo: [
        "Rolig tempo - alle nivåer velkommen",
        "Rute: Rundt Store Lungegårdsvann",
      ],
    },
    {
      name: "Yoga",
      image:
        "https://images.unsplash.com/photo-1544367567-0f2fcb009e0b?w=800&q=80",
      description: "Finn din indre ro før det braker løs på festmiddagen!",
      detailedInfo:
        "Vi har leid inn en instruktør! Yoga forsøker å skape balanse mellom kropp og sjel. Et system for fysisk, mental og åndelig mosjon.",
      color: colors.brageDarkBlue,
      time: "15:30 - 18:30",
      location: "Moxy hotellet",
      maxSpots: 12,
      responsible: { name: "Anne Helen Birkeland" },
      requirements:
        "Behagelige, tøyelige klær som gir god bevegelsesfrihet. Ta med sokker og en ekstra genser eller jakke til avspenningen for ikke å bli kald. Det er greit at klærne ikke strammer, glir ned eller er i veien når man bøyer og strekker seg.",
      extraInfo: [
        "Profesjonell instruktør",
        "Egnet for alle nivåer",
        "Eget lokale på hotellet",
      ],
    },
    {
      name: "Gå-gruppe",
      image:
        "https://images.unsplash.com/photo-1501555088652-021faa106b9b?w=800&q=80",
      description: "For dem som liker å flytte på beina på rolig vis",
      detailedInfo:
        "Har du gått over «småpudden» noen gang? Solheimsviken er utgangspunktet for flere fine rusleturer.",
      color: colors.brageDarkBlue,
      time: "15:30 - 18:30",
      location: "Start ved Moxy",
      maxSpots: null,
      responsible: { name: "Linn Morland" },
      extraInfo: [
        "Avslappet tempo",
        "Mulighet for god prat underveis",
        "Tid til å besøke loungen etterpå",
      ],
    },
    {
      name: "Lounge på Moxy",
      image:
        "https://images.unsplash.com/photo-1555396273-367ea4eb4db5?w=800&q=80",
      description: "Ta deg noe å spise og prat med en god kollega",
      detailedInfo:
        "Vi tilbyr en lounge med mat og drikke på Moxy hotellet. Den er åpen for alle Kick Off deltakere.",
      color: colors.brageDarkBlue,
      time: "15:30 - 18:30",
      location: "Moxy hotellet",
      maxSpots: null,
      responsible: { name: "Ingen påmelding nødvendig" },
      extraInfo: ["Mat og drikke tilgjengelig", "Åpent for alle deltakere"],
    },
  ];

  // 🔹 HENT REGISTRERINGER MED ROBUST ERROR HANDLING
  useEffect(() => {
    const fetchRegistrations = async () => {
      if (inProgress !== InteractionStatus.None) {
        console.log("⏳ MSAL initialization in progress...");
        return;
      }

      const account = instance.getActiveAccount();
      if (!account) {
        console.log("⚠️ No active account for fetching registrations");
        setLoadingSpots(false);
        return;
      }

      try {
        console.log("📊 Fetching registrations...");
        const token = await acquireToken();

        if (!token) {
          return;
        }

        const response = await fetch(
          `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
          { headers: { Authorization: `Bearer ${token}` } }
        );

        if (!response.ok) {
          throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        }

        const data = await response.json();
        const counts: { [key: string]: number } = {
          Badstu: 0,
          Løpegruppe: 0,
          Yoga: 0,
          "Gå-gruppe": 0,
          "Lounge på Moxy": 0,
        };
        let userActivity: string | null = null;

        data.value.forEach((item: any) => {
          const title = item.fields.Title;
          counts[title] = (counts[title] || 0) + 1;

          if (item.fields.Email === account.username) {
            userActivity = title;
          }
        });

        console.log("✅ Registrations fetched:", counts);
        setRegistrations(counts);
        setUserRegisteredActivity(userActivity);
      } catch (error: any) {
        console.error("❌ Error fetching registrations:", error);
      } finally {
        setLoadingSpots(false);
      }
    };

    fetchRegistrations();
  }, [instance, inProgress]);

  // 🔹 HENT TELEFONNUMMER MED ERROR HANDLING
  useEffect(() => {
    if (openModal && !phoneLoaded && !viewOnlyMode) {
      const fetchUserPhone = async () => {
        const account = instance.getActiveAccount();
        if (!account) return;

        setLoadingPhone(true);
        try {
          const token = await acquireToken();

          if (!token) {
            setLoadingPhone(false);
            setPhoneLoaded(true);
            return;
          }

          const res = await fetch("https://graph.microsoft.com/v1.0/me", {
            headers: { Authorization: `Bearer ${token}` },
          });

          if (res.ok) {
            const userData = await res.json();
            if (userData.mobilePhone) {
              setPhone(userData.mobilePhone);
            }
          }
          setPhoneLoaded(true);
        } catch (e) {
          console.warn("Could not fetch phone number:", e);
          setPhoneLoaded(true);
        } finally {
          setLoadingPhone(false);
        }
      };
      fetchUserPhone();
    }
  }, [openModal, instance, phoneLoaded, viewOnlyMode]);

  const showNotification = (
    type: "success" | "error" | "info",
    title: string,
    message: string
  ) => {
    setNotification({ open: true, type, title, message });
  };

  const closeNotification = () => {
    setNotification({ ...notification, open: false });
  };

  const handleActivityClick = (
    activity: Activity,
    viewOnly: boolean = false
  ) => {
    setSelectedActivity(activity);
    setViewOnlyMode(viewOnly);
    setOpenModal(true);
  };

  const handleCloseModal = () => {
    setOpenModal(false);
    setSelectedActivity(null);
    setPhoneLoaded(false);
    setViewOnlyMode(false);
  };

  const handleUnregister = async () => {
    const account = instance.getActiveAccount();
    if (!account || !userRegisteredActivity) return;

    try {
      const token = await acquireToken();
      if (!token) return;

      const response = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
        { headers: { Authorization: `Bearer ${token}` } }
      );

      const data = await response.json();
      const existingRegistration = data.value.find(
        (i: any) => i.fields.Email === account.username
      );

      if (existingRegistration) {
        await fetch(
          `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items/${existingRegistration.id}`,
          {
            method: "DELETE",
            headers: { Authorization: `Bearer ${token}` },
          }
        );

        showNotification(
          "success",
          "Avmelding vellykket",
          `Du er nå avmeldt ${userRegisteredActivity}.`
        );
        handleCloseModal();
        window.location.reload();
      }
    } catch (error) {
      console.error("Unregister error:", error);
      showNotification(
        "error",
        "Noe gikk galt",
        "Det oppstod en feil ved avmelding. Vennligst prøv igjen."
      );
    }
  };

  const handleConfirmRegistration = async () => {
    if (!selectedActivity || !phone) return;
    const account = instance.getActiveAccount();
    if (!account) return;

    if (selectedActivity.name === "Lounge på Moxy") {
      showNotification(
        "info",
        "Ingen påmelding nødvendig",
        "Lounge på Moxy krever ingen påmelding! Bare møt opp og kos deg."
      );
      handleCloseModal();
      return;
    }

    try {
      const token = await acquireToken();
      if (!token) return;

      const response = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
        { headers: { Authorization: `Bearer ${token}` } }
      );

      const data = await response.json();
      const activityRegs = data.value.filter(
        (i: any) => i.fields.Title === selectedActivity.name
      );

      if (
        selectedActivity.maxSpots !== null &&
        activityRegs.length >= selectedActivity.maxSpots
      ) {
        showNotification(
          "error",
          "Aktiviteten er full",
          `Beklager! ${selectedActivity.name} ble nettopp full. Prøv en annen aktivitet.`
        );
        handleCloseModal();
        return;
      }

      const existingRegistration = data.value.find(
        (i: any) => i.fields.Email === account.username
      );

      if (
        existingRegistration &&
        existingRegistration.fields.Title === selectedActivity.name
      ) {
        showNotification(
          "info",
          "Allerede påmeldt",
          `Du er allerede påmeldt ${selectedActivity.name}!`
        );
        handleCloseModal();
        return;
      }

      if (existingRegistration) {
        await fetch(
          `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items/${existingRegistration.id}`,
          {
            method: "DELETE",
            headers: { Authorization: `Bearer ${token}` },
          }
        );
      }

      await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items`,
        {
          method: "POST",
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
          body: JSON.stringify({
            fields: {
              EmployeeName: account.name,
              Email: account.username,
              Mobile: phone,
              Title: selectedActivity.name,
            },
          }),
        }
      );

      const message = existingRegistration
        ? `Du er nå meldt over fra ${existingRegistration.fields.Title} til ${selectedActivity.name}! Du vil motta en SMS med detaljer om oppmøte.`
        : `Du er nå påmeldt ${selectedActivity.name}! Du vil motta en SMS med detaljer om oppmøte.`;

      showNotification("success", "Påmelding vellykket!", message);
      handleCloseModal();
      window.location.reload();
    } catch (error) {
      console.error("Registration error:", error);
      showNotification(
        "error",
        "Noe gikk galt",
        "Det oppstod en feil ved påmelding. Vennligst prøv igjen."
      );
    }
  };

  const getSpotsLeft = (activity: Activity) => {
    if (activity.maxSpots === null) return null;
    return Math.max(0, activity.maxSpots - (registrations[activity.name] || 0));
  };

  const getNotificationIcon = () => {
    switch (notification.type) {
      case "success":
        return <CheckCircleIcon sx={{ fontSize: 50, color: colors.success }} />;
      case "error":
        return <ErrorIcon sx={{ fontSize: 50, color: colors.brageRed }} />;
      case "info":
        return <InfoIcon sx={{ fontSize: 50, color: colors.brageDarkBlue }} />;
    }
  };

  const handleBackToIntranet = () => {
    window.location.href =
      "https://bragefinans.sharepoint.com/sites/Ledelsen/SitePages/Kick_Off_Endelig.aspx";
  };

  return (
    <Box sx={{ position: "relative", minHeight: "100vh", overflow: "hidden" }}>
      <Box
        sx={{
          position: "fixed",
          top: 0,
          left: 0,
          width: "100%",
          height: "100%",
          backgroundImage:
            "url('https://images.unsplash.com/photo-1497366216548-37526070297c?w=1920&q=80')",
          backgroundSize: "cover",
          filter: "brightness(0.3)",
          zIndex: 0,
        }}
      />

      <Container maxWidth="lg" sx={{ position: "relative", zIndex: 2, py: 8 }}>
        <AuthenticatedTemplate>
          <Box sx={{ textAlign: "center", mb: 6 }}>
            <Typography
              variant="h2"
              sx={{
                color: colors.white,
                fontWeight: 700,
                mb: 2,
                textShadow: "0 4px 20px rgba(0,0,0,0.8)",
              }}
            >
              Brage Finans Kickoff 2026
            </Typography>
            <Typography
              sx={{ color: "rgba(255,255,255,0.9)", fontSize: "1.1rem" }}
            >
              Velkommen! Velg din favorittaktivitet for ettermiddagen.
            </Typography>
          </Box>

          <Card
            sx={{
              background: "rgba(255, 255, 255, 0.95)",
              borderRadius: 4,
              mb: 4,
              border: `2px solid ${colors.brageRed}`,
            }}
          >
            <CardContent sx={{ p: 4 }}>
              <Typography
                variant="h5"
                sx={{ color: colors.brageDarkBlue, fontWeight: 700, mb: 3 }}
              >
                Praktisk informasjon
              </Typography>
              <Grid container spacing={3}>
                <Grid item xs={12} sm={6} md={3}>
                  <Typography variant="subtitle2" sx={{ fontWeight: 700 }}>
                    Dusj og skift
                  </Typography>
                  <Typography variant="body2">
                    Hotellrom tilgjengelig. Håndklær ligger på rommet.
                  </Typography>
                </Grid>
                <Grid item xs={12} sm={6} md={3}>
                  <Typography variant="subtitle2" sx={{ fontWeight: 700 }}>
                    Mat og drikke
                  </Typography>
                  <Typography variant="body2">
                    Loungen på Moxy er åpen for alle deltakere.
                  </Typography>
                </Grid>
                <Grid item xs={12} sm={6} md={3}>
                  <Typography variant="subtitle2" sx={{ fontWeight: 700 }}>
                    SMS-varsling
                  </Typography>
                  <Typography variant="body2">
                    Du får SMS fra ansvarlig med detaljer for oppmøte.
                  </Typography>
                </Grid>
                <Grid item xs={12} sm={6} md={3}>
                  <Typography variant="subtitle2" sx={{ fontWeight: 700 }}>
                    Transport
                  </Typography>
                  <Typography variant="body2">
                    Vær klar ved Moxy kl. 18:30 for shuttle/felles gange.
                  </Typography>
                </Grid>
              </Grid>
            </CardContent>
          </Card>

          <Grid container spacing={3}>
            {activities.map((activity) => {
              const spotsLeft = getSpotsLeft(activity);
              const isFull = spotsLeft !== null && spotsLeft <= 0;
              const isRegistered = userRegisteredActivity === activity.name;
              const isLounge = activity.name === "Lounge på Moxy";

              return (
                <Grid item xs={12} sm={6} md={4} key={activity.name}>
                  <Card
                    sx={{
                      height: "100%",
                      borderRadius: 3,
                      opacity: isFull ? 0.6 : 1,
                      transition: "0.3s",
                      border: isRegistered
                        ? `3px solid ${colors.success}`
                        : "none",
                      boxShadow: isRegistered
                        ? `0 0 20px ${colors.success}`
                        : "none",
                      "&:hover": !isFull
                        ? { transform: "translateY(-5px)" }
                        : {},
                      display: "flex",
                      flexDirection: "column",
                    }}
                  >
                    <Box
                      sx={{
                        height: 200,
                        backgroundImage: `url(${activity.image})`,
                        backgroundSize: "cover",
                        backgroundPosition: "center",
                        position: "relative",
                      }}
                    >
                      <Chip
                        label={activity.time}
                        sx={{
                          position: "absolute",
                          top: 15,
                          right: 15,
                          bgcolor: "white",
                          fontWeight: 700,
                        }}
                      />
                      {isRegistered && (
                        <Chip
                          icon={<CheckCircleIcon />}
                          label="Påmeldt"
                          sx={{
                            position: "absolute",
                            top: 15,
                            left: 15,
                            bgcolor: colors.success,
                            color: "white",
                            fontWeight: 700,
                          }}
                        />
                      )}
                    </Box>
                    <CardContent
                      sx={{
                        p: 3,
                        flexGrow: 1,
                        display: "flex",
                        flexDirection: "column",
                      }}
                    >
                      <Typography variant="h5" sx={{ fontWeight: 700, mb: 1 }}>
                        {activity.name}
                      </Typography>
                      <Typography
                        variant="body2"
                        sx={{
                          color: colors.textGray,
                          mb: 2,
                          fontStyle: "italic",
                        }}
                      >
                        {activity.description}
                      </Typography>

                      <Divider sx={{ mb: 2 }} />

                      <Box
                        sx={{
                          bgcolor: colors.gray,
                          p: 2,
                          borderRadius: 2,
                          mb: 2,
                          flexGrow: 1,
                        }}
                      >
                        <Typography
                          variant="body2"
                          sx={{
                            color: colors.textGray,
                            fontSize: "0.875rem",
                            lineHeight: 1.6,
                          }}
                        >
                          {activity.detailedInfo}
                        </Typography>
                      </Box>

                      <Box sx={{ mb: 2 }}>
                        <Box
                          sx={{
                            display: "flex",
                            alignItems: "center",
                            mb: 0.75,
                          }}
                        >
                          <LocationOnIcon
                            sx={{ fontSize: 16, mr: 1, color: colors.textGray }}
                          />
                          <Typography
                            variant="caption"
                            sx={{ color: colors.textGray }}
                          >
                            {activity.location}
                          </Typography>
                        </Box>
                        <Box
                          sx={{
                            display: "flex",
                            alignItems: "center",
                            mb: 0.75,
                          }}
                        >
                          <AccessTimeIcon
                            sx={{ fontSize: 16, mr: 1, color: colors.textGray }}
                          />
                          <Typography
                            variant="caption"
                            sx={{ color: colors.textGray }}
                          >
                            {activity.time}
                          </Typography>
                        </Box>
                        <Box sx={{ display: "flex", alignItems: "center" }}>
                          <PersonIcon
                            sx={{ fontSize: 16, mr: 1, color: colors.textGray }}
                          />
                          <Typography
                            variant="caption"
                            sx={{ color: colors.textGray }}
                          >
                            {activity.responsible.name}
                          </Typography>
                        </Box>
                      </Box>

                      <Divider sx={{ mb: 2 }} />

                      <Typography
                        variant="body2"
                        sx={{
                          fontWeight: 700,
                          mb: 2,
                          color: isFull ? colors.brageRed : colors.success,
                        }}
                      >
                        {isLounge
                          ? "✓ Ingen påmelding trengs"
                          : spotsLeft === null
                          ? "✓ Ubegrenset antall plasser"
                          : isFull
                          ? "❌ Fullbooket"
                          : `✓ ${spotsLeft} plasser ledig`}
                      </Typography>

                      {isLounge ? (
                        <Box
                          sx={{
                            bgcolor: "rgba(76, 175, 80, 0.1)",
                            border: `1px solid ${colors.success}`,
                            borderRadius: 2,
                            p: 2,
                          }}
                        >
                          <Typography
                            variant="body2"
                            sx={{
                              color: colors.success,
                              textAlign: "center",
                              lineHeight: 1.6,
                              fontWeight: 600,
                            }}
                          >
                            Lounge på Moxy krever ingen påmelding!
                          </Typography>
                        </Box>
                      ) : isRegistered ? (
                        <Stack direction="row" spacing={1}>
                          <Button
                            fullWidth
                            variant="outlined"
                            onClick={() => handleActivityClick(activity, true)}
                            sx={{
                              color: colors.brageDarkBlue,
                              borderColor: colors.brageDarkBlue,
                              py: 1.5,
                              borderRadius: 2,
                              fontWeight: 700,
                              "&:hover": {
                                bgcolor: "rgba(0, 0, 43, 0.05)",
                                borderColor: colors.brageDarkBlue,
                              },
                            }}
                          >
                            Detaljer
                          </Button>
                          <Button
                            fullWidth
                            variant="outlined"
                            onClick={handleUnregister}
                            sx={{
                              color: colors.brageRed,
                              borderColor: colors.brageRed,
                              py: 1.5,
                              borderRadius: 2,
                              fontWeight: 700,
                              "&:hover": {
                                bgcolor: "rgba(218, 13, 43, 0.1)",
                                borderColor: colors.brageRed,
                              },
                            }}
                          >
                            Avmeld
                          </Button>
                        </Stack>
                      ) : (
                        <Button
                          fullWidth
                          variant="contained"
                          disabled={isFull}
                          onClick={() => handleActivityClick(activity, false)}
                          sx={{
                            bgcolor: colors.brageDarkBlue,
                            py: 1.5,
                            borderRadius: 2,
                            fontWeight: 700,
                          }}
                        >
                          {isFull ? "Fullt" : "Meld på"}
                        </Button>
                      )}
                    </CardContent>
                  </Card>
                </Grid>
              );
            })}

            {/* TILBAKE TIL INTRANETTET KORT */}
            <Grid item xs={12} sm={6} md={4}>
              <Card
                sx={{
                  height: "100%",
                  borderRadius: 3,
                  transition: "0.3s",
                  cursor: "pointer",
                  display: "flex",
                  flexDirection: "column",
                  background: `linear-gradient(135deg, ${colors.brageDarkBlue} 0%, ${colors.brageRed} 100%)`,
                  "&:hover": {
                    transform: "translateY(-5px)",
                    boxShadow: "0 10px 30px rgba(0,0,0,0.3)",
                  },
                }}
                onClick={handleBackToIntranet}
              >
                <Box
                  sx={{
                    height: 200,
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    position: "relative",
                    overflow: "hidden",
                  }}
                >
                  <ArrowBackIcon
                    sx={{
                      fontSize: 100,
                      color: "rgba(255,255,255,0.3)",
                    }}
                  />
                </Box>
                <CardContent
                  sx={{
                    p: 3,
                    flexGrow: 1,
                    display: "flex",
                    flexDirection: "column",
                    justifyContent: "center",
                    alignItems: "center",
                    textAlign: "center",
                  }}
                >
                  <Typography
                    variant="h5"
                    sx={{
                      fontWeight: 700,
                      mb: 2,
                      color: colors.white,
                    }}
                  >
                    Tilbake til Intranettet
                  </Typography>
                  <Typography
                    variant="body2"
                    sx={{
                      color: "rgba(255,255,255,0.9)",
                      mb: 3,
                    }}
                  >
                    Gå tilbake til SharePoint-siden
                  </Typography>

                  <Button
                    variant="contained"
                    startIcon={<ArrowBackIcon />}
                    sx={{
                      bgcolor: colors.white,
                      color: colors.brageDarkBlue,
                      py: 1.5,
                      px: 4,
                      borderRadius: 2,
                      fontWeight: 700,
                      "&:hover": {
                        bgcolor: colors.gray,
                      },
                    }}
                  >
                    Gå tilbake
                  </Button>
                </CardContent>
              </Card>
            </Grid>
          </Grid>
        </AuthenticatedTemplate>

        <UnauthenticatedTemplate>
          <Box
            sx={{
              minHeight: "70vh",
              display: "flex",
              flexDirection: "column",
              alignItems: "center",
              justifyContent: "center",
              color: "white",
            }}
          >
            <CircularProgress color="inherit" />
            <Typography sx={{ mt: 3, fontWeight: 500 }}>
              Logger deg inn automatisk...
            </Typography>
          </Box>
        </UnauthenticatedTemplate>
      </Container>

      <Dialog
        open={openModal}
        onClose={handleCloseModal}
        maxWidth="sm"
        fullWidth
      >
        <DialogTitle
          component="div"
          sx={{ bgcolor: colors.brageDarkBlue, color: "white", p: 3 }}
        >
          <Typography variant="h5" sx={{ fontWeight: 700 }}>
            {selectedActivity?.name}
          </Typography>
          <Typography variant="body2">
            {selectedActivity?.location} | {selectedActivity?.time}
          </Typography>
        </DialogTitle>
        <DialogContent sx={{ p: 4, mt: 2 }}>
          <Typography variant="subtitle1" sx={{ fontWeight: 700, mb: 1 }}>
            Om aktiviteten
          </Typography>
          <Typography variant="body2" sx={{ color: colors.textGray, mb: 3 }}>
            {selectedActivity?.detailedInfo}
          </Typography>

          <Box sx={{ bgcolor: colors.gray, p: 2, borderRadius: 2, mb: 3 }}>
            <Typography variant="body2" sx={{ fontWeight: 700 }}>
              Ansvarlig: {selectedActivity?.responsible.name}
            </Typography>
            <Typography variant="caption" sx={{ display: "block", mt: 1 }}>
              * Ved påmelding vil du motta en SMS fra ansvarlig med nøyaktig
              oppmøtepunkt.
            </Typography>
          </Box>

          {selectedActivity?.requirements && (
            <Box sx={{ mb: 3 }}>
              <Typography variant="subtitle2" sx={{ fontWeight: 700, mb: 1 }}>
                Husk:
              </Typography>
              <Typography variant="body2" sx={{ color: colors.textGray }}>
                {selectedActivity.requirements}
              </Typography>
            </Box>
          )}

          {selectedActivity?.extraInfo &&
            selectedActivity.extraInfo.length > 0 && (
              <Box sx={{ mb: 3 }}>
                <Typography variant="subtitle2" sx={{ fontWeight: 700, mb: 1 }}>
                  Viktig informasjon:
                </Typography>
                {selectedActivity.extraInfo.map((info, index) => (
                  <Typography
                    key={index}
                    variant="body2"
                    sx={{ color: colors.textGray, mb: 0.5, pl: 2 }}
                  >
                    • {info}
                  </Typography>
                ))}
              </Box>
            )}

          {!viewOnlyMode && (
            <>
              {userRegisteredActivity &&
                userRegisteredActivity !== selectedActivity?.name && (
                  <Box
                    sx={{
                      bgcolor: "#fff3cd",
                      p: 2,
                      borderRadius: 2,
                      mb: 3,
                      border: "1px solid #ffc107",
                    }}
                  >
                    <Typography
                      variant="body2"
                      sx={{ fontWeight: 700, color: "#856404" }}
                    >
                      ⚠️ Du er allerede påmeldt: {userRegisteredActivity}
                    </Typography>
                    <Typography
                      variant="caption"
                      sx={{ display: "block", mt: 1, color: "#856404" }}
                    >
                      Ved å bekrefte vil du bli meldt over til{" "}
                      {selectedActivity?.name}.
                    </Typography>
                  </Box>
                )}

              <TextField
                fullWidth
                label="Ditt mobilnummer"
                value={phone}
                onChange={(e) => setPhone(e.target.value)}
                placeholder="8 siffer"
                disabled={loadingPhone}
                helperText="Nødvendig for viktig info via SMS"
              />
            </>
          )}
        </DialogContent>
        <DialogActions sx={{ p: 3, bgcolor: "#fafafa" }}>
          <Button onClick={handleCloseModal} sx={{ color: colors.textGray }}>
            {viewOnlyMode ? "Lukk" : "Avbryt"}
          </Button>
          {!viewOnlyMode && (
            <Button
              onClick={handleConfirmRegistration}
              variant="contained"
              disabled={!phone || loadingPhone}
              sx={{
                bgcolor: colors.brageDarkBlue,
                px: 4,
                py: 1.2,
                borderRadius: 2,
              }}
            >
              {userRegisteredActivity &&
              userRegisteredActivity !== selectedActivity?.name
                ? "Meld over"
                : "Bekreft påmelding"}
            </Button>
          )}
        </DialogActions>
      </Dialog>

      <Dialog
        open={notification.open}
        onClose={closeNotification}
        maxWidth="xs"
        fullWidth
      >
        <DialogContent sx={{ textAlign: "center", p: 4 }}>
          <Box sx={{ mb: 2 }}>{getNotificationIcon()}</Box>
          <Typography variant="h6" sx={{ fontWeight: 700, mb: 1 }}>
            {notification.title}
          </Typography>
          <Typography variant="body2" sx={{ color: colors.textGray }}>
            {notification.message}
          </Typography>
        </DialogContent>
        <DialogActions sx={{ justifyContent: "center", pb: 3 }}>
          <Button
            onClick={closeNotification}
            variant="contained"
            sx={{
              bgcolor: colors.brageDarkBlue,
              px: 4,
              py: 1.2,
              borderRadius: 2,
            }}
          >
            OK
          </Button>
        </DialogActions>
      </Dialog>
    </Box>
  );
}
