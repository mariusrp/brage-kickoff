import React, { useState, useEffect } from "react";
import {
  useMsal,
  AuthenticatedTemplate,
  UnauthenticatedTemplate,
} from "@azure/msal-react";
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
} from "@mui/material";

const SITE_ID = "7326241b-3ff0-4513-ad18-64cfa81e1a60";
const LIST_ID = "4016477b-0fdf-4f68-b81b-79e296cb478d";

// Brage Finans fargepalett
const colors = {
  brageRed: "#DA0D2B",
  brageDarkBlue: "#00002B",
  white: "#FFFFFF",
  gray: "#F5F5F5",
  textGray: "#666666",
  darkBackground: "#1a1a1a",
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

export default function App() {
  const { instance, inProgress } = useMsal();
  const [phone, setPhone] = useState("");
  const [phoneLoaded, setPhoneLoaded] = useState(false);
  const [selectedActivity, setSelectedActivity] = useState<Activity | null>(
    null
  );
  const [openModal, setOpenModal] = useState(false);
  const [registrations, setRegistrations] = useState<{ [key: string]: number }>(
    {}
  );
  const [loadingSpots, setLoadingSpots] = useState(true);
  const [loadingPhone, setLoadingPhone] = useState(false);

  const login = () => instance.loginRedirect(loginRequest);
  const logout = () => instance.logoutRedirect();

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
      responsible: {
        name: "Martin Sundal Aandahl",
      },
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
      responsible: {
        name: "Inger Søndervik",
      },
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
      responsible: {
        name: "Anne Helen Birkeland",
      },
      requirements:
        "I utgangspunktet kan du gå i hva som helst. Det er greit at klærne ikke strammer, glir ned eller er i veien når man bøyer og strekker seg.",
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
      responsible: {
        name: "Linn Morland",
      },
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
      responsible: {
        name: "Ingen påmelding nødvendig",
      },
      extraInfo: [
        "Mat og drikke tilgjengelig",
        "Åpent for alle deltakere",
        "Krever ingen påmelding",
      ],
    },
  ];

  useEffect(() => {
    const fetchRegistrations = async () => {
      // ✅ Vent til MSAL er ferdig initialisert
      if (inProgress !== "none") {
        console.log(
          "⏳ MSAL is still initializing..., inProgress:",
          inProgress
        );
        setLoadingSpots(false);
        return;
      }

      const account = instance.getActiveAccount();
      if (!account) {
        console.log("ℹ️ No active account found");
        setLoadingSpots(false);
        return;
      }

      console.log("✅ MSAL initialized, account found:", account.name);

      try {
        const token = await instance.acquireTokenSilent({
          ...loginRequest,
          account,
        });

        console.log("🔑 Token acquired successfully");

        const response = await fetch(
          `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
          {
            headers: {
              Authorization: `Bearer ${token.accessToken}`,
            },
          }
        );

        const data = await response.json();

        console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
        console.log("🔍 RAW DATA FROM SHAREPOINT");
        console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
        console.log("Total items in list:", data.value.length);
        console.log("");

        const counts: { [key: string]: number } = {
          Badstu: 0,
          Løpegruppe: 0,
          Yoga: 0,
          "Gå-gruppe": 0,
          "Lounge på Moxy": 0,
        };

        // Grupper registreringer per aktivitet
        const registrationsByActivity: { [key: string]: any[] } = {
          Badstu: [],
          Løpegruppe: [],
          Yoga: [],
          "Gå-gruppe": [],
          "Lounge på Moxy": [],
        };

        data.value.forEach((item: any) => {
          const activityName = item.fields.Title;

          if (counts[activityName] !== undefined) {
            counts[activityName]++;
            registrationsByActivity[activityName].push({
              name: item.fields.EmployeeName,
              email: item.fields.Email,
              mobile: item.fields.Mobile,
              id: item.id,
            });
          } else {
            console.warn(
              "⚠️ Unknown activity name in SharePoint:",
              activityName
            );
          }
        });

        // Logg per aktivitet
        console.log("📋 REGISTRATIONS BY ACTIVITY:");
        console.log("");

        activities.forEach((activity) => {
          const activityRegs = registrationsByActivity[activity.name];
          const maxSpots = activity.maxSpots;
          const spotsLeft =
            maxSpots !== null ? maxSpots - activityRegs.length : null;

          console.log(`🎯 ${activity.name.toUpperCase()}`);
          console.log(
            `   Max spots: ${maxSpots !== null ? maxSpots : "Unlimited"}`
          );
          console.log(`   Registered: ${activityRegs.length}`);
          console.log(
            `   Spots left: ${spotsLeft !== null ? spotsLeft : "Unlimited"}`
          );
          console.log(
            `   Status: ${
              spotsLeft !== null && spotsLeft <= 0 ? "❌ FULL" : "✅ Available"
            }`
          );

          if (activityRegs.length > 0) {
            console.log("   Participants:");
            activityRegs.forEach((reg, index) => {
              console.log(
                `      ${index + 1}. ${reg.name} (${reg.email}) - ${reg.mobile}`
              );
            });
          } else {
            console.log("   No registrations yet");
          }
          console.log("");
        });

        console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
        console.log("📊 SUMMARY");
        console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
        Object.entries(counts).forEach(([name, count]) => {
          const activity = activities.find((a) => a.name === name);
          const max = activity?.maxSpots;
          const status =
            max !== null && count >= max ? "❌ FULL" : "✅ Available";
          console.log(
            `${status} ${name}: ${count}${
              max !== null ? `/${max}` : " (unlimited)"
            }`
          );
        });
        console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
        console.log("");

        setRegistrations(counts);
      } catch (error) {
        console.log("❌ Error fetching registrations:", error);
      } finally {
        setLoadingSpots(false);
      }
    };

    fetchRegistrations();
  }, [instance, inProgress]); // ✅ Legg til inProgress som dependency

  useEffect(() => {
    if (openModal && !phoneLoaded) {
      const fetchUserPhone = async () => {
        const account = instance.getActiveAccount();
        if (!account) return;

        setLoadingPhone(true);
        try {
          const token = await instance.acquireTokenSilent({
            ...loginRequest,
            account,
          });

          const response = await fetch("https://graph.microsoft.com/v1.0/me", {
            headers: {
              Authorization: `Bearer ${token.accessToken}`,
            },
          });

          const userData = await response.json();
          if (userData.mobilePhone) {
            setPhone(userData.mobilePhone);
          }
          setPhoneLoaded(true);
        } catch (error) {
          console.log("Kunne ikke hente mobilnummer:", error);
          setPhoneLoaded(true);
        } finally {
          setLoadingPhone(false);
        }
      };

      fetchUserPhone();
    }
  }, [openModal, instance, phoneLoaded]);

  const handleActivityClick = (activity: Activity) => {
    // Lounge krever ingen påmelding
    if (activity.name === "Lounge på Moxy") {
      alert(
        "Lounge på Moxy krever ingen påmelding!\n\nLoungen er åpen for alle deltakere mellom 15:30-18:30. Bare møt opp når det passer deg!"
      );
      return;
    }
    setSelectedActivity(activity);
    setOpenModal(true);
  };

  const handleCloseModal = () => {
    setOpenModal(false);
    setSelectedActivity(null);
    setPhoneLoaded(false);
  };

  const handleConfirmRegistration = async () => {
    if (!selectedActivity) return;

    const account = instance.getActiveAccount();
    if (!account) {
      console.log("No account");
      return;
    }

    if (!phone) {
      alert("Vennligst skriv inn telefonnummer før påmelding!");
      return;
    }

    try {
      const token = await instance.acquireTokenSilent({
        ...loginRequest,
        account,
      });

      // 🔥 SJEKK LEDIGE PLASSER FØR REGISTRERING
      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
      console.log("🔍 PRE-REGISTRATION CHECK");
      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");

      const checkResponse = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
        {
          headers: {
            Authorization: `Bearer ${token.accessToken}`,
          },
        }
      );

      const checkData = await checkResponse.json();

      console.log("Total items in SharePoint:", checkData.value.length);
      console.log("Selected activity:", selectedActivity.name);
      console.log("Max spots for activity:", selectedActivity.maxSpots);
      console.log("");

      // 📋 LOGG ALLE REGISTRERTE FOR DENNE AKTIVITETEN
      console.log(`📋 ALL REGISTRATIONS FOR "${selectedActivity.name}":`);
      const activityRegistrations = checkData.value.filter(
        (item: any) => item.fields.Title === selectedActivity.name
      );

      if (activityRegistrations.length > 0) {
        activityRegistrations.forEach((item: any, index: number) => {
          console.log(
            `   ${index + 1}. ${item.fields.EmployeeName} (${
              item.fields.Email
            }) - ${item.fields.Mobile}`
          );
        });
      } else {
        console.log("   No registrations yet");
      }
      console.log("");

      const currentRegistrations = activityRegistrations.length;

      console.log("📊 SUMMARY:");
      console.log(`   Total registered: ${currentRegistrations}`);
      console.log(`   Max spots: ${selectedActivity.maxSpots}`);
      console.log(
        `   Spots left: ${
          selectedActivity.maxSpots !== null
            ? selectedActivity.maxSpots - currentRegistrations
            : "unlimited"
        }`
      );
      console.log(
        `   Is full?: ${
          selectedActivity.maxSpots !== null &&
          currentRegistrations >= selectedActivity.maxSpots
        }`
      );
      console.log("");

      // 📊 LOGG OVERSIKT OVER ALLE AKTIVITETER
      console.log("📊 ALL ACTIVITIES OVERVIEW:");
      const allCounts: { [key: string]: number } = {
        Badstu: 0,
        Løpegruppe: 0,
        Yoga: 0,
        "Gå-gruppe": 0,
        "Lounge på Moxy": 0,
      };

      checkData.value.forEach((item: any) => {
        const activityName = item.fields.Title;
        if (allCounts[activityName] !== undefined) {
          allCounts[activityName]++;
        }
      });

      activities.forEach((activity) => {
        const count = allCounts[activity.name];
        const max = activity.maxSpots;
        const status =
          max !== null && count >= max ? "❌ FULL" : "✅ Available";
        console.log(
          `   ${status} ${activity.name}: ${count}${
            max !== null ? `/${max}` : " (unlimited)"
          }`
        );
      });
      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
      console.log("");

      // Sjekk om det er fullt
      if (
        selectedActivity.maxSpots !== null &&
        currentRegistrations >= selectedActivity.maxSpots
      ) {
        console.log("❌ ACTIVITY IS FULL - BLOCKING REGISTRATION!");
        alert(
          `Beklager! ${selectedActivity.name} er nå fullt. Det var ${selectedActivity.maxSpots} plasser og alle er tatt.`
        );
        handleCloseModal();

        // Oppdater visningen
        setRegistrations((prev) => ({
          ...prev,
          [selectedActivity.name]: currentRegistrations,
        }));
        return;
      }

      // Sjekk om brukeren allerede er påmeldt denne aktiviteten
      const alreadyRegistered = checkData.value.some(
        (item: any) =>
          item.fields.Title === selectedActivity.name &&
          item.fields.Email === account.username
      );

      if (alreadyRegistered) {
        console.log("ℹ️ User already registered for this activity");
        alert(`Du er allerede påmeldt ${selectedActivity.name}!`);
        handleCloseModal();
        return;
      }

      console.log("✅ Proceeding with registration...");
      console.log(`   User: ${account.name} (${account.username})`);
      console.log(`   Phone: ${phone}`);
      console.log("");

      // Alt OK - registrer brukeren
      await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items`,
        {
          method: "POST",
          headers: {
            Authorization: `Bearer ${token.accessToken}`,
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

      console.log("✅ Registration POST request completed");
      console.log("⏳ Waiting 1 second before refreshing data...");
      console.log("");

      // ✅ VENT LITT, HENT SÅ FERSKE DATA FRA SHAREPOINT
      await new Promise((resolve) => setTimeout(resolve, 1000));

      console.log("🔄 Refreshing registration data...");

      const refreshResponse = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields`,
        {
          headers: {
            Authorization: `Bearer ${token.accessToken}`,
          },
        }
      );

      const refreshData = await refreshResponse.json();

      // Oppdater alle tellere med ferske tall
      const counts: { [key: string]: number } = {
        Badstu: 0,
        Løpegruppe: 0,
        Yoga: 0,
        "Gå-gruppe": 0,
        "Lounge på Moxy": 0,
      };

      refreshData.value.forEach((item: any) => {
        const activityName = item.fields.Title;
        if (counts[activityName] !== undefined) {
          counts[activityName]++;
        }
      });

      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
      console.log("🔄 REFRESHED COUNTS AFTER REGISTRATION:");
      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
      activities.forEach((activity) => {
        const count = counts[activity.name];
        const max = activity.maxSpots;
        console.log(
          `   ${activity.name}: ${count}${
            max !== null ? `/${max}` : " (unlimited)"
          }`
        );
      });
      console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
      console.log("");

      setRegistrations(counts);

      const spotsLeft =
        selectedActivity.maxSpots !== null
          ? selectedActivity.maxSpots - counts[selectedActivity.name]
          : null;

      alert(
        `Du er nå påmeldt ${selectedActivity.name}!\n\n` +
          (spotsLeft !== null
            ? `Det er nå ${spotsLeft} ${
                spotsLeft === 1 ? "plass" : "plasser"
              } igjen.`
            : "Ubegrenset antall plasser.")
      );

      handleCloseModal();
    } catch (error) {
      alert("Noe gikk galt. Prøv igjen.");
      console.error("❌ Registration error:", error);
    }
  };

  const getSpotsLeft = (activity: Activity) => {
    if (activity.maxSpots === null) return null;
    const registered = registrations[activity.name] || 0;
    return activity.maxSpots - registered;
  };

  const isFull = (activity: Activity) => {
    const spotsLeft = getSpotsLeft(activity);
    return spotsLeft !== null && spotsLeft <= 0;
  };

  return (
    <Box
      sx={{
        minHeight: "100vh",
        position: "relative",
        bgcolor: "#0a0a0a",
        "&::before": {
          content: '""',
          position: "fixed",
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          backgroundImage:
            "url('https://images.unsplash.com/photo-1497366216548-37526070297c?w=1920&q=80')",
          backgroundSize: "cover",
          backgroundPosition: "center",
          filter: "brightness(0.15) grayscale(0.5)",
          zIndex: 0,
        },
        "&::after": {
          content: '""',
          position: "fixed",
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background:
            "linear-gradient(135deg, rgba(0,0,0,0.5) 0%, rgba(0,0,0,0.7) 100%)",
          zIndex: 0,
        },
      }}
    >
      <Container maxWidth="lg" sx={{ position: "relative", zIndex: 2, py: 8 }}>
        <AuthenticatedTemplate>
          <Box sx={{ textAlign: "center", mb: 6 }}>
            <Typography
              variant="h2"
              sx={{
                color: colors.white,
                fontWeight: 700,
                mb: 2.5,
                textShadow:
                  "0 6px 30px rgba(0,0,0,0.95), 0 2px 10px rgba(0,0,0,0.8)",
                fontSize: { xs: "2.5rem", md: "4rem" },
                letterSpacing: "-0.02em",
              }}
            >
              Brage Finans Kickoff 2026
            </Typography>
            <Typography
              variant="h6"
              sx={{
                color: colors.white,
                mb: 1.5,
                textShadow:
                  "0 4px 16px rgba(0,0,0,0.9), 0 2px 8px rgba(0,0,0,0.7)",
                fontWeight: 400,
                fontSize: "1.25rem",
              }}
            >
              Velkommen!
            </Typography>
            <Typography
              sx={{
                color: "rgba(255,255,255,0.95)",
                textShadow:
                  "0 3px 14px rgba(0,0,0,0.9), 0 2px 8px rgba(0,0,0,0.7)",
                fontSize: "1.05rem",
                maxWidth: 650,
                mx: "auto",
              }}
            >
              Etter en lang dag på Marinehagen tilbyr vi 5 aktiviteter mellom
              15:30-18:30. Meld deg på din favoritt!
            </Typography>
          </Box>

          {/* Praktisk informasjon */}
          <Card
            sx={{
              background: "rgba(255, 255, 255, 0.95)",
              backdropFilter: "blur(15px)",
              borderRadius: 4,
              boxShadow: "0 8px 24px rgba(0,0,0,0.3)",
              mb: 4,
              border: `2px solid ${colors.brageRed}`,
            }}
          >
            <CardContent sx={{ p: { xs: 3, md: 4 } }}>
              <Typography
                variant="h5"
                sx={{
                  color: colors.brageDarkBlue,
                  fontWeight: 700,
                  mb: 3,
                }}
              >
                Praktisk informasjon
              </Typography>

              <Grid container spacing={2.5}>
                <Grid item xs={12} sm={6}>
                  <Typography
                    variant="body2"
                    sx={{
                      color: colors.textGray,
                      fontWeight: 600,
                      mb: 0.5,
                    }}
                  >
                    🚿 Dusj og skift
                  </Typography>
                  <Typography
                    variant="body2"
                    sx={{ color: colors.textGray, lineHeight: 1.6 }}
                  >
                    Hotellrom er tilgjengelig for dusj og skift. Håndklær ligger
                    på rommet.
                  </Typography>
                </Grid>

                <Grid item xs={12} sm={6}>
                  <Typography
                    variant="body2"
                    sx={{
                      color: colors.textGray,
                      fontWeight: 600,
                      mb: 0.5,
                    }}
                  >
                    🍽️ Mat og drikke
                  </Typography>
                  <Typography
                    variant="body2"
                    sx={{ color: colors.textGray, lineHeight: 1.6 }}
                  >
                    Loungen på Moxy har mat og drikke tilgjengelig for alle
                    deltakere.
                  </Typography>
                </Grid>

                <Grid item xs={12} sm={6}>
                  <Typography
                    variant="body2"
                    sx={{
                      color: colors.textGray,
                      fontWeight: 600,
                      mb: 0.5,
                    }}
                  >
                    📱 SMS-varsling
                  </Typography>
                  <Typography
                    variant="body2"
                    sx={{ color: colors.textGray, lineHeight: 1.6 }}
                  >
                    Du får SMS fra aktivitetsansvarlig med detaljer for oppmøte.
                  </Typography>
                </Grid>

                <Grid item xs={12} sm={6}>
                  <Typography
                    variant="body2"
                    sx={{
                      color: colors.textGray,
                      fontWeight: 600,
                      mb: 0.5,
                    }}
                  >
                    🚌 Transport til festmiddag
                  </Typography>
                  <Typography
                    variant="body2"
                    sx={{ color: colors.textGray, lineHeight: 1.6 }}
                  >
                    Vær klar ved Moxy kl. 18:30. Gå til Marinehagen eller ta
                    shuttlebuss.
                  </Typography>
                </Grid>
              </Grid>
            </CardContent>
          </Card>

          <Card
            sx={{
              background: "rgba(255, 255, 255, 0.98)",
              backdropFilter: "blur(20px)",
              borderRadius: 5,
              boxShadow: "0 20px 60px rgba(0,0,0,0.4)",
              overflow: "hidden",
            }}
          >
            <CardContent sx={{ p: { xs: 4, md: 6 } }}>
              <Typography
                variant="h4"
                sx={{
                  color: colors.brageDarkBlue,
                  mb: 5,
                  fontWeight: 700,
                  textAlign: "center",
                  fontSize: { xs: "1.75rem", md: "2.125rem" },
                }}
              >
                Meld deg på aktivitet
              </Typography>

              <Grid container spacing={3}>
                {activities.map((activity) => {
                  const spotsLeft = getSpotsLeft(activity);
                  const isActivityFull = isFull(activity);

                  return (
                    <Grid item xs={12} sm={6} md={4} key={activity.name}>
                      <Card
                        sx={{
                          height: "100%",
                          cursor: isActivityFull ? "not-allowed" : "pointer",
                          transition: "all 0.3s cubic-bezier(0.4, 0, 0.2, 1)",
                          borderRadius: 3,
                          overflow: "hidden",
                          position: "relative",
                          boxShadow: "0 4px 12px rgba(0,0,0,0.12)",
                          opacity: isActivityFull ? 0.6 : 1,
                          "&:hover": !isActivityFull
                            ? {
                                transform: "translateY(-8px)",
                                boxShadow: "0 16px 32px rgba(0,0,0,0.2)",
                              }
                            : {},
                        }}
                        onClick={() =>
                          !isActivityFull && handleActivityClick(activity)
                        }
                      >
                        <Box
                          sx={{
                            height: 260,
                            backgroundImage: `url(${activity.image})`,
                            backgroundSize: "cover",
                            backgroundPosition: "center",
                            position: "relative",
                          }}
                        >
                          <Box
                            sx={{
                              position: "absolute",
                              top: 0,
                              left: 0,
                              right: 0,
                              bottom: 0,
                              background:
                                "linear-gradient(to bottom, rgba(0,0,0,0.2) 0%, rgba(0,0,0,0.7) 100%)",
                            }}
                          />

                          <Chip
                            label={activity.time}
                            sx={{
                              position: "absolute",
                              top: 16,
                              right: 16,
                              bgcolor: "rgba(255,255,255,0.95)",
                              fontWeight: 600,
                              fontSize: "0.875rem",
                              boxShadow: "0 2px 8px rgba(0,0,0,0.25)",
                            }}
                          />

                          <Box
                            sx={{
                              position: "absolute",
                              bottom: 20,
                              left: 24,
                              right: 24,
                              zIndex: 1,
                            }}
                          >
                            <Typography
                              variant="h4"
                              sx={{
                                color: colors.white,
                                fontWeight: 700,
                                textShadow: "0 3px 12px rgba(0,0,0,0.6)",
                                mb: 1,
                                fontSize: "2rem",
                              }}
                            >
                              {activity.name}
                            </Typography>

                            {loadingSpots ? (
                              <Box
                                sx={{
                                  display: "flex",
                                  alignItems: "center",
                                  gap: 1,
                                }}
                              >
                                <CircularProgress
                                  size={16}
                                  sx={{ color: colors.white }}
                                />
                                <Typography
                                  sx={{
                                    color: colors.white,
                                    fontSize: "0.9rem",
                                    fontWeight: 600,
                                  }}
                                >
                                  Henter...
                                </Typography>
                              </Box>
                            ) : (
                              <Typography
                                sx={{
                                  color: colors.white,
                                  fontWeight: 700,
                                  fontSize: "0.95rem",
                                  textShadow: "0 2px 10px rgba(0,0,0,0.9)",
                                  letterSpacing: "0.3px",
                                }}
                              >
                                {activity.name === "Lounge på Moxy"
                                  ? "✓ Åpent for alle - ingen påmelding"
                                  : spotsLeft === null
                                  ? "✓ Ubegrenset antall plasser"
                                  : `✓ ${spotsLeft} ${
                                      spotsLeft === 1 ? "plass" : "plasser"
                                    } ${spotsLeft === 1 ? "ledig" : "ledige"}`}
                              </Typography>
                            )}
                          </Box>
                        </Box>

                        <CardContent
                          sx={{
                            p: 3.5,
                            display: "flex",
                            flexDirection: "column",
                            gap: 2.5,
                            bgcolor: colors.white,
                          }}
                        >
                          <Typography
                            sx={{
                              color: colors.textGray,
                              fontSize: "1rem",
                              minHeight: 48,
                              lineHeight: 1.6,
                            }}
                          >
                            {activity.description}
                          </Typography>
                          <Button
                            fullWidth
                            variant="contained"
                            disabled={isActivityFull}
                            sx={{
                              bgcolor: activity.color,
                              color: colors.white,
                              "&:hover": {
                                bgcolor: activity.color,
                                filter: "brightness(1.1)",
                              },
                              "&.Mui-disabled": {
                                bgcolor: colors.textGray,
                                color: colors.white,
                              },
                              py: 1.8,
                              fontWeight: 600,
                              fontSize: "1rem",
                              borderRadius: 2,
                              textTransform: "none",
                              boxShadow: "none",
                              transition: "all 0.2s ease",
                            }}
                          >
                            {isActivityFull
                              ? "Fullt"
                              : activity.name === "Lounge på Moxy"
                              ? "Ingen påmelding nødvendig"
                              : "Meld meg på"}
                          </Button>
                        </CardContent>
                      </Card>
                    </Grid>
                  );
                })}
              </Grid>
            </CardContent>
          </Card>
        </AuthenticatedTemplate>

        <UnauthenticatedTemplate>
          <Box
            sx={{
              minHeight: "80vh",
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
            }}
          >
            <Card
              sx={{
                maxWidth: 500,
                width: "100%",
                background: "rgba(255, 255, 255, 0.98)",
                backdropFilter: "blur(20px)",
                borderRadius: 4,
                boxShadow: "0 20px 60px rgba(0,0,0,0.4)",
              }}
            >
              <CardContent sx={{ p: { xs: 4, md: 5 }, textAlign: "center" }}>
                <Typography
                  variant="h3"
                  gutterBottom
                  sx={{
                    color: colors.brageDarkBlue,
                    fontWeight: 700,
                    mb: 2,
                  }}
                >
                  Brage Finans Kickoff
                </Typography>
                <Typography
                  variant="body1"
                  gutterBottom
                  sx={{
                    color: colors.textGray,
                    mb: 4,
                    fontSize: "1.05rem",
                  }}
                >
                  Du må logge inn for å melde deg på.
                </Typography>
                <Button
                  variant="contained"
                  sx={{
                    mt: 2,
                    bgcolor: colors.brageDarkBlue,
                    color: colors.white,
                    "&:hover": {
                      bgcolor: colors.brageDarkBlue,
                      filter: "brightness(1.1)",
                    },
                    py: 1.5,
                    px: 5,
                    fontSize: "1rem",
                    fontWeight: 600,
                    textTransform: "none",
                    borderRadius: 2,
                    boxShadow: "none",
                  }}
                  onClick={login}
                >
                  Logg inn med jobbkonto
                </Button>
              </CardContent>
            </Card>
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
          sx={{
            bgcolor: selectedActivity?.color,
            color: colors.white,
            fontWeight: 700,
          }}
        >
          Bekreft påmelding - {selectedActivity?.name}
        </DialogTitle>
        <DialogContent sx={{ mt: 3 }}>
          <Box sx={{ mb: 3 }}>
            <Typography
              variant="body1"
              sx={{ mb: 1.5, color: colors.textGray, fontWeight: 600 }}
            >
              Sted: {selectedActivity?.location}
            </Typography>
            <Typography
              variant="body1"
              sx={{ mb: 1.5, color: colors.textGray, fontWeight: 600 }}
            >
              Tidspunkt: {selectedActivity?.time}
            </Typography>
            <Typography
              variant="body1"
              sx={{ mb: 2, color: colors.textGray, fontWeight: 600 }}
            >
              Ansvarlig: {selectedActivity?.responsible.name}
            </Typography>

            <Typography
              variant="body2"
              sx={{ mb: 2, color: colors.textGray, lineHeight: 1.7 }}
            >
              {selectedActivity?.detailedInfo}
            </Typography>

            {selectedActivity?.requirements && (
              <Box
                sx={{
                  bgcolor: colors.gray,
                  p: 2,
                  borderRadius: 2,
                  mb: 2,
                }}
              >
                <Typography
                  variant="body2"
                  sx={{
                    color: colors.textGray,
                    fontWeight: 600,
                    mb: 1,
                  }}
                >
                  Antrekk:
                </Typography>
                <Typography
                  variant="body2"
                  sx={{ color: colors.textGray, lineHeight: 1.6 }}
                >
                  {selectedActivity?.requirements}
                </Typography>
              </Box>
            )}

            {selectedActivity?.extraInfo &&
              selectedActivity.extraInfo.length > 0 && (
                <Box sx={{ mb: 2 }}>
                  <Typography
                    variant="body2"
                    sx={{
                      color: colors.textGray,
                      fontWeight: 600,
                      mb: 1,
                    }}
                  >
                    Viktig informasjon:
                  </Typography>
                  {selectedActivity.extraInfo.map((info, index) => (
                    <Typography
                      key={index}
                      variant="body2"
                      sx={{
                        color: colors.textGray,
                        mb: 0.5,
                        pl: 2,
                        lineHeight: 1.6,
                      }}
                    >
                      • {info}
                    </Typography>
                  ))}
                </Box>
              )}

            <Box
              sx={{
                bgcolor: colors.gray,
                p: 2.5,
                borderRadius: 2,
                mb: 3,
                borderLeft: `3px solid ${colors.brageDarkBlue}`,
              }}
            >
              <Typography
                variant="body2"
                sx={{
                  color: colors.textGray,
                  lineHeight: 1.6,
                  fontSize: "0.9rem",
                }}
              >
                Du vil motta en SMS fra aktivitetsansvarlig med detaljer om
                oppmøte.
              </Typography>
            </Box>
          </Box>

          {loadingPhone ? (
            <Box sx={{ display: "flex", alignItems: "center", gap: 2, mb: 2 }}>
              <CircularProgress size={20} />
              <Typography>Henter mobilnummer...</Typography>
            </Box>
          ) : null}

          <TextField
            fullWidth
            label="Mobilnummer *"
            value={phone}
            onChange={(e) => setPhone(e.target.value)}
            variant="outlined"
            placeholder="Skriv inn ditt mobilnummer"
            disabled={loadingPhone}
            helperText="Nødvendig for SMS fra aktivitetsansvarlig"
            sx={{
              "& .MuiOutlinedInput-root": {
                "&:hover fieldset": {
                  borderColor: selectedActivity?.color,
                },
                "&.Mui-focused fieldset": {
                  borderColor: selectedActivity?.color,
                },
              },
              "& .MuiInputLabel-root.Mui-focused": {
                color: selectedActivity?.color,
              },
            }}
          />
        </DialogContent>
        <DialogActions sx={{ p: 3, pt: 2 }}>
          <Button
            onClick={handleCloseModal}
            sx={{
              color: colors.textGray,
              textTransform: "none",
            }}
          >
            Avbryt
          </Button>
          <Button
            onClick={handleConfirmRegistration}
            variant="contained"
            disabled={!phone || loadingPhone}
            sx={{
              bgcolor: selectedActivity?.color,
              color: colors.white,
              "&:hover": {
                bgcolor: selectedActivity?.color,
                filter: "brightness(0.9)",
              },
              textTransform: "none",
              px: 4,
            }}
          >
            Bekreft påmelding
          </Button>
        </DialogActions>
      </Dialog>
    </Box>
  );
}
