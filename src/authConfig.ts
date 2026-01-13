import type { Configuration } from "@azure/msal-browser";

export const msalConfig: Configuration = {
  auth: {
    clientId: "e5f13576-809b-4214-9121-4f739c7a9df7",
    authority:
      "https://login.microsoftonline.com/70f40288-9a8c-4a7f-a3a0-7cef17f40b4d",
    redirectUri: window.location.origin,
  },
  cache: {
    cacheLocation: "localStorage",
    storeAuthStateInCookie: false,
  },
};

export const loginRequest = {
  scopes: ["User.Read", "Sites.ReadWrite.All"],
};
