// ─────────────────────────────────────────────────────────────────────────────
// My Learnings — app configuration
// This is the ONLY file you need to edit before deploying.
// See README.md for how to register the Azure app and get the client ID.
// ─────────────────────────────────────────────────────────────────────────────

export const CONFIG = {
  // Application (client) ID from your Azure app registration.
  clientId: "17fa9b97-7341-49fe-be5c-50a8d1a1afbd",

  // Personal Microsoft accounts only (hotmail.com / outlook.com / live.com).
  authority: "https://login.microsoftonline.com/consumers",

  // Delegated Microsoft Graph permissions. Files.Read = read-only OneDrive.
  // offline_access = refresh token so you stay signed in.
  scopes: ["Files.Read", "User.Read", "offline_access"],

  // OneDrive folder whose subfolders are the podcast series.
  // Each subfolder = one topic/series, each audio file inside = one episode.
  rootFolderPath: "Alessandro BAM - One Drive/Skills/My Learnings",

  // Audio file extensions treated as episodes.
  audioExtensions: [".m4a", ".mp3", ".wav", ".ogg", ".aac"],
};

export const isConfigured = () =>
  CONFIG.clientId && CONFIG.clientId !== "REPLACE_WITH_AZURE_CLIENT_ID";
