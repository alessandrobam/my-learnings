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

  // Delegated Microsoft Graph permissions. Files.ReadWrite = read lessons
  // from OneDrive + write new-lesson request files. User.Read = profile.
  // offline_access = refresh token so you stay signed in.
  scopes: ["Files.ReadWrite", "User.Read", "offline_access"],

  // OneDrive folder whose subfolders are the podcast series.
  // Each subfolder = one topic/series, each audio file inside = one episode.
  rootFolderPath: "Alessandro BAM - One Drive/Skills/My Learnings",

  // Drive-root folder where in-app "New lesson" requests are written as
  // JSON files. Deliberately outside rootFolderPath so it never shows up
  // as a series.
  requestsFolderName: "My Learnings Requests",

  // Drive-root folder for app settings, sibling of the requests folder and
  // outside rootFolderPath so it never shows up as a series. Persistent
  // context profiles live here as plain-text files.
  settingsFolderName: "My Learnings Settings",

  // Audio file extensions treated as episodes.
  audioExtensions: [".m4a", ".mp3", ".wav", ".ogg", ".aac"],
};

export const isConfigured = () =>
  CONFIG.clientId && CONFIG.clientId !== "REPLACE_WITH_AZURE_CLIENT_ID";
