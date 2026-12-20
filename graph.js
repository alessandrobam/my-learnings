// ─────────────────────────────────────────────────────────────────────────────
// Microsoft Graph access: list series (subfolders of the root learning
// folder), list episodes (audio files in a series folder), fetch fresh
// download URLs, and download episode audio for offline playback.
// ─────────────────────────────────────────────────────────────────────────────

import { CONFIG } from "./config.js";
import { getAccessToken } from "./auth.js";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export class AuthRequiredError extends Error {
  constructor() {
    super("Sign-in required");
    this.name = "AuthRequiredError";
  }
}

async function graphFetch(path, { retryOn401 = true } = {}) {
  const token = await getAccessToken();
  if (!token) throw new AuthRequiredError();

  const url = path.startsWith("http") ? path : `${GRAPH_BASE}${path}`;
  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (response.status === 401 && retryOn401) {
    // Token may have been revoked early: refresh once and retry.
    const fresh = await getAccessToken({ forceRefresh: true });
    if (!fresh) throw new AuthRequiredError();
    return graphFetch(path, { retryOn401: false });
  }
  if (response.status === 401) throw new AuthRequiredError();
  if (!response.ok) {
    let detail = "";
    try {
      const body = await response.json();
      detail = body?.error?.message || "";
    } catch {
      /* ignore */
    }
    throw new Error(
      `OneDrive request failed (${response.status})${detail ? `: ${detail}` : ""}`
    );
  }
  return response.json();
}

// Follow @odata.nextLink pagination and return all items.
async function graphList(path) {
  const items = [];
  let next = path;
  while (next) {
    const page = await graphFetch(next);
    items.push(...(page.value || []));
    next = page["@odata.nextLink"] || null;
  }
  return items;
}

const naturalCompare = (a, b) =>
  a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" });

// Series = subfolders of the My Learnings root folder, sorted by name.
// Resolution is deliberately forgiving: try the configured path and known
// variants, then search the drive for a matching folder by name.
export async function listSeries() {
  const select =
    `?$select=id,name,folder,createdDateTime,lastModifiedDateTime&$top=200`;
  const folderName = CONFIG.rootFolderPath.split("/").filter(Boolean).pop();
  const candidates = [
    ...new Set([
      CONFIG.rootFolderPath,
      "Alessandro BAM - One Drive/Skills/My Learnings",
      "Skills/My Learnings",
      "My Learnings",
      "Documents/Skills/My Learnings",
    ]),
  ];
  let items = null;
  let lastError = null;
  for (const path of candidates) {
    const encodedPath = path.split("/").map(encodeURIComponent).join("/");
    try {
      items = await graphList(
        `/me/drive/root:/${encodedPath}:/children${select}`
      );
      break;
    } catch (error) {
      lastError = error;
      if (!String(error?.message || "").includes("(404)")) throw error;
    }
  }
  if (!items) {
    const matches = await graphList(
      `/me/drive/root/search(q='${encodeURIComponent(folderName)}')` +
        `?$select=id,name,folder,parentReference&$top=50`
    ).catch(() => []);
    const folders = matches.filter((item) => item.folder);
    const folder =
      folders.find((item) => item.name === folderName) ||
      folders.find((item) =>
        item.name.toLowerCase().includes("learning")
      );
    if (!folder) {
      throw new Error(
        `Couldn't find a "${folderName}" folder in your OneDrive ` +
          `(tried: ${candidates.join(" · ")}). ` +
          `Check the folder name in OneDrive and tell Muse what it is.`
      );
    }
    items = await graphList(
      `/me/drive/items/${encodeURIComponent(folder.id)}/children${select}`
    );
  }
  return items
    .filter((item) => item.folder)
    .map((item) => ({
      id: item.id,
      name: item.name,
      childCount: item.folder.childCount ?? null,
      createdAt: item.createdDateTime || null,
      modifiedAt: item.lastModifiedDateTime || null,
    }))
    .sort((a, b) => naturalCompare(a.name, b.name));
}

function isAudioFile(name) {
  const lower = name.toLowerCase();
  return CONFIG.audioExtensions.some((ext) => lower.endsWith(ext));
}

const IMAGE_EXTENSIONS = [".png", ".jpg", ".jpeg", ".webp"];

function isImageFile(name) {
  const lower = name.toLowerCase();
  return IMAGE_EXTENSIONS.some((ext) => lower.endsWith(ext));
}

const baseName = (name) => name.replace(/\.[^.]+$/, "");

// Episodes = audio files in a series folder, natural filename sort so
// "Chapter 2" comes before "Chapter 10". An image file with the identical
// base name (e.g. "Chapter 1 - Foundations.png" next to the .m4a) is the
// episode's infographic and rides along as imageUrl/imageId.
export async function listEpisodes(folderId) {
  const items = await graphList(
    `/me/drive/items/${encodeURIComponent(folderId)}/children?$top=200`
  );
  const imagesByBaseName = new Map();
  for (const item of items) {
    if (item.file && isImageFile(item.name)) {
      const key = baseName(item.name);
      if (!imagesByBaseName.has(key)) imagesByBaseName.set(key, item);
    }
  }
  return items
    .filter((item) => item.file && isAudioFile(item.name))
    .map((item) => {
      const title = baseName(item.name);
      const image = imagesByBaseName.get(title) || null;
      return {
        id: item.id,
        name: item.name,
        title,
        size: item.size ?? null,
        durationMs: item.audio?.duration ?? null,
        downloadUrl: item["@microsoft.graph.downloadUrl"] || null,
        imageUrl: image?.["@microsoft.graph.downloadUrl"] || null,
        imageId: image?.id || null,
      };
    })
    .sort((a, b) => naturalCompare(a.name, b.name));
}

// downloadUrls are pre-authenticated but expire after a while. Fetch a fresh
// one for an episode (used when playback errors on a stale URL).
export async function getFreshDownloadUrl(itemId) {
  const item = await graphFetch(
    `/me/drive/items/${encodeURIComponent(itemId)}` +
      `?$select=id,name,@microsoft.graph.downloadUrl`
  );
  return item["@microsoft.graph.downloadUrl"] || null;
}

// Download the full audio as a Blob for offline storage, reporting progress
// (0..1, or null when the size is unknown). Tries the authenticated Graph
// /content endpoint first, then the pre-authenticated downloadUrl.
export async function downloadEpisodeBlob(episode, onProgress) {
  const token = await getAccessToken();
  if (!token) throw new AuthRequiredError();

  const attempts = [
    () =>
      fetch(
        `${GRAPH_BASE}/me/drive/items/${encodeURIComponent(episode.id)}/content`,
        { headers: { Authorization: `Bearer ${token}` } }
      ),
  ];
  if (episode.downloadUrl) {
    attempts.push(() => fetch(episode.downloadUrl));
  }

  let lastError = null;
  for (const attempt of attempts) {
    try {
      const response = await attempt();
      if (!response.ok) throw new Error(`Download failed (${response.status})`);
      return await readBlobWithProgress(response, episode.size, onProgress);
    } catch (error) {
      lastError = error;
    }
  }
  throw lastError || new Error("Download failed");
}

async function readBlobWithProgress(response, expectedSize, onProgress) {
  const contentType =
    response.headers.get("Content-Type") || "application/octet-stream";
  if (!response.body?.getReader || !onProgress) {
    return response.blob();
  }
  const total =
    Number(response.headers.get("Content-Length")) || expectedSize || null;
  const reader = response.body.getReader();
  const chunks = [];
  let received = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    received += value.byteLength;
    onProgress(total ? Math.min(received / total, 1) : null);
  }
  return new Blob(chunks, { type: contentType });
}
