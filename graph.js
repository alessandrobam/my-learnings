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

async function graphFetch(
  path,
  { retryOn401 = true, method = "GET", body = null, contentType = null } = {}
) {
  const token = await getAccessToken();
  if (!token) throw new AuthRequiredError();

  const url = path.startsWith("http") ? path : `${GRAPH_BASE}${path}`;
  const headers = { Authorization: `Bearer ${token}` };
  if (contentType) headers["Content-Type"] = contentType;
  const response = await fetch(url, { method, headers, body });

  if (response.status === 401 && retryOn401) {
    // Token may have been revoked early: refresh once and retry.
    const fresh = await getAccessToken({ forceRefresh: true });
    if (!fresh) throw new AuthRequiredError();
    return graphFetch(path, {
      retryOn401: false,
      method,
      body,
      contentType,
    });
  }
  if (response.status === 401) throw new AuthRequiredError();
  if (!response.ok) {
    let detail = "";
    try {
      const errorBody = await response.json();
      detail = errorBody?.error?.message || "";
    } catch {
      /* ignore */
    }
    const error = new Error(
      `OneDrive request failed (${response.status})${detail ? `: ${detail}` : ""}`
    );
    error.status = response.status;
    throw error;
  }
  if (response.status === 204) return null;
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

// ── Course mode metadata ─────────────────────────────────────────────────────
// A course folder may carry a tiny "_mode.json" file: {"mode":
// "engagement-brief" | "skill-dive"} (legacy "quick-learn" also accepted).
// The lesson watcher writes it for new courses; the app only reads it.
// listSeries finds all of them with ONE drive search (no per-folder
// requests); listEpisodes also spots it in the folder listing it already
// fetched, so the detail view is right even if search indexing lags.

export const MODE_METADATA_FILE = "_mode.json";
const MODE_METADATA_NAMES = ["_mode.json", "mode.json"];

export function normalizeMode(value) {
  const mode = String(value || "").trim().toLowerCase();
  if (mode === "engagement-brief" || mode === "quick-learn" || mode === "brief") {
    return "engagement-brief";
  }
  if (mode === "skill-dive" || mode === "skill") return "skill-dive";
  return null;
}

function isModeMetadataFile(item) {
  return Boolean(
    item?.file && MODE_METADATA_NAMES.includes(item.name.toLowerCase())
  );
}

async function downloadMode(item) {
  const url = item?.["@microsoft.graph.downloadUrl"];
  if (!url) return null;
  try {
    const response = await fetch(url);
    if (!response.ok) return null;
    const data = await response.json();
    return normalizeMode(data?.mode);
  } catch {
    return null;
  }
}

// Map of series folder id -> mode, from one search across the drive.
// Any failure (old token, search hiccup) just means no metadata modes;
// the app falls back to its known-course map.
async function fetchSeriesModes(seriesIds) {
  const modes = new Map();
  if (!seriesIds.size) return modes;
  let items;
  try {
    items = await graphList(
      `/me/drive/root/search(q='mode.json')` +
        `?$select=id,name,file,parentReference,@microsoft.graph.downloadUrl&$top=100`
    );
  } catch {
    return modes;
  }
  // "_mode.json" wins over "mode.json" when a folder somehow has both.
  const candidates = items
    .filter(isModeMetadataFile)
    .filter((item) => seriesIds.has(item.parentReference?.id))
    .sort((a, b) => a.name.localeCompare(b.name));
  await Promise.all(
    candidates.map(async (item) => {
      const folderId = item.parentReference.id;
      if (modes.has(folderId)) return;
      const mode = await downloadMode(item);
      if (mode && !modes.has(folderId)) modes.set(folderId, mode);
    })
  );
  return modes;
}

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
  const series = items
    .filter((item) => item.folder)
    .map((item) => ({
      id: item.id,
      name: item.name,
      childCount: item.folder.childCount ?? null,
      createdAt: item.createdDateTime || null,
      modifiedAt: item.lastModifiedDateTime || null,
      mode: null,
      modeSource: null,
    }))
    .sort((a, b) => naturalCompare(a.name, b.name));
  const modes = await fetchSeriesModes(new Set(series.map((s) => s.id)));
  for (const item of series) {
    if (modes.has(item.id)) {
      item.mode = modes.get(item.id);
      item.modeSource = "metadata";
    }
  }
  return series;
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
  const episodes = items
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
  // Mode metadata rides along on the array (episodes.mode) so callers keep
  // the plain-array shape; null when the folder has no _mode.json.
  const metadata = items
    .filter(isModeMetadataFile)
    .sort((a, b) => a.name.localeCompare(b.name))[0];
  episodes.mode = metadata ? await downloadMode(metadata) : null;
  return episodes;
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

// ── Lesson requests ──────────────────────────────────────────────────────────
// In-app "New lesson" requests are small JSON files in a drive-root folder
// (CONFIG.requestsFolderName), outside the series tree. An agent picks them
// up, generates the series into Skills/My Learnings, and may flip the JSON
// status to "done". Writing needs the Files.ReadWrite scope; a token issued
// before that scope was added gets a 403 here (error.status === 403).

function slugifyTopic(topic) {
  const slug = String(topic)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 60)
    .replace(/-+$/g, "");
  return slug || "lesson";
}

// "2026-12-20T143000Z-langchain.json" — sortable, and the topic slug stays
// readable even without downloading the file.
function requestFileName(request) {
  const stamp = request.requestedAt
    .replace(/[-:]/g, "")
    .replace(/\.\d+Z$/, "Z");
  return `${stamp}-${slugifyTopic(request.topic)}.json`;
}

export async function submitLessonRequest(request) {
  const folder = CONFIG.requestsFolderName;
  try {
    await graphFetch("/me/drive/root/children", {
      method: "POST",
      contentType: "application/json",
      body: JSON.stringify({
        name: folder,
        folder: {},
        "@microsoft.graph.conflictBehavior": "fail",
      }),
    });
  } catch (error) {
    // 409 = folder already exists, which is exactly what we want.
    if (error.status !== 409) throw error;
  }
  const path =
    `/me/drive/root:/${encodeURIComponent(folder)}` +
    `/${encodeURIComponent(requestFileName(request))}:/content` +
    `?@microsoft.graph.conflictBehavior=rename`;
  return graphFetch(path, {
    method: "PUT",
    contentType: "application/json",
    body: JSON.stringify(request, null, 2),
  });
}

// Pending requests, newest first. Missing folder (404) simply means none
// yet. Each JSON is tiny, so download up to 20 for the real topic/status;
// fall back to parsing the filename when a download fails.
export async function listLessonRequests() {
  let items;
  try {
    items = await graphList(
      `/me/drive/root:/${encodeURIComponent(CONFIG.requestsFolderName)}:` +
        `/children?$top=100`
    );
  } catch (error) {
    if (error.status === 404 || String(error?.message || "").includes("(404)")) {
      return [];
    }
    throw error;
  }
  const files = items
    .filter((item) => item.file && item.name.toLowerCase().endsWith(".json"))
    .sort((a, b) => b.name.localeCompare(a.name))
    .slice(0, 20);
  const requests = await Promise.all(
    files.map(async (file) => {
      const fallback = requestFromFileName(file);
      const url = file["@microsoft.graph.downloadUrl"];
      if (!url) return fallback;
      try {
        const response = await fetch(url);
        if (!response.ok) return fallback;
        const data = await response.json();
        return {
          id: file.id || null,
          fileName: file.name,
          topic: data.topic || fallback.topic,
          mode: data.mode || null,
          engagementName: data.engagementName || "",
          description: data.description || "",
          context: data.context || "",
          chapters: data.chapters ?? null,
          length: data.length || null,
          language: data.language || null,
          status: data.status || "requested",
          requestedAt: data.requestedAt || fallback.requestedAt,
        };
      } catch {
        return fallback;
      }
    })
  );
  return requests.filter((request) => request.topic);
}

function requestFromFileName(file) {
  const match = file.name.match(
    /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})Z-(.+)\.json$/i
  );
  if (!match) {
    return {
      id: file.id || null,
      fileName: file.name,
      topic: baseName(file.name),
      status: "requested",
      requestedAt: file.createdDateTime || null,
    };
  }
  const [, y, mo, d, h, mi, s, slug] = match;
  return {
    id: file.id || null,
    fileName: file.name,
    topic: slug.replace(/-/g, " "),
    status: "requested",
    requestedAt: `${y}-${mo}-${d}T${h}:${mi}:${s}Z`,
  };
}

// Delete one pending request file. Accepts the request object from
// listLessonRequests (id preferred, fileName as path fallback) or a bare
// item id string. OneDrive sends the file to the recycle bin; a 404 means
// it is already gone, which counts as success.
export async function deleteLessonRequest(request) {
  const id = typeof request === "string" ? request : request?.id;
  const fileName = typeof request === "string" ? null : request?.fileName;
  let path;
  if (id) {
    path = `/me/drive/items/${encodeURIComponent(id)}`;
  } else if (fileName) {
    path =
      `/me/drive/root:/${encodeURIComponent(CONFIG.requestsFolderName)}` +
      `/${encodeURIComponent(fileName)}:`;
  } else {
    throw new Error("This request can't be deleted from the app.");
  }
  try {
    await graphFetch(path, { method: "DELETE" });
  } catch (error) {
    if (error.status === 404) return; // already gone = deleted
    throw error;
  }
}
