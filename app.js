// ─────────────────────────────────────────────────────────────────────────────
// My Learnings — PWA podcast player for OneDrive learning series.
// Series = subfolders of CONFIG.rootFolderPath; episodes = audio files inside.
// ─────────────────────────────────────────────────────────────────────────────

import { CONFIG, isConfigured } from "./config.js";
import {
  handleRedirect,
  isSignedIn,
  signIn,
  signOut,
} from "./auth.js";
import {
  AuthRequiredError,
  listSeries,
  listEpisodes,
  getFreshDownloadUrl,
  downloadEpisodeBlob,
  submitLessonRequest,
  listLessonRequests,
  updateLessonRequest,
  deleteLessonRequest,
  normalizeMode,
  loadContextProfiles,
  saveContextProfile,
  cachedContextProfiles,
} from "./graph.js";

// ── Constants & state ────────────────────────────────────────────────────────

const AUDIO_CACHE = "learnings-audio-v1";
const PROGRESS_KEY = "learnings.progress.v1";
const SPEED_KEY = "learnings.speed.v1";
const LAST_PLAYED_KEY = "learnings.lastPlayed.v1";
const SERIES_STATS_KEY = "learnings.seriesStats.v1";
const LIBRARY_VIEW_KEY = "learnings.libraryView.v1";
const ARCHIVED_KEY = "learnings.archivedSeries.v1";
const SPEEDS = [0.75, 1, 1.25, 1.5, 1.75, 2];
const PLAY_PATH = "M8 5.6v12.8a1 1 0 0 0 1.53.85l10.2-6.4a1 1 0 0 0 0-1.7L9.53 4.75A1 1 0 0 0 8 5.6z";
const PAUSE_PATH = "M7 5h3a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1zm7 0h3a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1h-3a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1z";
const HEADPHONES_PATH =
  "M12 1c-4.97 0-9 4.03-9 9v7c0 1.66 1.34 3 3 3h3v-8H5v-2c0-3.87 3.13-7 7-7s7 3.13 7 7v2h-4v8h3c1.66 0 3-1.34 3-3v-7c0-4.97-4.03-9-9-9z";

const state = {
  series: [],
  currentSeries: null,
  episodes: [],
  queue: null, // { series, episodes, index }
  downloadedIds: new Set(),
  downloading: new Map(), // episodeId -> 0..1 | null
  speed: Number(localStorage.getItem(SPEED_KEY)) || 1,
  scrubbing: false,
  pendingSeek: null,
  lastKnownPosition: 0,
  retriedFreshUrl: false,
  objectUrl: null,
  playingFromCache: false,
  lastProgressSave: 0,
  infographicOpen: false,
  infographicZoomed: false,
  infographicRetried: false,
  // Viewer target: { key, kind: "episode"|"summary", title, image } where
  // image is the episode or summary-image object carrying imageUrl/imageId.
  infographicTarget: null,
  // Opened from course detail: don't auto-swap when the episode changes.
  infographicPinned: false,
  // Course-level summary infographic for the open series, if any.
  summaryImage: null,
  // Artifacts gallery: ordered infographic pages (summary first, then
  // chapter infographics in episode order) + current page index.
  galleryPages: [],
  galleryIndex: 0,
  // Library layout: "list" (default) or "cards"; persisted per device.
  libraryView: localStorage.getItem(LIBRARY_VIEW_KEY) === "cards" ? "cards" : "list",
  archivedOpen: false,
  lessonSubmitting: false,
  // Total chapters for the next request, including the optional
  // technology-background chapter when its flag is on.
  lessonChapters: 4,
  pendingLessonRequests: [],
  confirmingDeleteRequestKey: null,
  deletingRequestKey: null,
  // Snapshot of the pending request being edited in the lesson form, or
  // null when the form is creating a new request.
  editingRequest: null,
  // Persistent context profiles (OneDrive-backed, cache-seeded so the
  // lesson form and Settings render instantly; refreshed in background).
  contextProfiles: cachedContextProfiles(),
  contextProfilesLoaded: false,
  contextProfilesLoading: false,
  contextProfilesPromise: null,
  contextProfilesError: "",
  contextProfileSaving: { professional: false, personal: false },
  settingsReturnToLesson: false,
};

const $ = (id) => document.getElementById(id);
const audio = $("audio");

// ── Small helpers ────────────────────────────────────────────────────────────

function escapeHtml(text) {
  return String(text).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
  }[c]));
}

function formatTime(seconds) {
  if (!Number.isFinite(seconds) || seconds < 0) return "0:00";
  const total = Math.floor(seconds);
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  return h > 0
    ? `${h}:${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`
    : `${m}:${String(s).padStart(2, "0")}`;
}

function formatBytes(bytes) {
  if (!bytes && bytes !== 0) return "";
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  return `${(bytes / 1024 / 1024 / 1024).toFixed(2)} GB`;
}

// ── Series artwork (generative, CSS-drawn) ───────────────────────────────────
// Each series gets a stable duotone palette, a pattern and a sans monogram,
// all derived from a hash of its name. Purely visual: styles.css draws it.

function hashName(name) {
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    hash = (hash * 31 + name.charCodeAt(i)) >>> 0;
  }
  return hash;
}

// [light, mid, deep] — curated night-study palettes
const ART_PALETTES = [
  ["#f2b766", "#8a3f1c", "#1d1210"], // ember
  ["#e8d5b0", "#2f5d55", "#0e1716"], // sea-glass
  ["#f09a8a", "#6b2a4a", "#180d14"], // plum & coral
  ["#c9d89a", "#3b4a22", "#11140c"], // moss
  ["#9fc6e8", "#24406b", "#0c111b"], // midnight blue
  ["#d7b6f2", "#4b2d78", "#120d1c"], // lilac
  ["#f2c5a0", "#7a2f2a", "#1a0f0e"], // oxblood
  ["#8fe0d0", "#1f5160", "#0b1418"], // tide
];

function seriesPalette(name) {
  const [a, b, c] = ART_PALETTES[hashName(name) % ART_PALETTES.length];
  return { a, b, c };
}

function seriesVars(name) {
  const { a, b, c } = seriesPalette(name);
  return `--art-a:${a};--art-b:${b};--art-c:${c};--series-a:${a};--series-b:${b};--series-c:${c}`;
}

function applySeriesVars(element, name) {
  const { a, b, c } = seriesPalette(name);
  element.style.setProperty("--series-a", a);
  element.style.setProperty("--series-b", b);
  element.style.setProperty("--series-c", c);
}

// "2026m10 - Capital Leader RFP" → { title: "Capital Leader RFP", kicker: "Oct 2026" }
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
function seriesDisplay(name) {
  const match = String(name).match(/^(\d{4})\s*m(\d{1,2})\s*[-–—:]\s*(.+)$/i);
  if (match && Number(match[2]) >= 1 && Number(match[2]) <= 12) {
    return { title: match[3].trim(), kicker: `${MONTHS[Number(match[2]) - 1]} ${match[1]}` };
  }
  return { title: String(name), kicker: "" };
}

// ── Course mode pill ─────────────────────────────────────────────────────────
// Single-word pill per course: "Brief" (Engagement Brief) or "Skill"
// (Skill Dive). Mode comes from the folder's _mode.json via graph.js;
// courses made before that existed fall back to this known-course map.
// Unknown courses get no pill — never guess a type.
const KNOWN_COURSE_MODES = [
  ["bpcs", "engagement-brief"],
  ["sap ecc", "engagement-brief"],
  ["langchain", "skill-dive"],
  ["personal productivity", "skill-dive"],
];

function fallbackCourseMode(seriesName) {
  const name = String(seriesName || "").toLowerCase();
  for (const [needle, mode] of KNOWN_COURSE_MODES) {
    if (name.includes(needle)) return mode;
  }
  return null;
}

function courseMode(series) {
  return normalizeMode(series?.mode) || fallbackCourseMode(series?.name);
}

function modePillHtml(mode) {
  const normalized = normalizeMode(mode);
  if (!normalized) return "";
  const brief = normalized === "engagement-brief";
  const label = brief ? "Brief" : "Skill";
  const full = brief ? "Engagement Brief" : "Skill Dive";
  return `<span class="mode-pill mode-pill-${brief ? "brief" : "skill"}" title="${full}" aria-label="${full}">${label}</span>`;
}

const MINOR_WORDS = new Set(["a", "an", "and", "the", "of", "in", "on", "for", "to", "with", "-", "&"]);
function monogram(name) {
  const words = seriesDisplay(name).title.split(/\s+/).filter(Boolean);
  const major = words.filter((w) => !MINOR_WORDS.has(w.toLowerCase()));
  const picked = (major.length ? major : words).slice(0, 2);
  return picked.map((w) => w.replace(/[^\p{L}\p{N}]/gu, "").charAt(0)).join("").toUpperCase() || "♪";
}

function artworkHtml(seriesName, { title = true } = {}) {
  const { title: cleanTitle, kicker } = seriesDisplay(seriesName);
  const pattern = (hashName(seriesName) >>> 3) % 4;
  return `
    <div class="artwork art-p${pattern}" style="${seriesVars(seriesName)}">
      <span class="art-pattern" aria-hidden="true"></span>
      <span class="art-top">
        <svg class="artwork-glyph" viewBox="0 0 24 24" aria-hidden="true"><path d="${HEADPHONES_PATH}"/></svg>
        <span class="art-kicker">${escapeHtml(kicker || "My Learnings")}</span>
      </span>
      <span>
        <span class="art-mono" aria-hidden="true">${escapeHtml(monogram(seriesName))}</span>
        ${title ? `<span class="artwork-title">${escapeHtml(cleanTitle)}</span>` : ""}
      </span>
    </div>`;
}

function miniArtworkHtml(seriesName) {
  return `<span class="mini-mono" aria-hidden="true">${escapeHtml(monogram(seriesName))}</span>`;
}

// Per-series listening stats, cached when a series' episodes are loaded so
// library cards can show progress without fetching every folder.
function loadSeriesStats() {
  try {
    return JSON.parse(localStorage.getItem(SERIES_STATS_KEY)) || {};
  } catch {
    return {};
  }
}

function saveSeriesStats(series, episodes) {
  const played = episodes.filter((ep) => getProgress(ep.id)?.played).length;
  const started = episodes.filter((ep) => {
    const p = getProgress(ep.id);
    return p && !p.played && p.position > 5;
  }).length;
  const all = loadSeriesStats();
  const lastActivityAt = Math.max(
    all[series.id]?.lastActivityAt || 0,
    ...episodes.map((ep) => getProgress(ep.id)?.updatedAt || 0)
  );
  all[series.id] = { total: episodes.length, played, started, lastActivityAt };
  try {
    localStorage.setItem(SERIES_STATS_KEY, JSON.stringify(all));
  } catch { /* storage full: progress rail is optional */ }
}

function touchSeriesActivity(seriesId) {
  if (!seriesId) return;
  const all = loadSeriesStats();
  all[seriesId] = { ...(all[seriesId] || {}), lastActivityAt: Date.now() };
  try {
    localStorage.setItem(SERIES_STATS_KEY, JSON.stringify(all));
  } catch { /* ignore */ }
}

// Most recent first: last played wins, then newest course folder.
function seriesActivityTime(series) {
  const stats = loadSeriesStats()[series.id];
  let lastPlayedAt = 0;
  try {
    const last = JSON.parse(localStorage.getItem(LAST_PLAYED_KEY));
    if (last?.seriesId === series.id) {
      lastPlayedAt = getProgress(last.episodeId)?.updatedAt || 0;
    }
  } catch { /* ignore */ }
  const folderAt = Date.parse(series.modifiedAt || series.createdAt || "") || 0;
  return Math.max(stats?.lastActivityAt || 0, lastPlayedAt, folderAt);
}

function lastPlayedSeriesId() {
  try {
    return JSON.parse(localStorage.getItem(LAST_PLAYED_KEY))?.seriesId || null;
  } catch {
    return null;
  }
}

let toastTimer = null;
// toast(message, ms, { label, onAction }) — optional action button (e.g. Undo).
function toast(message, ms = 4200, action = null) {
  const el = $("toast");
  el.innerHTML = "";
  const text = document.createElement("span");
  text.textContent = message;
  el.append(text);
  if (action) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "toast-action";
    button.textContent = action.label;
    button.addEventListener("click", () => {
      clearTimeout(toastTimer);
      el.hidden = true;
      action.onAction();
    });
    el.append(button);
  }
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (el.hidden = true), ms);
}

// ── Archived courses (swipe left in the library) ────────────────────────────
// { [seriesId]: { name, archivedAt } } — progress/stats are untouched.

function loadArchived() {
  try {
    return JSON.parse(localStorage.getItem(ARCHIVED_KEY)) || {};
  } catch {
    return {};
  }
}

function isArchived(seriesId) {
  return Boolean(loadArchived()[seriesId]);
}

function setArchived(series, archived) {
  const all = loadArchived();
  if (archived) all[series.id] = { name: series.name, archivedAt: Date.now() };
  else delete all[series.id];
  try {
    localStorage.setItem(ARCHIVED_KEY, JSON.stringify(all));
  } catch { /* storage full: archive just won't persist */ }
  renderSeries();
  renderContinue();
  const { title } = seriesDisplay(series.name);
  toast(
    archived ? `Archived “${title}”.` : `Unarchived “${title}”.`,
    5000,
    { label: "Undo", onAction: () => setArchived(series, !archived) }
  );
}

// ── Progress persistence ─────────────────────────────────────────────────────

function loadProgress() {
  try {
    return JSON.parse(localStorage.getItem(PROGRESS_KEY)) || {};
  } catch {
    return {};
  }
}

function getProgress(episodeId) {
  return loadProgress()[episodeId] || null;
}

function saveProgress(episodeId, patch) {
  const all = loadProgress();
  all[episodeId] = { ...(all[episodeId] || {}), ...patch, updatedAt: Date.now() };
  localStorage.setItem(PROGRESS_KEY, JSON.stringify(all));
}

function currentEpisode() {
  return state.queue ? state.queue.episodes[state.queue.index] : null;
}

function persistCurrentProgress(force = false) {
  const episode = currentEpisode();
  if (!episode || !Number.isFinite(audio.duration) || audio.duration === 0) return;
  const now = Date.now();
  if (!force && now - state.lastProgressSave < 4000) return;
  state.lastProgressSave = now;
  const ratio = audio.currentTime / audio.duration;
  saveProgress(episode.id, {
    position: audio.currentTime,
    duration: audio.duration,
    played: ratio >= 0.95,
  });
}

// ── Offline downloads (Cache Storage) ────────────────────────────────────────

const cacheKeyFor = (episodeId) =>
  `https://offline.learnings.local/audio/${encodeURIComponent(episodeId)}`;

async function refreshDownloadedIds() {
  try {
    const cache = await caches.open(AUDIO_CACHE);
    const keys = await cache.keys();
    state.downloadedIds = new Set(
      keys.map((req) => decodeURIComponent(new URL(req.url).pathname.split("/").pop()))
    );
  } catch {
    state.downloadedIds = new Set();
  }
}

async function getCachedAudioUrl(episodeId) {
  try {
    const cache = await caches.open(AUDIO_CACHE);
    const response = await cache.match(cacheKeyFor(episodeId));
    if (!response) return null;
    const blob = await response.blob();
    return URL.createObjectURL(blob);
  } catch {
    return null;
  }
}

async function downloadEpisode(episode) {
  if (state.downloading.has(episode.id) || state.downloadedIds.has(episode.id)) return;
  state.downloading.set(episode.id, 0);
  updateDownloadUi(episode.id);
  try {
    if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
    const blob = await downloadEpisodeBlob(episode, (ratio) => {
      state.downloading.set(episode.id, ratio);
      updateDownloadUi(episode.id);
    });
    const cache = await caches.open(AUDIO_CACHE);
    await cache.put(
      cacheKeyFor(episode.id),
      new Response(blob, {
        headers: {
          "Content-Type": blob.type || "audio/mp4",
          "Content-Length": String(blob.size),
        },
      })
    );
    state.downloadedIds.add(episode.id);
    toast(`Downloaded “${episode.title}” for offline listening.`);
  } catch (error) {
    if (error instanceof AuthRequiredError) return showSignIn();
    toast(`Download failed: ${error.message}`);
  } finally {
    state.downloading.delete(episode.id);
    updateDownloadUi(episode.id);
    renderStorageFooter();
  }
}

async function deleteDownload(episode) {
  try {
    const cache = await caches.open(AUDIO_CACHE);
    await cache.delete(cacheKeyFor(episode.id));
    state.downloadedIds.delete(episode.id);
    toast("Download removed.");
  } catch {
    toast("Could not remove the download.");
  }
  updateDownloadUi(episode.id);
  renderStorageFooter();
}

// ── Views ────────────────────────────────────────────────────────────────────

function showView(name) {
  $("signin-view").hidden = name !== "signin";
  $("library-view").hidden = name !== "library";
  $("series-view").hidden = name !== "series";
  $("settings-view").hidden = name !== "settings";
}

function showSignIn(errorMessage) {
  showView("signin");
  const warning = $("setup-warning");
  const button = $("signin-button");
  warning.hidden = isConfigured();
  button.disabled = !isConfigured();
  const errorEl = $("signin-error");
  errorEl.hidden = !errorMessage;
  errorEl.textContent = errorMessage || "";
}

function statusHtml({ loading = false, title = "", message = "", retryId = null }) {
  return `
    <div class="status-box">
      ${loading ? '<div class="spinner"></div>' : ""}
      ${title ? `<strong>${escapeHtml(title)}</strong>` : ""}
      ${message ? `<span>${escapeHtml(message)}</span>` : ""}
      ${retryId ? `<button class="retry-button" id="${retryId}" type="button">Try again</button>` : ""}
    </div>`;
}

// ── Library ──────────────────────────────────────────────────────────────────

async function loadLibrary({ quiet = false } = {}) {
  const status = $("library-status");
  if (!quiet && state.series.length === 0) {
    status.innerHTML = statusHtml({ loading: true, message: "Loading your series…" });
  }
  try {
    state.series = await listSeries();
    status.innerHTML = state.series.length
      ? ""
      : statusHtml({
          title: "No series yet",
          message: `No folders found in OneDrive under “${CONFIG.rootFolderPath}”. Add a topic folder there and it will appear here.`,
        });
    renderSeries();
    renderContinue();
    renderStorageFooter();
    // Pending lesson requests ride along; never block the library on them.
    refreshLessonRequests();
  } catch (error) {
    if (error instanceof AuthRequiredError) return showSignIn();
    status.innerHTML = statusHtml({
      title: "Couldn't load your library",
      message: error.message,
      retryId: "library-retry",
    });
    $("library-retry")?.addEventListener("click", () => loadLibrary());
  }
}

// Shared display data for a series in either library layout.
function seriesSummary(series) {
  const { title, kicker } = seriesDisplay(series.name);
  const stats = loadSeriesStats()[series.id];
  // childCount includes the _mode.json metadata file when present.
  const folderCount =
    series.childCount == null
      ? null
      : Math.max(series.childCount - (series.modeSource === "metadata" ? 1 : 0), 0);
  const count = stats?.total ?? folderCount;
  const nowPlaying = lastPlayedSeriesId() === series.id;
  let meta = count != null ? `${count} episode${count === 1 ? "" : "s"}` : "Series";
  let ratio = 0;
  if (stats?.total) {
    ratio = stats.played / stats.total;
    if (stats.played === stats.total) {
      meta = `<span class="done">Completed</span> · ${stats.total} episodes`;
    } else if (stats.played || stats.started) {
      meta = `${stats.played} of ${stats.total} played`;
      ratio = Math.max(ratio, 0.03);
    }
  }
  return { title, kicker, meta, ratio, nowPlaying, mode: courseMode(series) };
}

const NOW_BADGE_HTML =
  '<span class="now-badge"><span class="eq" aria-hidden="true"><i></i><i></i><i></i></span>Now playing</span>';

function seriesCardHtml(series) {
  const { title, kicker, meta, ratio, nowPlaying, mode } = seriesSummary(series);
  return `
      <button class="series-card" type="button" data-series-id="${escapeHtml(series.id)}">
        <div class="series-art">
          ${artworkHtml(series.name, { title: false })}
          ${nowPlaying ? NOW_BADGE_HTML : ""}
        </div>
        ${kicker ? `<div class="series-kicker">${escapeHtml(kicker)}</div>` : ""}
        <div class="series-name">${escapeHtml(title)}</div>
        <div class="series-meta-line">${modePillHtml(mode)}<span class="series-meta">${meta}</span></div>
        ${ratio > 0 ? `<div class="series-progress"><span style="width:${(ratio * 100).toFixed(1)}%"></span></div>` : ""}
      </button>`;
}

function seriesRowHtml(series) {
  const { title, kicker, meta, ratio, nowPlaying, mode } = seriesSummary(series);
  return `
      <button class="series-row" type="button" data-series-id="${escapeHtml(series.id)}">
        <span class="series-row-art">
          ${artworkHtml(series.name, { title: false })}
          ${nowPlaying ? NOW_BADGE_HTML : ""}
        </span>
        <span class="series-row-main">
          ${kicker ? `<span class="series-kicker">${escapeHtml(kicker)}</span>` : ""}
          <span class="series-row-name">${escapeHtml(title)}</span>
          <span class="series-meta-line">${modePillHtml(mode)}<span class="series-meta">${meta}</span></span>
          ${ratio > 0 ? `<span class="series-progress"><span style="width:${(ratio * 100).toFixed(1)}%"></span></span>` : ""}
        </span>
        <svg class="series-row-chevron" viewBox="0 0 24 24" width="22" height="22" aria-hidden="true"><path d="M8.59 16.59 10 18l6-6-6-6-1.41 1.41L13.17 12z"/></svg>
      </button>`;
}

const ARCHIVE_ICON_PATH =
  "M20.54 5.23 15 11H9l-5.54-5.77A1 1 0 0 0 3 6v2h18V6a1 1 0 0 0-.46-.77zM3 10v9a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-9H3zm13 5H8v-2h8v2z";
const UNARCHIVE_ICON_PATH =
  "M19 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V5a2 2 0 0 0-2-2zm-7 14-5-5 1.41-1.41L12 14.17l4.59-4.58L18 11l-6 6z";

// Wrap a row/card so a left swipe reveals the Archive/Unarchive action.
function swipeWrapHtml(innerHtml, series, archived) {
  const label = archived ? "Unarchive" : "Archive";
  return `
    <div class="swipe-wrap" data-swipe-id="${escapeHtml(series.id)}" data-archived="${archived}">
      <div class="swipe-action" aria-hidden="true">
        <svg viewBox="0 0 24 24" width="22" height="22"><path d="${archived ? UNARCHIVE_ICON_PATH : ARCHIVE_ICON_PATH}"/></svg>
        <span>${label}</span>
      </div>
      ${innerHtml}
    </div>`;
}

const SWIPE_THRESHOLD = 70;
let lastSwipeAt = 0;

// Pointer-based left swipe: only captures once horizontal intent is clear
// (touch-action: pan-y keeps vertical scrolling native), snaps back below
// the threshold, animates out and archives/unarchives past it.
function attachSwipe(wrap) {
  const surface = wrap.querySelector(".series-row, .series-card");
  if (!surface) return;
  let startX = 0, startY = 0, dx = 0, tracking = false, swiping = false;

  surface.addEventListener("pointerdown", (event) => {
    if (event.pointerType === "mouse" && event.button !== 0) return;
    startX = event.clientX;
    startY = event.clientY;
    dx = 0;
    tracking = true;
    swiping = false;
  });

  surface.addEventListener("pointermove", (event) => {
    if (!tracking) return;
    const moveX = event.clientX - startX;
    const moveY = event.clientY - startY;
    if (!swiping) {
      if (Math.abs(moveY) > 12 && Math.abs(moveY) >= Math.abs(moveX)) {
        tracking = false; // vertical scroll wins
        return;
      }
      if (moveX > -12 || Math.abs(moveX) < Math.abs(moveY) * 1.4) return;
      swiping = true;
      wrap.classList.add("swiping");
      try { surface.setPointerCapture(event.pointerId); } catch { /* ignore */ }
    }
    dx = Math.max(-170, Math.min(0, moveX));
    surface.style.transform = `translateX(${dx}px)`;
    wrap.classList.toggle("swipe-armed", dx <= -SWIPE_THRESHOLD);
  });

  const finish = () => {
    if (!tracking && !swiping) return;
    tracking = false;
    if (!swiping) return;
    swiping = false;
    lastSwipeAt = Date.now(); // suppress the click that follows a swipe
    wrap.classList.remove("swiping", "swipe-armed");
    const series = state.series.find((s) => s.id === wrap.dataset.swipeId);
    if (dx <= -SWIPE_THRESHOLD && series) {
      // Animate out, then commit (renderSeries rebuilds the list).
      wrap.style.height = `${wrap.offsetHeight}px`;
      requestAnimationFrame(() => {
        surface.style.transition = "transform 0.22s var(--ease-out), opacity 0.22s ease";
        surface.style.transform = "translateX(-110%)";
        surface.style.opacity = "0";
        wrap.style.transition = "height 0.26s var(--ease-out) 0.08s, opacity 0.2s ease";
        wrap.style.height = "0px";
        wrap.style.opacity = "0";
      });
      setTimeout(() => setArchived(series, wrap.dataset.archived !== "true"), 320);
    } else {
      surface.style.transition = "transform 0.28s var(--ease-spring)";
      surface.style.transform = "";
      setTimeout(() => (surface.style.transition = ""), 300);
    }
    dx = 0;
  };
  surface.addEventListener("pointerup", finish);
  surface.addEventListener("pointercancel", finish);
}

function renderSeries() {
  const archivedMap = loadArchived();
  const visible = state.series.filter((s) => !archivedMap[s.id]);
  const archived = state.series.filter((s) => archivedMap[s.id]);
  $("courses-heading").hidden = visible.length === 0;
  const list = $("series-list");
  const cards = state.libraryView === "cards";
  list.className = cards ? "series-grid" : "series-list";
  const byActivity = (a, b) =>
    seriesActivityTime(b) - seriesActivityTime(a) ||
    a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" });
  const sorted = [...visible].sort(byActivity);
  list.innerHTML = sorted.length
    ? sorted
        .map((series) =>
          swipeWrapHtml(cards ? seriesCardHtml(series) : seriesRowHtml(series), series, false)
        )
        .join("")
    : state.series.length
      ? `<p class="archived-hint">All courses are archived. Open Archived below to bring one back.</p>`
      : "";

  // Archived section: only when something is archived; collapsed by default.
  const section = $("archived-section");
  section.hidden = archived.length === 0;
  if (archived.length) {
    $("archived-toggle-label").textContent = `Archived (${archived.length})`;
    $("archived-toggle").setAttribute("aria-expanded", String(state.archivedOpen));
    section.classList.toggle("open", state.archivedOpen);
    const archivedList = $("archived-list");
    archivedList.hidden = !state.archivedOpen;
    $("archived-hint").hidden = !state.archivedOpen;
    archivedList.innerHTML = [...archived]
      .sort((a, b) => (archivedMap[b.id]?.archivedAt || 0) - (archivedMap[a.id]?.archivedAt || 0))
      .map((series) => swipeWrapHtml(seriesRowHtml(series), series, true))
      .join("");
  }

  document.querySelectorAll("[data-series-id]").forEach((card) => {
    card.addEventListener("click", () => {
      if (Date.now() - lastSwipeAt < 350) return; // that was a swipe, not a tap
      const series = state.series.find((s) => s.id === card.dataset.seriesId);
      if (series) openSeries(series);
    });
  });
  document.querySelectorAll(".swipe-wrap").forEach(attachSwipe);
}

function setLibraryView(view) {
  state.libraryView = view === "cards" ? "cards" : "list";
  try {
    localStorage.setItem(LIBRARY_VIEW_KEY, state.libraryView);
  } catch { /* private mode: choice just won't persist */ }
  syncLibraryViewToggle();
  renderSeries();
}

function syncLibraryViewToggle() {
  const cards = state.libraryView === "cards";
  $("view-list-button").setAttribute("aria-pressed", String(!cards));
  $("view-cards-button").setAttribute("aria-pressed", String(cards));
  $("view-list-button").classList.toggle("selected", !cards);
  $("view-cards-button").classList.toggle("selected", cards);
}

async function renderStorageFooter() {
  const footer = $("storage-footer");
  const count = state.downloadedIds.size;
  let usageText = "";
  try {
    const estimate = await navigator.storage?.estimate?.();
    if (estimate?.usage) usageText = ` · ${formatBytes(estimate.usage)} used on this device`;
  } catch { /* ignore */ }
  footer.hidden = false;
  footer.innerHTML =
    count === 0
      ? `Tip: download episodes to listen offline${usageText}.`
      : `${count} episode${count === 1 ? "" : "s"} downloaded for offline listening${usageText}.<br>
         <button id="clear-downloads" type="button">Remove all downloads</button>`;
  $("clear-downloads")?.addEventListener("click", async () => {
    if (!confirm("Remove all downloaded episodes from this device?")) return;
    await caches.delete(AUDIO_CACHE);
    state.downloadedIds.clear();
    renderStorageFooter();
    if (state.currentSeries) renderEpisodes();
    updatePlayerDownloadButton();
    toast("All downloads removed.");
  });
}

// ── Lesson requests ──────────────────────────────────────────────────────────
// "+ New lesson" writes a JSON request file to OneDrive (graph.js); pending
// requests are listed above the library until the series appears or the
// request is marked done. All failures here are silent — the library itself
// must never depend on them.

const normalizeForMatch = (text) =>
  String(text)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();

function requestAlreadyInLibrary(request) {
  const topic = normalizeForMatch(request.topic);
  if (!topic) return false;
  return state.series.some((series) => {
    const name = normalizeForMatch(seriesDisplay(series.name).title);
    const fullName = normalizeForMatch(series.name);
    return (
      name.includes(topic) ||
      topic.includes(name) ||
      fullName.includes(topic)
    );
  });
}

async function refreshLessonRequests() {
  let requests;
  try {
    requests = await listLessonRequests();
  } catch {
    return; // offline, old token, missing folder: no section, no fuss
  }
  state.pendingLessonRequests = requests.filter(
    (request) =>
      request.status !== "done" && !requestAlreadyInLibrary(request)
  );
  // A refresh must not resurrect a confirm/delete state for a gone row.
  const keys = new Set(state.pendingLessonRequests.map(requestKey));
  if (!keys.has(state.confirmingDeleteRequestKey)) {
    state.confirmingDeleteRequestKey = null;
  }
  if (!keys.has(state.deletingRequestKey)) {
    state.deletingRequestKey = null;
  }
  renderLessonRequests();
}

const requestKey = (request) => request.id || request.fileName || request.topic;

const TRASH_PATH =
  "M6 19c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z";
const PENCIL_PATH =
  "M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04c.39-.39.39-1.02 0-1.41l-2.34-2.34c-.39-.39-1.02-.39-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z";

function renderLessonRequests() {
  const pending = state.pendingLessonRequests;
  const section = $("requests-section");
  section.hidden = pending.length === 0;
  $("requests-list").innerHTML = pending
    .map((request) => {
      const key = requestKey(request);
      const date = request.requestedAt
        ? new Date(request.requestedAt).toLocaleDateString(undefined, {
            month: "short",
            day: "numeric",
            year: "numeric",
          })
        : "";
      const details = [
        date ? `Requested ${date}` : "Requested",
        request.chapters ? `${request.chapters} chapters` : "",
        request.includeTechBackground ? "+ Tech background" : "",
        request.length === "shorter" ? "Shorter episodes" : "",
        request.language || "",
      ]
        .filter(Boolean)
        .join(" · ");
      const title = request.engagementName || request.topic;
      const snippetText = String(
        request.description || request.context || ""
      ).trim();
      const contextHint = snippetText
        ? snippetText.length > 110
          ? `${snippetText.slice(0, 110)}…`
          : snippetText
        : "";
      const chip =
        request.status === "in-progress" ? "In progress" : "Requested";
      const deleting = state.deletingRequestKey === key;
      const confirming = state.confirmingDeleteRequestKey === key;
      const side = deleting
        ? `<span class="request-chip">Deleting…</span>`
        : confirming
          ? `<span class="request-confirm">
               <span class="request-confirm-label">Delete request?</span>
               <button class="request-confirm-yes" type="button" data-request-action="confirm-delete" data-request-key="${escapeHtml(key)}">Delete</button>
               <button class="request-confirm-cancel" type="button" data-request-action="cancel-delete" data-request-key="${escapeHtml(key)}">Cancel</button>
             </span>`
          : `<span class="request-chip">${escapeHtml(chip)}</span>
             <span class="request-actions">
               ${
                 request.status === "in-progress"
                   ? `<button class="request-edit" type="button" disabled aria-label="Edit request ${escapeHtml(title)} — already in progress, can't be edited" title="Already in progress — can't be edited">
                        <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="${PENCIL_PATH}"/></svg>
                      </button>`
                   : `<button class="request-edit" type="button" data-request-action="edit" data-request-key="${escapeHtml(key)}" aria-label="Edit request ${escapeHtml(title)}" title="Edit request">
                        <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="${PENCIL_PATH}"/></svg>
                      </button>`
               }
               <button class="request-delete" type="button" data-request-action="delete" data-request-key="${escapeHtml(key)}" aria-label="Delete request ${escapeHtml(title)}" title="Delete request">
                 <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="${TRASH_PATH}"/></svg>
               </button>
             </span>`;
      return `
      <div class="request-row">
        <span class="request-main">
          <span class="request-title-line">${modePillHtml(request.mode)}<span class="request-topic">${escapeHtml(title)}</span></span>
          <span class="request-meta">${escapeHtml(details)}</span>
          ${contextHint ? `<span class="request-context">${escapeHtml(contextHint)}</span>` : ""}
        </span>
        <span class="request-side">${side}</span>
      </div>`;
    })
    .join("");
}

// Inline confirm (no undo from the app once OneDrive deletes the file,
// though it lands in the OneDrive recycle bin). Only pending requests are
// deletable here — never courses.
async function handleRequestAction(event) {
  const button = event.target.closest("[data-request-action]");
  if (!button || state.deletingRequestKey) return;
  const key = button.dataset.requestKey;
  const action = button.dataset.requestAction;
  if (action === "edit") {
    const request = state.pendingLessonRequests.find(
      (item) => requestKey(item) === key
    );
    if (!request) return;
    if (request.status === "in-progress") {
      toast("Already in progress — this request can't be edited.");
      return;
    }
    state.confirmingDeleteRequestKey = null;
    openEditLessonForm(request);
    return;
  }
  if (action === "delete") {
    state.confirmingDeleteRequestKey = key;
    renderLessonRequests();
    return;
  }
  if (action === "cancel-delete") {
    state.confirmingDeleteRequestKey = null;
    renderLessonRequests();
    return;
  }
  if (action !== "confirm-delete") return;
  const request = state.pendingLessonRequests.find(
    (item) => requestKey(item) === key
  );
  if (!request) {
    state.confirmingDeleteRequestKey = null;
    renderLessonRequests();
    return;
  }
  state.confirmingDeleteRequestKey = null;
  state.deletingRequestKey = key;
  renderLessonRequests();
  try {
    await deleteLessonRequest(request);
    state.pendingLessonRequests = state.pendingLessonRequests.filter(
      (item) => requestKey(item) !== key
    );
    state.deletingRequestKey = null;
    renderLessonRequests();
    toast("Request deleted");
  } catch (error) {
    state.deletingRequestKey = null;
    renderLessonRequests();
    toast(
      error instanceof AuthRequiredError
        ? "Sign in again to delete this request."
        : "Couldn't delete that request. Try again."
    );
  }
}

// The lesson sheet doubles as the pending-request editor: edit mode swaps
// the title/submit copy and shows the edit note. state.editingRequest
// holds the snapshot being edited (null = creating a new request).
function setLessonFormMode(editing) {
  $("lesson-title").textContent = editing ? "Edit request" : "New lesson";
  $("lesson-sub").hidden = editing;
  $("lesson-edit-note").hidden = !editing;
  $("lesson-submit").textContent = editing ? "Save changes" : "Request lesson";
  $("lesson-view").setAttribute(
    "aria-label",
    editing ? "Edit pending lesson request" : "Request a new lesson"
  );
}

// Back to a clean new-request form. Saved persistent profiles stay.
// After a successful submit the mode/language selections are kept, as
// before; discarding an edit resets to the defaults.
function resetLessonFields({ mode = "engagement-brief", language = "English" } = {}) {
  $("lesson-topic").value = "";
  $("lesson-description").value = "";
  $("lesson-context").value = "";
  const techToggle = $("lesson-tech-background");
  if (techToggle) techToggle.checked = false;
  selectLessonOption("mode", mode);
  selectLessonOption("language", language);
  applyLessonMode(mode);
}

function openLessonForm() {
  // An edit interrupted by sign-in resumes as an edit, values intact;
  // otherwise this is a fresh new-request form.
  setLessonFormMode(Boolean(state.editingRequest));
  $("lesson-view").hidden = false;
  renderSavedContextPreview();
  // Refresh the saved-context preview from OneDrive in the background.
  refreshContextProfiles();
  setTimeout(() => $("lesson-topic").focus(), 60);
}

function openEditLessonForm(request) {
  state.editingRequest = { ...request };
  const mode = normalizeMode(request.mode) || "engagement-brief";
  // Set the flag before applyLessonMode so its chapter preset accounts
  // for it; the request's own chapter total overrides right after.
  const techToggle = $("lesson-tech-background");
  if (techToggle) {
    techToggle.checked =
      mode !== "skill-dive" && request.includeTechBackground === true;
  }
  selectLessonOption("mode", mode);
  applyLessonMode(mode);
  $("lesson-topic").value = request.engagementName || request.topic || "";
  $("lesson-description").value = request.description || "";
  $("lesson-context").value = request.context || "";
  if (Number(request.chapters) > 0) {
    setLessonChapters(Number(request.chapters));
  }
  if (["default", "shorter"].includes(request.length)) {
    selectLessonOption("length", request.length);
  }
  if (["English", "Portuguese"].includes(request.language)) {
    selectLessonOption("language", request.language);
  }
  setLessonFormMode(true);
  $("lesson-view").hidden = false;
  renderSavedContextPreview();
  refreshContextProfiles();
  setTimeout(() => $("lesson-topic").focus(), 60);
}

function closeLessonForm() {
  if (state.lessonSubmitting) return;
  $("lesson-view").hidden = true;
}

// Cancel/backdrop/Escape: discarding an edit leaves the pending request
// untouched and resets the sheet for the next new request.
function cancelLessonForm() {
  if (state.lessonSubmitting) return;
  if (state.editingRequest) {
    state.editingRequest = null;
    resetLessonFields();
    setLessonFormMode(false);
  }
  closeLessonForm();
}

function selectedLessonOption(group) {
  return (
    document.querySelector(
      `[data-option-group="${group}"] button.selected`
    )?.dataset.value || null
  );
}

function selectLessonOption(group, value) {
  document
    .querySelectorAll(`[data-option-group="${group}"] button`)
    .forEach((button) => {
      const selected = button.dataset.value === String(value);
      button.classList.toggle("selected", selected);
      button.setAttribute("aria-pressed", String(selected));
    });
}

// The chapter buttons are presets for the *total* chapter count. The
// technology-background flag adds/removes one from that total, which can
// land between presets (e.g. 7 + 1 = 8); state.lessonChapters is the
// source of truth and the label always shows the total.
function setLessonChapters(count) {
  const total = Math.max(1, Math.round(Number(count)) || 1);
  state.lessonChapters = total;
  selectLessonOption("chapters", String(total));
  const label = $("lesson-chapters-total");
  if (label) label.textContent = `· ${total} total`;
}

function includeTechBackground(mode) {
  return (
    mode !== "skill-dive" &&
    Boolean($("lesson-tech-background")?.checked)
  );
}

// The flag only applies to Engagement Brief: hide it for Skill Dive and
// clear it so a Skill Dive request can never carry it.
function syncTechBackgroundOption(mode) {
  const option = $("tech-background-option");
  const toggle = $("lesson-tech-background");
  const skillDive = mode === "skill-dive";
  if (option) option.hidden = skillDive;
  if (skillDive && toggle) toggle.checked = false;
}

// Persistent context profiles: professional feeds Engagement Brief,
// personal feeds Skill Dive. Stored as text files in OneDrive
// ("My Learnings Settings") and edited in Settings; localStorage is only
// a last-known cache. Included in each request JSON as persistentContext.
function profileContextTypeForMode(mode) {
  return mode === "skill-dive" ? "personal" : "professional";
}

function savedProfileContext(type) {
  return state.contextProfiles[type] || "";
}

const PROFILE_TYPES = ["professional", "personal"];

// Load profiles from OneDrive (migrating any pre-OneDrive on-device text).
// Deduped while in flight; never blocks the library — callers that need
// the freshest copy (lesson submit) await the returned promise, and any
// failure falls back to the cache already in state.
function refreshContextProfiles({ force = false } = {}) {
  if (state.contextProfilesPromise && !force) {
    return state.contextProfilesPromise;
  }
  if (state.contextProfilesPromise && force) {
    // A load is already running; its result is as fresh as a new one.
    return state.contextProfilesPromise;
  }
  state.contextProfilesLoading = true;
  renderSavedContextPreview();
  renderSettingsStatus();
  const promise = (async () => {
    try {
      const result = await loadContextProfiles();
      state.contextProfiles = {
        professional: result.professional || "",
        personal: result.personal || "",
      };
      state.contextProfilesLoaded = true;
      const failures = Object.values(result.errors || {});
      state.contextProfilesError = failures.length
        ? "Couldn't reach OneDrive for your saved context — showing the last copy on this device."
        : "";
      if (result.migrated?.length) {
        toast("Saved context moved to OneDrive › My Learnings Settings.");
      }
      return state.contextProfiles;
    } catch (error) {
      // A failed load still settles on the cache; Settings can edit that.
      if (!(error instanceof AuthRequiredError)) {
        state.contextProfilesLoaded = true;
      }
      state.contextProfilesError =
        error instanceof AuthRequiredError
          ? "Sign in again to load your saved context."
          : "Couldn't load your saved context from OneDrive — showing the last copy on this device.";
      if (error instanceof AuthRequiredError) throw error;
      return state.contextProfiles;
    } finally {
      state.contextProfilesLoading = false;
      if (state.contextProfilesPromise === promise) {
        state.contextProfilesPromise = null;
      }
      renderSavedContextPreview();
      renderSettingsProfiles();
      renderSettingsStatus();
    }
  })();
  state.contextProfilesPromise = promise;
  // Background callers don't await; keep an auth rejection from surfacing
  // as an unhandled rejection. Awaiting callers still see it.
  promise.catch(() => {});
  return promise;
}

// Read-only preview in the lesson form: exactly what will be included.
function renderSavedContextPreview() {
  const preview = $("saved-context-preview");
  if (!preview) return;
  const mode = selectedLessonOption("mode") || "engagement-brief";
  const type = profileContextTypeForMode(mode);
  const summary = $("saved-context-summary");
  if (summary) {
    summary.textContent =
      type === "personal"
        ? "Saved personal context"
        : "Saved professional context";
  }
  const help = $("saved-context-help");
  if (help) {
    help.textContent =
      type === "personal"
        ? "Included in every Skill Dive request, so you don't rewrite it each time. Saved to OneDrive › My Learnings Settings."
        : "Included in every Engagement Brief request, so you don't rewrite it each time. Saved to OneDrive › My Learnings Settings.";
  }
  const text = savedProfileContext(type).trim();
  if (text) {
    preview.textContent = text;
    preview.classList.remove("is-empty");
  } else {
    preview.textContent = state.contextProfilesLoading
      ? "Loading your saved context…"
      : `No saved ${type} context yet — add it in Settings and it will ride along with every ${
          type === "personal" ? "Skill Dive" : "Engagement Brief"
        }.`;
    preview.classList.add("is-empty");
  }
}

// ── Settings ─────────────────────────────────────────────────────────────────

function settingsField(type) {
  return $(`settings-${type}`);
}

function settingsProfileDirty(type) {
  const field = settingsField(type);
  return Boolean(field) && field.value !== savedProfileContext(type);
}

function renderSettingsStatus() {
  const status = $("settings-status");
  if (!status || $("settings-view").hidden) return;
  // Until the first OneDrive load settles, lock editing so a save can't
  // overwrite a profile this device hasn't seen yet.
  const locked =
    state.contextProfilesLoading && !state.contextProfilesLoaded;
  for (const type of PROFILE_TYPES) {
    const field = settingsField(type);
    if (field) field.disabled = locked;
    if (locked) {
      const button = $(`settings-${type}-save`);
      if (button) button.disabled = true;
    }
  }
  if (state.contextProfilesLoading && !state.contextProfilesLoaded) {
    status.innerHTML = statusHtml({
      loading: true,
      message: "Loading your saved context from OneDrive…",
    });
  } else if (state.contextProfilesError) {
    status.innerHTML = statusHtml({
      title: "Saved context",
      message: state.contextProfilesError,
      retryId: "settings-retry",
    });
    $("settings-retry")?.addEventListener("click", () =>
      refreshContextProfiles({ force: true }).catch(() => showSignIn())
    );
  } else {
    status.innerHTML = "";
  }
}

// Fill the Settings textareas from state, preserving unsaved edits.
function renderSettingsProfiles() {
  if ($("settings-view").hidden) return;
  for (const type of PROFILE_TYPES) {
    const field = settingsField(type);
    if (!field) continue;
    if (!settingsProfileDirty(type) || !state.contextProfilesLoaded) {
      field.value = savedProfileContext(type);
    }
    updateSettingsSaveState(type);
  }
}

function updateSettingsSaveState(type) {
  const indicator = $(`settings-${type}-state`);
  const button = $(`settings-${type}-save`);
  if (!indicator || !button) return;
  if (state.contextProfileSaving[type]) {
    indicator.textContent = "Saving…";
    button.disabled = true;
  } else if (settingsProfileDirty(type)) {
    indicator.textContent = "Unsaved changes";
    button.disabled = false;
  } else {
    indicator.textContent = savedProfileContext(type).trim()
      ? "Saved to OneDrive"
      : "";
    button.disabled = true;
  }
}

async function saveSettingsProfile(type) {
  const field = settingsField(type);
  if (!field || state.contextProfileSaving[type]) return;
  const text = field.value;
  state.contextProfileSaving[type] = true;
  updateSettingsSaveState(type);
  try {
    // Let an in-flight load settle first so it can't overwrite this save.
    if (state.contextProfilesPromise) {
      await state.contextProfilesPromise.catch(() => {});
    }
    await saveContextProfile(type, text);
    state.contextProfiles[type] = text;
    state.contextProfilesLoaded = true;
    state.contextProfilesError = "";
    renderSavedContextPreview();
    renderSettingsStatus();
    toast(
      type === "professional"
        ? "Professional context saved to OneDrive."
        : "Personal context saved to OneDrive."
    );
  } catch (error) {
    if (error instanceof AuthRequiredError) {
      $("settings-view").hidden = true;
      $("lesson-view").hidden = true;
      return showSignIn();
    }
    toast("Couldn't save to OneDrive. Check your connection and try again.", 6500);
    const indicator = $(`settings-${type}-state`);
    if (indicator) indicator.textContent = "Couldn't save — try again";
  } finally {
    state.contextProfileSaving[type] = false;
    // Recompute dirty/saved state, but keep a failure message visible.
    const indicator = $(`settings-${type}-state`);
    const failed = indicator?.textContent.startsWith("Couldn't save");
    if (!failed) updateSettingsSaveState(type);
    else if ($(`settings-${type}-save`)) {
      $(`settings-${type}-save`).disabled = false;
    }
  }
}

function openSettings({ focusType = null, returnToLesson = false } = {}) {
  state.settingsReturnToLesson = returnToLesson;
  if (returnToLesson) $("lesson-view").hidden = true;
  showView("settings");
  $("settings-scroll").scrollTop = 0;
  // Show the cached copy instantly, then refresh from OneDrive.
  for (const type of PROFILE_TYPES) {
    const field = settingsField(type);
    if (field && !settingsProfileDirty(type)) {
      field.value = savedProfileContext(type);
    }
    updateSettingsSaveState(type);
  }
  renderSettingsStatus();
  const focusField = () => {
    if (focusType && !$("settings-view").hidden) {
      settingsField(focusType)?.focus();
    }
  };
  refreshContextProfiles({ force: true })
    .then(focusField)
    .catch(() => {
      $("settings-view").hidden = true;
      $("lesson-view").hidden = true;
      showSignIn();
    });
  setTimeout(focusField, 80);
}

function closeSettings() {
  if (PROFILE_TYPES.some((type) => state.contextProfileSaving[type])) {
    toast("Still saving — one moment.");
    return;
  }
  const dirty = PROFILE_TYPES.filter((type) => settingsProfileDirty(type));
  if (
    dirty.length &&
    !confirm("You have unsaved context changes. Leave without saving?")
  ) {
    return;
  }
  // Discard unsaved edits so the next open shows what's actually saved.
  for (const type of dirty) {
    const field = settingsField(type);
    if (field) field.value = savedProfileContext(type);
    updateSettingsSaveState(type);
  }
  const returnToLesson = state.settingsReturnToLesson;
  state.settingsReturnToLesson = false;
  showView("library");
  if (returnToLesson) {
    renderSavedContextPreview();
    $("lesson-view").hidden = false;
  }
}

function bindSettings() {
  $("settings-button").addEventListener("click", () => openSettings());
  $("settings-back").addEventListener("click", closeSettings);
  $("saved-context-edit").addEventListener("click", () => {
    const mode = selectedLessonOption("mode") || "engagement-brief";
    openSettings({
      focusType: profileContextTypeForMode(mode),
      returnToLesson: true,
    });
  });
  for (const type of PROFILE_TYPES) {
    settingsField(type)?.addEventListener("input", () =>
      updateSettingsSaveState(type)
    );
    $(`settings-${type}-save`)?.addEventListener("click", () =>
      saveSettingsProfile(type)
    );
  }
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !$("settings-view").hidden) {
      // Registered before the lesson form's Escape handler; returning to
      // the form must not let the same keypress close it too.
      event.stopImmediatePropagation();
      closeSettings();
    }
  });
}

// Mode presets: Engagement Brief = handle a client request end to end
// (4 shorter chapters: paths, trade-offs/complexity, questions/staffing,
// proposed phases/response; 5 with the technology-background flag on).
// Skill Dive = deeper build (5 default-length chapters).
// Chapters/length/language stay editable after.
function applyLessonMode(mode) {
  const note = $("lesson-mode-note");
  const topicLabel = $("lesson-topic-label");
  const topic = $("lesson-topic");
  const description = $("lesson-description");
  const context = $("lesson-context");
  const skillDive = mode === "skill-dive";
  syncTechBackgroundOption(mode);
  // Preview the saved profile that applies to this mode.
  renderSavedContextPreview();
  if (skillDive) {
    setLessonChapters(5);
    selectLessonOption("length", "default");
    if (note) {
      note.textContent =
        "A deeper series for building a real skill, pitched to your saved personal context.";
    }
    if (topicLabel) topicLabel.textContent = "Topic";
    if (topic) topic.placeholder = "e.g. LangChain agents in production";
    if (description) {
      description.placeholder =
        "What do you want to learn, and why? What should you be able to do after?";
    }
    if (context) {
      context.placeholder =
        "Anything specific to this topic: a project you're applying it to, a deadline, what you've already tried…";
    }
  } else {
    setLessonChapters(includeTechBackground(mode) ? 5 : 4);
    selectLessonOption("length", "shorter");
    if (note) {
      note.textContent =
        "Paths, trade-offs, questions to ask, staffing and proposed phases — tailored to your context below.";
    }
    if (topicLabel) topicLabel.textContent = "Engagement Name";
    if (topic) {
      topic.placeholder =
        "e.g. Abbott — separating a division into a new company";
    }
    if (description) {
      description.placeholder =
        "What is the client asking for? What is this engagement about?";
    }
    if (context) {
      context.placeholder =
        "This engagement's specific reality: the client situation, current systems, constraints, and the meeting or decision this is for…";
    }
  }
}

async function submitLessonForm(event) {
  event.preventDefault();
  if (state.lessonSubmitting) return;
  const mode = selectedLessonOption("mode") || "engagement-brief";
  const topic = $("lesson-topic").value.trim();
  if (!topic) {
    toast(
      mode === "skill-dive"
        ? "Give the lesson a topic first."
        : "Give the engagement a name first."
    );
    $("lesson-topic").focus();
    return;
  }
  const persistentContextType = profileContextTypeForMode(mode);
  const editing = state.editingRequest;
  const submitButton = $("lesson-submit");
  state.lessonSubmitting = true;
  submitButton.disabled = true;
  submitButton.textContent = "Loading saved context…";
  try {
    // Freshest saved profile from OneDrive; cache fallback if unreachable.
    // Editing also refreshes persistentContext from the current Settings
    // file, so a saved edit picks up the latest standing context.
    await refreshContextProfiles({ force: true });
    const request = {
      type: "deep-dive-lesson-request",
      version: 1,
      mode,
      topic,
      engagementName: mode === "skill-dive" ? "" : topic,
      description: $("lesson-description").value.trim(),
      context: $("lesson-context").value.trim(),
      persistentContext: savedProfileContext(persistentContextType).trim(),
      persistentContextType,
      includeTechBackground: includeTechBackground(mode),
      chapters: state.lessonChapters || 5,
      length: selectedLessonOption("length") || "default",
      language: selectedLessonOption("language") || "English",
      status: "requested",
      requestedAt: new Date().toISOString(),
      source: "my-learnings-pwa",
    };
    if (editing) {
      // Same file in place; identity fields stay with the original.
      request.type = editing.type || request.type;
      request.version = editing.version ?? request.version;
      request.status = editing.status || request.status;
      request.requestedAt = editing.requestedAt || request.requestedAt;
      request.source = editing.source || request.source;
      submitButton.textContent = "Saving…";
      await updateLessonRequest(editing, request);
      // Reflect the edit immediately, then reconcile with OneDrive.
      const key = requestKey(editing);
      state.pendingLessonRequests = state.pendingLessonRequests.map(
        (item) => (requestKey(item) === key ? { ...item, ...request } : item)
      );
      renderLessonRequests();
      state.editingRequest = null;
      state.lessonSubmitting = false;
      closeLessonForm();
      resetLessonFields({ mode, language: request.language });
      setLessonFormMode(false);
      toast("Request updated");
      refreshLessonRequests();
      return;
    }
    submitButton.textContent = "Sending…";
    await submitLessonRequest(request);
    state.lessonSubmitting = false;
    closeLessonForm();
    // Clear only this request's fields; saved persistent profiles stay.
    // The tech-background flag is per-request and defaults off.
    resetLessonFields({ mode, language: request.language });
    setLessonFormMode(false);
    toast("Lesson requested — it'll appear here when ready.");
    refreshLessonRequests();
  } catch (error) {
    if (error instanceof AuthRequiredError) {
      // Keep editingRequest and the typed values: after sign-in, opening
      // the form resumes this edit instead of starting over.
      state.lessonSubmitting = false;
      closeLessonForm();
      return showSignIn();
    }
    if (error.status === 403) {
      // Token predates the Files.ReadWrite scope: re-consent fixes it.
      toast(
        "OneDrive write access isn't granted yet. Sign out and back in to approve it, then try again.",
        6500
      );
    } else if (editing) {
      toast(`Couldn't update that request: ${error.message}`, 6500);
    } else {
      toast(`Couldn't send the request: ${error.message}`, 6500);
    }
    // Failure stays in the form with values (and edit target) intact.
  } finally {
    state.lessonSubmitting = false;
    submitButton.disabled = false;
    submitButton.textContent = state.editingRequest
      ? "Save changes"
      : "Request lesson";
  }
}

// ── Series detail ────────────────────────────────────────────────────────────

async function openSeries(series) {
  state.currentSeries = series;
  state.episodes = [];
  state.summaryImage = null;
  showView("series");
  $("series-scroll").scrollTop = 0;
  renderSeriesHero();
  $("episode-list").innerHTML = "";
  await loadEpisodes();
}

async function loadEpisodes({ quiet = false } = {}) {
  const series = state.currentSeries;
  if (!series) return;
  const status = $("series-status");
  if (!quiet && state.episodes.length === 0) {
    status.innerHTML = statusHtml({ loading: true, message: "Loading episodes…" });
  }
  try {
    const episodes = await listEpisodes(series.id);
    if (state.currentSeries?.id !== series.id) return; // user navigated away
    state.episodes = episodes;
    state.summaryImage = episodes.summaryImage || null;
    series.summaryImage = state.summaryImage;
    // _mode.json spotted in the folder listing: trust it over fallback.
    if (episodes.mode && series.mode !== episodes.mode) {
      series.mode = episodes.mode;
      series.modeSource = "metadata";
      renderSeries();
    }
    status.innerHTML = episodes.length
      ? ""
      : statusHtml({
          title: "No episodes yet",
          message: "No audio files in this folder yet.",
        });
    renderSeriesHero();
    renderEpisodes();
  } catch (error) {
    if (error instanceof AuthRequiredError) return showSignIn();
    status.innerHTML = statusHtml({
      title: "Couldn't load episodes",
      message: error.message,
      retryId: "series-retry",
    });
    $("series-retry")?.addEventListener("click", () => loadEpisodes());
  }
}

function renderSeriesHero() {
  const series = state.currentSeries;
  if (!series) return;
  const totalMs = state.episodes.reduce((sum, ep) => sum + (ep.durationMs || 0), 0);
  const meta = state.episodes.length
    ? `${state.episodes.length} episode${state.episodes.length === 1 ? "" : "s"}` +
      (totalMs ? ` · ${formatTime(totalMs / 1000)} total` : "")
    : "Loading…";
  const { title, kicker } = seriesDisplay(series.name);
  const resumeIndex = state.episodes.findIndex((ep) => !getProgress(ep.id)?.played);
  const anyProgress = state.episodes.some((ep) => getProgress(ep.id));
  const playLabel =
    resumeIndex > 0 || (resumeIndex === 0 && getProgress(state.episodes[0].id)?.position > 5)
      ? `Resume Episode ${resumeIndex + 1}`
      : anyProgress && resumeIndex === -1
        ? "Play Again"
        : "Play";
  applySeriesVars($("series-view"), series.name);
  $("series-header-title").textContent = title;
  $("series-hero").innerHTML = `
    <div class="hero-row">
      <div class="hero-artwork">${artworkHtml(series.name, { title: false })}</div>
      <div class="hero-text">
        ${kicker ? `<p class="hero-kicker">${escapeHtml(kicker)}</p>` : ""}
        <h2>${escapeHtml(title)}</h2>
        <p class="hero-meta-line">${modePillHtml(courseMode(series))}<span>${escapeHtml(meta)}</span></p>
      </div>
    </div>
    <div class="hero-actions">
      <button class="hero-play" id="hero-play" type="button" ${state.episodes.length ? "" : "disabled"}>
        <svg viewBox="0 0 24 24" aria-hidden="true"><path d="${PLAY_PATH}"/></svg>
        ${escapeHtml(playLabel)}
      </button>
      <button class="hero-archive" id="hero-archive" type="button">
        <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="${isArchived(series.id) ? UNARCHIVE_ICON_PATH : ARCHIVE_ICON_PATH}"/></svg>
        ${isArchived(series.id) ? "Unarchive" : "Archive"}
      </button>
    </div>
    ${artifactPages(state.episodes, state.summaryImage).length ? `
    <button class="summary-infographic-card" id="hero-artifacts" type="button"
            aria-label="View artifacts">
      <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20 6h-8l-2-2H4c-1.1 0-1.99.9-1.99 2L2 18c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2zm0 12H4V8h16v10z"/></svg>
      <span class="summary-infographic-text">
        <strong>Artifacts</strong>
        <small>${escapeHtml(artifactsSubtitle(state.episodes, state.summaryImage))}</small>
      </span>
      <svg class="summary-infographic-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="M8.59 16.59L13.17 12 8.59 7.41 10 6l6 6-6 6z"/></svg>
    </button>` : ""}`;
  $("hero-play")?.addEventListener("click", () => {
    if (!state.episodes.length) return;
    // Resume the first unfinished episode, else start from the top.
    const index = state.episodes.findIndex((ep) => !getProgress(ep.id)?.played);
    playFromQueue(series, state.episodes, index === -1 ? 0 : index);
  });
  $("hero-archive")?.addEventListener("click", () => {
    setArchived(series, !isArchived(series.id));
    renderSeriesHero();
  });
  $("hero-artifacts")?.addEventListener("click", () => openArtifacts());
}

function episodeMetaHtml(episode) {
  const progress = getProgress(episode.id);
  const parts = [];
  if (progress?.played) {
    parts.push('<span class="played-label">Played</span>');
  } else if (progress?.position > 5 && progress?.duration) {
    const remaining = Math.max(progress.duration - progress.position, 0);
    parts.push(`<span>${formatTime(remaining)} left</span>`);
  } else if (episode.durationMs) {
    parts.push(`<span>${formatTime(episode.durationMs / 1000)}</span>`);
  }
  if (episode.size) parts.push(`<span>${formatBytes(episode.size)}</span>`);
  if (state.downloadedIds.has(episode.id)) {
    parts.push(
      `<span class="badge"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm-2 15-5-5 1.41-1.41L10 14.17l7.59-7.59L19 8l-9 9z"/></svg>Downloaded</span>`
    );
  }
  const ratio =
    progress?.duration && !progress.played
      ? Math.min(progress.position / progress.duration, 1)
      : progress?.played
        ? 1
        : 0;
  return `
    <div class="episode-meta">${parts.join("<span aria-hidden='true'>·</span>")}</div>
    ${ratio > 0 ? `<div class="episode-progress"><div class="episode-progress-fill" style="width:${(ratio * 100).toFixed(1)}%"></div></div>` : ""}`;
}

function downloadButtonHtml(episode) {
  const downloading = state.downloading.has(episode.id);
  const downloaded = state.downloadedIds.has(episode.id);
  const ratio = state.downloading.get(episode.id);
  let inner;
  if (downloading) {
    const circumference = 2 * Math.PI * 17;
    const offset =
      ratio == null ? circumference * 0.75 : circumference * (1 - ratio);
    inner = `
      <svg class="dl-ring" viewBox="0 0 40 40" aria-hidden="true">
        <circle class="track" cx="20" cy="20" r="17"></circle>
        <circle class="bar" cx="20" cy="20" r="17"
          stroke-dasharray="${circumference.toFixed(1)}"
          stroke-dashoffset="${offset.toFixed(1)}"></circle>
      </svg>
      <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z"/></svg>`;
  } else if (downloaded) {
    inner = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm-2 15-5-5 1.41-1.41L10 14.17l7.59-7.59L19 8l-9 9z"/></svg>`;
  } else {
    inner = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z"/></svg>`;
  }
  return `
    <span class="episode-download ${downloaded ? "downloaded" : ""}"
      data-download-id="${escapeHtml(episode.id)}"
      role="button" tabindex="0"
      aria-label="${downloaded ? "Remove download" : "Download for offline"}: ${escapeHtml(episode.title)}">
      ${inner}
    </span>`;
}

function renderEpisodes() {
  const playingId = currentEpisode()?.id;
  if (state.currentSeries && state.episodes.length) saveSeriesStats(state.currentSeries, state.episodes);
  $("episode-list").innerHTML = state.episodes
    .map((episode, index) => {
      const progress = getProgress(episode.id);
      const classes = [
        "episode-row",
        episode.id === playingId ? "playing" : "",
        progress?.played ? "played" : "",
      ].join(" ");
      return `
      <li>
        <div class="${classes}" data-episode-index="${index}" role="button" tabindex="0"
             aria-label="Play ${escapeHtml(episode.title)}">
          <span class="episode-number">
            <span class="ep-num">${index + 1}</span>
            <svg class="ep-check" viewBox="0 0 24 24" aria-hidden="true"><path d="M9 16.2 4.8 12l-1.4 1.4L9 19 21 7l-1.4-1.4z"/></svg>
            <span class="eq" aria-hidden="true"><i></i><i></i><i></i></span>
          </span>
          <span class="episode-main">
            <span class="episode-title">${escapeHtml(episode.title)}</span>
            ${episodeMetaHtml(episode)}
          </span>
          ${downloadButtonHtml(episode)}
        </div>
      </li>`;
    })
    .join("");

  document.querySelectorAll("[data-episode-index]").forEach((row) => {
    row.addEventListener("click", (event) => {
      if (event.target.closest("[data-download-id]")) return;
      const index = Number(row.dataset.episodeIndex);
      const episode = state.episodes[index];
      if (currentEpisode()?.id === episode.id && audio.src) {
        togglePlay();
        openPlayer();
      } else {
        playFromQueue(state.currentSeries, state.episodes, index);
      }
    });
  });
  document.querySelectorAll("[data-download-id]").forEach((button) => {
    button.addEventListener("click", (event) => {
      event.stopPropagation();
      const episode = state.episodes.find((ep) => ep.id === button.dataset.downloadId);
      if (!episode || state.downloading.has(episode.id)) return;
      if (state.downloadedIds.has(episode.id)) {
        if (confirm(`Remove the offline download of “${episode.title}”?`)) {
          deleteDownload(episode);
        }
      } else {
        downloadEpisode(episode);
      }
    });
  });
}

// Refresh just the download affordance for one episode (list + player).
function updateDownloadUi(episodeId) {
  const episode =
    state.episodes.find((ep) => ep.id === episodeId) ||
    (currentEpisode()?.id === episodeId ? currentEpisode() : null);
  if (episode && state.currentSeries) {
    const existing = document.querySelector(
      `[data-download-id="${CSS.escape(episodeId)}"]`
    );
    if (existing) {
      const wrapper = document.createElement("div");
      wrapper.innerHTML = downloadButtonHtml(episode);
      const fresh = wrapper.firstElementChild;
      existing.replaceWith(fresh);
      fresh.addEventListener("click", (event) => {
        event.stopPropagation();
        if (state.downloading.has(episode.id)) return;
        if (state.downloadedIds.has(episode.id)) {
          if (confirm(`Remove the offline download of “${episode.title}”?`)) {
            deleteDownload(episode);
          }
        } else {
          downloadEpisode(episode);
        }
      });
    }
    // Downloaded badge in the meta line changes too; re-render rows quietly
    // only when a download finished (not on every progress tick).
    if (!state.downloading.has(episodeId)) renderEpisodes();
  }
  if (currentEpisode()?.id === episodeId) updatePlayerDownloadButton();
}

// ── Playback ─────────────────────────────────────────────────────────────────

async function playFromQueue(series, episodes, index, { autoplay = true } = {}) {
  state.queue = { series, episodes, index };
  await loadCurrentEpisode({ autoplay });
}

async function loadCurrentEpisode({ autoplay = true, seekTo = null } = {}) {
  const episode = currentEpisode();
  const series = state.queue.series;
  if (!episode) return;
  touchSeriesActivity(series?.id);

  persistCurrentProgress(true);
  state.retriedFreshUrl = false;
  state.lastKnownPosition = 0;

  const progress = getProgress(episode.id);
  state.pendingSeek =
    seekTo ??
    (progress && !progress.played && progress.position > 5
      ? progress.position
      : null);

  if (state.objectUrl) {
    URL.revokeObjectURL(state.objectUrl);
    state.objectUrl = null;
  }

  const cachedUrl = state.downloadedIds.has(episode.id)
    ? await getCachedAudioUrl(episode.id)
    : null;
  state.playingFromCache = Boolean(cachedUrl);
  if (cachedUrl) state.objectUrl = cachedUrl;

  if (!cachedUrl && !episode.downloadUrl) {
    try {
      episode.downloadUrl = await getFreshDownloadUrl(episode.id);
    } catch (error) {
      if (error instanceof AuthRequiredError) return showSignIn();
    }
  }
  if (!cachedUrl && !episode.downloadUrl) {
    toast("Couldn't get a playback link for this episode from OneDrive.");
    return;
  }

  audio.src = cachedUrl || episode.downloadUrl || "";
  audio.playbackRate = state.speed;

  localStorage.setItem(
    LAST_PLAYED_KEY,
    JSON.stringify({
      seriesId: series.id,
      seriesName: series.name,
      episodeId: episode.id,
      episodeTitle: episode.title,
    })
  );

  syncPlayerUi();
  if (state.currentSeries?.id === series.id) renderEpisodes();

  if (autoplay) {
    try {
      await audio.play();
    } catch (error) {
      // Surface the real reason instead of failing silently.
      toast(`Playback blocked: ${error?.name || "error"}${error?.message ? ` — ${error.message}` : ""}`);
    }
  }
}

function togglePlay() {
  if (!audio.src) {
    if (currentEpisode()) loadCurrentEpisode({ autoplay: true });
    return;
  }
  if (audio.paused) {
    audio.play().catch((error) =>
      toast(`Playback blocked: ${error?.name || "error"}${error?.message ? ` — ${error.message}` : ""}`)
    );
  } else audio.pause();
}

function skipBy(seconds) {
  if (!Number.isFinite(audio.duration)) return;
  audio.currentTime = Math.min(
    Math.max(audio.currentTime + seconds, 0),
    audio.duration
  );
}

async function playAdjacent(offset, { autoplay = true } = {}) {
  if (!state.queue) return;
  const nextIndex = state.queue.index + offset;
  if (nextIndex < 0 || nextIndex >= state.queue.episodes.length) return;
  persistCurrentProgress(true);
  state.queue.index = nextIndex;
  await loadCurrentEpisode({ autoplay });
}

function setSpeed(speed) {
  state.speed = speed;
  audio.playbackRate = speed;
  localStorage.setItem(SPEED_KEY, String(speed));
  $("btn-speed").textContent = `${speed}×`;
}

// ── Player UI sync ───────────────────────────────────────────────────────────

function syncPlayerUi() {
  const episode = currentEpisode();
  const series = state.queue?.series;
  if (!episode || !series) return;

  $("mini-player").hidden = false;
  $("mini-title").textContent = episode.title;
  $("mini-series").textContent = seriesDisplay(series.name).title;
  const miniArt = $("mini-artwork");
  miniArt.innerHTML = artworkHtml(series.name, { title: false }) + miniArtworkHtml(series.name);
  applySeriesVars($("mini-player"), series.name);
  applySeriesVars($("player-view"), series.name);

  $("player-series-label").textContent = series.name;
  $("player-artwork").innerHTML = artworkHtml(series.name, { title: false });
  $("player-title").textContent = episode.title;
  $("player-subtitle").textContent = seriesDisplay(series.name).title;

  $("btn-prev").disabled = state.queue.index === 0;
  $("btn-next").disabled =
    state.queue.index >= state.queue.episodes.length - 1;
  setSpeed(state.speed);
  updatePlayerDownloadButton();
  updateInfographicUi();
  updatePlayButtons();
  updateSeekUi();
  updateMediaSession();
  renderContinue();
}

function updatePlayButtons() {
  const path = audio.paused ? PLAY_PATH : PAUSE_PATH;
  $("play-path").setAttribute("d", path);
  $("mini-play-path").setAttribute("d", path);
  document.body.classList.toggle("is-playing", !audio.paused);
}

function updateSeekUi() {
  const duration = audio.duration;
  const current = state.scrubbing
    ? (Number($("seek-bar").value) / 1000) * (duration || 0)
    : audio.currentTime || 0;
  if (!state.scrubbing && Number.isFinite(duration) && duration > 0) {
    $("seek-bar").value = String(Math.round((audio.currentTime / duration) * 1000));
  }
  const playedPct =
    Number.isFinite(duration) && duration > 0 ? (current / duration) * 100 : 0;
  let bufferedPct = 0;
  try {
    if (audio.buffered.length && Number.isFinite(duration) && duration > 0) {
      bufferedPct = (audio.buffered.end(audio.buffered.length - 1) / duration) * 100;
    }
  } catch { /* ignore */ }
  const seek = $("seek-bar");
  seek.style.setProperty("--played", `${playedPct}%`);
  seek.style.setProperty("--buffered", `${Math.max(bufferedPct, playedPct)}%`);
  $("time-current").textContent = formatTime(current);
  $("time-remaining").textContent =
    Number.isFinite(duration) && duration > 0
      ? `-${formatTime(Math.max(duration - current, 0))}`
      : "-0:00";
  $("mini-progress-fill").style.width = `${playedPct}%`;
}

function updatePlayerDownloadButton() {
  const episode = currentEpisode();
  const button = $("btn-download");
  if (!episode) return;
  if (state.downloading.has(episode.id)) {
    const ratio = state.downloading.get(episode.id);
    button.textContent =
      ratio == null ? "Downloading…" : `Downloading ${Math.round(ratio * 100)}%`;
    button.classList.remove("downloaded");
  } else if (state.downloadedIds.has(episode.id)) {
    button.textContent = "Downloaded ✓";
    button.classList.add("downloaded");
  } else {
    button.textContent = "Download";
    button.classList.remove("downloaded");
  }
}

let playerCloseTimer = null;
function openPlayer() {
  if (!currentEpisode()) return;
  clearTimeout(playerCloseTimer);
  $("player-view").classList.remove("closing");
  $("player-view").hidden = false;
}
function closePlayer() {
  const view = $("player-view");
  if (view.hidden) return;
  // Let the sheet slide down before hiding it.
  const reduced = window.matchMedia?.("(prefers-reduced-motion: reduce)").matches;
  if (reduced) {
    view.hidden = true;
    return;
  }
  view.classList.add("closing");
  clearTimeout(playerCloseTimer);
  playerCloseTimer = setTimeout(() => {
    view.hidden = true;
    view.classList.remove("closing");
  }, 320);
}

// ── Infographic viewer ───────────────────────────────────────────────────────
// Overlay only: opening/closing never touches the audio element, so playback
// continues underneath while the chapter infographic is on screen.

function episodeInfographicTarget(episode) {
  if (!episode?.imageUrl && !episode?.imageId) return null;
  return {
    key: `episode:${episode.id}`,
    kind: "episode",
    title: episode.title,
    image: episode,
  };
}

function summaryInfographicTarget(image) {
  if (!image?.imageUrl && !image?.imageId) return null;
  return {
    key: `summary:${image.imageId || image.id}`,
    kind: "summary",
    title: "Summary infographic",
    image,
  };
}

// Artifacts gallery pages: summary first (when present), then chapter
// infographics in episode order. Episodes without an image are skipped.
function artifactPages(episodes, summaryImage) {
  const pages = [];
  const summary = summaryInfographicTarget(
    summaryImage || episodes?.summaryImage || null
  );
  if (summary) pages.push(summary);
  for (const episode of episodes || []) {
    const page = episodeInfographicTarget(episode);
    if (page) pages.push(page);
  }
  return pages;
}

function artifactsSubtitle(episodes, summaryImage) {
  const pages = artifactPages(episodes, summaryImage);
  const chapters = pages.filter((page) => page.kind === "episode").length;
  const hasSummary = pages.some((page) => page.kind === "summary");
  const chapterLabel =
    `${chapters} chapter infographic${chapters === 1 ? "" : "s"}`;
  if (hasSummary && chapters) {
    return `Summary + ${chapterLabel} · swipe to browse`;
  }
  if (hasSummary) return "Summary infographic · tap to view";
  return `${chapterLabel} · swipe to browse`;
}

// Player infographic: the chapter's own image when it has one, else the
// course summary. Used for the player button label/visibility.
function currentInfographicTarget() {
  return (
    episodeInfographicTarget(currentEpisode()) ||
    summaryInfographicTarget(
      state.queue?.episodes?.summaryImage || state.queue?.series?.summaryImage
    )
  );
}

function updateInfographicUi() {
  const target = currentInfographicTarget();
  const queuePages = state.queue
    ? artifactPages(
        state.queue.episodes,
        state.queue.episodes?.summaryImage || state.queue.series?.summaryImage
      )
    : [];
  const hasImage = queuePages.length > 0;
  $("btn-infographic").hidden = !hasImage;
  $("artwork-hint").hidden = !hasImage;
  $("player-artwork").classList.toggle("has-infographic", hasImage);
  const label =
    target?.kind === "summary" ? "Summary infographic" : "Infographic";
  $("btn-infographic-label").textContent = label;
  $("player-artwork").setAttribute("aria-label", `View ${label.toLowerCase()}`);
  // Gallery page is pinned while open: episode auto-advance underneath
  // never swaps the page being read.
}

async function ensurePageUrl(page) {
  if (page.image.imageUrl) return page.image.imageUrl;
  try {
    page.image.imageUrl = await getFreshDownloadUrl(page.image.imageId);
  } catch (error) {
    if (error instanceof AuthRequiredError) throw error;
  }
  return page.image.imageUrl || null;
}

function preloadGalleryNeighbors() {
  for (const offset of [-1, 1]) {
    const page = state.galleryPages[state.galleryIndex + offset];
    if (!page) continue;
    ensurePageUrl(page)
      .then((url) => {
        if (url) new Image().src = url;
      })
      .catch(() => {});
  }
}

function renderGalleryChrome() {
  const total = state.galleryPages.length;
  $("infographic-counter").textContent =
    total ? `${state.galleryIndex + 1} / ${total}` : "";
  $("infographic-prev").disabled = state.galleryIndex <= 0;
  $("infographic-next").disabled = state.galleryIndex >= total - 1;
  $("infographic-prev").hidden = total < 2;
  $("infographic-next").hidden = total < 2;
  $("infographic-dots").innerHTML = state.galleryPages
    .map(
      (page, index) =>
        `<button type="button" class="infographic-dot${index === state.galleryIndex ? " active" : ""}" data-index="${index}" aria-label="Go to ${escapeHtml(page.title)}"></button>`
    )
    .join("");
}

async function showGalleryPage(index, direction = 0) {
  const pages = state.galleryPages;
  if (!pages.length) return;
  const clamped = Math.min(Math.max(index, 0), pages.length - 1);
  state.galleryIndex = clamped;
  const page = pages[clamped];
  state.infographicTarget = page;
  state.infographicRetried = false;
  setInfographicZoom(false);
  const scroll = $("infographic-scroll");
  scroll.scrollTop = 0;
  scroll.scrollLeft = 0;
  $("infographic-title").textContent = page.title;
  renderGalleryChrome();
  const img = $("infographic-img");
  img.alt =
    page.kind === "summary"
      ? "Summary infographic"
      : `${page.title} infographic`;
  img.style.transform = "";
  img.classList.remove("slide-from-right", "slide-from-left");
  // Restart the slide animation for the incoming page.
  void img.offsetWidth;
  if (direction > 0) img.classList.add("slide-from-right");
  if (direction < 0) img.classList.add("slide-from-left");
  if (!page.image.imageUrl) {
    try {
      await ensurePageUrl(page);
    } catch (error) {
      if (error instanceof AuthRequiredError) {
        closeInfographic();
        return showSignIn();
      }
    }
    if (state.infographicTarget?.key !== page.key) return; // swiped away
  }
  if (page.image.imageUrl) {
    img.src = page.image.imageUrl;
  } else {
    toast(
      page.kind === "summary"
        ? "Couldn't load the summary infographic from OneDrive."
        : "Couldn't load this chapter's infographic from OneDrive."
    );
  }
  preloadGalleryNeighbors();
}

function galleryGoTo(index) {
  const direction = Math.sign(index - state.galleryIndex);
  if (direction === 0) return;
  showGalleryPage(index, direction);
}

async function openGallery(pages, startIndex = 0) {
  if (!pages.length) return;
  state.galleryPages = pages;
  state.infographicOpen = true;
  state.infographicPinned = true;
  $("infographic-view").hidden = false;
  await showGalleryPage(startIndex, 0);
}

// Hero Artifacts card: open at the first page (summary when present).
function openArtifacts() {
  return openGallery(artifactPages(state.episodes, state.summaryImage), 0);
}

// Player button/artwork: open the same gallery at the current chapter's
// page, or the summary when the chapter has no infographic.
async function openInfographic() {
  const episodes = state.queue?.episodes || state.episodes;
  const summary =
    state.queue?.episodes?.summaryImage ||
    state.queue?.series?.summaryImage ||
    state.summaryImage;
  const pages = artifactPages(episodes, summary);
  if (!pages.length) return;
  const episode = currentEpisode();
  let start = episode
    ? pages.findIndex((page) => page.key === `episode:${episode.id}`)
    : -1;
  if (start === -1) {
    start = pages.findIndex((page) => page.kind === "summary");
  }
  await openGallery(pages, start === -1 ? 0 : start);
}

function closeInfographic() {
  state.infographicOpen = false;
  state.infographicTarget = null;
  state.infographicPinned = false;
  state.galleryPages = [];
  state.galleryIndex = 0;
  setInfographicZoom(false);
  $("infographic-img").style.transform = "";
  $("infographic-view").hidden = true;
}

function setInfographicZoom(zoomed, clientX = null, clientY = null) {
  const scroll = $("infographic-scroll");
  const img = $("infographic-img");
  // Keep the tapped point roughly in place across the zoom toggle.
  let ratioX = 0.5;
  let ratioY = 0;
  if (clientX != null && img.clientWidth > 0) {
    const rect = img.getBoundingClientRect();
    ratioX = Math.min(Math.max((clientX - rect.left) / rect.width, 0), 1);
    ratioY = Math.min(Math.max((clientY - rect.top) / rect.height, 0), 1);
  }
  state.infographicZoomed = zoomed;
  img.classList.toggle("zoomed", zoomed);
  if (clientX != null) {
    requestAnimationFrame(() => {
      const rect = img.getBoundingClientRect();
      scroll.scrollLeft += rect.left + ratioX * rect.width - clientX;
      scroll.scrollTop += rect.top + ratioY * rect.height - clientY;
    });
  }
}

function toggleInfographicZoom(clientX, clientY) {
  setInfographicZoom(!state.infographicZoomed, clientX, clientY);
}

// ── Media Session (lock screen / Control Center) ─────────────────────────────

function updateMediaSession() {
  if (!("mediaSession" in navigator)) return;
  const episode = currentEpisode();
  const series = state.queue?.series;
  if (!episode || !series) return;
  navigator.mediaSession.metadata = new MediaMetadata({
    title: episode.title,
    artist: series.name,
    album: "My Learnings",
    artwork: [
      { src: new URL("icon-192.png", location.href).href, sizes: "192x192", type: "image/png" },
      { src: new URL("icon-512.png", location.href).href, sizes: "512x512", type: "image/png" },
    ],
  });
  navigator.mediaSession.setActionHandler("play", () => audio.play().catch(() => {}));
  navigator.mediaSession.setActionHandler("pause", () => audio.pause());
  navigator.mediaSession.setActionHandler("seekbackward", (d) => skipBy(-(d.seekOffset || 15)));
  navigator.mediaSession.setActionHandler("seekforward", (d) => skipBy(d.seekOffset || 30));
  navigator.mediaSession.setActionHandler("previoustrack", () => playAdjacent(-1));
  navigator.mediaSession.setActionHandler("nexttrack", () => playAdjacent(1));
  try {
    navigator.mediaSession.setActionHandler("seekto", (d) => {
      if (d.seekTime != null) audio.currentTime = d.seekTime;
    });
  } catch { /* older Safari */ }
}

function updatePositionState() {
  if (!("mediaSession" in navigator) || !navigator.mediaSession.setPositionState) return;
  if (!Number.isFinite(audio.duration) || audio.duration === 0) return;
  try {
    navigator.mediaSession.setPositionState({
      duration: audio.duration,
      playbackRate: audio.playbackRate,
      position: Math.min(audio.currentTime, audio.duration),
    });
  } catch { /* ignore */ }
}

// ── Audio element events ─────────────────────────────────────────────────────

audio.addEventListener("loadedmetadata", () => {
  if (state.pendingSeek != null && Number.isFinite(audio.duration)) {
    audio.currentTime = Math.min(state.pendingSeek, Math.max(audio.duration - 2, 0));
    state.pendingSeek = null;
  }
  audio.playbackRate = state.speed;
  updateSeekUi();
  updatePositionState();
});

audio.addEventListener("play", () => {
  updatePlayButtons();
  renderContinue();
  if ("mediaSession" in navigator) navigator.mediaSession.playbackState = "playing";
});
audio.addEventListener("pause", () => {
  updatePlayButtons();
  persistCurrentProgress(true);
  renderContinue();
  if ("mediaSession" in navigator) navigator.mediaSession.playbackState = "paused";
});
audio.addEventListener("timeupdate", () => {
  state.lastKnownPosition = audio.currentTime;
  updateSeekUi();
  persistCurrentProgress();
  updatePositionState();
});
audio.addEventListener("progress", updateSeekUi);
audio.addEventListener("durationchange", updateSeekUi);
audio.addEventListener("ratechange", updatePositionState);

audio.addEventListener("ended", async () => {
  const episode = currentEpisode();
  if (episode) {
    saveProgress(episode.id, {
      position: audio.duration || 0,
      duration: audio.duration || episode.durationMs / 1000 || 0,
      played: true,
    });
  }
  if (state.currentSeries?.id === state.queue?.series.id) renderEpisodes();
  if (state.queue && state.queue.index < state.queue.episodes.length - 1) {
    await playAdjacent(1);
  } else {
    updatePlayButtons();
    toast("Series finished. Nice work.");
  }
});

// Stale downloadUrl recovery: refetch a fresh URL and resume in place.
audio.addEventListener("error", async () => {
  const episode = currentEpisode();
  if (!episode || !audio.src) return;
  if (state.playingFromCache) {
    toast("Offline copy couldn't be played. Try removing and re-downloading it.");
    return;
  }
  if (state.retriedFreshUrl) {
    const code = audio.error?.code;
    toast(`Playback failed${code ? ` (media error ${code})` : ""}. Check your connection and try again.`);
    return;
  }
  state.retriedFreshUrl = true;
  const resumeAt = state.lastKnownPosition || getProgress(episode.id)?.position || 0;
  const wasPlaying = !audio.paused;
  try {
    const freshUrl = await getFreshDownloadUrl(episode.id);
    if (!freshUrl) throw new Error("No download URL returned");
    episode.downloadUrl = freshUrl;
    state.pendingSeek = resumeAt > 5 ? resumeAt : null;
    audio.src = freshUrl;
    if (wasPlaying) await audio.play().catch(() => {});
  } catch (error) {
    if (error instanceof AuthRequiredError) return showSignIn();
    toast("Playback failed. Check your connection and try again.");
  }
});

document.addEventListener("visibilitychange", () => {
  if (document.hidden) persistCurrentProgress(true);
});
window.addEventListener("pagehide", () => persistCurrentProgress(true));


// ── Continue listening strip (library home) ──────────────────────────────────
// One-tap resume for the last-played episode, above the course list. Play
// resumes in place (mini player takes over); tapping the strip body opens
// the full player if it's the loaded episode, else the series page.

function lastPlayed() {
  try {
    const last = JSON.parse(localStorage.getItem(LAST_PLAYED_KEY));
    return last?.episodeId ? last : null;
  } catch {
    return null;
  }
}

function renderContinue() {
  const section = $("continue-section");
  if (!section) return;
  const last = lastPlayed();
  // Archived courses stay out of Continue listening too.
  section.hidden = !last || isArchived(last.seriesId);
  if (!last || isArchived(last.seriesId)) return;

  const isCurrent = currentEpisode()?.id === last.episodeId;
  const progress = getProgress(last.episodeId);
  let ratio = 0;
  let timeLeft = "";
  if (isCurrent && Number.isFinite(audio.duration) && audio.duration > 0) {
    ratio = Math.min(audio.currentTime / audio.duration, 1);
    const remaining = Math.max(audio.duration - audio.currentTime, 0);
    if (remaining > 30) timeLeft = `${Math.ceil(remaining / 60)} min left`;
  } else if (progress?.duration) {
    ratio = Math.min((progress.position || 0) / progress.duration, 1);
    const remaining = Math.max(progress.duration - (progress.position || 0), 0);
    if (!progress.played && remaining > 30) {
      timeLeft = `${Math.ceil(remaining / 60)} min left`;
    }
  }
  const seriesTitle = last.seriesName ? seriesDisplay(last.seriesName).title : "";
  const sub = [seriesTitle, timeLeft].filter(Boolean).join(" · ");
  const playing = isCurrent && !audio.paused;
  const seriesName = last.seriesName || "My Learnings";

  const card = $("continue-card");
  card.innerHTML = `
    <div class="continue-card" id="continue-strip" role="button" tabindex="0"
         aria-label="Continue ${escapeHtml(last.episodeTitle || "last episode")}"
         style="--series-a:${seriesPalette(seriesName).a};--series-b:${seriesPalette(seriesName).b};--series-c:${seriesPalette(seriesName).c}">
      <span class="continue-art" aria-hidden="true">
        ${artworkHtml(seriesName, { title: false })}${miniArtworkHtml(seriesName)}
      </span>
      <span class="continue-main">
        <span class="continue-title">${escapeHtml(last.episodeTitle || "Last played")}</span>
        ${sub ? `<span class="continue-sub">${escapeHtml(sub)}</span>` : ""}
        ${ratio > 0 ? `<span class="continue-progress"><span style="width:${(ratio * 100).toFixed(1)}%"></span></span>` : ""}
      </span>
      <button class="continue-play" id="continue-play" type="button"
              aria-label="${playing ? "Pause" : "Resume"} ${escapeHtml(last.episodeTitle || "episode")}">
        <svg viewBox="0 0 24 24" width="24" height="24" aria-hidden="true"><path d="${playing ? PAUSE_PATH : PLAY_PATH}"/></svg>
      </button>
    </div>`;

  $("continue-play").addEventListener("click", (event) => {
    event.stopPropagation();
    if (currentEpisode()?.id === last.episodeId && audio.src) togglePlay();
    else resumeLastPlayed({ openPlayerAfter: false });
  });
  const openStrip = () => {
    if (currentEpisode()?.id === last.episodeId) {
      openPlayer();
      return;
    }
    const series = state.series.find((item) => item.id === last.seriesId);
    if (series) openSeries(series);
    else resumeLastPlayed();
  };
  $("continue-strip").addEventListener("click", openStrip);
  $("continue-strip").addEventListener("keydown", (event) => {
    if (event.target.closest("#continue-play")) return;
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      openStrip();
    }
  });
}

// ── Restore last-played into the mini player ─────────────────────────────────

function restoreLastPlayed() {
  try {
    const last = JSON.parse(localStorage.getItem(LAST_PLAYED_KEY));
    if (!last?.episodeId) return;
    $("mini-player").hidden = false;
    $("mini-title").textContent = last.episodeTitle || "Last played";
    $("mini-series").textContent = last.seriesName ? seriesDisplay(last.seriesName).title : "";
    const miniArt = $("mini-artwork");
    const lastName = last.seriesName || "My Learnings";
    miniArt.innerHTML = artworkHtml(lastName, { title: false }) + miniArtworkHtml(lastName);
    applySeriesVars($("mini-player"), lastName);
    const progress = getProgress(last.episodeId);
    if (progress?.duration) {
      $("mini-progress-fill").style.width =
        `${Math.min((progress.position / progress.duration) * 100, 100)}%`;
    }
  } catch { /* ignore */ }
}

async function resumeLastPlayed({ openPlayerAfter = true } = {}) {
  try {
    const last = JSON.parse(localStorage.getItem(LAST_PLAYED_KEY));
    if (!last?.seriesId) return;
    toast("Loading episode…", 2000);
    const episodes = await listEpisodes(last.seriesId);
    const index = episodes.findIndex((ep) => ep.id === last.episodeId);
    if (index === -1) return toast("That episode is no longer in OneDrive.");
    await playFromQueue(
      { id: last.seriesId, name: last.seriesName },
      episodes,
      index
    );
    if (openPlayerAfter) openPlayer();
    renderContinue();
  } catch (error) {
    if (error instanceof AuthRequiredError) return showSignIn();
    toast(`Couldn't resume: ${error.message}`);
  }
}

// ── Pull-to-refresh ──────────────────────────────────────────────────────────

// Frosted header once content scrolls beneath it (visual only).
function attachHeaderScrollState(scrollEl, threshold = 8) {
  const header = scrollEl.closest(".view")?.querySelector(".app-header");
  if (!header) return;
  let ticking = false;
  scrollEl.addEventListener(
    "scroll",
    () => {
      if (ticking) return;
      ticking = true;
      requestAnimationFrame(() => {
        header.classList.toggle("scrolled", scrollEl.scrollTop > threshold);
        ticking = false;
      });
    },
    { passive: true }
  );
}

function attachPullToRefresh(scrollEl, onRefresh) {
  let startY = null;
  let pulling = false;
  scrollEl.addEventListener(
    "touchstart",
    (event) => {
      startY = scrollEl.scrollTop <= 0 ? event.touches[0].clientY : null;
      pulling = false;
    },
    { passive: true }
  );
  scrollEl.addEventListener(
    "touchmove",
    (event) => {
      if (startY == null) return;
      const delta = event.touches[0].clientY - startY;
      pulling = delta > 72 && scrollEl.scrollTop <= 0;
      $("ptr").classList.toggle("visible", pulling);
    },
    { passive: true }
  );
  scrollEl.addEventListener("touchend", async () => {
    if (pulling) {
      pulling = false;
      try {
        await onRefresh();
      } finally {
        $("ptr").classList.remove("visible");
      }
    }
    startY = null;
  });
}

// ── Wire up controls ─────────────────────────────────────────────────────────

function wireControls() {
  $("signin-button").addEventListener("click", () => {
    signIn().catch((error) => showSignIn(error.message));
  });
  $("signout-button").addEventListener("click", () => {
    if (confirm("Sign out of My Learnings?")) signOut();
  });
  $("library-refresh").addEventListener("click", () => loadLibrary({ quiet: true }));
  $("view-list-button").addEventListener("click", () => setLibraryView("list"));
  $("view-cards-button").addEventListener("click", () => setLibraryView("cards"));
  $("archived-toggle").addEventListener("click", () => {
    state.archivedOpen = !state.archivedOpen;
    renderSeries();
  });
  syncLibraryViewToggle();

  $("requests-list").addEventListener("click", handleRequestAction);
  $("new-lesson-button").addEventListener("click", openLessonForm);
  $("lesson-cancel").addEventListener("click", cancelLessonForm);
  $("lesson-backdrop").addEventListener("click", cancelLessonForm);
  $("lesson-form").addEventListener("submit", submitLessonForm);
  $("lesson-tech-background")?.addEventListener("change", (event) => {
    // Add/remove the background chapter from the current total, keeping
    // any chapter count the user picked manually.
    setLessonChapters(state.lessonChapters + (event.target.checked ? 1 : -1));
  });
  syncTechBackgroundOption(selectedLessonOption("mode") || "engagement-brief");
  setLessonChapters(state.lessonChapters);
  bindSettings();
  renderSavedContextPreview();
  document.querySelectorAll("[data-option-group]").forEach((group) => {
    group.querySelectorAll("button").forEach((button) => {
      button.addEventListener("click", () => {
        group.querySelectorAll("button").forEach((other) => {
          const selected = other === button;
          other.classList.toggle("selected", selected);
          other.setAttribute("aria-pressed", String(selected));
        });
        if (group.dataset.optionGroup === "mode") {
          applyLessonMode(button.dataset.value);
        }
        if (group.dataset.optionGroup === "chapters") {
          setLessonChapters(Number(button.dataset.value));
        }
      });
    });
  });
  document.addEventListener("keydown", (event) => {
    if (
      event.key === "Escape" &&
      !$("lesson-view").hidden &&
      $("settings-view").hidden
    ) {
      cancelLessonForm();
    }
  });
  $("series-refresh").addEventListener("click", () => loadEpisodes({ quiet: true }));
  $("series-back").addEventListener("click", () => {
    state.currentSeries = null;
    showView("library");
    loadLibrary({ quiet: true });
  });

  $("mini-open").addEventListener("click", () => {
    if (currentEpisode()) openPlayer();
    else resumeLastPlayed();
  });
  $("mini-play").addEventListener("click", () => {
    if (currentEpisode()) togglePlay();
    else resumeLastPlayed();
  });
  $("mini-skip-back").addEventListener("click", () => skipBy(-15));
  $("mini-skip-forward").addEventListener("click", () => skipBy(30));

  $("player-close").addEventListener("click", closePlayer);
  $("btn-play").addEventListener("click", togglePlay);
  $("btn-back").addEventListener("click", () => skipBy(-15));
  $("btn-forward").addEventListener("click", () => skipBy(30));
  $("btn-prev").addEventListener("click", () => playAdjacent(-1));
  $("btn-next").addEventListener("click", () => playAdjacent(1));
  $("btn-speed").addEventListener("click", () => {
    const next = SPEEDS[(SPEEDS.indexOf(state.speed) + 1) % SPEEDS.length];
    setSpeed(next);
    toast(`Speed ${next}×`, 1400);
  });
  $("btn-download").addEventListener("click", () => {
    const episode = currentEpisode();
    if (!episode || state.downloading.has(episode.id)) return;
    if (state.downloadedIds.has(episode.id)) {
      if (confirm(`Remove the offline download of “${episode.title}”?`)) {
        deleteDownload(episode);
      }
    } else {
      downloadEpisode(episode);
    }
  });

  // Infographic: button and artwork both open the overlay; audio keeps
  // playing underneath. Close via button, backdrop tap, or Escape.
  $("btn-infographic").addEventListener("click", () => openInfographic());
  $("player-artwork").addEventListener("click", () => openInfographic());
  $("player-artwork").addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      openInfographic();
    }
  });
  $("infographic-close").addEventListener("click", closeInfographic);
  $("infographic-view").addEventListener("click", (event) => {
    if (event.target === $("infographic-view") ||
        event.target === $("infographic-scroll")) {
      closeInfographic();
    }
  });
  $("infographic-prev").addEventListener("click", () =>
    galleryGoTo(state.galleryIndex - 1)
  );
  $("infographic-next").addEventListener("click", () =>
    galleryGoTo(state.galleryIndex + 1)
  );
  $("infographic-dots").addEventListener("click", (event) => {
    const dot = event.target.closest(".infographic-dot");
    if (dot) galleryGoTo(Number(dot.dataset.index));
  });
  document.addEventListener("keydown", (event) => {
    if (!state.infographicOpen) return;
    if (event.key === "Escape") closeInfographic();
    if (event.key === "ArrowLeft") galleryGoTo(state.galleryIndex - 1);
    if (event.key === "ArrowRight") galleryGoTo(state.galleryIndex + 1);
  });

  const infographicImg = $("infographic-img");
  // Expired downloadUrl: fetch a fresh one for the image and retry once.
  infographicImg.addEventListener("error", async () => {
    const target = state.infographicTarget;
    if (!state.infographicOpen || !target?.image?.imageId) return;
    const failMessage =
      target.kind === "summary"
        ? "Couldn't load the summary infographic."
        : "Couldn't load this chapter's infographic.";
    if (state.infographicRetried) {
      toast(failMessage);
      return;
    }
    state.infographicRetried = true;
    try {
      const freshUrl = await getFreshDownloadUrl(target.image.imageId);
      if (!freshUrl) throw new Error("No download URL returned");
      if (state.infographicTarget?.key !== target.key) return;
      target.image.imageUrl = freshUrl;
      infographicImg.src = freshUrl;
    } catch (error) {
      if (error instanceof AuthRequiredError) {
        closeInfographic();
        return showSignIn();
      }
      toast(failMessage);
    }
  });
  // Double-tap / double-click toggles fit-to-width ⇄ 200% zoom.
  let lastTapAt = 0;
  let lastTouchToggleAt = 0;
  let touchStart = null;
  const infographicScroll = $("infographic-scroll");
  let swipeDrag = null;
  infographicScroll.addEventListener("touchstart", (event) => {
    const touch = event.touches[0];
    touchStart = { x: touch.clientX, y: touch.clientY, at: Date.now() };
    swipeDrag = null;
  }, { passive: true });
  infographicScroll.addEventListener("touchmove", (event) => {
    // Swipe between gallery pages like a book. Disabled while zoomed
    // (native pan/scroll takes over) and with a single page.
    if (!touchStart || state.infographicZoomed || state.galleryPages.length < 2) return;
    const touch = event.touches[0];
    const dx = touch.clientX - touchStart.x;
    const dy = touch.clientY - touchStart.y;
    if (!swipeDrag && Math.abs(dx) > 12 && Math.abs(dx) > Math.abs(dy) * 1.5) {
      swipeDrag = true;
    }
    if (swipeDrag) {
      event.preventDefault();
      // Follow the finger, with resistance at the first/last page.
      const atEdge =
        (state.galleryIndex === 0 && dx > 0) ||
        (state.galleryIndex === state.galleryPages.length - 1 && dx < 0);
      infographicImg.style.transform = `translateX(${atEdge ? dx * 0.35 : dx}px)`;
    }
  }, { passive: false });
  infographicScroll.addEventListener("touchend", (event) => {
    const touch = event.changedTouches[0];
    const now = Date.now();
    if (swipeDrag && touchStart) {
      const dx = touch.clientX - touchStart.x;
      swipeDrag = null;
      touchStart = null;
      lastTapAt = 0;
      infographicImg.style.transform = "";
      if (dx <= -60) galleryGoTo(state.galleryIndex + 1);
      else if (dx >= 60) galleryGoTo(state.galleryIndex - 1);
      return;
    }
    // Only count genuine taps, not scroll flicks.
    const isTap = touchStart &&
      now - touchStart.at < 250 &&
      Math.hypot(touch.clientX - touchStart.x, touch.clientY - touchStart.y) < 10;
    touchStart = null;
    if (!isTap) {
      lastTapAt = 0;
      return;
    }
    if (now - lastTapAt < 350) {
      event.preventDefault();
      lastTapAt = 0;
      lastTouchToggleAt = now;
      toggleInfographicZoom(touch.clientX, touch.clientY);
    } else {
      lastTapAt = now;
    }
  }, { passive: false });
  infographicScroll.addEventListener("touchcancel", () => {
    swipeDrag = null;
    touchStart = null;
    infographicImg.style.transform = "";
  }, { passive: true });
  infographicImg.addEventListener("dblclick", (event) => {
    // A touch double-tap may also synthesize dblclick; don't toggle twice.
    if (Date.now() - lastTouchToggleAt < 600) return;
    toggleInfographicZoom(event.clientX, event.clientY);
  });

  const seek = $("seek-bar");
  seek.addEventListener("input", () => {
    state.scrubbing = true;
    updateSeekUi();
  });
  seek.addEventListener("change", () => {
    if (Number.isFinite(audio.duration) && audio.duration > 0) {
      audio.currentTime = (Number(seek.value) / 1000) * audio.duration;
    }
    state.scrubbing = false;
    persistCurrentProgress(true);
    updateSeekUi();
  });

  attachPullToRefresh($("library-scroll"), () => loadLibrary({ quiet: true }));
  attachHeaderScrollState($("library-scroll"));
  attachHeaderScrollState($("series-scroll"), 220);
  attachPullToRefresh($("series-scroll"), () => loadEpisodes({ quiet: true }));
}

// ── Init ─────────────────────────────────────────────────────────────────────

async function init() {
  wireControls();
  setSpeed(state.speed);

  // Service-worker registration + update delivery live in an inline
  // script in index.html, so fresh HTML can force an update even when a
  // stale cached copy of this file is still running.

  await refreshDownloadedIds();

  let authError = null;
  try {
    await handleRedirect();
  } catch (error) {
    authError = error.message;
  }

  if (!isConfigured()) return showSignIn(authError);
  if (!isSignedIn()) return showSignIn(authError);

  showView("library");
  restoreLastPlayed();
  renderContinue();
  // Saved context profiles load/migrate in the background; the library
  // never waits on them.
  refreshContextProfiles();
  await loadLibrary();
}

init();
