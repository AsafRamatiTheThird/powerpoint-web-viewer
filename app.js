/**
 * Web Viewer Add-in — Application Logic
 *
 * Architecture:
 *  - Pure client-side. No data ever leaves the user's browser except the
 *    navigation requests made by the <iframe> to the user-specified URL.
 *  - The add-in persists the last loaded URL per presentation using the
 *    Office document settings API so it survives reopen.
 *  - No analytics, no telemetry, no external API calls from this script.
 */

/* ── History stack ──────────────────────────────────────────
   We maintain our own stack because cross-origin iframes block
   access to contentWindow.history.
────────────────────────────────────────────────────────────── */
const history = {
  back: [],    // URLs we've already navigated away from
  forward: [], // URLs available via the Forward button
  current: null,
};

/* ── DOM refs ─────────────────────────────────────────────── */
let frame, urlInput, btnBack, btnForward, btnReload,
    btnLoad, btnToggle, btnExpand,
    toolbar, toolbarCollapsed,
    placeholder, warningBanner, warningText, btnDismissWarning,
    btnZoomIn, btnZoomOut, zoomLabel;

/* ── Zoom ─────────────────────────────────────────────────────
   Ctrl+Scroll is captured by PowerPoint and cannot be
   intercepted from the add-in. Dedicated toolbar buttons
   apply CSS zoom to the iframe instead.
────────────────────────────────────────────────────────────── */
var ZOOM_LEVELS = [50, 75, 100, 125, 150, 175, 200];
var zoomIndex   = 2; // start at 100%

function applyZoom() {
  var pct = ZOOM_LEVELS[zoomIndex];
  frame.style.zoom      = pct + "%";
  zoomLabel.textContent = pct + "%";
  btnZoomOut.disabled   = zoomIndex === 0;
  btnZoomIn.disabled    = zoomIndex === ZOOM_LEVELS.length - 1;
}

/* ─────────────────────────────────────────────────────────────
   Initialisation — works both inside PowerPoint and as a
   plain browser page (for testing without Office).
────────────────────────────────────────────────────────────── */
function init() {
  // Cache DOM references
  frame               = document.getElementById("web-frame");
  urlInput            = document.getElementById("url-input");
  btnBack             = document.getElementById("btn-back");
  btnForward          = document.getElementById("btn-forward");
  btnReload           = document.getElementById("btn-reload");
  btnLoad             = document.getElementById("btn-load");
  btnToggle           = document.getElementById("btn-toggle");
  btnExpand           = document.getElementById("btn-expand");
  toolbar             = document.getElementById("toolbar");
  toolbarCollapsed    = document.getElementById("toolbar-collapsed");
  placeholder         = document.getElementById("placeholder");
  warningBanner       = document.getElementById("warning-banner");
  warningText         = document.getElementById("warning-text");
  btnDismissWarning   = document.getElementById("btn-dismiss-warning");
  btnZoomIn           = document.getElementById("btn-zoom-in");
  btnZoomOut          = document.getElementById("btn-zoom-out");
  zoomLabel           = document.getElementById("zoom-level");

  // Wire up events
  btnLoad.addEventListener("click", onLoadClick);
  btnBack.addEventListener("click", onBackClick);
  btnForward.addEventListener("click", onForwardClick);
  btnReload.addEventListener("click", onReloadClick);
  btnToggle.addEventListener("click", collapseToolbar);
  btnExpand.addEventListener("click", expandToolbar);
  btnDismissWarning.addEventListener("click", hideWarning);
  btnZoomIn.addEventListener("click", function () { if (zoomIndex < ZOOM_LEVELS.length - 1) { zoomIndex++; applyZoom(); } });
  btnZoomOut.addEventListener("click", function () { if (zoomIndex > 0) { zoomIndex--; applyZoom(); } });

  // Allow pressing Enter in the URL bar to load
  urlInput.addEventListener("keydown", function (e) {
    if (e.key === "Enter") onLoadClick();
  });

  // Remove invalid style as the user types
  urlInput.addEventListener("input", function () {
    urlInput.classList.remove("invalid");
  });

  // Restore the last URL from document settings (if any)
  restoreLastUrl();
}

// Start via Office.onReady when inside PowerPoint,
// or directly via DOMContentLoaded when opened in a plain browser.
if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(init);
} else {
  document.addEventListener("DOMContentLoaded", init);
}

/* ─────────────────────────────────────────────────────────────
   URL validation
────────────────────────────────────────────────────────────── */

/**
 * Returns the validated, normalised URL string, or null if invalid.
 * Only https:// URLs are accepted to avoid mixed-content warnings and
 * to prevent loading local file:// paths.
 */
function validateUrl(raw) {
  var trimmed = (raw || "").trim();
  if (!trimmed) return null;

  // Auto-prepend https:// if the user forgot the scheme
  if (/^(?!https?:\/\/)/.test(trimmed)) {
    trimmed = "https://" + trimmed;
  }

  try {
    var parsed = new URL(trimmed);
    if (parsed.protocol !== "https:") return null;
    return parsed.href;
  } catch (_) {
    return null;
  }
}

/* ─────────────────────────────────────────────────────────────
   Navigation helpers
────────────────────────────────────────────────────────────── */

function loadUrl(url, pushToBackStack) {
  if (pushToBackStack === undefined) pushToBackStack = true;

  if (pushToBackStack && history.current) {
    history.back.push(history.current);
    history.forward = []; // clear forward stack on new navigation
  }

  history.current = url;
  urlInput.value = url;
  hideWarning();

  // Show the frame, hide placeholder
  placeholder.style.display = "none";
  frame.style.display = "block";

  // Set a loading state briefly to reassure the user
  frame.setAttribute("src", "about:blank");

  // Use setTimeout to allow the blank page to clear before loading
  setTimeout(function () {
    frame.setAttribute("src", url);
  }, 50);

  updateNavButtons();
  persistUrl(url);

  // Show a non-blocking hint about possible blocking after a short delay
  scheduleEmbedWarning();
}

function updateNavButtons() {
  btnBack.disabled    = history.back.length === 0;
  btnForward.disabled = history.forward.length === 0;
}

function onLoadClick() {
  var raw       = urlInput.value;
  var validated = validateUrl(raw);

  if (!validated) {
    urlInput.classList.add("invalid");
    urlInput.focus();
    showWarning("Please enter a valid https:// URL, e.g. https://example.com");
    return;
  }

  loadUrl(validated, true);
}

function onBackClick() {
  if (history.back.length === 0) return;
  if (history.current) history.forward.push(history.current);
  var url = history.back.pop();
  loadUrl(url, false);
}

function onForwardClick() {
  if (history.forward.length === 0) return;
  if (history.current) history.back.push(history.current);
  var url = history.forward.pop();
  loadUrl(url, false);
}

function onReloadClick() {
  if (!history.current) return;
  // Force reload by clearing src first
  frame.setAttribute("src", "about:blank");
  setTimeout(function () {
    frame.setAttribute("src", history.current);
  }, 50);
  scheduleEmbedWarning();
}

/* ─────────────────────────────────────────────────────────────
   Toolbar toggle
────────────────────────────────────────────────────────────── */

function collapseToolbar() {
  toolbar.hidden = true;
  toolbarCollapsed.hidden = false;
}

function expandToolbar() {
  toolbar.hidden = false;
  toolbarCollapsed.hidden = true;
}

/* ─────────────────────────────────────────────────────────────
   Warning banner
────────────────────────────────────────────────────────────── */

function showWarning(message) {
  warningText.textContent = message;
  warningBanner.hidden = false;
}

function hideWarning() {
  warningBanner.hidden = true;
  warningText.textContent = "";
}

/**
 * Many websites set X-Frame-Options: DENY or SAMEORIGIN which silently
 * prevents them from loading inside an iframe.  The browser fires the
 * iframe's 'load' event even when embedding is blocked, so we cannot
 * detect this reliably.  We instead show a polite hint after a delay
 * that disappears once the user confirms the page loaded fine.
 *
 * Sites known to block embedding: google.com, github.com, etc.
 * Sites that typically allow embedding: dashboards, internal tools,
 * documentation sites, YouTube (via embed URL), etc.
 */
var embedWarningTimer = null;

function scheduleEmbedWarning() {
  clearTimeout(embedWarningTimer);
  embedWarningTimer = setTimeout(function () {
    // Only show if the banner is not already showing a different message
    if (warningBanner.hidden) {
      showWarning(
        "If the page appears blank, the website may not allow embedding. " +
        "Try a different site, or check if the site has an embed-friendly URL."
      );
    }
  }, 4000);
}

/* ─────────────────────────────────────────────────────────────
   Persistence via Office document settings
   The last URL is stored in the presentation's document settings
   so it is restored the next time the slide is opened.
────────────────────────────────────────────────────────────── */
var SETTINGS_KEY = "webviewer_last_url";

function persistUrl(url) {
  try {
    Office.context.document.settings.set(SETTINGS_KEY, url);
    Office.context.document.settings.saveAsync(function (result) {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        console.warn("Web Viewer: could not save URL setting:", result.error && result.error.message);
      }
    });
  } catch (e) {
    // Non-fatal: settings may not be available in all host versions
    console.warn("Web Viewer: settings API not available:", e);
  }
}

function restoreLastUrl() {
  try {
    var saved = Office.context.document.settings.get(SETTINGS_KEY);
    if (saved) {
      var validated = validateUrl(saved);
      if (validated) {
        urlInput.value = validated;
        loadUrl(validated, false);
      }
    }
  } catch (e) {
    // Non-fatal
    console.warn("Web Viewer: could not restore saved URL:", e);
  }
}
