import type { AuthState } from "./ms365-auth";
import type { CalendarEvent } from "./graph-api";

export function escapeHtml(unsafe: string): string {
  return unsafe
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

const MS_LOGO_SVG = `<svg width="20" height="20" viewBox="0 0 21 21"><rect x="1" y="1" width="9" height="9" fill="#f25022"/><rect x="11" y="1" width="9" height="9" fill="#7fba00"/><rect x="1" y="11" width="9" height="9" fill="#00a4ef"/><rect x="11" y="11" width="9" height="9" fill="#ffb900"/></svg>`;

const DOWNLOAD_ICON = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>`;

const CALENDAR_ICON = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`;

const LOCATION_ICON = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0118 0z"/><circle cx="12" cy="10" r="3"/></svg>`;

export function buildLoadingHtml(): string {
  return `<div class="loading"><div class="spinner"></div>Loading…</div>`;
}

export function buildLoginHtml(buttonText: string): string {
  return `
    <div class="login-card">
      <p>Connect your Microsoft account to load SharePoint calendar events.</p>
      <button class="ms-login-btn" data-sign-in>${MS_LOGO_SVG} ${escapeHtml(buttonText)}</button>
    </div>
  `;
}

export function buildMissingScopeHtml(scopes: string): string {
  return `
    <div class="error-card">
      <strong>Missing Permission</strong>
      <p>The <code>Sites.Read.All</code> permission is required to read SharePoint calendar events. Your Azure AD administrator must grant this permission to the Staffbase app.</p>
      <div class="scopes">Current scopes: ${escapeHtml(scopes) || "none"}</div>
    </div>
  `;
}

export function buildUnavailableHtml(): string {
  return `
    <div class="unavailable-card">
      Microsoft 365 integration is not available for this platform. Please contact your administrator.
    </div>
  `;
}

export function buildErrorHtml(message: string): string {
  return `
    <div class="error-card">
      <strong>Error</strong>
      <p>${escapeHtml(message)}</p>
    </div>
  `;
}

export function buildConfigErrorHtml(message: string): string {
  return `
    <div class="config-error">
      <strong>Configuration required</strong>
      <p>${escapeHtml(message)}</p>
    </div>
  `;
}

export function buildFetchErrorHtml(message: string): string {
  return `<div class="fetch-error">${escapeHtml(message)}</div>`;
}

export function buildCalendarHtml(exportFormat: string): string {
  const label = exportFormat === "xlsx" ? "Download XLSX" : "Download CSV";
  return `
    <div class="calendar-container">
      <div class="toolbar">
        <button class="download-btn" data-download disabled>
          ${DOWNLOAD_ICON} ${escapeHtml(label)}
        </button>
      </div>
      <div class="events-area" data-events-area>
        ${buildLoadingHtml()}
      </div>
    </div>
  `;
}

export function buildEmptyEventsHtml(): string {
  return `<div class="empty-state">No upcoming events found.</div>`;
}

function formatDateDisplay(isoString: string): string {
  if (!isoString) return "";
  const d = new Date(isoString);
  if (isNaN(d.getTime())) return isoString;
  return d.toLocaleString(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

export function buildEventsListHtml(events: CalendarEvent[]): string {
  if (events.length === 0) return buildEmptyEventsHtml();

  const items = events
    .map((e) => {
      const locationHtml = e.location
        ? `<div class="event-location">${LOCATION_ICON} ${escapeHtml(e.location)}</div>`
        : "";
      const descHtml = e.description
        ? `<details class="event-desc-details">
             <summary class="event-desc-summary">Description</summary>
             <p class="event-desc-text">${escapeHtml(e.description)}</p>
           </details>`
        : "";
      return `
        <div class="event-item">
          <div class="event-title">${escapeHtml(e.title)}</div>
          <div class="event-dates">
            ${CALENDAR_ICON}
            <span>${escapeHtml(formatDateDisplay(e.startDate))}</span>
            <span class="date-sep">→</span>
            <span>${escapeHtml(formatDateDisplay(e.endDate))}</span>
          </div>
          ${locationHtml}
          ${descHtml}
        </div>
      `;
    })
    .join("");

  return `<div class="events-list">${items}</div>`;
}

export function buildBodyHtml(state: AuthState, buttonText: string, exportFormat = "csv"): string {
  switch (state.kind) {
    case "loading": return buildLoadingHtml();
    case "logged_out": return buildLoginHtml(buttonText);
    case "missing_scope": return buildMissingScopeHtml(state.scopes);
    case "unavailable": return buildUnavailableHtml();
    case "ready": return buildCalendarHtml(exportFormat);
    case "error": return buildErrorHtml(state.message);
  }
}
