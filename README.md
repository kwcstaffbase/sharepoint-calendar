# SharePoint Calendar Export

A Staffbase custom widget that reads a SharePoint Calendar list via Microsoft Graph and lets users download the events as a CSV or XLSX spreadsheet.

---

## Prerequisites

1. **MS365 integration active** — The Staffbase MS365 integration must be configured and enabled for your platform. Users need to sign in with their Microsoft account.

2. **`Sites.Read.All` permission consented** — An Azure AD administrator must grant the `Sites.Read.All` delegated permission to the Staffbase Azure AD app registration. Without this, the widget will show a **Missing Permission** error with a message explaining what to do.

---

## Finding your SharePoint `siteId` and `listId`

### siteId

The `siteId` for a SharePoint site is a compound value in the form:

```
{hostname},{site-collection-id},{web-id}
```

Example: `contoso.sharepoint.com,d9d7c089-e97d-4f0b-b657-b9e0f5a72ded,bf378a07-f28e-4d2a-944b-0c3a9543f671`

To find it, call the Graph API directly (requires a token with `Sites.Read.All`):

```
GET https://graph.microsoft.com/v1.0/sites/{hostname}:/sites/{site-path}
```

E.g.:
```
GET https://graph.microsoft.com/v1.0/sites/contoso.sharepoint.com:/sites/MyIntranet
```

The `id` field in the response is your `siteId`.

### listId

Once you have the `siteId`, list all lists on that site to find the calendar:

```
GET https://graph.microsoft.com/v1.0/sites/{siteId}/lists
```

Look for the list whose `displayName` matches your calendar. The `id` field is a GUID — that is your `listId`.

**Tip:** Graph Explorer ([aka.ms/ge](https://aka.ms/ge)) makes this easy. Sign in, paste the URLs above, and copy the IDs from the response.

---

## Widget config properties

| Property | Type | Required | Default | Description |
|---|---|---|---|---|
| `site_id` | string | Yes | — | SharePoint site ID (compound format) |
| `list_id` | string | Yes | — | GUID of the Calendar list |
| `widget_title` | string | No | `SharePoint Calendar` | Heading shown at the top |
| `login_button_text` | string | No | `Sign in with Microsoft` | Text on the sign-in button |
| `show_past_events` | boolean | No | `false` | Include events whose end date is in the past |
| `max_events` | integer | No | `50` | Maximum number of events to load (1–500) |
| `export_format` | `"csv"` \| `"xlsx"` | No | `"csv"` | File format for the Download button |

---

## SharePoint field name assumptions

The widget reads the following **internal column names** from SharePoint list items. These are the defaults for a standard SharePoint **Calendar** list type.

| Widget constant | SharePoint internal name | Description |
|---|---|---|
| `FIELD_TITLE` | `Title` | Event name |
| `FIELD_START` | `EventDate` | Start date/time ("Start Time" column) |
| `FIELD_END` | `EndDate` | End date/time ("End Time" column) |
| `FIELD_LOCATION` | `Location` | Location string |
| `FIELD_DESCRIPTION` | `Description` | Event description/body |

> **If your list uses different internal names** (e.g. a modern Events list may use `StartDate` instead of `EventDate`), update the five `FIELD_*` constants at the top of [`src/graph-api.ts`](src/graph-api.ts).

To check your list's actual internal names, call:
```
GET https://graph.microsoft.com/v1.0/sites/{siteId}/lists/{listId}/columns
```
and look at the `name` field (not `displayName`) of each column.

---

## How to build and deploy

This widget uses the shared Bun build toolchain from the monorepo.

### Install dependencies
```bash
bun install
```

### Development (hot-reload preview)
```bash
bun run dev
```

### Production build
```bash
bun run build
```
The output bundle is written to `dist/`.

### Run tests
```bash
bun run test
```

### Deploy

Upload the built bundle to your Staffbase instance via the **Custom Widget** section in the Admin area, following Staffbase's standard custom widget deployment process.

---

## Deviations from the reference widget (viva-engage-search)

| Area | Reference | This widget | Reason |
|---|---|---|---|
| Required Graph scope | `Group.Read.All` | `Sites.Read.All` | Different API surface |
| New file: `export.ts` | Not present | Added | Export logic is a distinct concern; keeps `html-builders` and `widget` clean |
| `xlsx` dependency | None | `xlsx ^0.18.5` | XLSX generation requires SheetJS; loaded via dynamic import to reduce initial bundle size for CSV-only users |
| `_getConfig()` helper | Attributes read inline | Centralised helper | With 7 config values accessed across multiple methods, a helper avoids repetition without changing behaviour |
| Interaction model | User types to search (debounced) | Fetch on mount, download on click | Calendar is a list, not a search — events are fetched once when the widget loads |
| `_events` state | No event cache | `_events: CalendarEvent[]` | Needed to hold results for the download export |

---

## Bundle size note

The `xlsx` (SheetJS) package is approximately **1.3 MB minified** (~400 KB gzipped). It is imported dynamically in `export.ts`, so it is only fetched from the CDN when the user clicks **Download XLSX**. CSV users pay no bundle size cost.

If you only need CSV export, remove the `xlsx` dependency from `package.json` and delete the `exportToXlsx` function from `src/export.ts`.
