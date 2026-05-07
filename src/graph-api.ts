// SharePoint Calendar list field name constants.
// These are the internal column names Graph returns inside `fields`.
// Standard SharePoint Calendar lists use these names; customers with renamed
// columns should update these constants to match their list's internal names.
export const FIELD_TITLE = "Title";
export const FIELD_START = "EventDate";    // "Start Time" column
export const FIELD_END = "EndDate";        // "End Time" column
export const FIELD_LOCATION = "Location";
export const FIELD_DESCRIPTION = "Description";

export interface CalendarEvent {
  id: string;
  title: string;
  startDate: string; // ISO 8601
  endDate: string;   // ISO 8601
  location: string | null;
  description: string | null;
}

interface GraphListItemFields {
  [key: string]: unknown;
}

interface GraphListItem {
  id: string;
  fields: GraphListItemFields;
}

interface GraphListItemsResponse {
  "@odata.nextLink"?: string;
  value: GraphListItem[];
}

const GRAPH_V1 = "https://graph.microsoft.com/v1.0";

function parseStringField(fields: GraphListItemFields, key: string): string | null {
  const val = fields[key];
  return typeof val === "string" && val ? val : null;
}

function itemToEvent(item: GraphListItem): CalendarEvent | null {
  const { fields, id } = item;
  const startDate = parseStringField(fields, FIELD_START);
  const endDate = parseStringField(fields, FIELD_END);
  if (!startDate || !endDate) return null;
  return {
    id,
    title: parseStringField(fields, FIELD_TITLE) ?? "(Untitled)",
    startDate,
    endDate,
    location: parseStringField(fields, FIELD_LOCATION),
    description: parseStringField(fields, FIELD_DESCRIPTION),
  };
}

export async function fetchCalendarEvents(
  accessToken: string,
  siteId: string,
  listId: string,
  options: { showPastEvents: boolean; maxEvents: number },
): Promise<CalendarEvent[]> {
  const { showPastEvents, maxEvents } = options;
  const now = new Date().toISOString();

  const fieldSelect = [FIELD_TITLE, FIELD_START, FIELD_END, FIELD_LOCATION, FIELD_DESCRIPTION].join(",");
  let nextUrl: string | undefined =
    `${GRAPH_V1}/sites/${siteId}/lists/${listId}/items?$expand=fields($select=${fieldSelect})&$top=100`;

  const events: CalendarEvent[] = [];

  while (nextUrl && events.length < maxEvents) {
    const res = await fetch(nextUrl, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Graph API error ${res.status}: ${text}`);
    }

    const data: GraphListItemsResponse = await res.json();
    nextUrl = data["@odata.nextLink"];

    for (const item of data.value) {
      const event = itemToEvent(item);
      if (!event) continue;
      if (!showPastEvents && event.endDate < now) continue;
      events.push(event);
      if (events.length >= maxEvents) break;
    }
  }

  events.sort((a, b) => a.startDate.localeCompare(b.startDate));
  return events;
}
