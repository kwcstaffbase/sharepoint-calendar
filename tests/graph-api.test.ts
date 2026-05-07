import { describe, expect, test, mock, beforeEach } from "bun:test";
import {
  fetchCalendarEvents,
  FIELD_TITLE,
  FIELD_START,
  FIELD_END,
  FIELD_LOCATION,
  FIELD_DESCRIPTION,
} from "../src/graph-api";

const mockFetch = mock(() => Promise.resolve(new Response()));

beforeEach(() => {
  mockFetch.mockReset();
  (globalThis as any).fetch = mockFetch;
});

const SITE_ID = "contoso.sharepoint.com,abc123,def456";
const LIST_ID = "guid-calendar-list";
const TOKEN = "test-token";

const NOW_ISO = new Date().toISOString();
const FUTURE_ISO = new Date(Date.now() + 86400_000 * 7).toISOString();  // +7 days
const PAST_ISO = new Date(Date.now() - 86400_000 * 7).toISOString();    // -7 days

function makeItem(overrides: Partial<{
  id: string;
  Title: string;
  EventDate: string;
  EndDate: string;
  Location: string | null;
  Description: string | null;
}> = {}) {
  return {
    id: overrides.id ?? "item-1",
    fields: {
      [FIELD_TITLE]: overrides.Title ?? "Team Meeting",
      [FIELD_START]: overrides.EventDate ?? NOW_ISO,
      [FIELD_END]: overrides.EndDate ?? FUTURE_ISO,
      [FIELD_LOCATION]: overrides.Location ?? null,
      [FIELD_DESCRIPTION]: overrides.Description ?? null,
    },
  };
}

function makeItemsResponse(items: unknown[], nextLink?: string) {
  const body: Record<string, unknown> = { value: items };
  if (nextLink) body["@odata.nextLink"] = nextLink;
  return new Response(JSON.stringify(body), {
    headers: { "Content-Type": "application/json" },
  });
}

describe("fetchCalendarEvents", () => {
  test("calls correct Graph endpoint with Authorization header", async () => {
    mockFetch.mockResolvedValueOnce(makeItemsResponse([]));

    await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    const [url, opts] = mockFetch.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toContain(`/sites/${SITE_ID}/lists/${LIST_ID}/items`);
    expect(url).toContain("$expand=fields");
    expect((opts.headers as Record<string, string>).Authorization).toBe(`Bearer ${TOKEN}`);
  });

  test("includes all required fields in $select", async () => {
    mockFetch.mockResolvedValueOnce(makeItemsResponse([]));

    await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    const [url] = mockFetch.mock.calls[0] as unknown as [string];
    expect(url).toContain(FIELD_TITLE);
    expect(url).toContain(FIELD_START);
    expect(url).toContain(FIELD_END);
    expect(url).toContain(FIELD_LOCATION);
    expect(url).toContain(FIELD_DESCRIPTION);
  });

  test("returns mapped CalendarEvent objects", async () => {
    const item = makeItem({
      Title: "All Hands",
      EventDate: NOW_ISO,
      EndDate: FUTURE_ISO,
      Location: "Conf Room A",
      Description: "Monthly sync",
    });
    mockFetch.mockResolvedValueOnce(makeItemsResponse([item]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events).toHaveLength(1);
    expect(events[0].title).toBe("All Hands");
    expect(events[0].startDate).toBe(NOW_ISO);
    expect(events[0].endDate).toBe(FUTURE_ISO);
    expect(events[0].location).toBe("Conf Room A");
    expect(events[0].description).toBe("Monthly sync");
    expect(events[0].id).toBe("item-1");
  });

  test("sets location and description to null when absent", async () => {
    mockFetch.mockResolvedValueOnce(makeItemsResponse([makeItem()]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events[0].location).toBeNull();
    expect(events[0].description).toBeNull();
  });

  test("uses (Untitled) when Title field is absent", async () => {
    const item = { id: "x", fields: { [FIELD_START]: NOW_ISO, [FIELD_END]: FUTURE_ISO } };
    mockFetch.mockResolvedValueOnce(makeItemsResponse([item]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events[0].title).toBe("(Untitled)");
  });

  test("skips items missing EventDate or EndDate", async () => {
    const noStart = { id: "a", fields: { [FIELD_END]: FUTURE_ISO, [FIELD_TITLE]: "X" } };
    const noEnd = { id: "b", fields: { [FIELD_START]: NOW_ISO, [FIELD_TITLE]: "Y" } };
    mockFetch.mockResolvedValueOnce(makeItemsResponse([noStart, noEnd]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events).toHaveLength(0);
  });

  test("filters out past events when showPastEvents is false", async () => {
    const past = makeItem({ id: "past", EventDate: PAST_ISO, EndDate: PAST_ISO });
    const future = makeItem({ id: "future", EventDate: NOW_ISO, EndDate: FUTURE_ISO });
    mockFetch.mockResolvedValueOnce(makeItemsResponse([past, future]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events).toHaveLength(1);
    expect(events[0].id).toBe("future");
  });

  test("includes past events when showPastEvents is true", async () => {
    const past = makeItem({ id: "past", EventDate: PAST_ISO, EndDate: PAST_ISO });
    const future = makeItem({ id: "future", EventDate: NOW_ISO, EndDate: FUTURE_ISO });
    mockFetch.mockResolvedValueOnce(makeItemsResponse([past, future]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: true, maxEvents: 10 });

    expect(events).toHaveLength(2);
  });

  test("sorts events ascending by start date", async () => {
    const later = makeItem({ id: "later", EventDate: FUTURE_ISO, EndDate: FUTURE_ISO });
    const sooner = makeItem({ id: "sooner", EventDate: NOW_ISO, EndDate: FUTURE_ISO });
    mockFetch.mockResolvedValueOnce(makeItemsResponse([later, sooner]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: true, maxEvents: 10 });

    expect(events[0].id).toBe("sooner");
    expect(events[1].id).toBe("later");
  });

  test("respects maxEvents limit", async () => {
    const items = Array.from({ length: 5 }, (_, i) =>
      makeItem({ id: `item-${i}`, EventDate: NOW_ISO, EndDate: FUTURE_ISO }),
    );
    mockFetch.mockResolvedValueOnce(makeItemsResponse(items));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 3 });

    expect(events).toHaveLength(3);
  });

  test("follows @odata.nextLink for pagination", async () => {
    const page1Item = makeItem({ id: "p1" });
    const page2Item = makeItem({ id: "p2", EventDate: FUTURE_ISO, EndDate: FUTURE_ISO });
    mockFetch
      .mockResolvedValueOnce(makeItemsResponse([page1Item], "https://graph.microsoft.com/v1.0/next-page"))
      .mockResolvedValueOnce(makeItemsResponse([page2Item]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: true, maxEvents: 50 });

    expect(events).toHaveLength(2);
    expect(mockFetch).toHaveBeenCalledTimes(2);
    const [page2Url] = mockFetch.mock.calls[1] as unknown as [string];
    expect(page2Url).toBe("https://graph.microsoft.com/v1.0/next-page");
  });

  test("stops paginating once maxEvents collected", async () => {
    const items = [makeItem({ id: "a" }), makeItem({ id: "b", EventDate: FUTURE_ISO, EndDate: FUTURE_ISO })];
    mockFetch.mockResolvedValueOnce(
      makeItemsResponse(items, "https://graph.microsoft.com/v1.0/page2"),
    );

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: true, maxEvents: 2 });

    expect(events).toHaveLength(2);
    expect(mockFetch).toHaveBeenCalledTimes(1);
  });

  test("returns empty array when response has no items", async () => {
    mockFetch.mockResolvedValueOnce(makeItemsResponse([]));

    const events = await fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 });

    expect(events).toHaveLength(0);
  });

  test("throws on non-ok response with status code in message", async () => {
    mockFetch.mockResolvedValueOnce(new Response("Forbidden", { status: 403 }));

    await expect(
      fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 }),
    ).rejects.toThrow("Graph API error 403");
  });

  test("includes status code 404 in error message", async () => {
    mockFetch.mockResolvedValueOnce(new Response("Not Found", { status: 404 }));

    await expect(
      fetchCalendarEvents(TOKEN, SITE_ID, LIST_ID, { showPastEvents: false, maxEvents: 10 }),
    ).rejects.toThrow("Graph API error 404");
  });
});
