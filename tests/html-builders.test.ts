import { describe, expect, test } from "bun:test";
import {
  escapeHtml,
  buildLoadingHtml,
  buildLoginHtml,
  buildMissingScopeHtml,
  buildUnavailableHtml,
  buildErrorHtml,
  buildConfigErrorHtml,
  buildFetchErrorHtml,
  buildCalendarHtml,
  buildEmptyEventsHtml,
  buildEventsListHtml,
  buildBodyHtml,
} from "../src/html-builders";
import type { CalendarEvent } from "../src/graph-api";

const NOW = new Date().toISOString();
const FUTURE = new Date(Date.now() + 86400_000).toISOString();

const SAMPLE_EVENT: CalendarEvent = {
  id: "e1",
  title: "Team Meeting",
  startDate: NOW,
  endDate: FUTURE,
  location: "Room A",
  description: "Discuss roadmap",
};

describe("escapeHtml", () => {
  test("escapes all five dangerous characters", () => {
    expect(escapeHtml("<script>alert('xss')&\"</script>"))
      .toBe("&lt;script&gt;alert(&#39;xss&#39;)&amp;&quot;&lt;/script&gt;");
  });

  test("returns unchanged string when no special chars", () => {
    expect(escapeHtml("Hello World")).toBe("Hello World");
  });

  test("handles empty string", () => {
    expect(escapeHtml("")).toBe("");
  });
});

describe("buildLoadingHtml", () => {
  test("renders loading spinner and text", () => {
    const html = buildLoadingHtml();
    expect(html).toContain("spinner");
    expect(html).toContain("Loading");
  });
});

describe("buildLoginHtml", () => {
  test("renders sign-in button with custom text", () => {
    const html = buildLoginHtml("Log in now");
    expect(html).toContain("data-sign-in");
    expect(html).toContain("Log in now");
  });

  test("renders Microsoft logo SVG", () => {
    const html = buildLoginHtml("Sign in");
    expect(html).toContain("<svg");
  });

  test("mentions SharePoint calendar in description", () => {
    const html = buildLoginHtml("Sign in");
    expect(html.toLowerCase()).toContain("sharepoint");
  });

  test("escapes HTML in button text", () => {
    const html = buildLoginHtml("<em>click</em>");
    expect(html).not.toContain("<em>");
    expect(html).toContain("&lt;em&gt;");
  });
});

describe("buildMissingScopeHtml", () => {
  test("renders Sites.Read.All permission message", () => {
    const html = buildMissingScopeHtml("User.Read");
    expect(html).toContain("Sites.Read.All");
  });

  test("mentions Azure AD administrator", () => {
    const html = buildMissingScopeHtml("User.Read");
    expect(html).toContain("Azure AD");
  });

  test("renders current scopes", () => {
    const html = buildMissingScopeHtml("User.Read Mail.Send");
    expect(html).toContain("User.Read Mail.Send");
  });

  test("renders 'none' when scopes are empty", () => {
    const html = buildMissingScopeHtml("");
    expect(html).toContain("none");
  });
});

describe("buildUnavailableHtml", () => {
  test("renders unavailable message", () => {
    const html = buildUnavailableHtml();
    expect(html).toContain("not available");
  });
});

describe("buildErrorHtml", () => {
  test("renders error with message", () => {
    const html = buildErrorHtml("Something went wrong");
    expect(html).toContain("Error");
    expect(html).toContain("Something went wrong");
  });

  test("escapes HTML in message", () => {
    const html = buildErrorHtml("<script>alert(1)</script>");
    expect(html).not.toContain("<script>");
    expect(html).toContain("&lt;script&gt;");
  });
});

describe("buildConfigErrorHtml", () => {
  test("renders configuration required message", () => {
    const html = buildConfigErrorHtml("site_id must be set");
    expect(html).toContain("Configuration required");
    expect(html).toContain("site_id must be set");
  });

  test("escapes HTML in message", () => {
    const html = buildConfigErrorHtml("<b>bad</b>");
    expect(html).not.toContain("<b>");
    expect(html).toContain("&lt;b&gt;");
  });
});

describe("buildFetchErrorHtml", () => {
  test("renders error message", () => {
    const html = buildFetchErrorHtml("Graph API error 403: Forbidden");
    expect(html).toContain("Graph API error 403");
  });

  test("escapes HTML in message", () => {
    const html = buildFetchErrorHtml("<em>error</em>");
    expect(html).not.toContain("<em>");
    expect(html).toContain("&lt;em&gt;");
  });
});

describe("buildCalendarHtml", () => {
  test("renders download button for csv", () => {
    const html = buildCalendarHtml("csv");
    expect(html).toContain("data-download");
    expect(html).toContain("Download CSV");
  });

  test("renders download button for xlsx", () => {
    const html = buildCalendarHtml("xlsx");
    expect(html).toContain("Download XLSX");
  });

  test("download button is disabled initially", () => {
    const html = buildCalendarHtml("csv");
    expect(html).toContain("disabled");
  });

  test("renders events area placeholder", () => {
    const html = buildCalendarHtml("csv");
    expect(html).toContain("data-events-area");
    expect(html).toContain("spinner"); // loading state inside events area
  });
});

describe("buildEmptyEventsHtml", () => {
  test("renders no upcoming events message", () => {
    const html = buildEmptyEventsHtml();
    expect(html).toContain("No upcoming events");
  });
});

describe("buildEventsListHtml", () => {
  test("returns empty state when no events", () => {
    const html = buildEventsListHtml([]);
    expect(html).toContain("No upcoming events");
  });

  test("renders event title", () => {
    const html = buildEventsListHtml([SAMPLE_EVENT]);
    expect(html).toContain("Team Meeting");
  });

  test("renders start and end dates", () => {
    const html = buildEventsListHtml([SAMPLE_EVENT]);
    expect(html).toContain("event-dates");
    expect(html).toContain("→");
  });

  test("renders location when present", () => {
    const html = buildEventsListHtml([SAMPLE_EVENT]);
    expect(html).toContain("Room A");
    expect(html).toContain("event-location");
  });

  test("omits location section when null", () => {
    const event = { ...SAMPLE_EVENT, location: null };
    const html = buildEventsListHtml([event]);
    expect(html).not.toContain("event-location");
  });

  test("renders description in details element when present", () => {
    const html = buildEventsListHtml([SAMPLE_EVENT]);
    expect(html).toContain("<details");
    expect(html).toContain("Discuss roadmap");
  });

  test("omits description details when null", () => {
    const event = { ...SAMPLE_EVENT, description: null };
    const html = buildEventsListHtml([event]);
    expect(html).not.toContain("<details");
  });

  test("renders multiple events", () => {
    const e2 = { ...SAMPLE_EVENT, id: "e2", title: "All Hands" };
    const html = buildEventsListHtml([SAMPLE_EVENT, e2]);
    expect(html).toContain("Team Meeting");
    expect(html).toContain("All Hands");
  });

  test("escapes dangerous characters in event fields", () => {
    const evil: CalendarEvent = {
      id: "x",
      title: "<script>alert(1)</script>",
      startDate: NOW,
      endDate: FUTURE,
      location: "<em>loc</em>",
      description: "<b>desc</b>",
    };
    const html = buildEventsListHtml([evil]);
    expect(html).not.toContain("<script>");
    expect(html).not.toContain("<em>");
    expect(html).not.toContain("<b>desc");
    expect(html).toContain("&lt;script&gt;");
    expect(html).toContain("&lt;em&gt;");
  });
});

describe("buildBodyHtml", () => {
  test("renders loading state", () => {
    const html = buildBodyHtml({ kind: "loading" }, "Sign in");
    expect(html).toContain("Loading");
  });

  test("renders logged_out state with button text", () => {
    const html = buildBodyHtml({ kind: "logged_out", signIn: () => {} }, "Sign in with MS");
    expect(html).toContain("Sign in with MS");
    expect(html).toContain("data-sign-in");
  });

  test("renders missing_scope state with Sites.Read.All", () => {
    const html = buildBodyHtml({ kind: "missing_scope", scopes: "User.Read" }, "Sign in");
    expect(html).toContain("Sites.Read.All");
  });

  test("renders unavailable state", () => {
    const html = buildBodyHtml({ kind: "unavailable" }, "Sign in");
    expect(html).toContain("not available");
  });

  test("renders ready state with download button", () => {
    const html = buildBodyHtml({ kind: "ready", accessToken: "tok" }, "Sign in", "csv");
    expect(html).toContain("data-download");
    expect(html).toContain("data-events-area");
  });

  test("renders ready state with xlsx label when format is xlsx", () => {
    const html = buildBodyHtml({ kind: "ready", accessToken: "tok" }, "Sign in", "xlsx");
    expect(html).toContain("Download XLSX");
  });

  test("renders error state", () => {
    const html = buildBodyHtml({ kind: "error", message: "Oops" }, "Sign in");
    expect(html).toContain("Oops");
  });

  test("defaults export format to csv", () => {
    const html = buildBodyHtml({ kind: "ready", accessToken: "tok" }, "Sign in");
    expect(html).toContain("Download CSV");
  });
});
