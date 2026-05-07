import { describe, expect, test, mock, beforeEach } from "bun:test";
import { formatDate, buildCsvContent, exportToCsv } from "../src/export";
import type { CalendarEvent } from "../src/graph-api";

const EVENT_A: CalendarEvent = {
  id: "1",
  title: "Team Sync",
  startDate: "2025-06-15T09:00:00.000Z",
  endDate: "2025-06-15T10:00:00.000Z",
  location: "Conference Room A",
  description: "Monthly sync meeting",
};

const EVENT_B: CalendarEvent = {
  id: "2",
  title: 'Annual "Kickoff"',
  startDate: "2025-07-01T13:00:00.000Z",
  endDate: "2025-07-01T17:00:00.000Z",
  location: null,
  description: "Planning, goals,\nnext steps",
};

describe("formatDate", () => {
  test("formats a valid ISO string as YYYY-MM-DD HH:mm", () => {
    const result = formatDate("2025-06-15T09:00:00.000Z");
    // Output depends on local timezone — verify structure not value
    expect(result).toMatch(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/);
  });

  test("returns empty string for empty input", () => {
    expect(formatDate("")).toBe("");
  });

  test("returns original string for unparseable input", () => {
    expect(formatDate("not-a-date")).toBe("not-a-date");
  });

  test("pads month, day, hour, minute to two digits", () => {
    // Create a date where all components are single-digit to test padding.
    // Use UTC midnight then construct manually.
    const d = new Date(2025, 0, 5, 8, 3); // Jan 5, 08:03 local
    const result = formatDate(d.toISOString());
    expect(result).toMatch(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/);
    const [datePart, timePart] = result.split(" ");
    expect(datePart.split("-")[1].length).toBe(2);
    expect(timePart.split(":")[0].length).toBe(2);
    expect(timePart.split(":")[1].length).toBe(2);
  });
});

describe("buildCsvContent", () => {
  test("first row is the header", () => {
    const csv = buildCsvContent([]);
    const firstRow = csv.split("\r\n")[0];
    expect(firstRow).toBe("Title,Start Date,End Date,Location,Description");
  });

  test("produces one data row per event", () => {
    const csv = buildCsvContent([EVENT_A, EVENT_B]);
    const rows = csv.split("\r\n");
    expect(rows).toHaveLength(3); // header + 2 events
  });

  test("includes event fields in correct column order", () => {
    const csv = buildCsvContent([EVENT_A]);
    const dataRow = csv.split("\r\n")[1];
    expect(dataRow).toContain("Team Sync");
    expect(dataRow).toContain("Conference Room A");
    expect(dataRow).toContain("Monthly sync meeting");
  });

  test("wraps cells containing commas in double quotes", () => {
    const event: CalendarEvent = { ...EVENT_A, description: "a,b,c" };
    const csv = buildCsvContent([event]);
    expect(csv).toContain('"a,b,c"');
  });

  test("wraps cells containing double quotes and escapes them", () => {
    const csv = buildCsvContent([EVENT_B]);
    expect(csv).toContain('"Annual ""Kickoff"""');
  });

  test("wraps cells containing newlines in double quotes", () => {
    const csv = buildCsvContent([EVENT_B]);
    expect(csv).toContain('"Planning, goals,\nnext steps"');
  });

  test("uses empty string for null location", () => {
    const csv = buildCsvContent([EVENT_B]);
    const rows = csv.split("\r\n");
    const cols = rows[1].split(",");
    // Location column (index 3) should be empty between the surrounding commas
    expect(cols[3]).toBe("");
  });

  test("uses CRLF line endings", () => {
    const csv = buildCsvContent([EVENT_A]);
    expect(csv).toContain("\r\n");
  });

  test("formats dates with formatDate", () => {
    const csv = buildCsvContent([EVENT_A]);
    // Should contain formatted date, not raw ISO string
    expect(csv).not.toContain("T09:00:00.000Z");
  });

  test("returns header-only content for empty events array", () => {
    const csv = buildCsvContent([]);
    expect(csv).toBe("Title,Start Date,End Date,Location,Description");
  });
});

describe("exportToCsv", () => {
  let appendedEl: any;
  let clickedEl: any;
  let revokedUrl: string | null = null;
  let createdObjectUrl: string | null = null;

  beforeEach(() => {
    appendedEl = null;
    clickedEl = null;
    revokedUrl = null;
    createdObjectUrl = null;

    (globalThis as any).URL = {
      createObjectURL: mock((blob: Blob) => {
        createdObjectUrl = `blob:fake-${blob.size}`;
        return createdObjectUrl;
      }),
      revokeObjectURL: mock((url: string) => {
        revokedUrl = url;
      }),
    };

    (globalThis as any).document = {
      createElement: mock((_tag: string) => {
        return {
          href: "",
          download: "",
          click: mock(function (this: any) {
            clickedEl = this;
          }),
        };
      }),
      body: {
        appendChild: mock((el: any) => { appendedEl = el; }),
        removeChild: mock(() => {}),
      },
    };
  });

  test("creates a Blob with csv mime type", () => {
    const blobs: Blob[] = [];
    const origBlob = (globalThis as any).Blob;
    (globalThis as any).Blob = mock(function (this: Blob, parts: any[], opts: any) {
      const b = new origBlob(parts, opts);
      blobs.push(b);
      return b;
    });

    exportToCsv([EVENT_A], "test.csv");

    expect(blobs[0].type).toContain("text/csv");
    (globalThis as any).Blob = origBlob;
  });

  test("sets download attribute to filename", () => {
    exportToCsv([EVENT_A], "calendar-export-2025-06-01.csv");
    expect(appendedEl?.download).toBe("calendar-export-2025-06-01.csv");
  });

  test("calls click on the anchor element", () => {
    exportToCsv([EVENT_A], "test.csv");
    expect(clickedEl).toBeTruthy();
  });

  test("revokes the object URL after click", () => {
    exportToCsv([EVENT_A], "test.csv");
    expect(revokedUrl).toBe(createdObjectUrl);
  });
});
