import type { CalendarEvent } from "./graph-api";

export function formatDate(isoString: string): string {
  if (!isoString) return "";
  const d = new Date(isoString);
  if (isNaN(d.getTime())) return isoString;
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function csvCell(value: string): string {
  if (/[",\n\r]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

export function buildCsvContent(events: CalendarEvent[]): string {
  const rows = [
    ["Title", "Start Date", "End Date", "Location", "Description"].map(csvCell).join(","),
    ...events.map((e) =>
      [
        e.title,
        formatDate(e.startDate),
        formatDate(e.endDate),
        e.location ?? "",
        e.description ?? "",
      ]
        .map(csvCell)
        .join(","),
    ),
  ];
  return rows.join("\r\n");
}

export function exportToCsv(events: CalendarEvent[], filename: string): void {
  const content = buildCsvContent(events);
  const blob = new Blob([content], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// Dynamic import keeps xlsx (~1.3 MB minified) out of the initial bundle;
// it is only loaded when the user actually clicks Download XLSX.
export async function exportToXlsx(events: CalendarEvent[], filename: string): Promise<void> {
  const XLSX = await import("xlsx");
  const headers = ["Title", "Start Date", "End Date", "Location", "Description"];
  const rows = events.map((e) => [
    e.title,
    formatDate(e.startDate),
    formatDate(e.endDate),
    e.location ?? "",
    e.description ?? "",
  ]);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  XLSX.utils.book_append_sheet(wb, ws, "Events");
  XLSX.writeFile(wb, filename);
}
