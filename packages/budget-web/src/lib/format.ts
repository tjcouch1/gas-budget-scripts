const usd = new Intl.NumberFormat("en-US", {
  style: "currency",
  currency: "USD",
});

export function formatMoney(value: number | null | undefined): string {
  if (value === null || value === undefined || Number.isNaN(value)) return "";
  return usd.format(value);
}

/** "2026-03-05" -> "3/5/26" (no zero padding, like the sheet tab names). */
export function formatShortDate(iso: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return iso;
  return `${Number(m[2])}/${Number(m[3])}/${m[1].slice(2)}`;
}

/**
 * A row's cost as shown in the app: the numeric value as currency (the sheet's display text may be
 * a bare "23"), else the sheet's display text (e.g. an error value).
 */
export function formatCost(row: {
  cost: number | null;
  costDisplay: string;
}): string {
  return row.cost !== null && Number.isFinite(row.cost)
    ? formatMoney(row.cost)
    : row.costDisplay;
}

/**
 * "2026-12-09" + "15:42" -> "Wed, Dec 9, 2026, 3:42 PM". Without a time (date-only value or
 * midnight) it says so. Both are wall-clock values of the spreadsheet time zone, so they are
 * formatted as UTC to avoid any device time zone shift.
 */
export function formatFullDate(iso: string, time?: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return iso;
  const t = time ? /^(\d{2}):(\d{2})$/.exec(time) : null;
  const d = new Date(
    Date.UTC(
      Number(m[1]),
      Number(m[2]) - 1,
      Number(m[3]),
      t ? Number(t[1]) : 0,
      t ? Number(t[2]) : 0,
    ),
  );
  const day = new Intl.DateTimeFormat("en-US", {
    timeZone: "UTC",
    weekday: "short",
    month: "short",
    day: "numeric",
    year: "numeric",
  }).format(d);
  if (!t) return `${day} (no time recorded)`;
  const clock = new Intl.DateTimeFormat("en-US", {
    timeZone: "UTC",
    hour: "numeric",
    minute: "2-digit",
  })
    .format(d)
    .replace(/\s/g, " ");
  return `${day}, ${clock}`;
}
