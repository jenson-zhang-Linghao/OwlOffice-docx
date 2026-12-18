// DTTM has minute precision and no time zone. Use UTC in both directions.
export function decodeDttm(value: number): string | undefined {
  const year = 1900 + ((value >>> 20) & 511);
  const month = (value >>> 16) & 15;
  const day = (value >>> 11) & 31;
  const hour = (value >>> 6) & 31;
  const minute = value & 63;
  if (!month || month > 12 || !day || day > 31 || hour > 23 || minute > 59) return;
  return new Date(Date.UTC(year, month - 1, day, hour, minute)).toISOString();
}

export function encodeDttm(value?: string) {
  if (!value) return 0;
  const d = new Date(value);
  const year = d.getUTCFullYear() - 1900;
  if (!Number.isFinite(year) || year < 0 || year > 511) return 0;
  return d.getUTCMinutes() | d.getUTCHours() << 6 | d.getUTCDate() << 11 |
    (d.getUTCMonth() + 1) << 16 | year << 20 | d.getUTCDay() << 29;
}
