// An XML calendar (the model's `XmlCalendar`) as text: a document property's date in the metadata (REQ-515) and in a field.

/** The offset an XML calendar states, in minutes; undefined where it states none, which the runtime gives as NaN. */
export function zoneMinutes(date: { timezone?: number }): number | undefined {
  return date.timezone === undefined || date.timezone === null || Number.isNaN(date.timezone) ? undefined : date.timezone;
}

/** An XML calendar as its lexical form. */
export function calendarText(date: unknown): string | undefined {
  if (date === undefined || date === null) return undefined;
  if (typeof date === 'string') return date;
  const c = date as { year?: number; month?: number; day?: number; hour?: number; minute?: number; second?: number; fractionalSecond?: number; timezone?: number };
  if (typeof c.year !== 'number') return String(date);
  const p2 = (n: number | undefined): string => String(n ?? 0).padStart(2, '0');
  let out = `${String(c.year).padStart(4, '0')}-${p2(c.month)}-${p2(c.day)}`;
  if (c.hour !== undefined) {
    out += `T${p2(c.hour)}:${p2(c.minute)}:${p2(c.second)}`;
    if (c.fractionalSecond) out += String(c.fractionalSecond).replace(/^0/, '');
  }
  const zone = zoneMinutes(c);
  if (zone !== undefined) {
    if (zone === 0) out += 'Z';
    else {
      const sign = zone < 0 ? '-' : '+';
      const minutes = Math.abs(zone);
      out += `${sign}${p2(Math.floor(minutes / 60))}:${p2(minutes % 60)}`;
    }
  }
  return out;
}
