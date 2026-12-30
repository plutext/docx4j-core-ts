// An XML calendar (the model's `XmlCalendar`) as text: a document property's date in the metadata (REQ-515) and in a field.

/** The offset an XML calendar states, in minutes; undefined where it states none, which the runtime gives as NaN. */
export function zoneMinutes(date: { timezone?: number }): number | undefined {
  return date.timezone === undefined || date.timezone === null || Number.isNaN(date.timezone) ? undefined : date.timezone;
}

/** The fields of an XML calendar's date and time. */
interface Clock { year?: number; month?: number; day?: number; hour?: number; minute?: number; second?: number }

/**
 * A calendar's date and time, its fields read as a UTC clock's, in milliseconds, fractions of a second dropped; undefined for no
 * year, and for a date that doesn't exist (30 February, month 13, hour 25), which the objects package holds as the file has it
 * (its CR-028): `Date.UTC` would make another day of it. `24:00:00` is the midnight that follows, as XML Schema has it.
 */
export function clockMs(c: Clock): number | undefined {
  if (c.year === undefined || Number.isNaN(c.year)) return undefined;
  const month = c.month ?? 1, day = c.day ?? 1, hour = c.hour ?? 0, minute = c.minute ?? 0, second = Math.floor(c.second ?? 0);
  const date = new Date(0);
  date.setUTCFullYear(c.year, month - 1, day);
  if (date.getUTCFullYear() !== c.year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return undefined;
  if (hour < 0 || minute < 0 || second < 0 || minute > 59 || second > 59 || hour > 24 || (hour === 24 && minute + second > 0)) return undefined;
  return date.getTime() + ((hour * 60 + minute) * 60 + second) * 1000;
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
