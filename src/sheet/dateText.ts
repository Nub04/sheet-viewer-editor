// Date and time texts from serial numbers, shared by the extension host and the grid webview.

/**
 * What a date number format shows: bits of DATE_PART, TIME_PART, ELAPSED and
 * SECONDS, plus the decimal places of the seconds ("ss.00": 2) times
 * PLACES; 0 for a format that is not a date.
 */
export const DATE_PART = 1;
export const TIME_PART = 2;
export const ELAPSED = 4;
export const SECONDS = 8;
export const PLACES = 16;

/** Last serial in Excel's date range, 9999-12-31. */
const LAST_SERIAL = 2958465;

/**
 * The grid text of a date or time cell: "2023-03-15", "2023-03-15 18:00",
 * "18:00" or, for elapsed time, "36:00", by what its number format shows,
 * with seconds when the format or the value has them. Worked out from the
 * serial number with UTC arithmetic, never a local-time Date, so every time
 * zone reads the same day. A date-only format shows the day the serial is
 * in, as Excel does; a time is rounded to the second, or to the tenths,
 * hundredths or thousandths its format shows ("ss.0"), and a date and time
 * that rounds up to midnight shows the next day. A serial no date can show
 * (negative, or past 9999-12-31) reads as its number.
 */
export function dateText(serial: number, kind: number, date1904: boolean): string {
  // Fractions of a second the format shows: rounded to them, not to the second.
  const places = Math.floor(kind / PLACES) & 3;
  const scale = places ? 10 ** places : 1;
  if (!(serial >= 0) || serial > (kind & ELAPSED ? Number.MAX_SAFE_INTEGER / 86400 / scale : LAST_SERIAL)) return String(serial);
  const out: number[] = [];
  const two = (n: number) => out.push(48 + Math.floor(n / 10), 48 + (n % 10));
  const units = kind & (TIME_PART | ELAPSED) ? Math.round(serial * 86400 * scale) : Math.floor(serial) * 86400 * scale;
  const secs = places ? Math.floor(units / scale) : units;
  const tod = secs % 86400;
  if (kind & DATE_PART) {
    // The 1900 date system: 1 is 1900-01-01, 0 is 1900-01-00 and 60 is 1900-02-29, a day that did not exist.
    let day = (secs - tod) / 86400 + (date1904 ? 1462 : 0);
    let y = 1900;
    let m = 1;
    let d = 0;
    if (day === 60) {
      m = 2;
      d = 29;
    } else if (day !== 0) {
      if (day > 60) day--;
      const t = new Date(Date.UTC(1899, 11, 31) + day * 86400000);
      y = t.getUTCFullYear();
      m = t.getUTCMonth() + 1;
      d = t.getUTCDate();
    }
    if (y > 9999) return String(serial);
    two(Math.floor(y / 100));
    two(y % 100);
    out.push(45);
    two(m);
    out.push(45);
    two(d);
  }
  if (kind & (TIME_PART | ELAPSED)) {
    if (out.length > 0) out.push(32);
    const hours = kind & ELAPSED ? Math.floor(secs / 3600) : Math.floor(tod / 3600);
    if (hours >= 100) for (const ch of String(hours)) out.push(ch.charCodeAt(0));
    else two(hours);
    out.push(58);
    two(Math.floor(tod / 60) % 60);
    if (kind & SECONDS || tod % 60 !== 0) {
      out.push(58);
      two(tod % 60);
    }
    if (places) {
      out.push(46);
      const frac = String(units - secs * scale);
      for (let i = frac.length; i < places; i++) out.push(48);
      for (let i = 0; i < frac.length; i++) out.push(frac.charCodeAt(i));
    }
  }
  // One flat string, not a chain of concatenated pieces.
  return String.fromCharCode.apply(null, out);
}
