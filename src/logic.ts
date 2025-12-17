import * as XLSX from "xlsx";
import {
  ApprovalDecision,
  FacilityGroup,
  FlaggedShift,
  ParsedShift,
  PeriodKind,
  PeriodSelection,
  Position,
  ProcessedShift,
  RatesConfig,
  Worker
} from "./domain";

export type UploadParseResult = {
  facilities: string[];
  shifts: ParsedShift[];
  errors: string[];
  warnings: string[];
};

const REQUIRED_COLUMNS = ["Date", "Staff", "Shift", "Position"] as const;

function normalizeKey(k: string): string {
  return k.trim().toLowerCase().replace(/\s+/g, "");
}

function uid(): string {
  return Math.random().toString(16).slice(2) + "-" + Date.now().toString(16);
}

function parseDateLabel(label: string, year: number): Date | null {
  // Accept "1-Nov", "15-Nov", also allow "1 Nov", "1/11" etc as best-effort.
  const s = (label ?? "").toString().trim();
  if (!s) return null;

  const m1 = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3,})$/);
  if (m1) {
    const day = Number(m1[1]);
    const monText = m1[2].slice(0, 3).toLowerCase();
    const months = ["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"];
    const mi = months.indexOf(monText);
    if (mi >= 0) return new Date(year, mi, day);
  }

  // Excel serialized numbers may be present after sheet_to_json; handle if string is numeric
  if (/^\d+(\.\d+)?$/.test(s)) {
    const n = Number(s);
    const d = XLSX.SSF.parse_date_code(n);
    if (d) return new Date(d.y, d.m - 1, d.d);
  }

  // Fallback: Date.parse
  const t = Date.parse(s + " " + year);
  if (!Number.isNaN(t)) return new Date(t);

  return null;
}

function isValidPosition(p: string): p is Position {
  return p === "PSW" || p === "RPN" || p === "RN" || p === "Dietary Aide";
}

function parseShiftWindow(shift: string): { startMin: number; endMin: number; crossesMidnight: boolean } | null {
  // Examples: "6am-2pm", "2pm-10pm", "10pm-6am"
  const s = shift.trim().toLowerCase().replace(/\s+/g, "");
  const m = s.match(/^(\d{1,2})(?::(\d{2}))?(am|pm)-(\d{1,2})(?::(\d{2}))?(am|pm)$/);
  if (!m) return null;

  const sh = Number(m[1]);
  const sm = m[2] ? Number(m[2]) : 0;
  const sap = m[3];
  const eh = Number(m[4]);
  const em = m[5] ? Number(m[5]) : 0;
  const eap = m[6];

  function to24(h: number, ap: string): number {
    if (ap === "am") return h === 12 ? 0 : h;
    return h === 12 ? 12 : h + 12;
  }

  const s24 = to24(sh, sap);
  const e24 = to24(eh, eap);

  const startMin = s24 * 60 + sm;
  const endMinSameDay = e24 * 60 + em;

  // overnight if end <= start
  const crossesMidnight = endMinSameDay <= startMin;
  const endMin = crossesMidnight ? endMinSameDay + 24 * 60 : endMinSameDay;

  return { startMin, endMin, crossesMidnight };
}

export function calcDurationHours(shiftLabel: string): number | null {
  const w = parseShiftWindow(shiftLabel);
  if (!w) return null;
  const mins = w.endMin - w.startMin;
  return Math.round((mins / 60) * 100) / 100;
}

/** Canadian statutory holidays (observed on the date itself per your spec) */
export function getCanadianHolidays(year: number): Map<string, string> {
  // key: YYYY-MM-DD -> name
  const map = new Map<string, string>();

  const iso = (d: Date) => {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const da = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${da}`;
  };

  // Fixed
  map.set(`${year}-01-01`, "New Year's Day");
  map.set(`${year}-07-01`, "Canada Day");
  map.set(`${year}-09-30`, "National Day for Truth and Reconciliation");
  map.set(`${year}-11-11`, "Remembrance Day");
  map.set(`${year}-12-25`, "Christmas Day");
  map.set(`${year}-12-26`, "Boxing Day");

  // Easter-based Good Friday
  const easter = calcEasterSunday(year);
  const goodFriday = new Date(easter);
  goodFriday.setDate(easter.getDate() - 2);
  map.set(iso(goodFriday), "Good Friday");

  // Victoria Day: Monday preceding May 25
  const victoria = calcVictoriaDay(year);
  map.set(iso(victoria), "Victoria Day");

  // Labour Day: first Monday in September
  const labour = firstWeekdayOfMonth(year, 8, 1); // Sep (monthIndex 8), Monday=1
  map.set(iso(labour), "Labour Day");

  // Thanksgiving: second Monday in October
  const thanksgiving = nthWeekdayOfMonth(year, 9, 1, 2); // Oct (9), Monday, 2nd
  map.set(iso(thanksgiving), "Thanksgiving Day");

  return map;
}

function calcEasterSunday(year: number): Date {
  // Anonymous Gregorian algorithm
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31); // 3=March, 4=April
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}

function calcVictoriaDay(year: number): Date {
  // Monday on/before May 24 (preceding May 25)
  const d = new Date(year, 4, 24); // May 24
  while (d.getDay() !== 1) d.setDate(d.getDate() - 1);
  return d;
}

function firstWeekdayOfMonth(year: number, monthIndex: number, weekday: number): Date {
  const d = new Date(year, monthIndex, 1);
  while (d.getDay() !== weekday) d.setDate(d.getDate() + 1);
  return d;
}

function nthWeekdayOfMonth(year: number, monthIndex: number, weekday: number, n: number): Date {
  const first = firstWeekdayOfMonth(year, monthIndex, weekday);
  const d = new Date(first);
  d.setDate(first.getDate() + (n - 1) * 7);
  return d;
}

export function formatPeriodLabel(sel: PeriodSelection): string {
  const start = sel.period === "P1" ? 1 : 16;
  const end = sel.period === "P1" ? 15 : lastDayOfMonth(sel.year, sel.monthIndex);
  const monthName = new Date(sel.year, sel.monthIndex, 1).toLocaleString(undefined, { month: "long" });
  return `${monthName} ${start}-${end}, ${sel.year}`;
}

export function lastDayOfMonth(year: number, monthIndex: number): number {
  return new Date(year, monthIndex + 1, 0).getDate();
}

export function whichPeriod(d: Date): PeriodKind {
  return d.getDate() <= 15 ? "P1" : "P2";
}

export function inSelectedPeriod(d: Date, sel: PeriodSelection): boolean {
  if (d.getFullYear() !== sel.year) return false;
  if (d.getMonth() !== sel.monthIndex) return false;
  const day = d.getDate();
  if (sel.period === "P1") return day >= 1 && day <= 15;
  return day >= 16 && day <= lastDayOfMonth(sel.year, sel.monthIndex);
}

export function parseExcelFile(arrayBuffer: ArrayBuffer, year: number): UploadParseResult {
  const wb = XLSX.read(arrayBuffer, { type: "array" });
  const facilities = wb.SheetNames.filter((n: string) => n && n.trim().length > 0);

  const shifts: ParsedShift[] = [];
  const errors: string[] = [];
  const warnings: string[] = [];

  for (const sheetName of facilities) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;

    // raw json with headers inferred
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: "" });

    if (rows.length === 0) continue;

    // Map columns by normalized name
    const headerKeys = Object.keys(rows[0] ?? {});
    const headerMap = new Map<string, string>();
    for (const hk of headerKeys) headerMap.set(normalizeKey(hk), hk);

    const missing = REQUIRED_COLUMNS.filter((col) => !headerMap.has(normalizeKey(col)));
    if (missing.length) {
      errors.push(`Sheet "${sheetName}" missing required columns: ${missing.join(", ")}`);
      continue;
    }

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const dateRaw = String(r[headerMap.get(normalizeKey("Date"))!]).trim();
      const staffRaw = String(r[headerMap.get(normalizeKey("Staff"))!]).trim();
      const shiftRaw = String(r[headerMap.get(normalizeKey("Shift"))!]).trim();
      const posRaw = String(r[headerMap.get(normalizeKey("Position"))!]).trim();
      const notesRawKey = headerMap.get(normalizeKey("Notes"));
      const notesRaw = notesRawKey ? String(r[notesRawKey]).trim() : "";

      if (!dateRaw && !staffRaw && !shiftRaw && !posRaw) continue; // blank line

      const date = parseDateLabel(dateRaw, year);
      if (!date) {
        warnings.push(`Sheet "${sheetName}" row ${i + 2}: invalid date "${dateRaw}"`);
        continue;
      }

      if (!staffRaw) {
        warnings.push(`Sheet "${sheetName}" row ${i + 2}: missing staff name`);
        continue;
      }

      const dur = calcDurationHours(shiftRaw);
      if (dur === null) {
        warnings.push(`Sheet "${sheetName}" row ${i + 2}: cannot parse shift "${shiftRaw}"`);
        continue;
      }
      if (dur > 16) warnings.push(`Sheet "${sheetName}" row ${i + 2}: unusual shift duration ${dur}h`);

      if (!isValidPosition(posRaw)) {
        warnings.push(`Sheet "${sheetName}" row ${i + 2}: unknown position "${posRaw}"`);
        continue;
      }

      const ps: ParsedShift = {
        id: uid(),
        facility: sheetName,
        date,
        dateLabel: dateRaw,
        staff: staffRaw,
        shiftLabel: shiftRaw,
        position: posRaw,
        notes: notesRaw || undefined
      };
      shifts.push(ps);
    }
  }

  // Cross-facility/day overlap warning (rough): same staff + same date + same shiftLabel in different facilities
  const keyMap = new Map<string, Set<string>>();
  for (const s of shifts) {
    const iso = s.date.toISOString().slice(0, 10);
    const k = `${s.staff}__${iso}__${s.shiftLabel}`;
    if (!keyMap.has(k)) keyMap.set(k, new Set());
    keyMap.get(k)!.add(s.facility);
  }
  for (const [k, set] of keyMap.entries()) {
    if (set.size > 1) warnings.push(`Worker overlap: "${k}" appears in multiple facilities (${[...set].join(", ")})`);
  }

  return { facilities, shifts, errors, warnings };
}

export function detectOutOfPeriod(shifts: ParsedShift[], sel: PeriodSelection): FlaggedShift[] {
  const flagged: FlaggedShift[] = [];
  for (const s of shifts) {
    if (!inSelectedPeriod(s.date, sel)) {
      flagged.push({
        ...s,
        reason: "OUT_OF_PERIOD",
        suggestedPeriod: whichPeriod(s.date)
      });
    }
  }
  return flagged;
}

export function computeProcessed(
  allShifts: ParsedShift[],
  includedShiftIds: string[],
  sel: PeriodSelection,
  workers: Worker[],
  rates: RatesConfig
): ProcessedShift[] {
  const holidayMap = getCanadianHolidays(sel.year);

  const workerPay = rates.workerPayRates;
  const groupFor = (facility: string): FacilityGroup =>
    rates.facilityGroups[facility] ?? "OTHER";

  const billingFor = (facility: string, position: Position) => {
    const g = groupFor(facility);
    const entry =
      g === "DC_HOMES"
        ? rates.billingRates.DC_HOMES[position]
        : g === "EXTENDICARE"
          ? rates.billingRates.EXTENDICARE[position]
          : rates.billingRates.OTHER[position];
    return entry ? entry.rate : 0;
  };

  const included = new Set(includedShiftIds);
  const processed: ProcessedShift[] = [];

  for (const s of allShifts) {
    if (!included.has(s.id)) continue;

    const duration = calcDurationHours(s.shiftLabel);
    if (duration === null) continue;

    const iso = s.date.toISOString().slice(0, 10);
    const holidayName = holidayMap.get(iso);
    const holiday = Boolean(holidayName);

    // Lunch deduction applies for ANY shift >= 5 hours.
    // Holiday formula: (hours * 1.5) - 0.5 (the -0.5 is lunch; only if >=5)
    const lunchDeduct = duration >= 5 ? 0.5 : 0;
    const paidHours = holiday
      ? Math.max(0, Math.round(((duration * 1.5) - lunchDeduct) * 100) / 100)
      : Math.max(0, Math.round((duration - lunchDeduct) * 100) / 100);

    const payRate = workerPay[s.position];
    const payTotal = round2(paidHours * payRate);

    const billingRate = billingFor(s.facility, s.position);
    const billingTotal = round2(paidHours * billingRate);

    processed.push({
      ...s,
      durationHours: duration,
      paidHours,
      holiday,
      holidayName: holidayName,
      payRate,
      payTotal,
      billingRate,
      billingTotal
    });
  }

  // Validate: unknown billing rate
  // (we don't throw; UI will warn)
  return processed;
}

export function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

export function decisionsToIncludedIds(
  shifts: ParsedShift[],
  sel: PeriodSelection,
  approvals: ApprovalDecision[]
): { included: string[]; excluded: string[] } {
  const byId = new Map(approvals.map((a) => [a.shiftId, a]));
  const included: string[] = [];
  const excluded: string[] = [];

  for (const s of shifts) {
    const inPeriod = inSelectedPeriod(s.date, sel);
    if (inPeriod) {
      included.push(s.id);
      continue;
    }
    const d = byId.get(s.id);
    if (d?.include) included.push(s.id);
    else excluded.push(s.id);
  }

  return { included, excluded };
}

export type WorkerDeductionApplied = {
  worker: string;
  total: number;
};

export function computeWorkerDeductionTotals(
  workers: Worker[],
  sel: PeriodSelection
): Map<string, number> {
  const map = new Map<string, number>();
  const nowISO = new Date(sel.year, sel.monthIndex, sel.period === "P1" ? 1 : 16).toISOString().slice(0, 10);

  function inRange(dISO: string, start?: string, end?: string): boolean {
    if (start && dISO < start) return false;
    if (end && dISO > end) return false;
    return true;
  }

  for (const w of workers) {
    let total = 0;
    for (const d of w.deductions ?? []) {
      const freqOk =
        d.frequency === "BOTH" ||
        (d.frequency === "P1" && sel.period === "P1") ||
        (d.frequency === "P2" && sel.period === "P2");
      if (!freqOk) continue;
      if (!inRange(nowISO, d.startISO, d.endISO)) continue;
      total += d.amount;
    }
    map.set(w.name, round2(total));
  }
  return map;
}

