import * as XLSX from "xlsx";
import {
  PeriodSelection,
  ProcessedShift,
  RatesConfig,
  Worker
} from "./domain";
import { computeWorkerDeductionTotals, formatPeriodLabel, round2 } from "./logic";

function money(n: number): string {
  return `$${n.toFixed(2)}`;
}

function autoWidth(ws: XLSX.WorkSheet, rows: any[][]) {
  const colWidths = rows[0].map((_, colIdx) => {
    let max = 10;
    for (const r of rows) {
      const v = r[colIdx];
      const len = v == null ? 0 : String(v).length;
      max = Math.max(max, len);
    }
    return { wch: Math.min(60, max + 2) };
  });
  ws["!cols"] = colWidths;
}

export function buildShiftSummaryWorkbook(
  facility: string,
  sel: PeriodSelection,
  processedAllFacilities: ProcessedShift[],
  workers: Worker[]
): XLSX.WorkBook {
  const periodLabel = formatPeriodLabel(sel);
  const shifts = processedAllFacilities.filter((s) => s.facility === facility);

  // Worker pay summary (group by staff + position)
  type Key = string;
  const map = new Map<Key, { staff: string; position: string; hours: number; rate: number; gross: number }>();
  for (const s of shifts) {
    const k = `${s.staff}__${s.position}`;
    if (!map.has(k)) map.set(k, { staff: s.staff, position: s.position, hours: 0, rate: s.payRate, gross: 0 });
    const row = map.get(k)!;
    row.hours = round2(row.hours + s.paidHours);
    row.gross = round2(row.gross + s.payTotal);
  }

  // Deductions (IMPORTANT: never appear on invoices; only here)
  // To avoid double-counting when workers span facilities, allocate deductions proportionally by gross across facilities.
  const dedTotals = computeWorkerDeductionTotals(workers, sel);
  const workerGrossAll = new Map<string, number>();
  for (const s of processedAllFacilities) {
    workerGrossAll.set(s.staff, round2((workerGrossAll.get(s.staff) ?? 0) + s.payTotal));
  }

  // Allocate per line item (staff+position within this facility)
  const alloc = new Map<Key, number>();
  for (const [k, row] of map.entries()) {
    const totalDed = dedTotals.get(row.staff) ?? 0;
    const allGross = workerGrossAll.get(row.staff) ?? 0;
    const share = allGross > 0 ? row.gross / allGross : 0;
    alloc.set(k, round2(totalDed * share));
  }

  const summaryRows: any[][] = [
    [`Shift Summary - ${facility}`],
    [`Period: ${periodLabel}`],
    [],
    ["Staff Name", "Position", "Total Hours", "Rate/Hour", "Gross Pay", "Deductions", "Net Pay"]
  ];

  let totHours = 0;
  let totGross = 0;
  let totDed = 0;
  let totNet = 0;

  const sorted = [...map.entries()].sort((a, b) =>
    a[1].staff.localeCompare(b[1].staff) || a[1].position.localeCompare(b[1].position)
  );

  for (const [k, row] of sorted) {
    const d = alloc.get(k) ?? 0;
    const net = round2(row.gross - d);
    summaryRows.push([
      row.staff,
      row.position,
      row.hours,
      money(row.rate),
      money(row.gross),
      money(d),
      money(net)
    ]);
    totHours = round2(totHours + row.hours);
    totGross = round2(totGross + row.gross);
    totDed = round2(totDed + d);
    totNet = round2(totNet + net);
  }

  summaryRows.push([]);
  summaryRows.push(["TOTAL", "", totHours, "", money(totGross), money(totDed), money(totNet)]);

  const ws1 = XLSX.utils.aoa_to_sheet(summaryRows);
  autoWidth(ws1, summaryRows);

  // Detailed shift log
  const detailRows: any[][] = [
    [`Detailed Shift Log - ${facility}`],
    [`Period: ${periodLabel}`],
    [],
    ["Date", "Staff", "Shift", "Hours", "Position", "Pay Rate", "Total", "Holiday", "Notes"]
  ];

  const orderedShifts = [...shifts].sort((a, b) => a.date.getTime() - b.date.getTime() || a.staff.localeCompare(b.staff));
  for (const s of orderedShifts) {
    detailRows.push([
      s.dateLabel,
      s.staff,
      s.shiftLabel,
      s.paidHours,
      s.position,
      money(s.payRate),
      money(s.payTotal),
      s.holiday ? "Yes" : "No",
      s.holiday ? (s.holidayName ?? "") : (s.notes ?? "")
    ]);
  }

  const ws2 = XLSX.utils.aoa_to_sheet(detailRows);
  autoWidth(ws2, detailRows);

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws1, "Worker Pay Summary");
  XLSX.utils.book_append_sheet(wb, ws2, "Detailed Shift Log");
  return wb;
}

export function buildInvoiceWorkbook(
  facility: string,
  sel: PeriodSelection,
  processedAllFacilities: ProcessedShift[],
  rates: RatesConfig
): XLSX.WorkBook {
  const periodLabel = formatPeriodLabel(sel);
  const shifts = processedAllFacilities.filter((s) => s.facility === facility);

  const group = rates.facilityGroups[facility] ?? "OTHER";
  const hstRate = group === "EXTENDICARE" ? 0.13 : 0;

  // Group by position then worker
  type Line = { staff: string; hours: number; rate: number; amount: number };
  const posMap = new Map<string, Map<string, Line>>();

  for (const s of shifts) {
    const pos = s.position;
    if (!posMap.has(pos)) posMap.set(pos, new Map());
    const wm = posMap.get(pos)!;
    if (!wm.has(s.staff)) wm.set(s.staff, { staff: s.staff, hours: 0, rate: s.billingRate, amount: 0 });
    const line = wm.get(s.staff)!;
    line.hours = round2(line.hours + s.paidHours);
    line.amount = round2(line.amount + s.billingTotal);
  }

  const rows: any[][] = [
    ["INVOICE"],
    ["-----------------------------------------"],
    [`Facility: ${facility}`],
    [`Period: ${periodLabel}`],
    [`Date Generated: ${new Date().toLocaleDateString()}`],
    []
  ];

  let subtotal = 0;

  const posOrder = ["Dietary Aide", "PSW", "RPN", "RN"];
  for (const pos of posOrder) {
    const wm = posMap.get(pos);
    if (!wm || wm.size === 0) continue;

    rows.push([`${pos.toUpperCase()} WORKERS`]);
    rows.push(["Contractor Name", "Total Hours", "Rate/Hr", "Amount"]);
    rows.push(["---------------------------------------------------------"]);

    let posSub = 0;
    const lines = [...wm.values()].sort((a, b) => a.staff.localeCompare(b.staff));
    for (const l of lines) {
      rows.push([l.staff, l.hours, money(l.rate), money(l.amount)]);
      posSub = round2(posSub + l.amount);
    }
    rows.push(["", "", `${pos} SUBTOTAL:`, money(posSub)]);
    rows.push([]);
    subtotal = round2(subtotal + posSub);
  }

  if (hstRate > 0) {
    const hst = round2(subtotal * hstRate);
    rows.push(["", "", "SUBTOTAL:", money(subtotal)]);
    rows.push(["", "", `HST (${Math.round(hstRate * 100)}%):`, money(hst)]);
    rows.push([]);
    rows.push(["", "", "TOTAL AMOUNT:", money(round2(subtotal + hst))]);
  } else {
    rows.push(["", "", "TOTAL AMOUNT:", money(subtotal)]);
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);
  autoWidth(ws, rows);

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Invoice");
  return wb;
}

export function downloadWorkbook(wb: XLSX.WorkBook, filename: string) {
  XLSX.writeFile(wb, filename, { bookType: "xlsx" });
}

