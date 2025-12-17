import React, { useEffect, useMemo, useState } from "react";
import {
  Building2,
  Calendar,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  History,
  Settings,
  Users,
  AlertTriangle
} from "lucide-react";

import {
  ApprovalDecision,
  DEFAULT_RATES,
  ParsedShift,
  PeriodKind,
  PeriodRecord,
  PeriodSelection,
  RatesConfig,
  Worker,
  Position
} from "./domain";

import {
  decisionsToIncludedIds,
  detectOutOfPeriod,
  formatPeriodLabel,
  parseExcelFile,
  computeProcessed
} from "./logic";

import { buildInvoiceWorkbook, buildShiftSummaryWorkbook, downloadWorkbook } from "./excel";
import { indexAdd, indexList, storageGet, storageRemove, storageSet } from "./storage";

type Screen = "UPLOAD" | "PROCESS" | "REVIEW" | "EXPORT" | "WORKERS" | "HISTORY" | "SETTINGS";

const WORKERS_INDEX_KEY = "workers:index";
const PERIODS_INDEX_KEY = "periods:index";
const RATES_KEY = "config:rates";

function clsx(...x: Array<string | false | null | undefined>) {
  return x.filter(Boolean).join(" ");
}

function money(n: number) {
  return `$${n.toFixed(2)}`;
}

function toPeriodKey(sel: PeriodSelection) {
  const mm = String(sel.monthIndex + 1).padStart(2, "0");
  return `periods:${sel.year}-${mm}-${sel.period}`;
}

function monthName(mi: number) {
  return new Date(2025, mi, 1).toLocaleString(undefined, { month: "long" });
}

function todayYearMonth() {
  const d = new Date();
  return { y: d.getFullYear(), m: d.getMonth() };
}

const POSITIONS: Position[] = ["Dietary Aide", "PSW", "RPN", "RN"];

export default function App() {
  const now = todayYearMonth();

  const [screen, setScreen] = useState<Screen>("UPLOAD");

  // Config
  const [rates, setRates] = useState<RatesConfig>(DEFAULT_RATES);

  // Workers
  const [workers, setWorkers] = useState<Worker[]>([]);
  const [workerQuery, setWorkerQuery] = useState("");

  // Upload + parse
  const [uploadName, setUploadName] = useState<string | null>(null);
  const [facilities, setFacilities] = useState<string[]>([]);
  const [parsedShifts, setParsedShifts] = useState<ParsedShift[]>([]);
  const [parseErrors, setParseErrors] = useState<string[]>([]);
  const [parseWarnings, setParseWarnings] = useState<string[]>([]);

  // Period selection
  const [sel, setSel] = useState<PeriodSelection>({
    year: 2025,
    monthIndex: now.m,
    period: "P1"
  });

  // Review decisions
  const [approvals, setApprovals] = useState<ApprovalDecision[]>([]);

  // Processing outputs
  const [includedShiftIds, setIncludedShiftIds] = useState<string[]>([]);
  const [processed, setProcessed] = useState<any[]>([]);

  // History list
  const [historyKeys, setHistoryKeys] = useState<string[]>([]);
  const [historyLoading, setHistoryLoading] = useState(false);

  // Load config/workers/history index
  useEffect(() => {
    (async () => {
      const savedRates = await storageGet(RATES_KEY);
      if (savedRates) {
        try { setRates(JSON.parse(savedRates)); } catch { /* ignore */ }
      }

      const wkKeys = await indexList(WORKERS_INDEX_KEY);
      const wk: Worker[] = [];
      for (const k of wkKeys) {
        const raw = await storageGet(k);
        if (!raw) continue;
        try { wk.push(JSON.parse(raw)); } catch { /* ignore */ }
      }
      setWorkers(wk);

      const pk = await indexList(PERIODS_INDEX_KEY);
      setHistoryKeys(pk);
    })();
  }, []);

  const outOfPeriod = useMemo(() => detectOutOfPeriod(parsedShifts, sel), [parsedShifts, sel]);

  const hasOutOfPeriod = outOfPeriod.length > 0;

  const stats = useMemo(() => {
    const workersSet = new Set(processed.map((s: any) => s.staff));
    const hours = processed.reduce((a: number, s: any) => a + s.paidHours, 0);
    const pay = processed.reduce((a: number, s: any) => a + s.payTotal, 0);
    const bill = processed.reduce((a: number, s: any) => a + s.billingTotal, 0);
    return {
      workers: workersSet.size,
      hours: Math.round(hours * 100) / 100,
      pay: Math.round(pay * 100) / 100,
      bill: Math.round(bill * 100) / 100
    };
  }, [processed]);

  const facilityCards = useMemo(() => {
    const map = new Map<string, { hours: number; pay: number; bill: number; workers: Set<string> }>();
    for (const f of facilities) map.set(f, { hours: 0, pay: 0, bill: 0, workers: new Set() });
    for (const s of processed as any[]) {
      if (!map.has(s.facility)) map.set(s.facility, { hours: 0, pay: 0, bill: 0, workers: new Set() });
      const r = map.get(s.facility)!;
      r.hours += s.paidHours;
      r.pay += s.payTotal;
      r.bill += s.billingTotal;
      r.workers.add(s.staff);
    }
    return [...map.entries()].map(([facility, v]) => ({
      facility,
      hours: Math.round(v.hours * 100) / 100,
      pay: Math.round(v.pay * 100) / 100,
      bill: Math.round(v.bill * 100) / 100,
      workers: v.workers.size
    }));
  }, [processed, facilities]);

  async function refreshHistoryIndex() {
    const pk = await indexList(PERIODS_INDEX_KEY);
    setHistoryKeys(pk);
  }

  async function onUpload(file: File) {
    setUploadName(file.name);
    setParseErrors([]);
    setParseWarnings([]);
    setFacilities([]);
    setParsedShifts([]);
    setApprovals([]);
    setProcessed([]);
    setIncludedShiftIds([]);

    const buf = await file.arrayBuffer();
    const res = parseExcelFile(buf, sel.year);
    setFacilities(res.facilities);
    setParsedShifts(res.shifts);
    setParseErrors(res.errors);
    setParseWarnings(res.warnings);

    setScreen("PROCESS");
  }

  function upsertApproval(shiftId: string, include: boolean, note?: string) {
    setApprovals((prev) => {
      const next = [...prev];
      const i = next.findIndex((x) => x.shiftId === shiftId);
      if (i >= 0) next[i] = { shiftId, include, note };
      else next.push({ shiftId, include, note });
      return next;
    });
  }

  function processNow() {
    const { included } = decisionsToIncludedIds(parsedShifts, sel, approvals);
    setIncludedShiftIds(included);

    const proc = computeProcessed(parsedShifts, included, sel, workers, rates);
    setProcessed(proc);

    setScreen("EXPORT");
  }

  async function savePeriodToHistory() {
    const key = toPeriodKey(sel);
    const rec: PeriodRecord = {
      key,
      selection: sel,
      createdAtISO: new Date().toISOString(),
      facilities,
      approvals,
      shifts: parsedShifts,
      includedShiftIds,
      processed: processed as any,
      workersSnapshot: workers,
      ratesSnapshot: rates
    };
    await storageSet(key, JSON.stringify(rec));
    await indexAdd(PERIODS_INDEX_KEY, key);
    await refreshHistoryIndex();
  }

  function downloadSummary(facility: string) {
    const wb = buildShiftSummaryWorkbook(facility, sel, processed as any, workers);
    const safeFacility = facility.replace(/[^\w\- ]+/g, "").trim().replace(/\s+/g, "_");
    downloadWorkbook(wb, `Shift_Summary_${safeFacility}_${sel.year}-${String(sel.monthIndex + 1).padStart(2, "0")}_${sel.period}.xlsx`);
  }

  function downloadInvoice(facility: string) {
    const wb = buildInvoiceWorkbook(facility, sel, processed as any, rates);
    const safeFacility = facility.replace(/[^\w\- ]+/g, "").trim().replace(/\s+/g, "_");
    downloadWorkbook(wb, `Invoice_${safeFacility}_${sel.year}-${String(sel.monthIndex + 1).padStart(2, "0")}_${sel.period}.xlsx`);
  }

  async function upsertWorker(w: Worker) {
    const key = `workers:${w.name}`;
    await storageSet(key, JSON.stringify(w));
    await indexAdd(WORKERS_INDEX_KEY, key);

    setWorkers((prev) => {
      const next = [...prev];
      const i = next.findIndex((x) => x.name === w.name);
      if (i >= 0) next[i] = w;
      else next.unshift(w);
      return next.sort((a, b) => a.name.localeCompare(b.name));
    });
  }

  async function deleteWorker(name: string) {
    const key = `workers:${name}`;
    await storageRemove(key);
    // remove from index (optional), but keep minimal here:
    // We'll rebuild index lazily by filtering missing keys on reload.
    setWorkers((prev) => prev.filter((w) => w.name !== name));
  }

  async function saveRates(next: RatesConfig) {
    setRates(next);
    await storageSet(RATES_KEY, JSON.stringify(next));
  }

  async function loadHistoryRecord(key: string): Promise<PeriodRecord | null> {
    const raw = await storageGet(key);
    if (!raw) return null;
    try { return JSON.parse(raw) as PeriodRecord; } catch { return null; }
  }

  async function openHistory(key: string) {
    setHistoryLoading(true);
    try {
      const rec = await loadHistoryRecord(key);
      if (!rec) return;

      setSel(rec.selection);
      setFacilities(rec.facilities);
      setParsedShifts(rec.shifts);
      setApprovals(rec.approvals);
      setIncludedShiftIds(rec.includedShiftIds);
      setProcessed(rec.processed as any);
      // Use snapshots for consistency when re-downloading:
      setWorkers(rec.workersSnapshot);
      setRates(rec.ratesSnapshot);

      setScreen("EXPORT");
    } finally {
      setHistoryLoading(false);
    }
  }

  async function deleteHistory(key: string) {
    await storageRemove(key);
    // remove from index list
    const raw = await storageGet("periods:index");
    const arr: string[] = raw ? JSON.parse(raw) : [];
    const next = arr.filter((k) => k !== key);
    await storageSet("periods:index", JSON.stringify(next));
    await refreshHistoryIndex();
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <TopNav screen={screen} setScreen={setScreen} />

      <div className="mx-auto max-w-6xl px-4 py-6">
        <HeaderBlock
          uploadName={uploadName}
          sel={sel}
          facilities={facilities}
          shiftCount={parsedShifts.length}
          processedCount={(processed as any[]).length}
          stats={stats}
        />

        {screen === "UPLOAD" && (
          <UploadScreen
            onUpload={onUpload}
            parseErrors={parseErrors}
            parseWarnings={parseWarnings}
          />
        )}

        {screen === "PROCESS" && (
          <ProcessScreen
            sel={sel}
            setSel={setSel}
            facilities={facilities}
            shifts={parsedShifts}
            parseErrors={parseErrors}
            parseWarnings={parseWarnings}
            hasOutOfPeriod={hasOutOfPeriod}
            outOfPeriodCount={outOfPeriod.length}
            onGoReview={() => setScreen("REVIEW")}
            onProcess={() => processNow()}
          />
        )}

        {screen === "REVIEW" && (
          <ReviewScreen
            sel={sel}
            flagged={outOfPeriod}
            approvals={approvals}
            upsertApproval={upsertApproval}
            onDone={() => setScreen("PROCESS")}
          />
        )}

        {screen === "EXPORT" && (
          <ExportScreen
            sel={sel}
            facilityCards={facilityCards}
            rates={rates}
            onDownloadSummary={downloadSummary}
            onDownloadInvoice={downloadInvoice}
            onSaveHistory={savePeriodToHistory}
          />
        )}

        {screen === "WORKERS" && (
          <WorkersScreen
            workers={workers}
            query={workerQuery}
            setQuery={setWorkerQuery}
            upsertWorker={upsertWorker}
            deleteWorker={deleteWorker}
          />
        )}

        {screen === "HISTORY" && (
          <HistoryScreen
            keys={historyKeys}
            loading={historyLoading}
            openHistory={openHistory}
            deleteHistory={deleteHistory}
          />
        )}

        {screen === "SETTINGS" && (
          <SettingsScreen rates={rates} saveRates={saveRates} />
        )}
      </div>
    </div>
  );
}

function TopNav({ screen, setScreen }: { screen: Screen; setScreen: (s: Screen) => void }) {
  const tabs: Array<{ id: Screen; label: string; icon: React.ReactNode }> = [
    { id: "UPLOAD", label: "Upload", icon: <FileSpreadsheet className="h-4 w-4" /> },
    { id: "PROCESS", label: "Process", icon: <Calendar className="h-4 w-4" /> },
    { id: "REVIEW", label: "Review", icon: <AlertTriangle className="h-4 w-4" /> },
    { id: "EXPORT", label: "Export", icon: <Download className="h-4 w-4" /> },
    { id: "WORKERS", label: "Workers", icon: <Users className="h-4 w-4" /> },
    { id: "HISTORY", label: "History", icon: <History className="h-4 w-4" /> },
    { id: "SETTINGS", label: "Settings", icon: <Settings className="h-4 w-4" /> }
  ];

  return (
    <div className="sticky top-0 z-20 border-b bg-white/90 backdrop-blur">
      <div className="mx-auto flex max-w-6xl items-center justify-between px-4 py-3">
        <div className="flex items-center gap-2">
          <Building2 className="h-5 w-5" />
          <div className="font-semibold">AI Shift Summary & Invoice Processor</div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {tabs.map((t) => (
            <button
              key={t.id}
              onClick={() => setScreen(t.id)}
              className={clsx(
                "inline-flex items-center gap-2 rounded-xl px-3 py-2 text-sm",
                screen === t.id ? "bg-slate-900 text-white" : "bg-slate-100 hover:bg-slate-200"
              )}
            >
              {t.icon}
              {t.label}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

function HeaderBlock({
  uploadName,
  sel,
  facilities,
  shiftCount,
  processedCount,
  stats
}: {
  uploadName: string | null;
  sel: PeriodSelection;
  facilities: string[];
  shiftCount: number;
  processedCount: number;
  stats: { workers: number; hours: number; pay: number; bill: number };
}) {
  return (
    <div className="mb-6 rounded-2xl bg-white p-5 shadow-sm ring-1 ring-slate-200">
      <div className="flex flex-col gap-2 md:flex-row md:items-center md:justify-between">
        <div>
          <div className="text-sm text-slate-600">Current period</div>
          <div className="text-xl font-semibold">{formatPeriodLabel(sel)}</div>
          <div className="mt-1 text-sm text-slate-600">
            File: {uploadName ?? "—"} • Facilities: {facilities.length} • Parsed shifts: {shiftCount} • Included shifts: {processedCount}
          </div>
        </div>

        <div className="grid grid-cols-2 gap-3 md:grid-cols-4">
          <Stat label="Workers" value={stats.workers} />
          <Stat label="Hours" value={stats.hours} />
          <Stat label="Worker Pay" value={money(stats.pay)} />
          <Stat label="Billing" value={money(stats.bill)} />
        </div>
      </div>
    </div>
  );
}

function Stat({ label, value }: { label: string; value: any }) {
  return (
    <div className="rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200">
      <div className="text-xs text-slate-600">{label}</div>
      <div className="text-lg font-semibold">{value}</div>
    </div>
  );
}

function UploadScreen({
  onUpload,
  parseErrors,
  parseWarnings
}: {
  onUpload: (f: File) => void;
  parseErrors: string[];
  parseWarnings: string[];
}) {
  return (
    <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
      <div className="text-lg font-semibold">Upload Excel</div>
      <div className="mt-1 text-sm text-slate-600">
        Upload an <b>.xlsx</b> or <b>.xls</b> file with one sheet per facility.
      </div>

      <div className="mt-4">
        <label className="flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed border-slate-300 bg-slate-50 p-10 hover:bg-slate-100">
          <FileSpreadsheet className="h-10 w-10 text-slate-500" />
          <div className="mt-2 text-sm text-slate-700">Click to choose a file</div>
          <input
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onUpload(f);
            }}
          />
        </label>
      </div>

      {(parseErrors.length > 0 || parseWarnings.length > 0) && (
        <div className="mt-6 space-y-3">
          {parseErrors.length > 0 && (
            <div className="rounded-xl border border-red-200 bg-red-50 p-3 text-sm">
              <div className="font-semibold text-red-800">Errors</div>
              <ul className="mt-1 list-disc pl-5 text-red-800">
                {parseErrors.map((e, i) => <li key={i}>{e}</li>)}
              </ul>
            </div>
          )}

          {parseWarnings.length > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50 p-3 text-sm">
              <div className="font-semibold text-amber-900">Warnings</div>
              <ul className="mt-1 list-disc pl-5 text-amber-900">
                {parseWarnings.slice(0, 12).map((w, i) => <li key={i}>{w}</li>)}
                {parseWarnings.length > 12 && <li>…and {parseWarnings.length - 12} more</li>}
              </ul>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function ProcessScreen({
  sel,
  setSel,
  facilities,
  shifts,
  parseErrors,
  parseWarnings,
  hasOutOfPeriod,
  outOfPeriodCount,
  onGoReview,
  onProcess
}: {
  sel: PeriodSelection;
  setSel: (s: PeriodSelection) => void;
  facilities: string[];
  shifts: ParsedShift[];
  parseErrors: string[];
  parseWarnings: string[];
  hasOutOfPeriod: boolean;
  outOfPeriodCount: number;
  onGoReview: () => void;
  onProcess: () => void;
}) {
  const breakdown = useMemo(() => {
    const map = new Map<string, number>();
    for (const f of facilities) map.set(f, 0);
    for (const s of shifts) map.set(s.facility, (map.get(s.facility) ?? 0) + 1);
    return [...map.entries()].sort((a, b) => b[1] - a[1]);
  }, [facilities, shifts]);

  return (
    <div className="grid gap-6 md:grid-cols-2">
      <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
        <div className="text-lg font-semibold">Select Pay Period</div>

        <div className="mt-4 grid grid-cols-2 gap-3">
          <div>
            <label className="text-sm text-slate-600">Year</label>
            <input
              type="number"
              value={sel.year}
              onChange={(e) => setSel({ ...sel, year: Number(e.target.value || 2025) })}
              className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2"
            />
          </div>
          <div>
            <label className="text-sm text-slate-600">Month</label>
            <select
              value={sel.monthIndex}
              onChange={(e) => setSel({ ...sel, monthIndex: Number(e.target.value) })}
              className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2"
            >
              {Array.from({ length: 12 }).map((_, i) => (
                <option key={i} value={i}>{monthName(i)}</option>
              ))}
            </select>
          </div>
        </div>

        <div className="mt-3">
          <label className="text-sm text-slate-600">Period</label>
          <div className="mt-2 flex gap-2">
            <button
              onClick={() => setSel({ ...sel, period: "P1" })}
              className={clsx(
                "rounded-xl px-4 py-2 text-sm",
                sel.period === "P1" ? "bg-slate-900 text-white" : "bg-slate-100 hover:bg-slate-200"
              )}
            >
              1st–15th
            </button>
            <button
              onClick={() => setSel({ ...sel, period: "P2" })}
              className={clsx(
                "rounded-xl px-4 py-2 text-sm",
                sel.period === "P2" ? "bg-slate-900 text-white" : "bg-slate-100 hover:bg-slate-200"
              )}
            >
              16th–End
            </button>
          </div>
        </div>

        {hasOutOfPeriod && (
          <div className="mt-4 rounded-xl border border-amber-200 bg-amber-50 p-3 text-sm text-amber-900">
            <div className="font-semibold">Out-of-period shifts detected</div>
            <div className="mt-1">{outOfPeriodCount} shift(s) need review before inclusion.</div>
            <button
              onClick={onGoReview}
              className="mt-3 inline-flex items-center gap-2 rounded-xl bg-amber-900 px-4 py-2 text-sm text-white hover:bg-amber-800"
            >
              <AlertTriangle className="h-4 w-4" />
              Review shifts
            </button>
          </div>
        )}

        <div className="mt-5 flex gap-3">
          <button
            disabled={parseErrors.length > 0 || shifts.length === 0}
            onClick={onProcess}
            className={clsx(
              "inline-flex items-center gap-2 rounded-xl px-4 py-2 text-sm",
              parseErrors.length > 0 || shifts.length === 0
                ? "bg-slate-200 text-slate-500"
                : "bg-slate-900 text-white hover:bg-slate-800"
            )}
          >
            <CheckCircle2 className="h-4 w-4" />
            Process
          </button>
        </div>

        {parseErrors.length > 0 && (
          <div className="mt-4 rounded-xl border border-red-200 bg-red-50 p-3 text-sm text-red-800">
            Fix upload errors before processing.
          </div>
        )}
        {parseWarnings.length > 0 && (
          <div className="mt-3 text-xs text-slate-600">
            Warnings: {parseWarnings.length} (see Upload screen for details)
          </div>
        )}
      </div>

      <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
        <div className="text-lg font-semibold">Facilities detected</div>
        <div className="mt-2 text-sm text-slate-600">Shift counts by sheet</div>

        <div className="mt-4 space-y-2">
          {breakdown.map(([f, n]) => (
            <div key={f} className="flex items-center justify-between rounded-xl bg-slate-50 px-4 py-3 ring-1 ring-slate-200">
              <div className="font-medium">{f}</div>
              <div className="text-sm text-slate-700">{n} shifts</div>
            </div>
          ))}
          {breakdown.length === 0 && <div className="text-sm text-slate-600">No facilities yet.</div>}
        </div>
      </div>
    </div>
  );
}

function ReviewScreen({
  sel,
  flagged,
  approvals,
  upsertApproval,
  onDone
}: {
  sel: PeriodSelection;
  flagged: any[];
  approvals: ApprovalDecision[];
  upsertApproval: (shiftId: string, include: boolean, note?: string) => void;
  onDone: () => void;
}) {
  const decisions = useMemo(() => new Map(approvals.map((a) => [a.shiftId, a])), [approvals]);

  return (
    <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
      <div className="flex items-center justify-between gap-3">
        <div>
          <div className="text-lg font-semibold">Out-of-period approval</div>
          <div className="text-sm text-slate-600">Period: {formatPeriodLabel(sel)}</div>
        </div>
        <button
          onClick={onDone}
          className="rounded-xl bg-slate-900 px-4 py-2 text-sm text-white hover:bg-slate-800"
        >
          Done
        </button>
      </div>

      <div className="mt-4 rounded-xl border border-amber-200 bg-amber-50 p-3 text-sm text-amber-900">
        Each shift below falls outside the selected period. Choose <b>Approve & Include</b> or <b>Skip</b>.
      </div>

      <div className="mt-4 space-y-3">
        {flagged.map((s: any) => {
          const d = decisions.get(s.id);
          return (
            <div key={s.id} className="rounded-2xl bg-slate-50 p-4 ring-1 ring-slate-200">
              <div className="flex flex-col gap-2 md:flex-row md:items-center md:justify-between">
                <div>
                  <div className="font-semibold">{s.staff} • {s.facility}</div>
                  <div className="text-sm text-slate-700">
                    {s.dateLabel} • {s.shiftLabel} • {s.position} • Suggested: {s.suggestedPeriod}
                  </div>
                </div>

                <div className="flex items-center gap-2">
                  <button
                    onClick={() => upsertApproval(s.id, true, d?.note)}
                    className={clsx(
                      "rounded-xl px-3 py-2 text-sm",
                      d?.include ? "bg-green-700 text-white" : "bg-white hover:bg-slate-100 ring-1 ring-slate-300"
                    )}
                  >
                    Approve & Include
                  </button>
                  <button
                    onClick={() => upsertApproval(s.id, false, d?.note)}
                    className={clsx(
                      "rounded-xl px-3 py-2 text-sm",
                      d && !d.include ? "bg-slate-900 text-white" : "bg-white hover:bg-slate-100 ring-1 ring-slate-300"
                    )}
                  >
                    Skip
                  </button>
                </div>
              </div>

              <div className="mt-3">
                <label className="text-xs text-slate-600">Note (optional, shown in internal history only)</label>
                <input
                  value={d?.note ?? ""}
                  onChange={(e) => upsertApproval(s.id, d?.include ?? false, e.target.value)}
                  placeholder="e.g., Missed from previous billing"
                  className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
            </div>
          );
        })}
        {flagged.length === 0 && <div className="text-sm text-slate-600">No flagged shifts.</div>}
      </div>
    </div>
  );
}

function ExportScreen({
  sel,
  facilityCards,
  rates,
  onDownloadSummary,
  onDownloadInvoice,
  onSaveHistory
}: {
  sel: PeriodSelection;
  facilityCards: Array<{ facility: string; hours: number; pay: number; bill: number; workers: number }>;
  rates: RatesConfig;
  onDownloadSummary: (facility: string) => void;
  onDownloadInvoice: (facility: string) => void;
  onSaveHistory: () => void;
}) {
  return (
    <div className="space-y-4">
      <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
        <div className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
          <div>
            <div className="text-lg font-semibold">Export</div>
            <div className="text-sm text-slate-600">Period: {formatPeriodLabel(sel)}</div>
          </div>
          <button
            onClick={onSaveHistory}
            className="rounded-xl bg-slate-900 px-4 py-2 text-sm text-white hover:bg-slate-800"
          >
            Save this period to History
          </button>
        </div>
      </div>

      <div className="grid gap-4 md:grid-cols-2">
        {facilityCards.map((c) => {
          const group = rates.facilityGroups[c.facility] ?? "OTHER";
          const hst = group === "EXTENDICARE" ? "HST 13%" : "No HST";
          return (
            <div key={c.facility} className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <div className="text-lg font-semibold">{c.facility}</div>
                  <div className="text-sm text-slate-600">{group} • {hst}</div>
                </div>
                <div className="text-right text-sm text-slate-700">
                  <div>{c.workers} workers</div>
                  <div>{c.hours} hours</div>
                </div>
              </div>

              <div className="mt-4 grid grid-cols-2 gap-3">
                <Stat label="Worker Pay (internal)" value={money(c.pay)} />
                <Stat label="Billing (pre-HST)" value={money(c.bill)} />
              </div>

              <div className="mt-4 flex flex-wrap gap-2">
                <button
                  onClick={() => onDownloadSummary(c.facility)}
                  className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2 text-sm text-white hover:bg-slate-800"
                >
                  <Download className="h-4 w-4" />
                  Download Shift Summary
                </button>
                <button
                  onClick={() => onDownloadInvoice(c.facility)}
                  className="inline-flex items-center gap-2 rounded-xl bg-slate-100 px-4 py-2 text-sm hover:bg-slate-200"
                >
                  <Download className="h-4 w-4" />
                  Download Invoice
                </button>
              </div>
            </div>
          );
        })}
        {facilityCards.length === 0 && (
          <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200 text-sm text-slate-600">
            Nothing to export yet—upload and process shifts first.
          </div>
        )}
      </div>
    </div>
  );
}

function WorkersScreen({
  workers,
  query,
  setQuery,
  upsertWorker,
  deleteWorker
}: {
  workers: Worker[];
  query: string;
  setQuery: (s: string) => void;
  upsertWorker: (w: Worker) => Promise<void>;
  deleteWorker: (name: string) => Promise<void>;
}) {
  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return workers;
    return workers.filter((w) => w.name.toLowerCase().includes(q));
  }, [workers, query]);

  return (
    <div className="grid gap-6 md:grid-cols-[1fr_420px]">
      <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
        <div className="flex items-center justify-between gap-3">
          <div>
            <div className="text-lg font-semibold">Workers</div>
            <div className="text-sm text-slate-600">Manage positions and recurring deductions</div>
          </div>
          <input
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Search workers…"
            className="w-56 rounded-xl border border-slate-300 px-3 py-2 text-sm"
          />
        </div>

        <div className="mt-4 space-y-2">
          {filtered.map((w) => (
            <div key={w.name} className="rounded-2xl bg-slate-50 p-4 ring-1 ring-slate-200">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <div className="font-semibold">{w.name}</div>
                  <div className="text-sm text-slate-700">
                    Positions: {w.positions.join(", ") || "—"}
                  </div>
                  <div className="text-xs text-slate-600">
                    Deductions: {w.deductions?.length ?? 0}
                  </div>
                </div>
                <button
                  onClick={() => deleteWorker(w.name)}
                  className="rounded-xl bg-white px-3 py-2 text-sm ring-1 ring-slate-300 hover:bg-slate-100"
                >
                  Delete
                </button>
              </div>
            </div>
          ))}
          {filtered.length === 0 && <div className="text-sm text-slate-600">No workers found.</div>}
        </div>
      </div>

      <WorkerEditor upsertWorker={upsertWorker} />
    </div>
  );
}

function WorkerEditor({ upsertWorker }: { upsertWorker: (w: Worker) => Promise<void> }) {
  const [name, setName] = useState("");
  const [positions, setPositions] = useState<Position[]>(["PSW"]);
  const [dedLabel, setDedLabel] = useState("Rent");
  const [dedAmount, setDedAmount] = useState<number>(0);
  const [dedFreq, setDedFreq] = useState<"P1" | "P2" | "BOTH">("P1");
  const [deductions, setDeductions] = useState<any[]>([]);

  function togglePos(p: Position) {
    setPositions((prev) => (prev.includes(p) ? prev.filter((x) => x !== p) : [...prev, p]));
  }

  function addDeduction() {
    if (!dedLabel.trim() || dedAmount <= 0) return;
    setDeductions((prev) => [
      ...prev,
      { id: cryptoRandom(), label: dedLabel.trim(), amount: dedAmount, frequency: dedFreq }
    ]);
    setDedAmount(0);
  }

  async function save() {
    const n = name.trim();
    if (!n) return;
    const w: Worker = { name: n, positions, deductions };
    await upsertWorker(w);
    setName("");
    setPositions(["PSW"]);
    setDeductions([]);
  }

  return (
    <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
      <div className="text-lg font-semibold">Add / Replace Worker</div>

      <div className="mt-4">
        <label className="text-sm text-slate-600">Full name</label>
        <input
          value={name}
          onChange={(e) => setName(e.target.value)}
          placeholder="Worker Name"
          className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2"
        />
      </div>

      <div className="mt-4">
        <div className="text-sm text-slate-600">Positions</div>
        <div className="mt-2 flex flex-wrap gap-2">
          {POSITIONS.map((p) => (
            <button
              key={p}
              onClick={() => togglePos(p)}
              className={clsx(
                "rounded-xl px-3 py-2 text-sm",
                positions.includes(p) ? "bg-slate-900 text-white" : "bg-slate-100 hover:bg-slate-200"
              )}
            >
              {p}
            </button>
          ))}
        </div>
      </div>

      <div className="mt-5 rounded-2xl bg-slate-50 p-4 ring-1 ring-slate-200">
        <div className="font-semibold">Recurring deductions</div>

        <div className="mt-3 grid grid-cols-2 gap-3">
          <div>
            <label className="text-xs text-slate-600">Label</label>
            <input
              value={dedLabel}
              onChange={(e) => setDedLabel(e.target.value)}
              className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label className="text-xs text-slate-600">Amount</label>
            <input
              type="number"
              value={dedAmount}
              onChange={(e) => setDedAmount(Number(e.target.value || 0))}
              className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
        </div>

        <div className="mt-3 flex items-center gap-2">
          <label className="text-xs text-slate-600">Frequency</label>
          <select
            value={dedFreq}
            onChange={(e) => setDedFreq(e.target.value as any)}
            className="rounded-xl border border-slate-300 px-3 py-2 text-sm"
          >
            <option value="P1">1st–15th</option>
            <option value="P2">16th–End</option>
            <option value="BOTH">Both periods</option>
          </select>

          <button
            onClick={addDeduction}
            className="ml-auto rounded-xl bg-slate-900 px-3 py-2 text-sm text-white hover:bg-slate-800"
          >
            Add
          </button>
        </div>

        <div className="mt-3 space-y-2">
          {deductions.map((d) => (
            <div key={d.id} className="flex items-center justify-between rounded-xl bg-white px-3 py-2 text-sm ring-1 ring-slate-200">
              <div>
                <div className="font-medium">{d.label}</div>
                <div className="text-xs text-slate-600">{money(d.amount)} • {d.frequency}</div>
              </div>
              <button
                onClick={() => setDeductions((prev) => prev.filter((x) => x.id !== d.id))}
                className="rounded-lg bg-slate-100 px-2 py-1 text-xs hover:bg-slate-200"
              >
                Remove
              </button>
            </div>
          ))}
          {deductions.length === 0 && <div className="text-sm text-slate-600">No deductions.</div>}
        </div>
      </div>

      <button
        onClick={save}
        className="mt-5 w-full rounded-xl bg-slate-900 px-4 py-2 text-sm text-white hover:bg-slate-800"
      >
        Save Worker
      </button>
    </div>
  );
}

function HistoryScreen({
  keys,
  loading,
  openHistory,
  deleteHistory
}: {
  keys: string[];
  loading: boolean;
  openHistory: (k: string) => void;
  deleteHistory: (k: string) => void;
}) {
  return (
    <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
      <div className="text-lg font-semibold">History</div>
      <div className="text-sm text-slate-600">Browse processed periods and re-download exports</div>

      <div className="mt-4 space-y-2">
        {keys.map((k) => (
          <div key={k} className="flex items-center justify-between rounded-2xl bg-slate-50 px-4 py-3 ring-1 ring-slate-200">
            <div className="text-sm font-medium">{k}</div>
            <div className="flex items-center gap-2">
              <button
                onClick={() => openHistory(k)}
                className="rounded-xl bg-slate-900 px-3 py-2 text-sm text-white hover:bg-slate-800"
              >
                Open
              </button>
              <button
                onClick={() => deleteHistory(k)}
                className="rounded-xl bg-white px-3 py-2 text-sm ring-1 ring-slate-300 hover:bg-slate-100"
              >
                Delete
              </button>
            </div>
          </div>
        ))}
        {keys.length === 0 && <div className="text-sm text-slate-600">No saved periods yet.</div>}
      </div>

      {loading && <div className="mt-4 text-sm text-slate-600">Loading…</div>}
    </div>
  );
}

function SettingsScreen({ rates, saveRates }: { rates: RatesConfig; saveRates: (r: RatesConfig) => Promise<void> }) {
  const [draft, setDraft] = useState<RatesConfig>(rates);

  useEffect(() => setDraft(rates), [rates]);

  return (
    <div className="rounded-2xl bg-white p-6 shadow-sm ring-1 ring-slate-200">
      <div className="text-lg font-semibold">Settings</div>
      <div className="text-sm text-slate-600">Edit pay rates and facility billing groups</div>

      <div className="mt-5 grid gap-6 md:grid-cols-2">
        <div className="rounded-2xl bg-slate-50 p-4 ring-1 ring-slate-200">
          <div className="font-semibold">Worker Pay Rates</div>
          <div className="mt-3 space-y-2">
            {Object.entries(draft.workerPayRates).map(([pos, rate]) => (
              <div key={pos} className="flex items-center justify-between gap-3">
                <div className="text-sm">{pos}</div>
                <input
                  type="number"
                  value={rate}
                  onChange={(e) =>
                    setDraft((p) => ({
                      ...p,
                      workerPayRates: { ...p.workerPayRates, [pos]: Number(e.target.value || 0) }
                    }))
                  }
                  className="w-32 rounded-xl border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
            ))}
          </div>
        </div>

        <div className="rounded-2xl bg-slate-50 p-4 ring-1 ring-slate-200">
          <div className="font-semibold">Facility Groups</div>
          <div className="mt-3 space-y-2 text-sm text-slate-700">
            {Object.entries(draft.facilityGroups).map(([facility, group]) => (
              <div key={facility} className="flex items-center justify-between gap-3">
                <div className="font-medium">{facility}</div>
                <select
                  value={group}
                  onChange={(e) =>
                    setDraft((p) => ({
                      ...p,
                      facilityGroups: { ...p.facilityGroups, [facility]: e.target.value as any }
                    }))
                  }
                  className="rounded-xl border border-slate-300 px-3 py-2 text-sm"
                >
                  <option value="DC_HOMES">DC_HOMES</option>
                  <option value="EXTENDICARE">EXTENDICARE</option>
                  <option value="OTHER">OTHER</option>
                </select>
              </div>
            ))}
          </div>
          <div className="mt-3 text-xs text-slate-600">
            To add a new facility mapping, extend <code>facilityGroups</code> in saved config.
          </div>
        </div>
      </div>

      <button
        onClick={() => saveRates(draft)}
        className="mt-6 rounded-xl bg-slate-900 px-4 py-2 text-sm text-white hover:bg-slate-800"
      >
        Save Settings
      </button>
    </div>
  );
}

function cryptoRandom() {
  // avoid depending on crypto availability
  try {
    const arr = new Uint32Array(2);
    crypto.getRandomValues(arr);
    return `${arr[0].toString(16)}-${arr[1].toString(16)}`;
  } catch {
    return Math.random().toString(16).slice(2) + "-" + Date.now().toString(16);
  }
}

