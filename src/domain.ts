export type Position = "PSW" | "RPN" | "RN" | "Dietary Aide";
export type PeriodKind = "P1" | "P2";

export type RawRow = {
  Date: string;
  Staff: string;
  Shift: string;
  Position: string;
  Notes?: string;
};

export type ParsedShift = {
  id: string;
  facility: string;
  date: Date;
  dateLabel: string; // original-ish (e.g., 1-Nov)
  staff: string;
  shiftLabel: string;
  position: Position;
  notes?: string;
};

export type FlaggedShift = ParsedShift & {
  reason: "OUT_OF_PERIOD";
  suggestedPeriod: PeriodKind;
};

export type ApprovalDecision = {
  shiftId: string;
  include: boolean;
  note?: string;
};

export type ProcessedShift = ParsedShift & {
  durationHours: number; // raw duration (no lunch)
  paidHours: number;     // after lunch/holiday logic
  holiday: boolean;
  holidayName?: string;
  payRate: number;       // worker pay rate
  payTotal: number;      // paidHours * payRate
  billingRate: number;   // facility billing rate (pre-HST)
  billingTotal: number;  // paidHours * billingRate
};

export type DeductionFrequency = "P1" | "P2" | "BOTH";

export type Deduction = {
  id: string;
  label: string;
  amount: number; // dollars
  frequency: DeductionFrequency;
  startISO?: string; // optional
  endISO?: string;   // optional
};

export type Worker = {
  name: string;
  positions: Position[];
  deductions: Deduction[];
};

export type FacilityGroup = "DC_HOMES" | "EXTENDICARE" | "OTHER";

export type RatesConfig = {
  workerPayRates: Record<Position, number>;
  billingRates: {
    DC_HOMES: Partial<Record<Position, { rate: number; hst: 0 }>>;
    EXTENDICARE: Partial<Record<Position, { rate: number; hst: 0.13 }>>;
    OTHER: Partial<Record<Position, { rate: number; hst: 0 }>>;
  };
  facilityGroups: Record<string, FacilityGroup>; // facility name -> group
};

export const DEFAULT_RATES: RatesConfig = {
  workerPayRates: {
    PSW: 30,
    RPN: 50,
    RN: 60,
    "Dietary Aide": 25
  },
  billingRates: {
    DC_HOMES: {
      PSW: { rate: 45, hst: 0 },
      RPN: { rate: 65, hst: 0 },
      RN: { rate: 80, hst: 0 }
    },
    EXTENDICARE: {
      "Dietary Aide": { rate: 33, hst: 0.13 },
      PSW: { rate: 42, hst: 0.13 },
      RPN: { rate: 63, hst: 0.13 },
      RN: { rate: 72, hst: 0.13 }
    },
    OTHER: {}
  },
  facilityGroups: {
    "Glenhill Terrace": "DC_HOMES",
    "Glenhill Strathhaven": "DC_HOMES",
    "Brierwood Gardens": "EXTENDICARE",
    "Trillium": "EXTENDICARE",
    "Trillium Court": "EXTENDICARE"
  }
};

export type PeriodSelection = {
  year: number;        // default 2025
  monthIndex: number;  // 0-11
  period: PeriodKind;
};

export type PeriodRecord = {
  key: string; // periods:YYYY-MM-P1/P2
  selection: PeriodSelection;
  createdAtISO: string;
  facilities: string[];
  approvals: ApprovalDecision[];
  shifts: ParsedShift[];     // all parsed
  includedShiftIds: string[]; // after approvals/out-of-period decisions
  processed: ProcessedShift[];
  // snapshots:
  workersSnapshot: Worker[];
  ratesSnapshot: RatesConfig;
};

