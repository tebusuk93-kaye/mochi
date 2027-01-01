export const CALCULATION_STATUS = {
  liveEngine: "integrated-financial-planning",
  reason:
    "Live standard product costing remains the Phase 2A comparator. Live forecast operational economics and integrated financial statements are calculated by the application engine. Accounting profit is not cash generation. Full financial parity is not declared. Microsoft Excel recalculation is not evaluated here.",
} as const;

export const REFERENCE_ASSERTIONS = [
  { id: "REG-01", assertion: "Revenue M1", expected: 374 },
  { id: "REG-02", assertion: "COGS M1", expected: 288 },
  { id: "REG-03", assertion: "Gross profit M1", expected: 86 },
  { id: "REG-04", assertion: "Net income M1", expected: 56 },
  { id: "REG-05", assertion: "Cash M1", expected: 876 },
  { id: "REG-06", assertion: "Cash M2", expected: 1024.8 },
  { id: "REG-07", assertion: "Cash M3", expected: 923.6 },
  { id: "REG-08", assertion: "Net income M2", expected: -101.2 },
  { id: "REG-09", assertion: "Receivables M1", expected: 180 },
  { id: "REG-10", assertion: "Manufacturing cost M1", expected: 281 },
  { id: "REG-11", assertion: "Sold cost M1", expected: 229.822222 },
  { id: "REG-12", assertion: "Disposal M1", expected: 41.177778 },
  { id: "REG-13", assertion: "Payroll M1", expected: 110 },
  { id: "REG-14", assertion: "Component cost per unit", expected: 0.15 },
  { id: "REG-15", assertion: "Strawberry standard DM", expected: 1 },
  { id: "REG-16", assertion: "Strawberry standard DL", expected: 1.2 },
  { id: "REG-17", assertion: "Strawberry forecast UPC", expected: 3.1 },
] as const;
