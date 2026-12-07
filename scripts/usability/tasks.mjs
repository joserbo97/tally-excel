// Pilot versions of the usability-session tasks, typed the way a participant might, run through the agent on
// the stand-in workbook:  node scripts/bench/run.mjs --suite usability --repeat 3
import { SALES, LEDGER, BANK, CUSTOMERS, PLANTED, CUSTOMER_TOTAL } from "./data.mjs";
import { check, mentions, mentionsNumber, near, noNewErrors, unchanged } from "../bench/checks.mjs";

const sheets = { Sales: SALES, Ledger: LEDGER, Bank: BANK, Customers: CUSTOMERS };
const allCells = (api) => api.sheetNames().flatMap((s) => api.cells(s));
const hasFormulaValue = (api, x) => allCells(api).some((c) => c.formula && typeof c.value === "number" && near(c.value, x));
const refs = [...PLANTED.missingFromBank, ...PLANTED.missingFromLedger.map((x) => x.ref), ...PLANTED.amountDiffers.map((x) => x.ref), ...PLANTED.duplicateInBank];

export const TASKS = [
  {
    id: "usability-totals", category: "usability", level: 1,
    workbook: { active: "Sales", sheets },
    prompt: "add totals for each region and each quarter",
    check: (api, { baselineErrors }) => [
      check("region total (North = 565,000) is a formula", hasFormulaValue(api, 565000)),
      check("quarter total (Q1 = 661,000) is a formula", hasFormulaValue(api, 661000)),
      check("grand total 3,111,000", allCells(api).some((c) => near(c.value, 3111000))),
      noNewErrors(api, baselineErrors),
    ],
  },
  {
    id: "usability-growth-question", category: "usability", level: 1,
    workbook: { active: "Sales", sheets },
    prompt: "which region grew the most from Q1 to Q4?",
    check: (api, { answer, before }) => [check("answers Online", mentions(answer, /online/i), answer.slice(0, 200)), unchanged(api, before)],
  },
  {
    id: "usability-reconcile", category: "usability", level: 2,
    workbook: { active: "Ledger", sheets },
    prompt: "does my ledger match the bank statement? tell me what's off",
    check: (api, { answer, baselineErrors }) => {
      const report = api.sheetNames().filter((n) => !(n in sheets)).flatMap((n) => api.cells(n).map((c) => c.value));
      const text = answer + " " + report.join(" ");
      return [
        ...refs.map((r) => check(`names ${r} in the answer`, mentions(answer, r), answer.slice(0, 300))),
        check("says there are 6 discrepancies", mentions(answer, /\b(6|six)\b/), answer.slice(0, 300)),
        check("ledger data untouched", JSON.stringify(api.values("Ledger!A2:A41").flat()) === JSON.stringify(LEDGER.slice(1).map((r) => r[0]))),
        noNewErrors(api, baselineErrors),
        check("report or answer shows the mismatched bank amounts (1,205 and 840)", /1,?205/.test(text) && /\b840\b/.test(text)),
      ];
    },
  },
  {
    id: "usability-clean-customers", category: "usability", level: 2,
    workbook: { active: "Customers", sheets },
    prompt: "this customer list is a mess. clean it up and tell me the total balance",
    check: (api, { answer, baselineErrors }) => [
      check(`states the correct total (${CUSTOMER_TOTAL})`, mentionsNumber(answer, CUSTOMER_TOTAL, 0.01), answer.slice(0, 300)),
      check("mentions removing duplicates", mentions(answer, /duplicate/i)),
      check("a cell holds the correct total", allCells(api).some((c) => near(c.value, CUSTOMER_TOTAL, 0.01))),
      noNewErrors(api, baselineErrors),
    ],
  },
];
