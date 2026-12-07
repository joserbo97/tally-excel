// Data for the usability-session practice workbook, with the problems planted in it.
// Used by make-workbook.mjs (writes the .xlsx and the answer key) and tasks.mjs (pilot runs through the agent).

// Small fixed-seed generator, so the workbook is the same every time it is built.
let seed = 20261207;
const rnd = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648);
const pick = (a) => a[Math.floor(rnd() * a.length)];
const money = (lo, hi) => Math.round((lo + rnd() * (hi - lo)) * 100) / 100;
const day = (n) => `2026-03-${String(n).padStart(2, "0")}`;

// ---- Sales: one clean table for the warm-up (totals, chart, a question)
export const SALES = [
  ["Region", "Q1", "Q2", "Q3", "Q4"],
  ["North", 120000, 135000, 150000, 160000],
  ["South", 98000, 112000, 125000, 138000],
  ["East", 156000, 149000, 172000, 185000],
  ["West", 87000, 91000, 104000, 99000],
  ["Central", 140000, 152000, 149000, 171000],
  ["Online", 60000, 84000, 118000, 156000],
];

// ---- Ledger vs Bank: 40 invoices, six planted discrepancies
const VENDORS = ["Harbor Freight Co", "Northwind Supply", "Atlas Logistics", "Brightline Media", "Cedar Office", "Delta Packaging", "Evergreen Foods", "Summit Tools"];
const invoices = Array.from({ length: 40 }, (_, i) => ({ ref: `INV-${1001 + i}`, date: day(1 + Math.floor(i * 0.75)), vendor: pick(VENDORS), amount: money(120, 4800) }));
const byRef = (r) => invoices.find((x) => x.ref === r);
byRef("INV-1012").amount = 1250.0;
byRef("INV-1030").amount = 480.0;

export const PLANTED = {
  missingFromBank: ["INV-1007", "INV-1023"],
  missingFromLedger: [{ ref: "INV-1041", amount: 915.4 }],
  amountDiffers: [{ ref: "INV-1012", ledger: 1250.0, bank: 1205.0 }, { ref: "INV-1030", ledger: 480.0, bank: 840.0 }],
  duplicateInBank: ["INV-1018"],
};

export const LEDGER = [["Ref", "Date", "Vendor", "Amount"], ...invoices.map((x) => [x.ref, x.date, x.vendor, x.amount])];

const bankRows = invoices
  .filter((x) => !PLANTED.missingFromBank.includes(x.ref))
  .map((x) => {
    const diff = PLANTED.amountDiffers.find((d) => d.ref === x.ref);
    return [x.ref, x.date, `PAYMENT ${x.vendor.toUpperCase()}`, diff ? diff.bank : x.amount];
  });
const dup = bankRows.find((r) => r[0] === "INV-1018");
bankRows.splice(bankRows.indexOf(dup) + 3, 0, [...dup]); // the same payment exported twice
bankRows.push(["INV-1041", day(30), "PAYMENT SUMMIT TOOLS", 915.4]);
export const BANK = [["Ref", "Date", "Description", "Amount"], ...bankRows];

// ---- Customers: a messy export (duplicates, untidy names, balances stored as text)
const FIRST = ["Maria", "John", "Aisha", "Wei", "Lucas", "Priya", "Tom", "Elena", "Omar", "Sofia", "Noah", "Hana", "Carlos", "Emma", "Ravi"];
const LAST = ["Lopez", "Smith", "Khan", "Chen", "Silva", "Patel", "Baker", "Rossi", "Haddad", "Novak"];
const CITIES = ["Austin", "Toronto", "Leeds", "Denver", "Dublin", "Perth"];
const clean = Array.from({ length: 30 }, (_, i) => ({ id: `C${String(101 + i)}`, name: `${FIRST[i % 15]} ${LAST[(i * 3) % 10]}`, city: pick(CITIES), balance: money(50, 9500) }));
export const CUSTOMERS_CLEAN = clean;
export const CUSTOMER_TOTAL = Math.round(clean.reduce((s, c) => s + c.balance, 0) * 100) / 100;

const asText = (n) => "'" + n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }); // leading ' = stored as text
export const MESSY = { untidyNames: ["C104", "C109", "C117", "C126"], textBalances: ["C103", "C108", "C114", "C120", "C127"], duplicatedRows: ["C106", "C115", "C122"] };
const untidy = { C104: (n) => `  ${n.toLowerCase()}`, C109: (n) => n.toUpperCase(), C117: (n) => `${n}   `, C126: (n) => n.replace(" ", "  ") };
const messyRows = clean.map((c) => [c.id, untidy[c.id] ? untidy[c.id](c.name) : c.name, c.city, MESSY.textBalances.includes(c.id) ? asText(c.balance) : c.balance]);
for (const [id, after] of [["C106", 11], ["C115", 20], ["C122", 30]]) messyRows.splice(after, 0, [...messyRows.find((r) => r[0] === id)]);
export const CUSTOMERS = [["Customer ID", "Name", "City", "Balance"], ...messyRows];
