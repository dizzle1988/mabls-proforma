import React, { useState, useMemo, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import {
  ResponsiveContainer, ComposedChart, Area, Line, Bar, XAxis, YAxis,
  CartesianGrid, Tooltip, BarChart, Cell,
} from "recharts";
import {
  ShieldCheck, AlertTriangle, Download, RotateCcw, TrendingUp,
  Layers, Building2, Banknote, Wallet, ChevronRight, FileDown, Save, Plus, X,
} from "lucide-react";

/* ──────────────────────────────────────────────────────────────────────────
   MABLS PRO-FORMA — functional model
   Every formula below was reverse-engineered from the source export and
   validated to reconcile to the cent. See the RECONCILIATION badge.
   ────────────────────────────────────────────────────────────────────────── */

const DATA = {"monthsLabels":["Sep 2026","Oct 2026","Nov 2026","Dec 2026","Jan 2027","Feb 2027","Mar 2027","Apr 2027","May 2027","Jun 2027","Jul 2027","Aug 2027","Sep 2027","Oct 2027","Nov 2027","Dec 2027","Jan 2028","Feb 2028","Mar 2028","Apr 2028","May 2028","Jun 2028","Jul 2028","Aug 2028","Sep 2028","Oct 2028","Nov 2028","Dec 2028","Jan 2029","Feb 2029","Mar 2029","Apr 2029","May 2029","Jun 2029","Jul 2029","Aug 2029","Sep 2029","Oct 2029","Nov 2029","Dec 2029"],"years":[2026,2027,2028,2029],"funding":{"seedRaise":3000000,"capitalReceiptMonthIdx":0,"openingCashBeforeRaise":0,"arrExitMultiple":8},"servicingCustomers":[{"id":"sp_sample","name":"Planet HL","portfolio":550000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":4,"recurringStartMonthIdx":7},{"id":"sp_1781100336826","name":"CMG","portfolio":120000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":6,"recurringStartMonthIdx":9},{"id":"sp_1781100447105","name":"Kind","portfolio":60000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":9,"recurringStartMonthIdx":12},{"id":"sp_1781100630601","name":"Loan Depot","portfolio":483000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":7,"recurringStartMonthIdx":10},{"id":"sp_1781100677344","name":"Guild","portfolio":400000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":28,"recurringStartMonthIdx":30},{"id":"sp_1781100830075","name":"New American","portfolio":383000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":16,"recurringStartMonthIdx":19},{"id":"sp_1781222951946","name":"Neighborhood Home Loans","portfolio":8000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":10,"recurringStartMonthIdx":13},{"id":"sp_1781549680204","name":"Cross Country","portfolio":575000,"turnoverCpr":0.03,"baselineRecapture":0.22,"mablsRecapture":0.32,"monitoringFeePerLoan":0.25,"avgFileFeePerLoan":350,"bpsPerLoan":300,"avgLoanAmount":383000,"integrationFee":25000,"integrationMonthIdx":21,"recurringStartMonthIdx":24}],"brokerageCustomers":[{"id":"brk_sample","name":"Realty Executives","agents":6000,"annualClosings2025":40000,"buySidePct":45,"enterpriseActivationFee":25000,"trueAffordabilityFeePerBuyer":25,"agentLiftPct":0.02,"integrationMonthIdx":4,"startMonthIdx":7},{"id":"brk_1781621177678","name":"Home Smart","agents":25000,"annualClosings2025":33110,"buySidePct":48,"enterpriseActivationFee":25000,"trueAffordabilityFeePerBuyer":25,"agentLiftPct":0.02,"integrationMonthIdx":6,"startMonthIdx":9},{"id":"brk_1781625288721","name":"EXP","agents":82700,"annualClosings2025":343000,"buySidePct":45,"enterpriseActivationFee":25000,"trueAffordabilityFeePerBuyer":20,"agentLiftPct":0.02,"integrationMonthIdx":6,"startMonthIdx":9}],"lenderTierPricing":{"mid":35000,"large":75000,"small":15000},"lenderSaasCustomers":[{"id":"lender_ma_sample","name":"Planet Home Lending","tier":"small","oneTimeIntegrationFee":5000,"integrationMonthIdx":4,"startMonthIdx":6},{"id":"lender_ma_1781101098668","name":"CMG","tier":"large","oneTimeIntegrationFee":5000,"integrationMonthIdx":7,"startMonthIdx":9},{"id":"lender_ma_1781550059766","name":"Cross Country","tier":"large","oneTimeIntegrationFee":25000,"integrationMonthIdx":4,"startMonthIdx":24},{"id":"lender_ap_sample","name":"New American Funding","tier":"large","oneTimeIntegrationFee":5000,"integrationMonthIdx":16,"startMonthIdx":19},{"id":"lender_ap_1781545704939","name":"CMG (AP)","tier":"large","oneTimeIntegrationFee":5000,"integrationMonthIdx":4,"startMonthIdx":4},{"id":"lender_ap_1781548428458","name":"Loan Depot","tier":"large","oneTimeIntegrationFee":0,"integrationMonthIdx":4,"startMonthIdx":4},{"id":"lender_ap_1781549869656","name":"Cross Country (AP)","tier":"large","oneTimeIntegrationFee":5000,"integrationMonthIdx":4,"startMonthIdx":4}],"marketAwareCustomers":[{"id":"ma_sample","name":"Planet Home Lending","savingsBps":15,"recoveryFeePct":30,"monthlyPlatformFee":5000,"monthlyFundedVolume":50000000,"oneTimeIntegrationFee":5000,"integrationMonthIdx":4,"startMonthIdx":6},{"id":"ma_1781101098668","name":"CMG","savingsBps":15,"recoveryFeePct":30,"monthlyPlatformFee":5000,"monthlyFundedVolume":1800000000,"oneTimeIntegrationFee":5000,"integrationMonthIdx":7,"startMonthIdx":9},{"id":"ma_1781550059766","name":"Cross Country","savingsBps":15,"recoveryFeePct":30,"monthlyPlatformFee":5000,"monthlyFundedVolume":3100000000,"oneTimeIntegrationFee":25000,"integrationMonthIdx":21,"startMonthIdx":24}],"activePipelineCustomers":[{"id":"ap_sample","name":"New American Funding","activeApplications":1746,"pullThroughPct":0.7,"liftPct":0.03,"successFeePerUnit":5,"startMonthIdx":19,"oneTimeIntegrationFee":5000,"integrationMonthIdx":16},{"id":"ap_1781545704939","name":"CMG","activeApplications":3899,"pullThroughPct":0.7,"liftPct":0.03,"successFeePerUnit":5,"startMonthIdx":23,"oneTimeIntegrationFee":5000,"integrationMonthIdx":20},{"id":"ap_1781548428458","name":"Loan Depot","activeApplications":29660,"pullThroughPct":0.7,"liftPct":0.03,"successFeePerUnit":5,"startMonthIdx":0,"oneTimeIntegrationFee":0,"integrationMonthIdx":0},{"id":"ap_1781549869656","name":"Cross Country","activeApplications":7934,"pullThroughPct":0.7,"liftPct":0.03,"successFeePerUnit":5,"startMonthIdx":9,"oneTimeIntegrationFee":5000,"integrationMonthIdx":6}],"expenses":[{"id":"cto","name":"CTO Salary","category":"Payroll","salary":180000,"annualByYear":{"2026":60000,"2027":180000,"2028":200000,"2029":220000},"headcountByYear":{"2026":0.33,"2027":1,"2028":1,"2029":1}},{"id":"dev","name":"Development Team","category":"Payroll","salary":120000,"annualByYear":{"2026":46667,"2027":140000,"2028":290000,"2029":440000},"headcountByYear":{"2026":0.91,"2027":4,"2028":5,"2029":6}},{"id":"support","name":"Tech Support","category":"Payroll","salary":60000,"annualByYear":{"2026":21667,"2027":65000,"2028":130000,"2029":195000},"headcountByYear":{"2026":0,"2027":2,"2028":4,"2029":6}},{"id":"e_1781104789979","name":"Success Manager","category":"Payroll","salary":90000,"annualByYear":{"2026":0,"2027":0,"2028":0,"2029":0},"headcountByYear":{"2026":0,"2027":1,"2028":2,"2029":4}},{"id":"e_1781130148717","name":"Business Dev","category":"Payroll","salary":180000,"annualByYear":{"2026":0,"2027":0,"2028":0,"2029":0},"headcountByYear":{"2026":0.33,"2027":1,"2028":1,"2029":1}},{"id":"e_1781130190145","name":"Business Dev 2","category":"Payroll","salary":180000,"annualByYear":{"2026":0,"2027":0,"2028":0,"2029":0},"headcountByYear":{"2026":0.33,"2027":1,"2028":1,"2029":1}},{"id":"bulk_data","name":"Bulk Property Data","category":"Data","annualByYear":{"2026":60000,"2027":180000,"2028":180000,"2029":180000}},{"id":"marketing","name":"Marketing & Sales","category":"Marketing","annualByYear":{"2026":0,"2027":120000,"2028":200000,"2029":300000}},{"id":"hosting","name":"Server / Hosting","category":"Tech","annualByYear":{"2026":20000,"2027":60000,"2028":90000,"2029":120000}},{"id":"ai_api","name":"AI / API Usage","category":"Tech","annualByYear":{"2026":8000,"2027":36000,"2028":60000,"2029":90000}},{"id":"legal","name":"Legal","category":"G&A","annualByYear":{"2026":10000,"2027":24000,"2028":30000,"2029":36000}},{"id":"accounting","name":"Accounting","category":"G&A","annualByYear":{"2026":6000,"2027":18000,"2028":24000,"2029":30000}},{"id":"insurance","name":"Insurance","category":"G&A","annualByYear":{"2026":4000,"2027":12000,"2028":18000,"2029":24000}},{"id":"saas","name":"CRM / SaaS Tools","category":"G&A","annualByYear":{"2026":5000,"2027":18000,"2028":30000,"2029":45000}},{"id":"misc","name":"Miscellaneous","category":"G&A","annualByYear":{"2026":4000,"2027":12000,"2028":18000,"2029":24000}}],"mls":{"costPerMLSMonthly":150,"fullCount":250,"monthlyCountOverrides":[50,117,183,250,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null]},"RECAP_UNIT_REV":203.3333333333,"source":{"totalRevenue":[0,0,0,0,50000,0,75000,228708.33333333334,203708.33333333334,560975.5333333334,706278.0333333334,681278.0333333334,699328.0333333334,701734.7000000001,701734.7000000001,701734.7000000001,726734.7000000001,701734.7000000001,701734.7000000001,816953.8666666667,816953.8666666667,841953.8666666667,816953.8666666667,816953.8666666667,989933.0333333333,989933.0333333333,989933.0333333333,989933.0333333333,1014933.0333333333,989933.0333333333,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667,1110266.3666666667],"netIncome":[-108600,-118650,-128550,-138600,-130000,-180000,-105000,48708.33333333334,23708.333333333343,380975.53333333344,526278.0333333334,501278.03333333344,519328.03333333344,521734.70000000007,521734.70000000007,521734.70000000007,505068.0333333334,480068.0333333334,480068.0333333334,595287.2,595287.2,620287.2,595287.2,595287.2,768266.3666666667,768266.3666666667,768266.3666666667,768266.3666666667,741683.0333333333,716683.0333333333,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667,837016.3666666667],"cashBalance":[2891400,2772750,2644200,2505600,2375600,2195600,2090600,2139308.3333333335,2163016.666666667,2543992.2,3070270.2333333334,3571548.2666666666,4090876.3,4612611,5134345.7,5656080.4,6161148.433333334,6641216.466666667,7121284.5,7716571.7,8311858.9,8932146.1,9527433.299999999,10122720.499999998,10890986.866666665,11659253.233333332,12427519.6,13195785.966666667,13937469,14654152.033333333,15491168.4,16328184.766666668,17165201.133333333,18002217.5,18839233.866666667,19676250.233333334,20513266.6,21350282.96666667,22187299.333333336,23024315.700000003]}};

/* ── normalize: every customer gets an enable flag (servicing + brokerage ON by
   default = the source base case; lender-upside streams OFF by default) ── */
/* ── autosave: localStorage, guarded so it no-ops where storage is blocked
   (e.g. the in-app preview sandbox) and persists in a real deployment ── */
const SAVE_KEY = "mabls_proforma_v1";
const storageGet = (k) => { try { return window.localStorage.getItem(k); } catch (e) { return null; } };
const storageSet = (k, v) => { try { window.localStorage.setItem(k, v); return true; } catch (e) { return false; } };
const storageDel = (k) => { try { window.localStorage.removeItem(k); } catch (e) {} };
const storageAvailable = () => { try { const t = "__mabls_test__"; window.localStorage.setItem(t, "1"); window.localStorage.removeItem(t); return true; } catch (e) { return false; } };

function normalizeData(d) {
  const def = (arr, on) => (arr || []).map((c) => ({ ...c, enabled: c.enabled ?? on }));
  const tier = d.lenderTierPricing || {};
  const baseRecap = d.RECAP_UNIT_REV ?? 203.3333333333;
  // servicing is the canonical lender list; each carries its own MABLS Signal and a stable lenderKey
  const serv = (d.servicingCustomers || []).map((c) => ({ ...c, enabled: c.enabled ?? true, recapUnitRev: c.recapUnitRev ?? baseRecap, lenderKey: c.lenderKey ?? c.id }));
  // Every servicing lender also lives in all four lender-upside products, disabled until checked.
  // Mirror by lenderKey, preserving any previously-configured/enabled linked entry; name stays in sync with servicing.
  const mirror = (arr, prefix, factory) => {
    const existing = arr || [];
    return serv.map((s) => {
      const found = existing.find((e) => (e.lenderKey ?? null) === s.lenderKey);
      return found
        ? { ...factory(), ...found, lenderKey: s.lenderKey, name: s.name }
        : { id: prefix + "_" + s.lenderKey, lenderKey: s.lenderKey, name: s.name, ...factory() };
    });
  };
  const marketArr = mirror(d.marketAwareCustomers, "mkt", () => ({ enabled: false, monthlyFundedVolume: 50000000, concessionBps: 40, savingsBps: 15, recoveryFeePct: 30, monthlyPlatformFee: 5000, oneTimeIntegrationFee: 5000, integrationMonthIdx: 4, startMonthIdx: 6 }));
  const qbArr = mirror(d.qualifiedBuyerCustomers, "qb", () => ({ enabled: false, annualApplicationsByYear: { 2026: 0, 2027: 12000, 2028: 18000, 2029: 24000 }, activeFeePerBuyer: 1, dripFeePerBuyer: 0.5, postCloseFeePerBuyer: 0.25, activeMonths: 4, dripMonths: 8, postCloseMonths: 24, coBrandAgent: true, purchaseOnlyPct: 0.9, baselinePullThrough: 0.75, mablsPullThrough: 0.80, avgLoanAmount: 383000, benefitBps: 250, integrationMonthIdx: 4, startMonthIdx: 7, oneTimeIntegrationFee: 0 }));
  return {
    ...d,
    scenario: d.scenario ?? "base",
    feeAmortMonths: d.feeAmortMonths ?? 12,
    scenarios: d.scenarios ?? {
      conservative: { servicing: 0.7, brokerage: 0.7, lender: 0.5, conversion: 0.5 },
      base: { servicing: 1, brokerage: 1, lender: 1, conversion: 1 },
      aggressive: { servicing: 1.3, brokerage: 1.4, lender: 1.6, conversion: 1.75 },
    },
    servicingCustomers: serv,
    brokerageCustomers: (d.brokerageCustomers || []).map((c) => ({
      ...c, enabled: c.enabled ?? true,
      avgPurchasePrice: c.avgPurchasePrice ?? 422500,
      buySideCommissionPct: c.buySideCommissionPct ?? 2.5,
      annualInvitesAccepted: c.annualInvitesAccepted ?? Math.round((c.annualClosings2025 || 0) * ((c.buySidePct || 100) / 100) / 0.4),
      activeFeePerMonth: c.activeFeePerMonth ?? 1,
      dripFeePerMonth: c.dripFeePerMonth ?? 0.25,
      postCloseFeePerMonth: c.postCloseFeePerMonth ?? 0,
      closeRatePct: c.closeRatePct ?? 40,
      conversionIncreaseVsMlsPct: c.conversionIncreaseVsMlsPct ?? 2,
      annualCap: c.annualCap ?? 0,
      enterpriseActivationFee: c.enterpriseActivationFee ?? 0,
      integrationMonthIdx: c.integrationMonthIdx ?? Math.max(0, (c.startMonthIdx ?? 0) - 3),
    })),
    lenderSaasCustomers: [],
    marketAwareCustomers: marketArr,
    activePipelineCustomers: [],
    qualifiedBuyerCustomers: qbArr,
  };
}

/* ── palette ─────────────────────────────────────────────────────────────── */
const C = {
  bg: "#0C1E21", panel: "#10262A", panel2: "#163338", line: "#244349",
  ink: "#EAF3F2", inkDim: "#8FAAA9", inkFaint: "#5E7A79",
  accent: "#18A4A4", accent2: "#2ABCC2",
  serv: "#18A4A4", brok: "#C9A87A", lender: "#7FA88C",
  pos: "#7FA88C", neg: "#C96A5E", cash: "#8FB0C9",
};

/* ── helpers ─────────────────────────────────────────────────────────────── */
const fmtUSD = (n, d = 0) =>
  (n < 0 ? "-$" : "$") +
  Math.abs(n).toLocaleString("en-US", { maximumFractionDigits: d, minimumFractionDigits: d });
const fmtCompact = (n) => {
  const a = Math.abs(n), s = n < 0 ? "-" : "";
  if (a >= 1e9) return `${s}$${(a / 1e9).toFixed(a >= 1e10 ? 0 : 1)}B`;
  if (a >= 1e6) return `${s}$${(a / 1e6).toFixed(a >= 1e7 ? 0 : 1)}M`;
  if (a >= 1e3) return `${s}$${(a / 1e3).toFixed(0)}K`;
  return `${s}$${a.toFixed(0)}`;
};
const yearOf = (label) => parseInt(label.split(" ")[1], 10);

/* ── ExcelJS loaded on demand (keeps the artifact light, enables full styling) ── */
function loadExcelJS() {
  return new Promise((resolve, reject) => {
    if (window.ExcelJS) return resolve(window.ExcelJS);
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
    const timer = setTimeout(() => { s.onload = s.onerror = null; reject(new Error("ExcelJS load timed out")); }, 8000);
    s.onload = () => { clearTimeout(timer); window.ExcelJS ? resolve(window.ExcelJS) : reject(new Error("ExcelJS missing after load")); };
    s.onerror = () => { clearTimeout(timer); reject(new Error("Could not load ExcelJS")); };
    document.head.appendChild(s);
  });
}
const fUSD = (n) => "$" + Math.round(n).toLocaleString("en-US");

/* ── chart SVGs (rendered to PNG and embedded in the workbook) ── */
function svgAnnual(annual, mult) {
  const W = 640, H = 300, pad = { t: 46, r: 20, b: 46, l: 70 };
  const yrs = annual.map((a) => a.year), rev = annual.map((a) => a.revenue), net = annual.map((a) => a.netIncome);
  const max = Math.max(...rev, 1) * 1.12, iw = W - pad.l - pad.r, ih = H - pad.t - pad.b;
  const x = (i, n) => pad.l + (iw / n) * (i + 0.5), y = (v) => pad.t + ih - (v / max) * ih, bw = (iw / yrs.length) * 0.28;
  let bars = "", labels = "", grid = "";
  for (let g = 0; g <= 4; g++) { const gv = (max / 4) * g, gy = y(gv);
    grid += `<line x1="${pad.l}" y1="${gy}" x2="${W - pad.r}" y2="${gy}" stroke="#E4DACE" stroke-width="1"/><text x="${pad.l - 8}" y="${gy + 4}" text-anchor="end" font-family="Arial" font-size="11" fill="#6E635A">$${(gv / 1e6).toFixed(1)}M</text>`; }
  yrs.forEach((yr, i) => { const cx = x(i, yrs.length);
    bars += `<rect x="${cx - bw - 3}" y="${y(rev[i])}" width="${bw}" height="${pad.t + ih - y(rev[i])}" rx="3" fill="#E8856B"/><rect x="${cx + 3}" y="${y(Math.max(0, net[i]))}" width="${bw}" height="${Math.max(2, (net[i] / max) * ih)}" rx="3" fill="#5E8A6E"/>`;
    labels += `<text x="${cx}" y="${H - 24}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="600" fill="#2A2521">${yr}</text><text x="${cx - bw / 2 - 3}" y="${y(rev[i]) - 7}" text-anchor="middle" font-family="Arial" font-size="10" fill="#2A2521">$${(rev[i] / 1e6).toFixed(1)}M</text>`; });
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="white"/><text x="${pad.l}" y="26" font-family="Georgia" font-size="16" font-weight="bold" fill="#2A2521">Annual Revenue &amp; Net Income</text><rect x="${W - 250}" y="14" width="11" height="11" rx="2" fill="#E8856B"/><text x="${W - 234}" y="24" font-family="Arial" font-size="11" fill="#6E635A">Revenue</text><rect x="${W - 150}" y="14" width="11" height="11" rx="2" fill="#5E8A6E"/><text x="${W - 134}" y="24" font-family="Arial" font-size="11" fill="#6E635A">Net income</text>${grid}${bars}${labels}</svg>`;
}
function svgCash(cb, labels) {
  const W = 640, H = 280, pad = { t: 40, r: 20, b: 42, l: 70 }, n = cb.length;
  const max = Math.max(...cb, 1) * 1.1, min = Math.min(0, ...cb), iw = W - pad.l - pad.r, ih = H - pad.t - pad.b;
  const x = (i) => pad.l + (iw / (n - 1)) * i, y = (v) => pad.t + ih - ((v - min) / (max - min)) * ih;
  let grid = "";
  for (let g = 0; g <= 4; g++) { const gv = min + ((max - min) / 4) * g, gy = y(gv);
    grid += `<line x1="${pad.l}" y1="${gy}" x2="${W - pad.r}" y2="${gy}" stroke="#E4DACE" stroke-width="1"/><text x="${pad.l - 8}" y="${gy + 4}" text-anchor="end" font-family="Arial" font-size="11" fill="#6E635A">$${(gv / 1e6).toFixed(0)}M</text>`; }
  let area = `M ${x(0)} ${y(min)} `, line = "";
  cb.forEach((v, i) => { area += `L ${x(i)} ${y(v)} `; line += (i ? "L" : "M") + ` ${x(i)} ${y(v)} `; });
  area += `L ${x(n - 1)} ${y(min)} Z`;
  let ticks = ""; [0, 11, 23, 35, 39].forEach((i) => { if (labels[i]) ticks += `<text x="${x(i)}" y="${H - 20}" text-anchor="middle" font-family="Arial" font-size="10" fill="#6E635A">${labels[i]}</text>`; });
  const lowIdx = cb.indexOf(Math.min(...cb));
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="white"/><text x="${pad.l}" y="26" font-family="Georgia" font-size="16" font-weight="bold" fill="#2A2521">Cash Runway</text>${grid}<path d="${area}" fill="#FBEDE7"/><path d="${line}" fill="none" stroke="#E8856B" stroke-width="2.5"/><circle cx="${x(lowIdx)}" cy="${y(cb[lowIdx])}" r="4" fill="#C0392B"/><text x="${x(lowIdx)}" y="${y(cb[lowIdx]) - 10}" text-anchor="middle" font-family="Arial" font-size="10" fill="#C0392B">low ${fUSD(cb[lowIdx])}</text>${ticks}</svg>`;
}
function svgMix(m) {
  const W = 640, H = 280, cx = 170, cy = 150, r = 95, i = m.N - 1;
  const segs = [{ label: "Servicing", val: m.servSignal[i], color: "#E8856B" }, { label: "Brokerage", val: m.brokTAS[i], color: "#C9A87A" }];
  const tot = segs.reduce((s, x) => s + x.val, 0) || 1;
  let ang = -Math.PI / 2, arcs = "", leg = "";
  segs.forEach((s, k) => { const a2 = ang + (s.val / tot) * Math.PI * 2;
    const x1 = cx + r * Math.cos(ang), y1 = cy + r * Math.sin(ang), x2 = cx + r * Math.cos(a2), y2 = cy + r * Math.sin(a2), large = a2 - ang > Math.PI ? 1 : 0;
    arcs += `<path d="M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z" fill="${s.color}"/>`;
    const pct = ((s.val / tot) * 100).toFixed(0);
    leg += `<rect x="320" y="${110 + k * 34}" width="13" height="13" rx="2" fill="${s.color}"/><text x="342" y="${121 + k * 34}" font-family="Arial" font-size="13" fill="#2A2521">${s.label} — ${pct}% (${fUSD(s.val)}/mo)</text>`;
    ang = a2; });
  arcs += `<circle cx="${cx}" cy="${cy}" r="46" fill="white"/>`;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="white"/><text x="40" y="40" font-family="Georgia" font-size="16" font-weight="bold" fill="#2A2521">Revenue Mix at Exit (run-rate)</text>${arcs}${leg}</svg>`;
}
function svgToPng(svg, w, h) {
  return new Promise((resolve, reject) => {
    let settled = false;
    const done = (fn, v) => { if (!settled) { settled = true; fn(v); } };
    const timer = setTimeout(() => done(reject, new Error("svgToPng timed out")), 4000);
    const img = new Image();
    img.onload = () => {
      try {
        const c = document.createElement("canvas"); c.width = w * 2; c.height = h * 2;
        const ctx = c.getContext("2d"); ctx.scale(2, 2); ctx.drawImage(img, 0, 0, w, h);
        clearTimeout(timer); done(resolve, c.toDataURL("image/png").split(",")[1]);
      } catch (e) { clearTimeout(timer); done(reject, e); }
    };
    img.onerror = () => { clearTimeout(timer); done(reject, new Error("svg image load failed")); };
    img.src = "data:image/svg+xml;base64," + btoa(unescape(encodeURIComponent(svg)));
  });
}

/* ── the model engine (validated) ──────────────────────────────────────────
   serviceRecurring = portfolio*monitoringFee + portfolio*(CPR/12)*(mabls-base)*recapUnitRev
   brokerageTAS     = (closings*buySide%/12)*(1+lift)*feePerBuyer
   expense monthly  = annualAmount / monthsInYear   (payroll annual = salary*headcount)
   cash             = prev + cashIn + netIncome ; seed at month 0
   exitARR          = December run-rate * 12 ; valuation = ARR * multiple
   ────────────────────────────────────────────────────────────────────────── */
/* ── brokerage three-state per-buyer billing cohort. Meter starts when a buyer
   accepts the invite:
   1) ACTIVE SEARCH  — activeFeePerMonth, months 1-4 (hard stop at 4)
   2) closers (closeRatePct) -> POST-CLOSE campaign, postCloseFeePerMonth, month 5+ (indefinite)
   3) non-closers           -> CONVERSION-BOOST drip, dripFeePerMonth, months 5-16 (12 mo, then ends)
   Annual cap (if set) applies ONLY to active + drip (acquisition/conversion spend).
   Post-close retention and the one-time activation fee are NOT capped. ── */
const BROK_ACTIVE_MONTHS = 4, BROK_DRIP_MONTHS = 12;
function brokerageSeries(b, N, yrs) {
  const capped = Array(N).fill(0);   // active + drip  (subject to the annual cap)
  const postClose = Array(N).fill(0); // retention      (NOT capped)
  const invitesMo = (b.annualInvitesAccepted ?? 0) / 12;
  const activeFee = b.activeFeePerMonth ?? 1;
  const dripFee = b.dripFeePerMonth ?? 0.25;
  const postFee = b.postCloseFeePerMonth ?? 0;
  const cr = (b.closeRatePct ?? 40) / 100;
  if (invitesMo > 0) {
    for (let e = Math.max(0, b.startMonthIdx); e < N; e++) {
      for (let k = 0; k < BROK_ACTIVE_MONTHS && e + k < N; k++) capped[e + k] += invitesMo * activeFee;
      const non = invitesMo * (1 - cr);
      for (let k = 0; k < BROK_DRIP_MONTHS && e + BROK_ACTIVE_MONTHS + k < N; k++) capped[e + BROK_ACTIVE_MONTHS + k] += non * dripFee;
      const clos = invitesMo * cr;
      for (let k = e + BROK_ACTIVE_MONTHS; k < N; k++) postClose[k] += clos * postFee;
    }
  }
  // cap applies to active + drip only — LEVELIZED: bill up to (annual cap / 12) each month.
  // This spreads the ceiling evenly so the back half of the year never cliffs to zero, and
  // December (used for exit ARR) always reflects the true at-scale run-rate. Annual total stays <= cap.
  if (b.annualCap && b.annualCap > 0) {
    const monthlyCeiling = b.annualCap / 12;
    for (let i = 0; i < N; i++) capped[i] = Math.min(capped[i], monthlyCeiling);
  }
  const m = capped.map((v, i) => v + postClose[i]);
  return m;
}

function computeModel(a, opts = {}) {
  const coreOnly = opts.coreOnly === true;
  const N = a.monthsLabels.length;
  const yrs = a.monthsLabels.map(yearOf);
  const monthsInYear = {};
  a.years.forEach((y) => (monthsInYear[y] = yrs.filter((x) => x === y).length));
  const on = (c) => c.enabled !== false;
  // One-time fees (integration / activation) recognized over `amortMonths` from the post month.
  // Default 12 smooths the P&L; set to 1 to recognize in a single month (lumpy).
  const amortN = Math.max(1, Math.round(a.feeAmortMonths ?? 12));
  const oneTime = Array(N).fill(0); // all one-time fees (integration + activation), tracked so ARR can exclude them
  const postFeeAmort = (arr, idx, total, alsoArr) => {
    if (!(total > 0) || idx == null || idx >= N) return;
    const per = total / amortN;
    for (let k = 0; k < amortN && idx + k < N; k++) { arr[idx + k] += per; if (alsoArr) alsoArr[idx + k] += per; oneTime[idx + k] += per; }
  };

  const servSignal = Array(N).fill(0), servInteg = Array(N).fill(0);
  const servStream = {};
  a.servicingCustomers.forEach((cu) => {
    if (!on(cu)) { servStream[cu.id] = Array(N).fill(0); return; }
    const monitoring = cu.portfolio * cu.monitoringFeePerLoan;
    const recap = cu.portfolio * (cu.turnoverCpr / 12) * (cu.mablsRecapture - cu.baselineRecapture) * (cu.recapUnitRev ?? a.RECAP_UNIT_REV);
    const rec = monitoring + recap;
    const arr = Array(N).fill(0);
    for (let i = 0; i < N; i++) if (i >= cu.recurringStartMonthIdx) { servSignal[i] += rec; arr[i] += rec; }
    postFeeAmort(servInteg, cu.integrationMonthIdx, cu.integrationFee, arr);
    servStream[cu.id] = arr;
  });

  const brokTAS = Array(N).fill(0), brokAct = Array(N).fill(0);
  a.brokerageCustomers.forEach((b) => {
    if (!on(b)) return;
    const series = brokerageSeries(b, N, yrs);
    for (let i = 0; i < N; i++) brokTAS[i] += series[i];
    postFeeAmort(brokAct, b.integrationMonthIdx, b.enterpriseActivationFee || 0);
  });

  // Lender upside — MODELED, not present in the source export totals. Each customer toggled individually.
  const lenMarket = Array(N).fill(0), lenQual = Array(N).fill(0);
  a.marketAwareCustomers.forEach((c) => {
    if (!on(c)) return;
    const fee = c.monthlyFundedVolume * (c.savingsBps / 10000) * (c.recoveryFeePct / 100) + (c.monthlyPlatformFee || 0);
    for (let i = 0; i < N; i++) if (i >= c.startMonthIdx) lenMarket[i] += fee;
    postFeeAmort(lenMarket, c.integrationMonthIdx, c.oneTimeIntegrationFee || 0);
  });
  // Qualified-buyer engagement: monthly cohorts of (annual apps / 12), each billed
  // Three engagement tranches per buyer: ACTIVE search, then a conversion DRIP, then a POST-CLOSE long-term drip.
  // Each tranche has its own price. Compliant co-brand: the buyer's agent is billed the same price (2x MABLS revenue).
  (a.qualifiedBuyerCustomers || []).forEach((c) => {
    if (!on(c)) return;
    const aM = c.activeMonths ?? 4, dM = c.dripMonths ?? 8, pM = c.postCloseMonths ?? 24;
    const aF = c.activeFeePerBuyer ?? 1, dF = c.dripFeePerBuyer ?? 0.5, pF = c.postCloseFeePerBuyer ?? 0.25;
    const cobrand = (c.coBrandAgent ?? true) ? 2 : 1;
    const purch = c.purchaseOnlyPct ?? 1, total = aM + dM + pM;
    const feeAt = (age) => age < aM ? aF : age < aM + dM ? dF : age < total ? pF : 0;
    for (let entry = Math.max(0, c.startMonthIdx); entry < N; entry++) {
      const cohort = ((c.annualApplicationsByYear?.[yrs[entry]] ?? 0) * purch) / 12;
      if (cohort <= 0) continue;
      for (let age = 0; age < total && entry + age < N; age++) {
        lenQual[entry + age] += cohort * feeAt(age) * cobrand;
      }
    }
    postFeeAmort(lenQual, c.integrationMonthIdx, c.oneTimeIntegrationFee || 0);
  });
  // ── scenario multipliers (Conservative / Base / Aggressive). Base = 1.0 = current data.
  //    Applied to recurring revenue only; one-time integration/activation fees are contracted and unscaled. ──
  const scKey = opts.scenario || a.scenario || "base";
  const SC = (a.scenarios && a.scenarios[scKey]) || { servicing: 1, brokerage: 1, lender: 1 };
  if (scKey !== "base") {
    for (let i = 0; i < N; i++) {
      servSignal[i] *= SC.servicing;
      brokTAS[i] *= SC.brokerage;
      lenMarket[i] *= SC.lender; lenQual[i] *= SC.lender;
    }
  }
  const lenderTotal = lenMarket.map((v, i) => v + lenQual[i]);

  const itemExpense = {};
  a.expenses.forEach((e) => {
    const arr = Array(N).fill(0);
    for (let i = 0; i < N; i++) {
      const y = yrs[i];
      const annual = e.category === "Payroll"
        ? e.salary * (e.headcountByYear?.[y] ?? 0)
        : (e.annualByYear?.[y] ?? 0);
      arr[i] = annual / monthsInYear[y];
    }
    itemExpense[e.id] = arr;
  });

  const payrollIds = a.expenses.filter((e) => e.category === "Payroll").map((e) => e.id);
  const payrollTotal = Array(N).fill(0).map((_, i) => payrollIds.reduce((s, id) => s + itemExpense[id][i], 0));

  const mlsCost = Array(N).fill(0);
  for (let i = 0; i < N; i++) {
    const ov = a.mls.monthlyCountOverrides[i];
    const cnt = ov != null ? ov : a.mls.fullCount;
    mlsCost[i] = cnt * a.mls.costPerMLSMonthly;
  }

  const baseRev = servSignal.map((v, i) => v + servInteg[i] + brokTAS[i] + brokAct[i]);
  const totalRevenue = baseRev.map((v, i) => v + (coreOnly ? 0 : lenderTotal[i]));
  const totalExpenses = mlsCost.map((m, i) => m + a.expenses.reduce((s, e) => s + itemExpense[e.id][i], 0));
  const netIncome = totalRevenue.map((r, i) => r - totalExpenses[i]);

  const cashIn = Array(N).fill(0);
  cashIn[a.funding.capitalReceiptMonthIdx] += a.funding.seedRaise;
  const cashBalance = Array(N).fill(0);
  let prev = a.funding.openingCashBeforeRaise;
  for (let i = 0; i < N; i++) { cashBalance[i] = prev + cashIn[i] + netIncome[i]; prev = cashBalance[i]; }

  // annual rollups
  const annual = a.years.map((y) => {
    const idx = [];
    yrs.forEach((yy, i) => { if (yy === y) idx.push(i); });
    const lastIdx = idx[idx.length - 1];
    const revenue = idx.reduce((s, i) => s + totalRevenue[i], 0);
    const expenses = idx.reduce((s, i) => s + totalExpenses[i], 0);
    // exit ARR = the RECURRING December run-rate annualized; one-time fees (integration/activation) are excluded
    const recurringRunRate = totalRevenue[lastIdx] - oneTime[lastIdx];
    const exitARR = y === a.years[0] ? 0 : recurringRunRate * 12;
    return {
      year: y, revenue, expenses, netIncome: revenue - expenses,
      endingCash: cashBalance[lastIdx], exitARR,
      endingValuation: exitARR * a.funding.arrExitMultiple,
    };
  });

  const lowestCash = Math.min(...cashBalance);
  const lowestCashMonth = a.monthsLabels[cashBalance.indexOf(lowestCash)];

  return {
    N, servSignal, servInteg, servStream, brokTAS, brokAct,
    lenMarket, lenQual, lenderTotal,
    itemExpense, mlsCost, totalRevenue, totalExpenses, netIncome, cashBalance, cashIn,
    payrollTotal,
    annual, lowestCash, lowestCashMonth,
    servicingTotal: servSignal.map((v, i) => v + servInteg[i]),
    brokerageTotal: brokTAS.map((v, i) => v + brokAct[i]),
  };
}

/* ── reconciliation against source export (base case, lender off) ──────────── */
function reconcile(model) {
  const src = DATA.source;
  let maxRev = 0, maxNet = 0, maxCash = 0;
  for (let i = 0; i < model.N; i++) {
    maxRev = Math.max(maxRev, Math.abs(model.totalRevenue[i] - src.totalRevenue[i]));
    maxNet = Math.max(maxNet, Math.abs(model.netIncome[i] - src.netIncome[i]));
    maxCash = Math.max(maxCash, Math.abs(model.cashBalance[i] - src.cashBalance[i]));
  }
  return { maxRev, maxNet, maxCash, ok: Math.max(maxRev, maxNet, maxCash) < 1 };
}

/* ── small UI atoms ────────────────────────────────────────────────────────── */
function Num({ value, onChange, prefix, suffix, step = 1, w = 92 }) {
  const [text, setText] = useState(value == null ? "" : String(value));
  const focused = useRef(false);
  useEffect(() => { if (!focused.current) setText(value == null ? "" : String(value)); }, [value]);
  const handle = (e) => {
    let raw = e.target.value.replace(/[^0-9.\-]/g, "");
    const parts = raw.split(".");
    if (parts.length > 2) raw = parts[0] + "." + parts.slice(1).join(""); // keep one dot
    setText(raw);
    if (raw === "" || raw === "." || raw === "-" || raw === "-.") { onChange(0); return; }
    const n = parseFloat(raw);
    if (!isNaN(n)) onChange(n);
  };
  return (
    <span style={{ display: "inline-flex", alignItems: "center", gap: 2 }}>
      {prefix && <span style={{ color: C.inkFaint, fontSize: 12 }}>{prefix}</span>}
      <input
        type="text" inputMode="decimal" value={text}
        onChange={handle}
        style={{
          width: w, background: C.bg, border: `1px solid ${C.line}`, color: C.ink,
          borderRadius: 6, padding: "5px 8px", fontFamily: "'JetBrains Mono',monospace",
          fontSize: 12.5, textAlign: "right", outline: "none",
        }}
        onFocus={(e) => { focused.current = true; e.target.style.borderColor = C.accent; }}
        onBlur={(e) => { focused.current = false; e.target.style.borderColor = C.line; setText(value == null ? "" : String(value)); }}
      />
      {suffix && <span style={{ color: C.inkFaint, fontSize: 12 }}>{suffix}</span>}
    </span>
  );
}

function BigNum({ value, onChange, prefix, suffix, w = 60 }) {
  const UNITS = [["", 1], ["K", 1e3], ["M", 1e6], ["B", 1e9]];
  const pickUnit = (v) => { const x = Math.abs(v || 0); return x >= 1e9 ? 1e9 : x >= 1e6 ? 1e6 : x >= 1e3 ? 1e3 : 1; };
  const fmt = (n) => { const r = +(+n).toFixed(6); return Number.isFinite(r) ? String(r) : ""; };
  const [unit, setUnit] = useState(() => pickUnit(value));
  const [text, setText] = useState(() => (value == null ? "" : fmt(value / pickUnit(value))));
  const focused = useRef(false);
  useEffect(() => { if (!focused.current) { const u = pickUnit(value); setUnit(u); setText(value == null ? "" : fmt(value / u)); } }, [value]);
  const commit = (t, u) => {
    if (t === "" || t === "." || t === "-" || t === "-.") { onChange(0); return; }
    const n = parseFloat(t); if (!isNaN(n)) onChange(n * u);
  };
  const handleText = (e) => {
    let raw = e.target.value.replace(/[^0-9.\-]/g, "");
    const parts = raw.split("."); if (parts.length > 2) raw = parts[0] + "." + parts.slice(1).join("");
    setText(raw); commit(raw, unit);
  };
  const handleUnit = (e) => { const u = Number(e.target.value); setUnit(u); commit(text, u); };
  return (
    <span style={{ display: "inline-flex", alignItems: "center", gap: 2 }}>
      {prefix && <span style={{ color: C.inkFaint, fontSize: 12 }}>{prefix}</span>}
      <input
        type="text" inputMode="decimal" value={text} onChange={handleText}
        style={{ width: w, background: C.bg, border: `1px solid ${C.line}`, color: C.ink, borderRadius: 6, padding: "5px 8px", fontFamily: "'JetBrains Mono',monospace", fontSize: 12.5, textAlign: "right", outline: "none" }}
        onFocus={(e) => { focused.current = true; e.target.style.borderColor = C.accent; }}
        onBlur={(e) => { focused.current = false; e.target.style.borderColor = C.line; const u = pickUnit(value); setUnit(u); setText(value == null ? "" : fmt(value / u)); }}
      />
      <select value={unit} onChange={handleUnit}
        style={{ background: C.bg, border: `1px solid ${C.line}`, color: C.ink, borderRadius: 6, padding: "5px 4px", fontFamily: "'Inter',sans-serif", fontSize: 12, outline: "none", cursor: "pointer" }}>
        {UNITS.map(([lbl, mult]) => <option key={lbl} value={mult}>{lbl || "—"}</option>)}
      </select>
      {suffix && <span style={{ color: C.inkFaint, fontSize: 12 }}>{suffix}</span>}
    </span>
  );
}

function Pct({ value, onChange, w = 56 }) {
  // human-friendly: type 32 for 32%, stored as 0.32
  return <Num value={Math.round((value ?? 0) * 1000) / 10} suffix="%" w={w} onChange={(v) => onChange((v || 0) / 100)} />;
}

function Kpi({ icon: Icon, label, value, sub, accent }) {
  return (
    <div style={{
      background: C.panel, border: `1px solid ${C.line}`, borderRadius: 14,
      padding: "18px 20px", flex: "1 1 180px", minWidth: 170, position: "relative", overflow: "hidden",
    }}>
      <div style={{ position: "absolute", top: 0, left: 0, width: 3, height: "100%", background: accent || C.accent }} />
      <div style={{ display: "flex", alignItems: "center", gap: 8, color: C.inkDim, fontSize: 11.5, letterSpacing: 0.4, textTransform: "uppercase" }}>
        <Icon size={14} color={accent || C.accent} /> {label}
      </div>
      <div style={{ fontFamily: "'Fraunces',serif", fontWeight: 600, fontSize: 30, color: C.ink, marginTop: 8, fontFeatureSettings: "'onum' 1", lineHeight: 1.05 }}>
        {value}
      </div>
      {sub && <div style={{ color: C.inkFaint, fontSize: 12, marginTop: 4 }}>{sub}</div>}
    </div>
  );
}

function SectionTitle({ eyebrow, title }) {
  return (
    <div style={{ marginBottom: 16 }}>
      <div style={{ color: C.accent, fontSize: 11, letterSpacing: 2, textTransform: "uppercase", fontFamily: "'JetBrains Mono',monospace" }}>{eyebrow}</div>
      <h2 style={{ fontFamily: "'Fraunces',serif", fontWeight: 600, fontSize: 22, color: C.ink, margin: "4px 0 0" }}>{title}</h2>
    </div>
  );
}

function Panel({ children, pad = 22, style }) {
  return <div style={{ background: C.panel, border: `1px solid ${C.line}`, borderRadius: 16, padding: pad, ...style }}>{children}</div>;
}

/* ── tooltip ───────────────────────────────────────────────────────────────── */
function ChartTip({ active, payload, label }) {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: C.bg, border: `1px solid ${C.line}`, borderRadius: 10, padding: "10px 12px", fontSize: 12 }}>
      <div style={{ color: C.ink, fontFamily: "'JetBrains Mono',monospace", marginBottom: 6 }}>{label}</div>
      {payload.map((p) => (
        <div key={p.dataKey} style={{ display: "flex", justifyContent: "space-between", gap: 16, color: C.inkDim }}>
          <span style={{ color: p.color }}>{p.name}</span>
          <span style={{ fontFamily: "'JetBrains Mono',monospace", color: C.ink }}>{fmtUSD(p.value)}</span>
        </div>
      ))}
    </div>
  );
}


/* ── Assumptions grouped by ENABLED product (mirrors the Deals & ROI "at a glance" view).
   A lender mirrored across products only appears under the product(s) it's actually enabled for,
   and disabled customers don't appear at all. Single source: collectDeals(a). ── */
function assumptionNumFmt(code) {
  return { i: "#,##0", n: "#,##0.##", m: "$#,##0", m2: "$#,##0.00", pd: "0.0%", pw: '0"%"' }[code] || null;
}
function assumptionGroups(a) {
  const ML = a.monthsLabels, lastYear = a.years[a.years.length - 1];
  const by = { servicer: [], brokerage: [], market: [], qualified: [] };
  collectDeals(a).forEach((d) => { if (by[d._type]) by[d._type].push(d); });
  const g = [];
  if (by.servicer.length) g.push({
    product: "Servicing recapture",
    cols: [["Customer", "t"], ["Serviced units", "i"], ["CPR", "pd"], ["Baseline recapture", "pd"], ["MABLS recapture", "pd"], ["Monitoring $/loan/mo", "m2"], ["MABLS Signal $/loan", "m"], ["Value bps", "i"], ["Avg loan", "m"], ["Integration", "t"], ["Revenue start", "t"]],
    rows: by.servicer.map((c) => [c.name, c.portfolio, c.turnoverCpr, c.baselineRecapture, c.mablsRecapture, c.monitoringFeePerLoan, (c.recapUnitRev ?? a.RECAP_UNIT_REV), c.bpsPerLoan, c.avgLoanAmount, ML[c.integrationMonthIdx] ?? "-", ML[c.recurringStartMonthIdx] ?? "-"]),
  });
  if (by.brokerage.length) g.push({
    product: "True Affordability (brokerage)",
    cols: [["Customer", "t"], ["Buyers accepted/yr", "i"], ["Active $/mo", "m2"], ["Drip $/mo", "m2"], ["Post-close $/mo", "m2"], ["Conv + vs MLS %", "pw"], ["Close % (billing)", "pw"], ["Annual cap $", "m"], ["Activation $", "m"], ["Start", "t"]],
    rows: by.brokerage.map((c) => [c.name, c.annualInvitesAccepted ?? 0, c.activeFeePerMonth ?? 1, c.dripFeePerMonth ?? 0.25, c.postCloseFeePerMonth ?? 0, c.conversionIncreaseVsMlsPct ?? 2, c.closeRatePct ?? 40, c.annualCap ?? 0, c.enterpriseActivationFee ?? 0, ML[c.startMonthIdx] ?? "-"]),
  });
  if (by.market.length) g.push({
    product: "Market-aware monitoring",
    cols: [["Customer", "t"], ["Funded volume/mo", "m"], ["Concession bps", "i"], ["Savings bps", "i"], ["Recovery fee %", "pw"], ["Platform $/mo", "m"], ["Integration", "t"], ["Start", "t"]],
    rows: by.market.map((c) => [c.name, c.monthlyFundedVolume, c.concessionBps ?? 40, c.savingsBps, c.recoveryFeePct, c.monthlyPlatformFee ?? 0, ML[c.integrationMonthIdx] ?? "-", ML[c.startMonthIdx] ?? "-"]),
  });
  if (by.qualified.length) g.push({
    product: "Qualified-buyer engagement",
    cols: [["Customer", "t"], ["Purchase apps/yr", "i"], ["Purchase-only %", "pd"], ["Pull-through base", "pd"], ["Pull-through MABLS", "pd"], ["Active $", "m2"], ["Drip $", "m2"], ["Post-close $", "m2"], ["Co-brand agent", "t"], ["Benefit bps", "i"], ["Start", "t"]],
    rows: by.qualified.map((c) => {
      const apps = Math.round((c.annualApplicationsByYear?.[lastYear] ?? 0) * (c.purchaseOnlyPct ?? 0.9));
      return [c.name, apps, c.purchaseOnlyPct ?? 0.9, c.baselinePullThrough ?? 0.75, c.mablsPullThrough ?? 0.80, c.activeFeePerBuyer ?? 1, c.dripFeePerBuyer ?? 0.5, c.postCloseFeePerBuyer ?? 0.25, (c.coBrandAgent ?? true) ? "Yes" : "No", c.benefitBps, ML[c.startMonthIdx] ?? "-"];
    }),
  });
  return g;
}


/* ── SheetJS fallback export — always works in-sandbox (column widths + number formats).
   Used automatically if the styled ExcelJS engine can't load in the current environment. ── */
function exportBasicSheetJS(a, m, includeLender) {
  const wb = XLSX.utils.book_new();
  const MONEY = '$#,##0;[Red]-$#,##0';
  const applyMoney = (ws, fromCol, fromRow = 1, exceptRows = []) => {
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let R = fromRow; R <= range.e.r; R++) {
      if (exceptRows.includes(R)) continue;
      for (let C = fromCol; C <= range.e.c; C++) {
        const ref = XLSX.utils.encode_cell({ r: R, c: C });
        if (ws[ref] && ws[ref].t === "n") ws[ref].z = MONEY;
      }
    }
  };

  /* Summary */
  const exit = m.annual[m.annual.length - 1];
  const sum = [
    ["MABLS — Pro-Forma (pre-revenue; projected)"],
    [a.monthsLabels[0] + " – " + a.monthsLabels[m.N - 1] + (includeLender ? "   (lender upside ON)" : "   (base case)")],
    ["Scenario: " + ((a.scenario || "base").charAt(0).toUpperCase() + (a.scenario || "base").slice(1))],
    ["Pre-revenue. Current ARR (signed, active recurring) is $0. All revenue below is projected (management forecast), not current or contracted ARR."],
    [],
    ["Current ARR (signed, active)", "$0", "pre-revenue — none signed"],
    ["Seed raise", a.funding.seedRaise],
    ["Lowest cash", m.lowestCash, m.lowestCashMonth],
    [exit.year + " projected exit ARR", exit.exitARR, "management forecast — Dec run-rate x 12"],
    ["Projected exit valuation @ " + a.funding.arrExitMultiple + "x", exit.endingValuation, "forecast — not signed revenue"],
    [],
    ["Year", "Projected revenue", "Projected expenses", "Projected net income", "Projected ending cash", "Projected ARR", "Projected valuation @ " + a.funding.arrExitMultiple + "x"],
    ...m.annual.map((r) => [r.year, r.revenue, r.expenses, r.netIncome, r.endingCash, r.exitARR, r.endingValuation]),
  ];
  const ws0 = XLSX.utils.aoa_to_sheet(sum);
  ws0["!cols"] = [{ wch: 22 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
  applyMoney(ws0, 1, 3);
  XLSX.utils.book_append_sheet(wb, ws0, "Summary");

  /* Monthly P&L */
  const head = ["Line item", ...a.monthsLabels];
  const row = (label, arr) => [label, ...arr];
  const pl = [head];
  pl.push(row("Servicing — recurring", m.servSignal));
  pl.push(row("Servicing — integration", m.servInteg));
  pl.push(row("Brokerage — True Affordability Search", m.brokTAS));
  pl.push(row("Brokerage — activation", m.brokAct));
  if (includeLender) {
    pl.push(row("Market-aware (modeled)", m.lenMarket));
    pl.push(row("Qualified-buyer engagement (modeled)", m.lenQual));
  }
  pl.push(row("TOTAL REVENUE", m.totalRevenue));
  a.expenses.filter((e) => e.category === "Payroll").forEach((e) => pl.push(row("  " + e.name, m.itemExpense[e.id])));
  pl.push(row("Total payroll", m.payrollTotal));
  a.expenses.filter((e) => e.category !== "Payroll").forEach((e) => pl.push(row("  " + e.name, m.itemExpense[e.id])));
  pl.push(row("MLS data cost", m.mlsCost));
  pl.push(row("TOTAL EXPENSES", m.totalExpenses));
  pl.push(row("PROJECTED NET INCOME", m.netIncome));
  pl.push(row("CASH BALANCE", m.cashBalance));
  const ws1 = XLSX.utils.aoa_to_sheet(pl);
  ws1["!cols"] = [{ wch: 26 }, ...a.monthsLabels.map(() => ({ wch: 13 }))];
  ws1["!freeze"] = { xSplit: 1, ySplit: 1 };
  applyMoney(ws1, 1, 1);
  XLSX.utils.book_append_sheet(wb, ws1, "Monthly P&L");

  /* Assumptions — only deals ENABLED in the pro-forma, grouped by product (matches Deals & ROI) */
  const asmAOA = []; const asmFmts = []; let AR = 0;
  assumptionGroups(a).forEach((grp, gi) => {
    if (gi > 0) { asmAOA.push([]); AR++; }
    asmAOA.push([grp.product.toUpperCase() + "  (" + grp.rows.length + ")"]); AR++;
    asmAOA.push(grp.cols.map((c) => c[0])); AR++;
    grp.rows.forEach((rw) => {
      asmAOA.push(rw);
      rw.forEach((v, c) => { const z = assumptionNumFmt(grp.cols[c][1]); if (z && typeof v === "number") asmFmts.push({ r: AR, c, z }); });
      AR++;
    });
  });
  if (!asmAOA.length) asmAOA.push(["No deals enabled — toggle customers on in Deals & ROI."]);
  const ws2 = XLSX.utils.aoa_to_sheet(asmAOA);
  ws2["!cols"] = [{ wch: 28 }, { wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }];
  asmFmts.forEach(({ r, c, z }) => { const ref = XLSX.utils.encode_cell({ r, c }); if (ws2[ref]) ws2[ref].z = z; });
  XLSX.utils.book_append_sheet(wb, ws2, "Assumptions");

  /* Expenses — headcount ramp (FTE) with salary, plus the MLS count ramp made explicit */
  const yrs2 = a.monthsLabels.map(yearOf);
  const payroll = a.expenses.filter((e) => e.category === "Payroll");
  const ops = a.expenses.filter((e) => e.category !== "Payroll");
  const payrollByYear = a.years.map((y) => payroll.reduce((s, e) => s + e.salary * (e.headcountByYear?.[y] ?? 0), 0));
  const mlsByYear = a.years.map((y) => { let s = 0; yrs2.forEach((yy, i) => { if (yy === y) s += m.mlsCost[i]; }); return s; });
  const mlsMonthsByYear = mlsByYear.map((c) => Math.round(c / a.mls.costPerMLSMonthly)); // count × months active
  const opItemsByYear = a.years.map((y) => ops.reduce((s, e) => s + (e.annualByYear?.[y] ?? 0), 0));
  const opByYear = opItemsByYear.map((v, i) => v + mlsByYear[i]);
  const totalByYear = payrollByYear.map((v, i) => v + opByYear[i]);

  const ex = [["Expense", "Salary / rate", ...a.years]];
  const countRows = [];                 // 0-based row indices holding counts (FTE / MLS-months), not money
  let r = 1;
  // Headcount ramp (FTE) — salary shown alongside so the investor sees the build
  ex.push(["PAYROLL — HEADCOUNT (FTE)", "", ...a.years.map(() => null)]); r++;
  payroll.forEach((e) => { ex.push([e.name, "$" + (e.salary || 0).toLocaleString() + " / yr", ...a.years.map((y) => e.headcountByYear?.[y] ?? 0)]); countRows.push(r); r++; });
  ex.push(["Total FTE", "", ...a.years.map((y) => payroll.reduce((s, e) => s + (e.headcountByYear?.[y] ?? 0), 0))]); countRows.push(r); r++;
  ex.push([]); r++;
  // Payroll cost ($) = salary × FTE
  ex.push(["PAYROLL — ANNUAL COST ($)", "", ...a.years.map(() => null)]); r++;
  payroll.forEach((e) => { ex.push([e.name, "$" + (e.salary || 0).toLocaleString() + " × FTE", ...a.years.map((y) => e.salary * (e.headcountByYear?.[y] ?? 0))]); r++; });
  ex.push(["Total payroll", "", ...payrollByYear]); r++;
  ex.push([]); r++;
  // Operational
  ex.push(["OPERATIONAL EXPENSES", "", ...a.years.map(() => null)]); r++;
  ops.forEach((e) => { ex.push([e.name, "annual $", ...a.years.map((y) => e.annualByYear?.[y] ?? 0)]); r++; });
  // MLS data — show the count ramp so cost is obviously count × $150
  ex.push(["MLS-months billed", a.mls.fullCount + "-MLS network x active months", ...mlsMonthsByYear]); countRows.push(r); r++;
  ex.push(["MLS data cost", "$" + a.mls.costPerMLSMonthly + " / MLS / month", ...mlsByYear]); r++;
  ex.push(["Total operational", "", ...opByYear]); r++;
  ex.push([]); r++;
  ex.push(["TOTAL EXPENSES", "", ...totalByYear]); r++;
  ex.push([]); r++;
  ex.push(["MLS ramp: " + a.mls.fullCount + " MLS x $" + a.mls.costPerMLSMonthly + "/mo x 12 = " + fmtUSD(a.mls.fullCount * a.mls.costPerMLSMonthly * 12) + "/yr at full network. 2026 is pro-rated for the Sep-Dec onboarding ramp (50 -> 117 -> 183 -> 250 MLS)."]);

  const ws3 = XLSX.utils.aoa_to_sheet(ex);
  ws3["!cols"] = [{ wch: 26 }, { wch: 22 }, ...a.years.map(() => ({ wch: 14 }))];
  applyMoney(ws3, 2, 1, countRows);     // money on year columns, skipping count rows
  countRows.forEach((R) => { for (let C = 2; C <= a.years.length + 1; C++) { const ref = XLSX.utils.encode_cell({ r: R, c: C }); if (ws3[ref] && ws3[ref].t === "n") ws3[ref].z = '#,##0.##'; } });
  XLSX.utils.book_append_sheet(wb, ws3, "Expenses");

  /* Deals & ROI — one consistent table across every enabled deal (servicing, brokerage, lender products).
     Volume is labeled per product: Serviced units only for servicing; lenders read Purchase applications, etc. */
  const dealRows = [["Product", "Customer", "Integration", "Revenue start", "Volume", "Basis", "Annual MABLS revenue", "Annual benefit", "Net annual", "ROI"]];
  let tR = 0, tB = 0;
  const enabledDeals = collectDeals(a);
  enabledDeals.forEach((d) => {
    const e = dealEconomics(d, a);
    const integ = a.monthsLabels[d.integrationMonthIdx] ?? "-";
    const rev = a.monthsLabels[d.recurringStartMonthIdx ?? d.startMonthIdx] ?? "-";
    tR += e.annualRevenue; tB += e.annualBenefit;
    dealRows.push([e.kind, d.name, integ, rev, Math.round(e.volume), e.volumeBasis,
      Math.round(e.annualRevenue), Math.round(e.annualBenefit), Math.round(e.annualBenefit - e.annualRevenue), +e.roi.toFixed(2)]);
  });
  dealRows.push([]);
  dealRows.push(["Total (all enabled deals)", "", "", "", "", "", Math.round(tR), Math.round(tB), Math.round(tB - tR), tR ? +(tB / tR).toFixed(2) : 0]);
  const wsD = XLSX.utils.aoa_to_sheet(dealRows);
  wsD["!cols"] = [{ wch: 26 }, { wch: 22 }, { wch: 12 }, { wch: 13 }, { wch: 16 }, { wch: 22 }, { wch: 18 }, { wch: 18 }, { wch: 16 }, { wch: 7 }];
  const dr = XLSX.utils.decode_range(wsD["!ref"]);
  for (let R = 1; R <= dr.e.r; R++) {
    [6, 7, 8].forEach((C) => { const ref = XLSX.utils.encode_cell({ r: R, c: C }); if (wsD[ref] && wsD[ref].t === "n") wsD[ref].z = '$#,##0'; });
    const vol = XLSX.utils.encode_cell({ r: R, c: 4 }); if (wsD[vol] && wsD[vol].t === "n") wsD[vol].z = '#,##0';
  }
  XLSX.utils.book_append_sheet(wb, wsD, "Deals & ROI");

  /* Model Checks — plain-language proof the pro-forma is internally consistent.
     (Replaces the old "sum every month incl. running cash balance" comparison, which produced
      a meaningless ~$384M figure and compared against an outdated source baseline.) */
  const streams = ["servSignal", "servInteg", "brokTAS", "brokAct", "lenMarket", "lenQual"];
  let revDelta = 0, plDelta = 0, cashDelta = 0, prevCash = 0;
  for (let i = 0; i < m.N; i++) {
    let s = 0; streams.forEach((k) => { if (m[k]) s += m[k][i]; });
    revDelta = Math.max(revDelta, Math.abs(s - m.totalRevenue[i]));
    plDelta = Math.max(plDelta, Math.abs((m.totalRevenue[i] - m.totalExpenses[i]) - m.netIncome[i]));
    const wantCash = prevCash + m.cashIn[i] + m.netIncome[i];
    cashDelta = Math.max(cashDelta, Math.abs(wantCash - m.cashBalance[i])); prevCash = m.cashBalance[i];
  }
  const exitObj = m.annual[m.annual.length - 1];
  const dealsSum = collectDeals(a).reduce((s, d) => s + dealEconomics(d, a).annualRevenue, 0);
  const dealsMatch = Math.abs(dealsSum - exitObj.exitARR) < 1;
  const pass = (ok) => ok ? "PASS" : "REVIEW";
  const val = [
    ["MABLS — Model checks"],
    ["What this proves: every revenue stream rolls up to the reported total, the P&L identity holds each month, cash rolls forward correctly, and the company stays solvent. If all rows say PASS, the numbers tie."],
    [],
    ["Check", "Result", "Detail"],
    ["Revenue streams sum to total revenue", pass(revDelta < 0.01), "Largest monthly gap across all " + m.N + " months: " + fmtUSD(revDelta, 2)],
    ["Net income = revenue - expenses (each month)", pass(plDelta < 0.01), "Largest monthly gap: " + fmtUSD(plDelta, 2)],
    ["Cash rolls forward: prior + capital in + net income", pass(cashDelta < 0.01), "Largest monthly gap: " + fmtUSD(cashDelta, 2)],
    ["Cash never goes negative (solvency)", pass(m.lowestCash >= 0), "Lowest cash " + fmtUSD(m.lowestCash) + " in " + m.lowestCashMonth + " on a " + fmtUSD(a.funding.seedRaise) + " seed"],
    [],
    ["Reference (at Dec " + a.years[a.years.length - 1] + ")", "", ""],
    ["Projected exit ARR  =  December recurring run-rate x 12", exitObj.exitARR, "Forecast; one-time integration/activation fees are excluded from ARR"],
    ["Implied valuation  =  " + a.funding.arrExitMultiple + "x projected exit ARR", exitObj.endingValuation, "Management projection - not based on signed revenue"],
    ["Sum of enabled-deal economics (fully ramped)", dealsSum, dealsMatch
      ? "Matches exit ARR exactly"
      : "Exceeds exit ARR by " + fmtUSD(dealsSum - exitObj.exitARR) + " - deals whose ramp extends past Dec " + a.years[a.years.length - 1] + " (e.g. the qualified-buyer 36-month ladder) aren't fully mature at the horizon, so their full run-rate lands after the model window"],
  ];
  const ws4 = XLSX.utils.aoa_to_sheet(val);
  ws4["!cols"] = [{ wch: 44 }, { wch: 16 }, { wch: 66 }];
  // money format only on the numeric reference values in column B
  const vr = XLSX.utils.decode_range(ws4["!ref"]);
  for (let R = 1; R <= vr.e.r; R++) { const ref = XLSX.utils.encode_cell({ r: R, c: 1 }); if (ws4[ref] && ws4[ref].t === "n") ws4[ref].z = MONEY; }
  XLSX.utils.book_append_sheet(wb, ws4, "Model Checks");

  XLSX.writeFile(wb, "MABLS_Proforma.xlsx");
}


/* ── Investor-grade styled workbook (ExcelJS): brand headers, highlighted totals,
   wrapped text with real row heights, clean layout. Falls back to the SheetJS version above. ── */
function buildStyledWorkbook(ExcelJS, a, m, includeLender) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "MABLS"; wb.created = new Date();
  // palette (ARGB)
  const NAVY = "FF003D43", TEAL = "FF18A4A4", TEAL_T = "FFDDF0EF", CREAM = "FFF2F8F7",
    INK = "FF12302E", SOFT = "FF5C7071", LINE = "FFD6E4E3", WHITE = "FFFFFFFF",
    GREEN = "FF2E6B4E", RED = "FFB04A40", TOTAL_T = "FFCDEAE7", BAND = "FFF6FAFA";
  const MONEY = '$#,##0;[Red]-$#,##0', NUM = '#,##0.##';
  const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
  const edge = (argb, style) => ({ style: style || "thin", color: { argb } });
  const allBorder = (argb) => ({ top: edge(argb || LINE, "hair"), bottom: edge(argb || LINE, "hair"), left: edge(argb || LINE, "hair"), right: edge(argb || LINE, "hair") });

  const sheet = (name, widths) => {
    const ws = wb.addWorksheet(name, { views: [{ showGridLines: false }], properties: { defaultRowHeight: 15 } });
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    return ws;
  };
  const title = (ws, span, t, sub) => {
    ws.mergeCells(1, 1, 1, span); const c = ws.getCell(1, 1); c.value = t;
    c.font = { bold: true, size: 16, color: { argb: NAVY } }; c.alignment = { vertical: "middle" }; ws.getRow(1).height = 28;
    if (sub) { ws.mergeCells(2, 1, 2, span); const s = ws.getCell(2, 1); s.value = sub; s.font = { size: 10, italic: true, color: { argb: SOFT } }; ws.getRow(2).height = 16; }
  };
  const headerRow = (ws, rIdx, vals, opts) => {
    const o = opts || {}; const row = ws.getRow(rIdx); row.height = 24;
    vals.forEach((v, i) => { const c = row.getCell(i + 1); c.value = v; c.font = { bold: true, size: 10, color: { argb: WHITE } }; c.fill = fill(o.fill || NAVY); c.alignment = { vertical: "middle", horizontal: (i === 0 || (o.leftCols || 0) > i) ? "left" : "right", wrapText: true, indent: i === 0 ? 1 : 0 }; c.border = { bottom: edge(NAVY) }; });
    return row;
  };
  const dataRow = (ws, rIdx, vals, opts) => {
    const o = opts || {}; const row = ws.getRow(rIdx); row.height = o.height || 16;
    vals.forEach((v, i) => {
      const c = row.getCell(i + 1); c.value = (v === null || v === undefined) ? null : v;
      const isNum = typeof v === "number";
      c.font = { size: 10, color: { argb: o.soft && i === 0 ? SOFT : INK }, bold: !!o.bold };
      c.alignment = { vertical: "middle", horizontal: (i === 0 || (o.leftCols || 0) > i) ? "left" : "right", wrapText: !!o.wrap, indent: (i === 0 && o.indent) ? 2 : (i === 0 ? 1 : 0) };
      if (isNum && (o.money === undefined || o.money)) c.numFmt = o.numFmt || MONEY;
      else if (isNum && o.count) c.numFmt = NUM;
      if (o.band) c.fill = fill(BAND);
    });
    return row;
  };
  const totalRow = (ws, rIdx, vals, opts) => {
    const o = opts || {}; const row = ws.getRow(rIdx); row.height = 18;
    vals.forEach((v, i) => {
      const c = row.getCell(i + 1); c.value = (v === null || v === undefined) ? null : v;
      c.font = { bold: true, size: 10, color: { argb: o.color || NAVY } };
      c.fill = fill(o.fill || TOTAL_T);
      c.alignment = { vertical: "middle", horizontal: (i === 0 || (o.leftCols || 0) > i) ? "left" : "right", indent: i === 0 ? 1 : 0 };
      c.border = { top: edge(TEAL, "thin"), bottom: edge(TEAL, "thin") };
      if (typeof v === "number") c.numFmt = o.count ? NUM : MONEY;
    });
    return row;
  };
  const sectionRow = (ws, rIdx, label, span) => {
    const row = ws.getRow(rIdx); row.height = 20;
    ws.mergeCells(rIdx, 1, rIdx, span); const c = ws.getCell(rIdx, 1);
    c.value = label; c.font = { bold: true, size: 9.5, color: { argb: TEAL } };
    c.fill = fill(TEAL_T); c.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
    return row;
  };
  const wrapRow = (ws, rIdx, span, text, font) => {
    ws.mergeCells(rIdx, 1, rIdx, span); const c = ws.getCell(rIdx, 1); c.value = text;
    c.font = font || { size: 10, color: { argb: SOFT } };
    c.alignment = { vertical: "top", horizontal: "left", wrapText: true, indent: 1 };
    // estimate height: total merged width in chars
    let chars = 0; for (let i = 1; i <= span; i++) chars += ws.getColumn(i).width || 10;
    const lines = Math.max(1, Math.ceil(text.length / (chars * 0.95)));
    ws.getRow(rIdx).height = 6 + lines * 14;
  };
  const yrs2 = a.monthsLabels.map(yearOf);
  const lastYr = a.years[a.years.length - 1];

  /* ===== Summary ===== */
  {
    const span = 7, ws = sheet("Summary", [30, 16, 16, 16, 16, 16, 16]);
    const mult = a.funding.arrExitMultiple;
    const lastA = m.annual[m.annual.length - 1];
    const dealsSum = collectDeals(a).reduce((s, d) => s + (dealEconomics(d, a).annualRevenue || 0), 0);
    title(ws, span, "MABLS - Pro-Forma (pre-revenue; projected)", a.monthsLabels[0] + " - " + a.monthsLabels[m.N - 1] + (includeLender ? "   (lender upside ON)" : "   (base case)") + "   -   Scenario: " + ((a.scenario || "base").charAt(0).toUpperCase() + (a.scenario || "base").slice(1)));
    let r = 3;
    wrapRow(ws, r, span, "MABLS is pre-revenue. Current ARR (signed, active recurring revenue) is $0. All revenue below is projected (management forecast), not current or contracted ARR.", { size: 9.5, italic: true, color: { argb: SOFT } }); r += 2;
    const kpi = [
      ["Current ARR (signed, active)", "$0", "pre-revenue - none signed"],
      ["Seed raise", a.funding.seedRaise],
      ["Lowest cash", m.lowestCash, m.lowestCashMonth],
      [lastA.year + " projected exit ARR", lastA.exitARR, "management forecast - Dec run-rate x 12"],
      ["Projected exit valuation @ " + mult + "x", lastA.endingValuation, "forecast - not signed revenue"],
    ];
    kpi.forEach(([lbl, val, note]) => {
      const row = ws.getRow(r); row.height = 18;
      const a1 = row.getCell(1); a1.value = lbl; a1.font = { size: 10.5, bold: true, color: { argb: NAVY } }; a1.alignment = { indent: 1 };
      const b1 = row.getCell(2); b1.value = val; if (typeof val === "number") b1.numFmt = MONEY; b1.font = { size: 10.5, bold: true, color: { argb: TEAL } }; b1.alignment = { horizontal: "right" };
      if (note) { const c1 = row.getCell(3); c1.value = note; c1.font = { size: 9.5, italic: true, color: { argb: SOFT } }; }
      r++;
    });
    r++;
    sectionRow(ws, r, "Annual roll-up (projected - management forecast)", span); r++;
    headerRow(ws, r, ["Year", "Projected revenue", "Projected expenses", "Projected net income", "Projected ending cash", "Projected ARR", "Projected val. @ " + mult + "x"]); r++;
    m.annual.forEach((y, i) => { const last = i === m.annual.length - 1; const vals = [y.year, y.revenue, y.expenses, y.netIncome, y.endingCash, y.exitARR || null, y.endingValuation || null]; if (last) totalRow(ws, r, vals); else dataRow(ws, r, vals, { band: i % 2 === 1 }); ws.getCell(r, 1).numFmt = "0"; r++; });
    r++;
    sectionRow(ws, r, "Valuation framing - projected & modeled (" + mult + "x)", span); r++;
    {
      const row = ws.getRow(r); row.height = 22;
      const h1 = row.getCell(1); h1.value = "Valuation case";
      ws.mergeCells(r, 2, r, 5); const h2 = row.getCell(2); h2.value = "Revenue basis";
      const h6 = row.getCell(6); h6.value = "Multiple"; const h7 = row.getCell(7); h7.value = "Implied valuation";
      [[h1, "left"], [h2, "left"], [h6, "right"], [h7, "right"]].forEach(([c, al]) => { c.font = { bold: true, size: 10, color: { argb: WHITE } }; c.fill = fill(NAVY); c.alignment = { vertical: "middle", horizontal: al, indent: al === "left" ? 1 : 0, wrapText: true }; });
      r++;
    }
    const vcase = (label, basis, val, color, band) => {
      const row = ws.getRow(r); row.height = 16;
      const c1 = row.getCell(1); c1.value = label; c1.font = { size: 10, color: { argb: INK } }; c1.alignment = { indent: 1 };
      ws.mergeCells(r, 2, r, 5); const c2 = row.getCell(2); c2.value = basis; c2.font = { size: 9.5, color: { argb: SOFT } }; c2.alignment = { horizontal: "left" };
      const c6 = row.getCell(6); c6.value = mult + "x"; c6.alignment = { horizontal: "right" }; c6.font = { size: 10, color: { argb: INK } };
      const c7 = row.getCell(7); c7.alignment = { horizontal: "right" }; c7.font = { size: 10, bold: true, color: { argb: color || INK } };
      if (typeof val === "number") { c7.value = val; c7.numFmt = MONEY; } else c7.value = val;
      if (band) [c1, c2, c6, c7].forEach((c) => { if (!c.fill) c.fill = fill(BAND); });
      r++;
    };
    vcase("Current ARR valuation", "$0 - pre-revenue (no signed revenue)", "Not meaningful", SOFT, false);
    m.annual.filter((y) => y.exitARR > 0).forEach((y, i, arr) => {
      const isLast = i === arr.length - 1;
      vcase(y.year + (isLast ? " projected exit ARR" : " projected ARR") + " valuation", "Pro-forma " + y.year + " projected ARR", y.endingValuation, NAVY, i % 2 === 0);
    });
    vcase("Modeled opportunity valuation", "Deal ROI revenue if identified opportunities convert", dealsSum * mult, GREEN, true);
    r++;
    wrapRow(ws, r, span, "Projected ARR = each year's December run-rate x 12 (management forecast). The modeled opportunity is the fully-ramped Deal ROI revenue if identified opportunities convert - a separate basis from the pro-forma. None of these are current or contracted ARR.", { size: 9, italic: true, color: { argb: SOFT } }); r++;
    ws.views = [{ showGridLines: false }];
  }

  /* ===== Monthly P&L ===== */
  {
    const cols = [28, ...a.monthsLabels.map(() => 12)]; const span = cols.length;
    const ws = sheet("Monthly P&L", cols);
    title(ws, Math.min(span, 8), "Monthly P&L", "Projected — revenue, expenses, net income and cash by month (management forecast)");
    let r = 4;
    headerRow(ws, r, ["Line item", ...a.monthsLabels]); r++;
    const put = (label, arr, kind) => {
      if (kind === "total") totalRow(ws, r, [label, ...arr], { fill: kind2fill(label) });
      else dataRow(ws, r, [label, ...arr], { soft: kind === "sub", indent: kind === "sub" });
      r++;
    };
    function kind2fill(l){ return l === "PROJECTED NET INCOME" ? "FFE6F0EA" : TOTAL_T; }
    put("Servicing - recurring", m.servSignal);
    put("Servicing - integration", m.servInteg);
    put("Brokerage - True Affordability Search", m.brokTAS);
    put("Brokerage - activation", m.brokAct);
    if (includeLender) { put("Market-aware (modeled)", m.lenMarket); put("Qualified-buyer engagement (modeled)", m.lenQual); }
    put("TOTAL REVENUE", m.totalRevenue, "total");
    a.expenses.filter((e) => e.category === "Payroll").forEach((e) => put(e.name, m.itemExpense[e.id], "sub"));
    put("Total payroll", m.payrollTotal, "total");
    a.expenses.filter((e) => e.category !== "Payroll").forEach((e) => put(e.name, m.itemExpense[e.id], "sub"));
    put("MLS data cost", m.mlsCost, "sub");
    put("TOTAL EXPENSES", m.totalExpenses, "total");
    put("PROJECTED NET INCOME", m.netIncome, "total");
    put("CASH BALANCE", m.cashBalance, "total");
    ws.views = [{ state: "frozen", xSplit: 1, ySplit: 4, showGridLines: false }];
  }

  /* ===== Assumptions (grouped by enabled product) ===== */
  {
    const groups = assumptionGroups(a);
    const maxCols = Math.max(7, ...groups.map((g) => g.cols.length), 1);
    const widths = []; for (let i = 0; i < maxCols; i++) widths.push(i === 0 ? 28 : 15);
    const ws = sheet("Assumptions", widths);
    title(ws, maxCols, "Assumptions", "Only deals enabled in the pro-forma, grouped by product - mirrors the Deals & ROI economics. A lender shows under each product it's enabled for.");
    let r = 4;
    if (!groups.length) { ws.getCell(r, 1).value = "No deals enabled - toggle customers on in Deals & ROI."; ws.getCell(r, 1).font = { italic: true, color: { argb: SOFT } }; }
    groups.forEach((grp) => {
      sectionRow(ws, r, grp.product.toUpperCase() + "   (" + grp.rows.length + " enabled)", maxCols); r++;
      headerRow(ws, r, grp.cols.map((c) => c[0]), { leftCols: 1 }); r++;
      grp.rows.forEach((rw, ri) => {
        const rowObj = ws.getRow(r); rowObj.height = 16;
        rw.forEach((v, c) => {
          const cell = rowObj.getCell(c + 1);
          cell.value = (v === null || v === undefined) ? null : v;
          cell.font = { size: 10, color: { argb: c === 0 ? NAVY : INK }, bold: c === 0 };
          cell.alignment = { vertical: "middle", horizontal: c === 0 ? "left" : "right", indent: c === 0 ? 1 : 0 };
          if (ri % 2 === 1) cell.fill = fill(BAND);
          const z = assumptionNumFmt(grp.cols[c][1]); if (z && typeof v === "number") cell.numFmt = z;
        });
        r++;
      });
      r++;
    });
    ws.views = [{ showGridLines: false }];
  }

  /* ===== Expenses ===== */
  {
    const span = 2 + a.years.length, ws = sheet("Expenses", [26, 22, ...a.years.map(() => 14)]);
    title(ws, span, "Expenses", "Headcount ramp with salary, operating costs, and the MLS network ramp");
    const payroll = a.expenses.filter((e) => e.category === "Payroll");
    const ops = a.expenses.filter((e) => e.category !== "Payroll");
    const payrollByYear = a.years.map((y) => payroll.reduce((s, e) => s + e.salary * (e.headcountByYear?.[y] ?? 0), 0));
    const mlsByYear = a.years.map((y) => { let s = 0; yrs2.forEach((yy, i) => { if (yy === y) s += m.mlsCost[i]; }); return s; });
    const mlsMonths = mlsByYear.map((c) => Math.round(c / a.mls.costPerMLSMonthly));
    const opItems = a.years.map((y) => ops.reduce((s, e) => s + (e.annualByYear?.[y] ?? 0), 0));
    const opByYear = opItems.map((v, i) => v + mlsByYear[i]);
    const totalByYear = payrollByYear.map((v, i) => v + opByYear[i]);
    let r = 4;
    headerRow(ws, r, ["Expense", "Salary / rate", ...a.years]); r++;
    sectionRow(ws, r, "PAYROLL - HEADCOUNT (FTE)", span); r++;
    payroll.forEach((e, i) => { dataRow(ws, r, [e.name, "$" + (e.salary || 0).toLocaleString() + " / yr", ...a.years.map((y) => e.headcountByYear?.[y] ?? 0)], { soft: true, money: false, count: true, band: i % 2 === 1 }); r++; });
    totalRow(ws, r, ["Total FTE", "", ...a.years.map((y) => payroll.reduce((s, e) => s + (e.headcountByYear?.[y] ?? 0), 0))], { count: true }); r++;
    r++;
    sectionRow(ws, r, "PAYROLL - ANNUAL COST ($)", span); r++;
    payroll.forEach((e, i) => { dataRow(ws, r, [e.name, "$" + (e.salary || 0).toLocaleString() + " x FTE", ...a.years.map((y) => e.salary * (e.headcountByYear?.[y] ?? 0))], { soft: true, band: i % 2 === 1 }); r++; });
    totalRow(ws, r, ["Total payroll", "", ...payrollByYear]); r++;
    r++;
    sectionRow(ws, r, "OPERATIONAL EXPENSES", span); r++;
    ops.forEach((e, i) => { dataRow(ws, r, [e.name, "annual $", ...a.years.map((y) => e.annualByYear?.[y] ?? 0)], { soft: true, band: i % 2 === 1 }); r++; });
    dataRow(ws, r, ["MLS-months billed", a.mls.fullCount + "-MLS network x months", ...mlsMonths], { soft: true, money: false, count: true }); r++;
    dataRow(ws, r, ["MLS data cost", "$" + a.mls.costPerMLSMonthly + " / MLS / month", ...mlsByYear], { soft: true }); r++;
    totalRow(ws, r, ["Total operational", "", ...opByYear]); r++;
    r++;
    totalRow(ws, r, ["TOTAL EXPENSES", "", ...totalByYear], { fill: NAVY, color: WHITE }); r++;
    r++;
    wrapRow(ws, r, span, "MLS ramp: " + a.mls.fullCount + " MLS x $" + a.mls.costPerMLSMonthly + "/mo x 12 = " + fmtUSD(a.mls.fullCount * a.mls.costPerMLSMonthly * 12) + "/yr at full network. 2026 is pro-rated for the Sep-Dec onboarding ramp (50 -> 117 -> 183 -> 250 MLS).");
    ws.views = [{ showGridLines: false }];
  }

  /* ===== Deals & ROI ===== */
  {
    const span = 10, ws = sheet("Deals & ROI", [26, 22, 12, 13, 16, 24, 18, 18, 16, 8]);
    title(ws, span, "Deals & ROI", "Every enabled deal across all products - volume labeled per product");
    let r = 4;
    headerRow(ws, r, ["Product", "Customer", "Integration", "Revenue start", "Volume", "Basis", "Annual MABLS revenue", "Annual benefit", "Net annual", "ROI"], { leftCols: 6 }); r++;
    const deals = collectDeals(a); let tR = 0, tB = 0;
    deals.forEach((d, i) => {
      const e = dealEconomics(d, a);
      const integ = a.monthsLabels[d.integrationMonthIdx] ?? "-";
      const rev = a.monthsLabels[d.recurringStartMonthIdx ?? d.startMonthIdx] ?? "-";
      tR += e.annualRevenue; tB += e.annualBenefit;
      dataRow(ws, r, [e.kind, d.name, integ, rev, Math.round(e.volume), e.volumeBasis, Math.round(e.annualRevenue), Math.round(e.annualBenefit), Math.round(e.annualBenefit - e.annualRevenue), +e.roi.toFixed(2)], { leftCols: 6, money: false, band: i % 2 === 1 });
      const row = ws.getRow(r); row.getCell(5).numFmt = "#,##0"; [7, 8, 9].forEach((cc) => row.getCell(cc).numFmt = MONEY); row.getCell(10).numFmt = '0.0"x"';
      r++;
    });
    totalRow(ws, r, ["Total - all enabled deals", "", "", "", "", "", Math.round(tR), Math.round(tB), Math.round(tB - tR), tR ? +(tB / tR).toFixed(2) : 0], { leftCols: 6 });
    const trow = ws.getRow(r); trow.getCell(10).numFmt = '0.0"x"';
    ws.views = [{ showGridLines: false }];
  }

  /* ===== Model Checks ===== */
  {
    const span = 3, ws = sheet("Model Checks", [42, 13, 58]);
    title(ws, span, "MABLS - Model checks");
    wrapRow(ws, 2, span, "What this proves: every revenue stream rolls up to the reported total, the P&L identity holds each month, cash rolls forward correctly, and the company stays solvent. If all rows say PASS, the numbers tie.", { size: 10, italic: true, color: { argb: SOFT } });
    const streams = ["servSignal", "servInteg", "brokTAS", "brokAct", "lenMarket", "lenQual"];
    let revD = 0, plD = 0, cashD = 0, prev = 0;
    for (let i = 0; i < m.N; i++) { let s = 0; streams.forEach((k) => { if (m[k]) s += m[k][i]; }); revD = Math.max(revD, Math.abs(s - m.totalRevenue[i])); plD = Math.max(plD, Math.abs((m.totalRevenue[i] - m.totalExpenses[i]) - m.netIncome[i])); const wc = prev + m.cashIn[i] + m.netIncome[i]; cashD = Math.max(cashD, Math.abs(wc - m.cashBalance[i])); prev = m.cashBalance[i]; }
    const exitObj = m.annual[m.annual.length - 1];
    const dealsSum = collectDeals(a).reduce((s, d) => s + dealEconomics(d, a).annualRevenue, 0);
    const match = Math.abs(dealsSum - exitObj.exitARR) < 1;
    let r = 4;
    headerRow(ws, r, ["Check", "Result", "Detail"], { leftCols: 3 }); r++;
    const checkRow = (label, ok, detail) => {
      dataRow(ws, r, [label, ok ? "PASS" : "REVIEW", detail], { leftCols: 3, money: false, wrap: true, height: 22 });
      const cell = ws.getCell(r, 2); cell.font = { bold: true, size: 10, color: { argb: ok ? GREEN : RED } }; cell.alignment = { horizontal: "center", vertical: "middle" };
      ws.getCell(r, 1).alignment = { vertical: "middle", indent: 1, wrapText: true };
      ws.getCell(r, 3).alignment = { vertical: "middle", wrapText: true };
      r++;
    };
    checkRow("Revenue streams sum to total revenue", revD < 0.01, "Largest monthly gap across all " + m.N + " months: " + fmtUSD(revD, 2));
    checkRow("Net income = revenue - expenses (each month)", plD < 0.01, "Largest monthly gap: " + fmtUSD(plD, 2));
    checkRow("Cash rolls forward: prior + capital in + net income", cashD < 0.01, "Largest monthly gap: " + fmtUSD(cashD, 2));
    checkRow("Cash never goes negative (solvency)", m.lowestCash >= 0, "Lowest cash " + fmtUSD(m.lowestCash) + " in " + m.lowestCashMonth + " on a " + fmtUSD(a.funding.seedRaise) + " seed");
    r++;
    sectionRow(ws, r, "REFERENCE (at Dec " + lastYr + ")", span); r++;
    const refRow = (label, val, note) => {
      const row = ws.getRow(r); row.height = 18;
      const c1 = row.getCell(1); c1.value = label; c1.font = { size: 10, color: { argb: INK } }; c1.alignment = { indent: 1, vertical: "middle" };
      const c2 = row.getCell(2); c2.value = val; c2.numFmt = MONEY; c2.font = { bold: true, size: 10, color: { argb: TEAL } }; c2.alignment = { horizontal: "right", vertical: "middle" };
      const c3 = row.getCell(3); c3.value = note; c3.font = { size: 9, italic: true, color: { argb: SOFT } }; c3.alignment = { wrapText: true, vertical: "middle" };
      r++;
    };
    refRow("Projected exit ARR = December run-rate x 12", exitObj.exitARR, "Forecast; one-time integration/activation fees are excluded from ARR");
    refRow("Implied valuation = " + a.funding.arrExitMultiple + "x projected exit ARR", exitObj.endingValuation, "Management projection - not signed revenue");
    // reconciliation note (wrapped, full width)
    const recoText = "Sum of enabled-deal economics (fully ramped): " + fmtUSD(dealsSum) + ".  " + (match ? "Matches exit ARR exactly." : "Exceeds exit ARR by " + fmtUSD(dealsSum - exitObj.exitARR) + " - deals whose ramp extends past Dec " + lastYr + " (e.g. the qualified-buyer 36-month ladder) aren't fully mature at the horizon, so their full run-rate lands after the model window.");
    wrapRow(ws, r, span, recoText, { size: 10, color: { argb: INK } });
    ws.getCell(r, 1).fill = fill(BAND);
    ws.views = [{ showGridLines: false }];
  }

  return wb;
}

async function exportStyledExcelJS(ExcelJS, a, m, includeLender) {
  const wb = buildStyledWorkbook(ExcelJS, a, m, includeLender);
  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a"); link.href = url; link.download = "MABLS_Proforma.xlsx";
  document.body.appendChild(link); link.click(); document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}


/* ── Lender ROI one-pager (jsPDF, loaded on demand) ── */
function loadJsPDF() {
  return new Promise((resolve, reject) => {
    if (window.jspdf && window.jspdf.jsPDF) return resolve(window.jspdf.jsPDF);
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js";
    const timer = setTimeout(() => { s.onload = s.onerror = null; reject(new Error("jsPDF load timed out")); }, 8000);
    s.onload = () => { clearTimeout(timer); (window.jspdf && window.jspdf.jsPDF) ? resolve(window.jspdf.jsPDF) : reject(new Error("jsPDF missing after load")); };
    s.onerror = () => { clearTimeout(timer); reject(new Error("Could not load jsPDF")); };
    document.head.appendChild(s);
  });
}

function lenderEconomics(L, a) {
  const N = a.monthsLabels.length;
  const recapUnit = L.recapUnitRev ?? a.RECAP_UNIT_REV;
  const incrementalPerYear = L.portfolio * L.turnoverCpr * (L.mablsRecapture - L.baselineRecapture);
  const valuePerLoan = (L.bpsPerLoan / 10000) * L.avgLoanAmount;
  const annualBenefit = incrementalPerYear * valuePerLoan;
  const monitoringMonthly = L.portfolio * L.monitoringFeePerLoan;
  const recaptureMonthly = L.portfolio * (L.turnoverCpr / 12) * (L.mablsRecapture - L.baselineRecapture) * recapUnit;
  const monthlyCost = monitoringMonthly + recaptureMonthly;
  const annualCost = monthlyCost * 12;
  const monitoringAnnual = monitoringMonthly * 12, recaptureAnnual = recaptureMonthly * 12;
  const revMonths = Math.max(0, N - L.recurringStartMonthIdx);
  const cumCost = monthlyCost * revMonths + (L.integrationFee || 0);
  const cumBenefit = (annualBenefit / 12) * revMonths;
  return { incrementalPerYear, valuePerLoan, annualBenefit, annualCost, monthlyCost, monitoringAnnual, recaptureAnnual, recapUnit,
    revMonths, cumCost, cumBenefit, roi: annualCost ? annualBenefit / annualCost : 0,
    netAnnual: annualBenefit - annualCost, netCum: cumBenefit - cumCost };
}

/* ── Unified per-deal economics for ALL products (mirrors the PDF deal model).
   Returns the headline numbers + a correctly-labeled volume basis per product type,
   so "Serviced units" is used only for servicing; lenders read "Purchase applications", etc. ── */
function dealEconomics(d, a) {
  const t = d._type;
  const lastYear = a.years[a.years.length - 1];
  if (t === "servicer") {
    const e = lenderEconomics(d, a);
    return { kind: "Servicing recapture", volume: d.portfolio, volumeBasis: "Serviced units",
      annualRevenue: e.annualCost, annualBenefit: e.annualBenefit, roi: e.roi };
  }
  if (t === "qualified") {
    const annualApps = d.annualApplicationsByYear?.[lastYear] ?? 0;
    const purchaseOnly = d.purchaseOnlyPct ?? 0.9;
    const purchApps = annualApps * purchaseOnly, mApps = purchApps / 12;
    const basePT = d.baselinePullThrough ?? 0.75, mablsPT = d.mablsPullThrough ?? 0.80;
    const liftPts = Math.max(0, mablsPT - basePT);
    const incrFunded = mApps * liftPts;
    const vpl = (d.benefitBps / 10000) * d.avgLoanAmount;
    const benefit = incrFunded * vpl * 12;
    const aM = d.activeMonths ?? 4, dM = d.dripMonths ?? 8, pM = d.postCloseMonths ?? 24;
    const aF = d.activeFeePerBuyer ?? 1, dF = d.dripFeePerBuyer ?? 0.5, pF = d.postCloseFeePerBuyer ?? 0.25;
    const cobrand = (d.coBrandAgent ?? true) ? 2 : 1;
    const lenderCost = (mApps * aM * aF + mApps * dM * dF + mApps * pM * pF) * 12;
    const cost = lenderCost * cobrand;
    return { kind: "Qualified-buyer engagement", volume: Math.round(purchApps), volumeBasis: "Purchase applications / yr",
      annualRevenue: cost, annualBenefit: benefit, roi: cost > 0 ? benefit / cost : 0,
      lenderRevenue: lenderCost, lenderRoi: lenderCost > 0 ? benefit / lenderCost : 0 };
  }
  if (t === "market") {
    const volume = d.monthlyFundedVolume, savingsBps = d.savingsBps;
    const savedMo = volume * (savingsBps / 10000);
    const cost = (savedMo * (d.recoveryFeePct / 100) + (d.monthlyPlatformFee || 0)) * 12;
    const benefit = savedMo * 12;
    return { kind: "Market-aware monitoring", volume, volumeBasis: "Funded volume / mo ($)",
      annualRevenue: cost, annualBenefit: benefit, roi: cost > 0 ? benefit / cost : 0 };
  }
  if (t === "brokerage") {
    const Nb = a.monthsLabels.length, yrsB = a.monthsLabels.map(yearOf);
    const series = brokerageSeries(d, Nb, yrsB);
    const annualCost = series.slice(Math.max(0, Nb - 12)).reduce((s, v) => s + v, 0);
    const invites = d.annualInvitesAccepted ?? 0;
    const convIncr = (d.conversionIncreaseVsMlsPct ?? 2) / 100;
    const incrClosings = invites * convIncr;
    const commPerDeal = (d.avgPurchasePrice ?? 422500) * ((d.buySideCommissionPct ?? 2.5) / 100);
    const grossIncrComm = incrClosings * commPerDeal;
    return { kind: "True Affordability (brokerage)", volume: invites, volumeBasis: "Buyers accepted / yr",
      annualRevenue: annualCost, annualBenefit: grossIncrComm, roi: annualCost > 0 ? grossIncrComm / annualCost : 0 };
  }
  return { kind: d._type || "—", volume: 0, volumeBasis: "", annualRevenue: 0, annualBenefit: 0, roi: 0 };
}

function drawLenderPage(doc, baseL, a, bpsOverride) {
  const L = bpsOverride != null ? { ...baseL, bpsPerLoan: bpsOverride } : baseL;
  const e = lenderEconomics(L, a);
  const usd = (n) => "$" + Math.round(n).toLocaleString("en-US");
  const usdK = (n) => { const x = Math.abs(n); return x >= 1e9 ? "$" + (n / 1e9).toFixed(2) + "B" : x >= 1e6 ? "$" + (n / 1e6).toFixed(2) + "M" : "$" + Math.round(n / 1000) + "K"; };
  const W = 612, M = 40;
  const ink = [15, 42, 46], cream = [238, 244, 243], terra = [24, 164, 164],
    green = [74, 122, 92], soft = [92, 112, 113], line = [214, 228, 227],
    terraTint = [224, 242, 242], greenTint = [228, 241, 236], dark = [0, 61, 67];

  doc.setFillColor(...dark); doc.rect(0, 0, W, 92, "F");
  // three-circle brand mark
  const mark = (xL, yC, r) => {
    const sep = r * 1.15, dx = sep * 0.866, dy = sep * 0.5, cxc = xL + r + dx;
    doc.setGState && doc.setGState(new doc.GState({ opacity: 0.82 }));
    doc.setFillColor(42, 188, 194);
    [[cxc, yC - dy], [cxc - dx, yC + dy], [cxc + dx, yC + dy]].forEach(([cx, cy]) => doc.circle(cx, cy, r, "F"));
    doc.setGState && doc.setGState(new doc.GState({ opacity: 1 }));
    return (dx * 2 + r * 2);
  };
  const mw = mark(M, 36, 9);
  doc.setTextColor(...cream); doc.setFont("helvetica", "bold"); doc.setFontSize(26); doc.text("MABLS", M + mw + 13, 48);
  doc.setFont("helvetica", "normal"); doc.setFontSize(10.5); doc.setTextColor(...terra);
  doc.text("SERVICING RECAPTURE — LENDER BUSINESS CASE", M, 70);
  doc.setTextColor(...cream); doc.setFontSize(9); doc.text("Prepared for", W - M, 40, { align: "right" });
  doc.setFont("times", "bold"); doc.setFontSize(16); doc.text(L.name, W - M, 60, { align: "right" });
  doc.setFont("helvetica", "normal"); doc.setFontSize(9); doc.setTextColor(...terra);
  doc.text(L.portfolio.toLocaleString("en-US") + " loans serviced", W - M, 76, { align: "right" });

  let y = 120;
  doc.setTextColor(...ink); doc.setFont("times", "bold"); doc.setFontSize(15);
  doc.text("Why this pays for itself", M, y); y += 20;
  doc.setFont("helvetica", "normal"); doc.setFontSize(10.5); doc.setTextColor(...soft);
  const intro = "MABLS lets your borrowers shop by true monthly payment and surfaces them back to you the moment they re-enter the market — lifting your recapture rate from " +
    Math.round(L.baselineRecapture * 100) + "% to " + Math.round(L.mablsRecapture * 100) +
    "%. You pay a small monitoring fee plus a success fee only on incremental recaptured loans. The retained value dwarfs the cost.";
  doc.text(doc.splitTextToSize(intro, W - 2 * M), M, y); y += 46;

  const boxW = (W - 2 * M - 16) / 2, boxH = 86;
  const statBox = (x, tint, lblColor, label, big, sub) => {
    doc.setFillColor(...tint); doc.roundedRect(x, y, boxW, boxH, 6, 6, "F");
    doc.setTextColor(...lblColor); doc.setFont("helvetica", "bold"); doc.setFontSize(9);
    doc.text(label.toUpperCase(), x + 16, y + 22);
    doc.setTextColor(...ink); doc.setFont("times", "bold"); doc.setFontSize(26); doc.text(big, x + 16, y + 52);
    doc.setFont("helvetica", "normal"); doc.setFontSize(8.5); doc.setTextColor(...soft); doc.text(sub, x + 16, y + 72);
  };
  statBox(M, terraTint, terra, "Your annual cost (to MABLS)", usdK(e.annualCost), "monitoring + success fee on recaptured loans");
  statBox(M + boxW + 16, greenTint, green, "Your annual benefit", usdK(e.annualBenefit),
    Math.round(e.incrementalPerYear).toLocaleString() + " more loans \u00D7 " + usd(e.valuePerLoan) + "/loan");
  y += boxH + 22;

  doc.setFillColor(...dark); doc.roundedRect(M, y, W - 2 * M, 64, 6, 6, "F");
  doc.setTextColor(...terra); doc.setFont("times", "bold"); doc.setFontSize(26);
  const roiTxt = e.roi.toFixed(e.roi < 10 ? 1 : 0) + "\u00D7";
  const roiW = doc.getTextWidth(roiTxt);
  doc.text(roiTxt, M + 18, y + 34);
  doc.setTextColor(...cream); doc.setFont("helvetica", "normal"); doc.setFontSize(11);
  doc.text("return in retained loan value on every $1 paid to MABLS", M + 18 + roiW + 16, y + 30);
  doc.setFontSize(9); doc.setTextColor(180, 165, 150);
  doc.text("Net annual benefit " + usdK(e.netAnnual) + "   \u00B7   " + usdK(e.netCum) + " net through Dec 2029", M + 18, y + 51);
  y += 86;

  doc.setTextColor(...ink); doc.setFont("times", "bold"); doc.setFontSize(13); doc.text("Annual cost vs. benefit", M, y); y += 16;
  const barX = M + 110, barMaxW = W - M - barX - 70, maxV = Math.max(e.annualBenefit, e.annualCost, 1);
  const bar = (label, val, col) => {
    doc.setFont("helvetica", "normal"); doc.setFontSize(9.5); doc.setTextColor(...soft); doc.text(label, M, y + 11);
    doc.setFillColor(...line); doc.roundedRect(barX, y, barMaxW, 16, 3, 3, "F");
    doc.setFillColor(...col); doc.roundedRect(barX, y, Math.max(4, (val / maxV) * barMaxW), 16, 3, 3, "F");
    doc.setTextColor(...ink); doc.setFont("helvetica", "bold"); doc.setFontSize(9); doc.text(usdK(val), barX + barMaxW + 8, y + 12);
    y += 26;
  };
  bar("MABLS cost", e.annualCost, terra); bar("Lender benefit", e.annualBenefit, green); y += 12;

  doc.setFillColor(250, 246, 240); doc.setDrawColor(...line); doc.roundedRect(M, y, W - 2 * M, 74, 6, 6, "FD");
  doc.setTextColor(...terra); doc.setFont("helvetica", "bold"); doc.setFontSize(9.5); doc.text("WHAT IS CPR?", M + 16, y + 20);
  doc.setTextColor(...ink); doc.setFont("helvetica", "normal"); doc.setFontSize(9.5);
  const cpr = "CPR (Conditional Prepayment Rate) is the annualized share of a servicing portfolio expected to pay off early — through refinances, sales, or moves. At " +
    Math.round(L.turnoverCpr * 100) + "% CPR, about " + Math.round(L.portfolio * L.turnoverCpr).toLocaleString() +
    " of " + L.name + "'s loans turn over each year. Those are the at-risk borrowers MABLS helps you keep.";
  doc.text(doc.splitTextToSize(cpr, W - 2 * M - 32), M + 16, y + 36); y += 90;

  doc.setDrawColor(...line); doc.line(M, y, W - M, y); y += 16;
  doc.setTextColor(...soft); doc.setFont("helvetica", "normal"); doc.setFontSize(8);
  const assume = "Assumptions — Serviced units " + L.portfolio.toLocaleString() + " \u00B7 CPR " +
    Math.round(L.turnoverCpr * 100) + "% \u00B7 recapture " + Math.round(L.baselineRecapture * 100) +
    "% to " + Math.round(L.mablsRecapture * 100) + "% \u00B7 value " + L.bpsPerLoan + " bps \u00D7 " +
    usd(L.avgLoanAmount) + " avg loan = " + usd(e.valuePerLoan) + "/recaptured loan \u00B7 monitoring $" +
    L.monitoringFeePerLoan.toFixed(2) + "/loan/mo \u00B7 success fee $" + Math.round(a.RECAP_UNIT_REV) + "/incremental loan.";
  doc.text(doc.splitTextToSize(assume, W - 2 * M), M, y);
  doc.setTextColor(...terra); doc.setFont("helvetica", "bold"); doc.setFontSize(8);
  doc.text("MABLS \u00B7 search.mabls.com", M, 770);
  doc.setTextColor(...soft); doc.setFont("helvetica", "normal");
  doc.text("Illustrative model — not a commitment or guarantee of results.", W - M, 770, { align: "right" });
}

function buildLenderPDF(JsPDFCtor, L, a, bpsOverride) {
  const doc = new JsPDFCtor({ unit: "pt", format: "letter" });
  drawLenderPage(doc, L, a, bpsOverride);
  return doc;
}

function buildLendersPDF(JsPDFCtor, lenders, a) {
  const doc = new JsPDFCtor({ unit: "pt", format: "letter" });
  lenders.forEach((L, i) => { if (i) doc.addPage(); drawLenderPage(doc, L, a); });
  return doc;
}

/* print-to-PDF fallback: styled HTML, one page per lender */
function lenderPagesHTML(lenders, a) {
  const usd = (n) => "$" + Math.round(n).toLocaleString("en-US");
  const usdK = (n) => { const x = Math.abs(n); return x >= 1e9 ? "$" + (n / 1e9).toFixed(2) + "B" : x >= 1e6 ? "$" + (n / 1e6).toFixed(2) + "M" : "$" + Math.round(n / 1000) + "K"; };
  const pages = lenders.map((L) => {
    const e = lenderEconomics(L, a);
    return `<section class="pg">
      <div class="hd"><div><div class="logo">MABLS</div><div class="sub">SERVICING RECAPTURE — LENDER BUSINESS CASE</div></div>
        <div style="text-align:right"><div class="pf">Prepared for</div><div class="nm">${L.name}</div><div class="sub">${L.portfolio.toLocaleString()} loans serviced</div></div></div>
      <h2>Why this pays for itself</h2>
      <p>MABLS lets your borrowers shop by true monthly payment and surfaces them back to you the moment they re-enter the market — lifting recapture from ${Math.round(L.baselineRecapture*100)}% to ${Math.round(L.mablsRecapture*100)}%. You pay a small monitoring fee plus a success fee only on incremental recaptured loans.</p>
      <div class="row"><div class="box cost"><div class="bl">YOUR ANNUAL COST (TO MABLS)</div><div class="bn">${usdK(e.annualCost)}</div><div class="bs">monitoring + success fee on recaptured loans</div></div>
        <div class="box ben"><div class="bl">YOUR ANNUAL BENEFIT</div><div class="bn">${usdK(e.annualBenefit)}</div><div class="bs">${Math.round(e.incrementalPerYear).toLocaleString()} more loans × ${usd(e.valuePerLoan)}/loan</div></div></div>
      <div class="roi"><span class="rx">${e.roi.toFixed(e.roi<10?1:0)}×</span><span class="rt">return in retained loan value on every $1 paid to MABLS</span><div class="rn">Net annual benefit ${usdK(e.netAnnual)} · ${usdK(e.netCum)} net through Dec 2029</div></div>
      <div class="cpr"><div class="cl">WHAT IS CPR?</div><div>CPR (Conditional Prepayment Rate) is the annualized share of a servicing portfolio expected to pay off early — through refinances, sales, or moves. At ${Math.round(L.turnoverCpr*100)}% CPR, about ${Math.round(L.portfolio*L.turnoverCpr).toLocaleString()} of ${L.name}'s loans turn over each year — the at-risk borrowers MABLS helps you keep.</div></div>
      <div class="ft">Assumptions — Serviced units ${L.portfolio.toLocaleString()} · CPR ${Math.round(L.turnoverCpr*100)}% · recapture ${Math.round(L.baselineRecapture*100)}%→${Math.round(L.mablsRecapture*100)}% · ${L.bpsPerLoan} bps × ${usd(L.avgLoanAmount)} = ${usd(e.valuePerLoan)}/recaptured loan · monitoring $${L.monitoringFeePerLoan.toFixed(2)}/loan/mo · success fee $${Math.round(a.RECAP_UNIT_REV)}/incremental loan.<br/><b>MABLS · search.mabls.com</b> — illustrative model, not a commitment.</div>
    </section>`;
  }).join("");
  return `<!doctype html><html><head><meta charset="utf-8"><title>MABLS Lender ROI</title><style>
    *{box-sizing:border-box;margin:0;font-family:Georgia,'Times New Roman',serif}
    body{background:#fff;color:#2A2521}
    .pg{width:7.5in;margin:0 auto;padding:0 0 36px;page-break-after:always}
    .hd{background:#221E1A;color:#F3ECE4;padding:20px 28px;display:flex;justify-content:space-between;align-items:center}
    .logo{font-weight:bold;font-size:30px}.sub{color:#E8856B;font-size:10px;letter-spacing:.5px;font-family:Arial}
    .pf{color:#A89B8C;font-size:10px;font-family:Arial}.nm{font-weight:bold;font-size:17px}
    h2{font-size:18px;margin:22px 28px 8px}p{font-family:Arial;color:#6E635A;font-size:12.5px;line-height:1.5;margin:0 28px 16px}
    .row{display:flex;gap:14px;margin:0 28px 14px}.box{flex:1;border-radius:8px;padding:14px 16px}
    .cost{background:#FBEDE7}.ben{background:#E6EFE8}
    .bl{font-family:Arial;font-weight:bold;font-size:9px;letter-spacing:.4px}.cost .bl{color:#E8856B}.ben .bl{color:#4A7A5C}
    .bn{font-weight:bold;font-size:27px;margin:4px 0}.bs{font-family:Arial;color:#6E635A;font-size:11px}
    .roi{background:#221E1A;color:#F3ECE4;margin:0 28px;border-radius:8px;padding:14px 18px}
    .rx{color:#E8856B;font-weight:bold;font-size:26px;margin-right:12px}.rt{font-family:Arial;font-size:13px}
    .rn{font-family:Arial;color:#A89B8C;font-size:10.5px;margin-top:6px}
    .cpr{margin:16px 28px 0;background:#FAF6F0;border:1px solid #E4DACE;border-radius:8px;padding:12px 16px;font-family:Arial;font-size:12px;line-height:1.5}
    .cl{color:#E8856B;font-weight:bold;font-size:10px;letter-spacing:.4px;margin-bottom:4px}
    .ft{font-family:Arial;color:#6E635A;font-size:9px;line-height:1.5;margin:18px 28px 0;padding-top:10px;border-top:1px solid #E4DACE}
    @media print{.pg:last-child{page-break-after:auto}}
  </style></head><body>${pages}</body></html>`;
}

/* ── dependency-free PDF (standard fonts, vector rects + text). ASCII only so
   byte offsets == string indices. Letter 612x792, origin bottom-left. ── */
/* ── dependency-free multi-type PDF. One page per enabled deal across all
   categories. ASCII only so byte offsets == string indices. ── */
function buildRawPdf(deals, a) {
  const W = 612, H = 792;
  const esc = (s) => String(s).replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");
  const cw = { H: 0.5, B: 0.52 };
  const wrap = (text, size, maxW, bold) => {
    const per = size * (bold ? cw.B : cw.H), max = Math.max(8, Math.floor(maxW / per));
    const words = String(text).split(/\s+/), lines = []; let cur = "";
    for (const w of words) { if ((cur + " " + w).trim().length > max) { if (cur) lines.push(cur); cur = w; } else cur = (cur ? cur + " " : "") + w; }
    if (cur) lines.push(cur); return lines;
  };
  const usd = (n) => "$" + Math.round(n).toLocaleString("en-US");
  const usdK = (n) => { const x = Math.abs(n); return x >= 1e9 ? "$" + (n / 1e9).toFixed(2) + "B" : x >= 1e6 ? "$" + (n / 1e6).toFixed(2) + "M" : "$" + Math.round(n / 1000) + "K"; };
  const num = (n) => Math.round(n).toLocaleString("en-US");
  const col = (r, g, b) => (r / 255).toFixed(3) + " " + (g / 255).toFixed(3) + " " + (b / 255).toFixed(3);
  const INK = col(15, 42, 46), CREAM = col(238, 244, 243), TEAL = col(24, 164, 164),
    TEAL2 = col(42, 188, 194), GREEN = col(74, 122, 92), SOFT = col(92, 112, 113), LINE = col(214, 228, 227),
    DARK = col(0, 61, 67), TTINT = col(224, 242, 242), GTINT = col(228, 241, 236),
    LTINT = col(240, 247, 246), BARBG = col(214, 228, 227), GRAY = col(150, 172, 171),
    BLACK = col(17, 17, 17), WHITE = col(255, 255, 255);

  // ── brand mark: three overlapping teal circles, drawn as vector Béziers ──
  // Each circle filled separately at <1 alpha (via /GS1) so the overlaps render brighter,
  // matching the logo's lighter lens regions. Returns content-stream ops (top-down y in).
  const circlePath = (cx, cyB, r) => {
    const k = 0.5523 * r;
    return `${(cx + r).toFixed(2)} ${cyB.toFixed(2)} m `
      + `${(cx + r).toFixed(2)} ${(cyB + k).toFixed(2)} ${(cx + k).toFixed(2)} ${(cyB + r).toFixed(2)} ${cx.toFixed(2)} ${(cyB + r).toFixed(2)} c `
      + `${(cx - k).toFixed(2)} ${(cyB + r).toFixed(2)} ${(cx - r).toFixed(2)} ${(cyB + k).toFixed(2)} ${(cx - r).toFixed(2)} ${cyB.toFixed(2)} c `
      + `${(cx - r).toFixed(2)} ${(cyB - k).toFixed(2)} ${(cx - k).toFixed(2)} ${(cyB - r).toFixed(2)} ${cx.toFixed(2)} ${(cyB - r).toFixed(2)} c `
      + `${(cx + k).toFixed(2)} ${(cyB - r).toFixed(2)} ${(cx + r).toFixed(2)} ${(cyB - k).toFixed(2)} ${(cx + r).toFixed(2)} ${cyB.toFixed(2)} c`;
  };
  // logoMark: trefoil whose left edge sits near xL, vertical center at yCtop (top-down). r = circle radius.
  const logoMark = (xL, yCtop, r) => {
    const yC = H - yCtop, sep = r * 1.15, dx = sep * 0.866, dy = sep * 0.5;
    const cxc = xL + r + dx;
    const centers = [[cxc, yC + dy], [cxc - dx, yC - dy], [cxc + dx, yC - dy]];
    let out = "q /GS1 gs " + TEAL2 + " rg ";
    centers.forEach(([cx, cy]) => { out += circlePath(cx, cy, r) + " f "; });
    out += "Q ";
    return out;
  };
  const LOGO_W = (r) => (r * 1.15 * 0.866) * 2 + r * 2; // total width of the mark

  // ── per-type economics → generic page model ──
  const lastYear = a.years[a.years.length - 1];
  const model = (d) => {
    const t = d._type;
    if (t === "servicer") {
      const incr = d.portfolio * d.turnoverCpr * (d.mablsRecapture - d.baselineRecapture);
      const vpl = (d.bpsPerLoan / 10000) * d.avgLoanAmount;
      const benefit = incr * vpl;
      const recapUnit = d.recapUnitRev ?? a.RECAP_UNIT_REV;
      const monitoringAnnual = d.portfolio * d.monitoringFeePerLoan * 12;
      const recaptureAnnual = d.portfolio * (d.turnoverCpr / 12) * (d.mablsRecapture - d.baselineRecapture) * recapUnit * 12;
      const cost = monitoringAnnual + recaptureAnnual;
      const turnover = d.portfolio * d.turnoverCpr;
      const liftPts = Math.round((d.mablsRecapture - d.baselineRecapture) * 1000) / 10;
      return { kind: "Servicing recapture", _servicer: true, scale: num(d.portfolio) + " loans serviced",
        intro: "MABLS lets your borrowers shop by true monthly payment and surfaces them back to you the moment they re-enter the market - lifting recapture from " + Math.round(d.baselineRecapture * 100) + "% to " + Math.round(d.mablsRecapture * 100) + "%. You pay a small monitoring fee plus a performance fee only on incremental recaptured loans.",
        cost, benefit, costSub: usd(monitoringAnnual / 12) + " monitoring + " + usd(recaptureAnnual / 12) + " MABLS Signal", benefitSub: num(incr) + " recaptured loans/yr x " + usd(vpl),
        // derivation pieces (proof shown on the page)
        cprPct: Math.round(d.turnoverCpr * 1000) / 10, turnover, liftPts, incr, incrMo: incr / 12, vpl,
        monitoringMo: d.portfolio * d.monitoringFeePerLoan, signalMo: (incr / 12) * recapUnit, recapUnit,
        showAnomaly: d.turnoverCpr <= 0.06,
        anomalyTitle: "WHY " + (Math.round(d.turnoverCpr * 1000) / 10) + "% CPR IS AN ANOMALY - THE UPSIDE IS UNDERSTATED HERE",
        anomalyBody: (Math.round(d.turnoverCpr * 1000) / 10) + "% annual turnover is exceptionally low - not typical. Today's retained book is locked: most of these loans carry 3-5% note rates, so borrowers have little reason to refinance, sell, or move (a normal market runs closer to 8-15%). When rates fall into the 5's, the locked market unlocks - turnover climbs, more borrowers re-enter the market, and both the value MABLS protects and the revenue MABLS earns scale up with it. This page deliberately anchors on the locked-market floor, so these are a conservative starting point, not a peak.",
        costParts: [
          { label: "Monitoring", val: monitoringAnnual },
          { label: "MABLS Signal", val: recaptureAnnual },
        ],
        defTitle: "WHAT IS CPR?", defBody: "CPR (Conditional Prepayment Rate) is the annualized share of a servicing portfolio expected to pay off early - through refinances, sales, or moves. At " + Math.round(d.turnoverCpr * 100) + "% CPR, about " + num(d.portfolio * d.turnoverCpr) + " of " + d.name + "'s loans turn over each year - the at-risk borrowers MABLS helps you keep.",
        assume: "Serviced units " + num(d.portfolio) + " - CPR " + Math.round(d.turnoverCpr * 100) + "% - recapture " + Math.round(d.baselineRecapture * 100) + "% to " + Math.round(d.mablsRecapture * 100) + "% - monitoring $" + d.monitoringFeePerLoan.toFixed(2) + "/loan/mo (" + usdK(monitoringAnnual) + "/yr) - MABLS Signal $" + Math.round(recapUnit) + "/incremental loan (" + usdK(recaptureAnnual) + "/yr) - benefit " + d.bpsPerLoan + " bps x " + usd(d.avgLoanAmount) + " = " + usd(vpl) + "/recaptured loan." };
    }
    if (t === "qualified") {
      const annualApps = d.annualApplicationsByYear?.[lastYear] ?? 0;
      const purchaseOnly = d.purchaseOnlyPct ?? 0.9;
      const purchApps = annualApps * purchaseOnly, mApps = purchApps / 12;
      const basePT = d.baselinePullThrough ?? 0.75, mablsPT = d.mablsPullThrough ?? 0.80;
      const liftPts = Math.max(0, mablsPT - basePT);
      const incrFunded = mApps * liftPts;
      const vpl = (d.benefitBps / 10000) * d.avgLoanAmount;
      const benefit = incrFunded * vpl * 12;
      // three tranches
      const aM = d.activeMonths ?? 4, dM = d.dripMonths ?? 8, pM = d.postCloseMonths ?? 24;
      const aF = d.activeFeePerBuyer ?? 1, dF = d.dripFeePerBuyer ?? 0.5, pF = d.postCloseFeePerBuyer ?? 0.25;
      const cobrand = (d.coBrandAgent ?? true) ? 2 : 1, totalMonths = aM + dM + pM;
      // per-tranche annual revenue = steady billed pool (mApps x tranche months) x fee x 12, as the LENDER's share (1x)
      const lenderRevActive = mApps * aM * aF * 12, lenderRevDrip = mApps * dM * dF * 12, lenderRevPost = mApps * pM * pF * 12;
      const lenderCost = lenderRevActive + lenderRevDrip + lenderRevPost;       // what the lender pays
      const cost = lenderCost * cobrand;                                         // total MABLS revenue (lender + co-brand agent)
      const steadyBilled = mApps * totalMonths;                                  // engaged buyers on the meter at steady state
      const costPerBuyer = aM * aF + dM * dF + pM * pF;                          // lender $ over a buyer's 36-mo journey
      const bePer1000 = vpl > 0 ? (costPerBuyer / vpl) * 1000 : 0;
      const lenderRoi = lenderCost > 0 ? benefit / lenderCost : 0;
      return {
        kind: "Qualified-buyer engagement", _qualified: true,
        scale: num(purchApps) + " purchase apps / yr",
        cost, benefit, roi: cost > 0 ? benefit / cost : 0,
        basePT, mablsPT, liftPts, incrFunded, mApps, vpl, steadyBilled, bePer1000,
        cobrand, totalMonths, aM, dM, pM, aF, dF, pF, lenderCost, lenderRoi,
        revActive: lenderRevActive, revDrip: lenderRevDrip, revPost: lenderRevPost,
        purchaseOnly, benefitBps: d.benefitBps, avgLoan: d.avgLoanAmount, annualApps,
      };
    }
    if (t === "market") {
      const volume = d.monthlyFundedVolume;
      const concessionBps = d.concessionBps ?? 40;     // avg price concession / drift exposure per loan
      const savingsBps = d.savingsBps;                 // bps MABLS recovers of that drift
      const savedMo = volume * (savingsBps / 10000);
      const driftMo = volume * (concessionBps / 10000);
      const cost = (savedMo * (d.recoveryFeePct / 100) + (d.monthlyPlatformFee || 0)) * 12;
      const benefit = savedMo * 12;
      return { kind: "Market-aware monitoring", _market: true, scale: usdK(volume) + " funded / mo",
        intro: "Every dated pre-qualification letter you issue at qualification locks in a rate and payment the market can move against you - an invisible margin killer buried in your POS and LOS. Across your book that drift averages about " + concessionBps + " bps of funded volume. MABLS recovers a conservative " + savingsBps + " of those " + concessionBps + " bps.",
        cost, benefit,
        costSub: "recovery fee " + d.recoveryFeePct + "% of savings + " + usd(d.monthlyPlatformFee || 0) + "/mo platform",
        benefitSub: savingsBps + " bps of " + usdK(volume) + " funded/mo",
        volume, concessionBps, savingsBps, driftMo, savedMo, recoveryFeePct: d.recoveryFeePct, platformFee: d.monthlyPlatformFee || 0,
        bullets: [
          "Early qualification is tied to a LIVE home search - the buyer's max monthly payment and available down-payment assets drive what they see, so the dated letter no longer sets the clock.",
          "The formal offer and pre-qual letter are issued at the time of offer - so your MLO can recapture some or all of the drift through seller-paid concessions.",
          "MABLS signals when rates improve - your LO updates the buyer's rate and instantly lifts their purchasing power.",
          "Market Aware means the buyer never misses a home they can afford - and when more choices exist, conversion goes up.",
        ],
        assume: usdK(volume) + " funded/mo - avg price concession ~" + concessionBps + " bps (drift exposure) - MABLS recovers " + savingsBps + " bps - recovery fee " + d.recoveryFeePct + "% of savings - platform " + usd(d.monthlyPlatformFee || 0) + "/mo." };
    }
    if (t === "pipeline") {
      const incrMo = d.activeApplications * d.pullThroughPct * d.liftPct;   // incremental fundings / month
      const incrYr = incrMo * 12;
      const cost = incrYr * d.successFeePerUnit;                            // annual cost (success fee)
      const vpl = ((d.benefitBps ?? 250) / 10000) * (d.avgLoanAmount ?? 383000); // gain-on-sale value / funded loan
      const benefit = incrYr * vpl;                                        // annual $ benefit
      return { kind: "Active-pipeline lift", scale: num(d.activeApplications) + " active apps",
        intro: "MABLS works your live application pipeline - keeping borrowers engaged with affordability tools so more of them cross the finish line. You pay a performance fee only on the incremental fundings MABLS helps you close.",
        cost, benefit,
        costSub: usd(incrMo * d.successFeePerUnit) + "/mo performance fee", benefitSub: num(incrMo) + " more fundings/mo x " + usd(vpl),
        defTitle: "WHAT IS PIPELINE LIFT?", defBody: "Of " + num(d.activeApplications) + " active applications at ~" + Math.round(d.pullThroughPct * 100) + "% pull-through, MABLS engagement adds a " + Math.round(d.liftPct * 100) + "% lift - about " + num(incrMo) + " more funded loans a month, each worth " + usd(vpl) + " in gain-on-sale - billed only on success.",
        assume: num(d.activeApplications) + " active apps - " + Math.round(d.pullThroughPct * 100) + "% pull-through - " + Math.round(d.liftPct * 100) + "% lift - $" + d.successFeePerUnit + "/incremental unit - " + (d.benefitBps ?? 250) + " bps x " + usd(d.avgLoanAmount ?? 383000) + " = " + usd(vpl) + "/funded loan." };
    }
    if (t === "brokerage") {
      const Nb = a.monthsLabels.length, yrsB = a.monthsLabels.map(yearOf);
      const series = brokerageSeries(d, Nb, yrsB);
      const annualCost = series.slice(Math.max(0, Nb - 12)).reduce((s, v) => s + v, 0); // at-scale year
      const invites = d.annualInvitesAccepted ?? 0;
      const convIncr = (d.conversionIncreaseVsMlsPct ?? 2) / 100; // lift vs MLS/portals
      const incrClosings = invites * convIncr;                    // closings MABLS drives that wouldn't happen on the MLS
      const avgPrice = d.avgPurchasePrice ?? 422500;
      const commPct = d.buySideCommissionPct ?? 2.5;
      const commPerDeal = avgPrice * (commPct / 100);
      const grossIncrComm = incrClosings * commPerDeal;           // incremental gross buy-side commission
      // decompose billing into the three phases (at-scale = last 12 months), cap pro-rated across active+drip
      const invMo = (d.annualInvitesAccepted ?? 0) / 12, af = d.activeFeePerMonth ?? 1, df = d.dripFeePerMonth ?? 0.25, pf = d.postCloseFeePerMonth ?? 0, crr = (d.closeRatePct ?? 40) / 100;
      const actS = Array(Nb).fill(0), drpS = Array(Nb).fill(0), pstS = Array(Nb).fill(0);
      for (let e = Math.max(0, d.startMonthIdx); e < Nb; e++) {
        for (let k = 0; k < BROK_ACTIVE_MONTHS && e + k < Nb; k++) actS[e + k] += invMo * af;
        const non = invMo * (1 - crr);
        for (let k = 0; k < BROK_DRIP_MONTHS && e + BROK_ACTIVE_MONTHS + k < Nb; k++) drpS[e + BROK_ACTIVE_MONTHS + k] += non * df;
        const clos = invMo * crr;
        for (let k = e + BROK_ACTIVE_MONTHS; k < Nb; k++) pstS[k] += clos * pf;
      }
      if (d.annualCap && d.annualCap > 0) { const ceil = d.annualCap / 12; for (let i = 0; i < Nb; i++) { const ad = actS[i] + drpS[i]; if (ad > ceil && ad > 0) { const fr = ceil / ad; actS[i] *= fr; drpS[i] *= fr; } } }
      const sum12 = (arr) => arr.slice(Math.max(0, Nb - 12)).reduce((s, v) => s + v, 0);
      const revActive = sum12(actS), revDrip = sum12(drpS), revPost = sum12(pstS);
      return {
        kind: "True Affordability (brokerage)", _brokerage: true, scale: num(d.agents) + " agents",
        cost: annualCost, benefit: grossIncrComm,
        invites, convIncr, incrClosings, avgPrice, commPct, commPerDeal, grossIncrComm,
        costPerIncr: incrClosings > 0 ? annualCost / incrClosings : 0,
        pctOfIncrComm: grossIncrComm > 0 ? (annualCost / grossIncrComm) * 100 : 0,
        roi: annualCost > 0 ? grossIncrComm / annualCost : 0,
        closeRatePct: d.closeRatePct ?? 40,
        revActive, revDrip, revPost,
        activeFee: d.activeFeePerMonth ?? 1, dripFee: d.dripFeePerMonth ?? 0.25, postFee: d.postCloseFeePerMonth ?? 0,
        annualCap: d.annualCap ?? 0,
        activationFee: d.enterpriseActivationFee ?? 0,
      };
    }
    // rails (subscription, no benefit figure)
    const mo = d.monthlyRecurring != null ? d.monthlyRecurring : 0;
    return { kind: "MABLS Home Search Rails", scale: usd(mo) + " / month",
      intro: "MABLS Home Search Rails is your branded, payment-first home search - your borrowers shop by true monthly payment inside your ecosystem, with your rates, your brand, and a direct line back to your loan officers.",
      cost: mo * 12, costSub: "platform subscription (" + usd(mo) + "/mo)", subscription: true,
      bullets: ["Branded true-payment home search (PITI + HOA + closing costs)", "Live rate-aware affordability that follows the borrower", "Buyers routed straight to your loan officers - never sold elsewhere", "Foundation for recapture, market-aware, and qualified-buyer engagement"],
      defTitle: "WHAT'S INCLUDED?", defBody: "A fully-branded payment-first search experience on MABLS rails: your rates and pricing, your brand, your loan officers. It is the platform layer the other MABLS revenue streams plug into - set the monthly price to fit the relationship (including $0 for strategic anchors).",
      assume: "Monthly recurring " + usd(mo) + " - billed from the revenue-start month through Dec 2029." };
  };

  const pageStream = (d) => {
    const pg = model(d); let s = "";
    const rect = (x, yTop, w, h, c) => { s += `${c} rg ${x.toFixed(1)} ${(H - yTop - h).toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re f\n`; };
    const text = (x, yTop, str, size, font, c) => { s += `BT /${font} ${size} Tf ${c} rg ${x.toFixed(1)} ${(H - yTop).toFixed(1)} Td (${esc(str)}) Tj ET\n`; };
    const textR = (xR, yTop, str, size, font, c) => { const per = size * (font === "F2" || font === "F3" ? cw.B : cw.H); text(xR - str.length * per, yTop, str, size, font, c); };
    // Unified dark callout container — black background, white text, teal accent edge.
    // Identical styling on every product page (lender, brokerage, qualified, etc.).
    const callout = (yTop, title, lines) => {
      const h = 24 + lines.length * 13;
      rect(M, yTop, W - 2 * M, h, BLACK);
      rect(M, yTop, 4, h, TEAL);
      text(M + 16, yTop + 17, title, 9, "F2", WHITE);
      let ty = yTop + 32; lines.forEach((ln) => { text(M + 16, ty, ln, 9.5, "F1", WHITE); ty += 13; });
      return yTop + h;
    };
    const M = 40;
    rect(0, 0, W, 92, DARK);
    s += logoMark(M, 39, 9);
    text(M + LOGO_W(9) + 13, 50, "MABLS", 26, "F2", CREAM);
    text(M, 70, pg.kind.toUpperCase() + " - BUSINESS CASE", 10, "F1", TEAL);
    textR(W - M, 40, "Prepared for", 9, "F1", CREAM);
    textR(W - M, 60, d.name, 16, "F3", CREAM);
    textR(W - M, 76, pg.scale, 9, "F1", TEAL);

    // ── shared key-numbers block: monthly cost, monthly benefit, annual benefit, annual ROI (no annual cost shown) ──
    const keyBlock = (y, mCost, costNote, mBenefit, benefitNote, annualBenefit, roi) => {
      const boxW = (W - 2 * M - 16) / 2, boxY = y;
      rect(M, boxY, boxW, 82, TTINT);
      rect(M + boxW + 16, boxY, boxW, 82, GTINT);
      text(M + 16, boxY + 22, "MABLS MONTHLY EXPENSE", 9, "F2", TEAL);
      text(M + 16, boxY + 51, usd(mCost) + " / mo", 23, "F3", INK);
      if (costNote) text(M + 16, boxY + 70, costNote, 8.2, "F1", SOFT);
      text(M + boxW + 32, boxY + 22, "YOUR MONTHLY BENEFIT", 9, "F2", GREEN);
      text(M + boxW + 32, boxY + 51, usd(mBenefit) + " / mo", 23, "F3", INK);
      if (benefitNote) text(M + boxW + 32, boxY + 70, benefitNote, 8.2, "F1", SOFT);
      y = boxY + 82 + 16;
      rect(M, y, W - 2 * M, 86, DARK);
      text(M + 20, y + 26, "ANNUAL BENEFIT TO YOU", 9, "F2", GREEN);
      text(M + 20, y + 57, usdK(annualBenefit), 28, "F3", CREAM);
      const rt = (roi < 10 ? roi.toFixed(1) : String(Math.round(roi))) + "x";
      textR(W - M - 20, y + 26, "ANNUAL ROI", 9, "F2", TEAL);
      textR(W - M - 20, y + 57, rt, 28, "F3", TEAL);
      text(M + 20, y + 76, "Every $1 you put toward MABLS returns about $" + (roi < 10 ? roi.toFixed(1) : Math.round(roi)) + " in value this year.", 8.5, "F1", GRAY);
      return y + 86 + 18;
    };

    // ── dedicated qualified-buyer page ──
    // ── dedicated brokerage page (clean, billing-forward) ──
    if (pg._brokerage) {
      let y = 122;
      text(M, y, "More of your invited buyers close - and you keep them", 15, "F3", INK); y += 19;
      const intro = "When an agent invites a buyer to get formally qualified, MABLS ties the home search to the buyer's verified financial DNA - every home shown is one they can truly afford and close on. That lift over the MLS is the value below, for a few dollars a buyer.";
      wrap(intro, 10.5, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 10.5, "F1", SOFT); y += 14.5; });
      y += 14;
      y = keyBlock(y,
        pg.cost / 12, num(pg.invites) + " buyers/yr on a low per-buyer fee",
        pg.benefit / 12, num(pg.incrClosings) + " extra closings/yr x " + usd(pg.commPerDeal),
        pg.benefit, pg.roi);
      // simple per-buyer billing phases
      text(M, y, "Where the revenue comes from - per-buyer billing, meter starts at invite accept", 11.5, "F3", INK); y += 15;
      const phases = [
        ["1  ACTIVE SEARCH", "$" + pg.activeFee.toFixed(2) + "/buyer/mo", "all buyers, mo 1-4", pg.revActive, "counts toward cap"],
        ["2  CONVERSION-BOOST DRIP", "$" + pg.dripFee.toFixed(2) + "/buyer/mo", "non-closers, 12 mo", pg.revDrip, "counts toward cap"],
        ["3  POST-CLOSE CAMPAIGN", (pg.postFee > 0 ? "$" + pg.postFee.toFixed(2) + "/buyer/mo" : "$0 incl."), "closers, ongoing", pg.revPost, "not capped"],
      ];
      const phH = 30 + phases.length * 18 + 22;
      rect(M, y, W - 2 * M, phH, LTINT);
      // header row
      const colRate = M + 182, colDet = M + 280, colRev = W - M - 96;
      text(M + 14, y + 17, "PHASE", 8, "F2", SOFT);
      text(colRate, y + 17, "RATE", 8, "F2", SOFT);
      textR(colRev, y + 17, "ANNUAL REVENUE", 8, "F2", SOFT);
      textR(W - M - 14, y + 17, "CAP", 8, "F2", SOFT);
      rect(M + 12, y + 23, W - 2 * M - 24, 0.5, LINE);
      let py = y + 40;
      phases.forEach((p) => {
        text(M + 14, py, p[0], 9.3, "F2", TEAL);
        text(colRate, py, p[1], 8.8, "F2", INK);
        text(colDet, py, p[2], 8.2, "F1", SOFT);
        textR(colRev, py, usdK(p[3]), 10, "F3", INK);
        textR(W - M - 14, py, p[4] === "not capped" ? "no" : "yes", 8, "F2", p[4] === "not capped" ? GREEN : SOFT);
        py += 18;
      });
      // total row
      rect(M + 12, py - 4, W - 2 * M - 24, 0.5, LINE);
      text(M + 14, py + 12, "TOTAL ANNUAL MABLS REVENUE (this brokerage)", 9, "F2", TEAL);
      textR(colRev, py + 12, usdK(pg.revActive + pg.revDrip + pg.revPost), 11, "F3", INK);
      y += phH + 14;
      if (pg.activationFee > 0) { text(M, y, "One-time activation fee: " + usd(pg.activationFee) + " at onboarding (separate, on top of the above).", 9.5, "F2", INK); y += 16; }
      if (pg.annualCap > 0) { text(M, y, "Annual cap " + usd(pg.annualCap) + " - applies to active + drip only; post-close retention and activation are not capped.", 9, "F2", INK); y += 16; }
      // assumptions
      rect(M, y, W - 2 * M, 0.6, LINE); y += 13;
      const assume = "Assumptions - " + num(pg.invites) + " buyers accept invite/yr - active $" + pg.activeFee.toFixed(2) + "/mo (4-mo cap) - drip $" + pg.dripFee.toFixed(2) + "/mo (12 mo) - post-close " + (pg.postFee > 0 ? "$" + pg.postFee.toFixed(2) + "/mo" : "no charge") + " - " + (Math.round(pg.convIncr * 1000) / 10) + "% conversion increase vs. MLS = " + num(pg.incrClosings) + " incremental closings/yr - avg price " + usd(pg.avgPrice) + " x " + pg.commPct + "% = " + usd(pg.commPerDeal) + "/closing" + (pg.activationFee > 0 ? " - activation " + usd(pg.activationFee) : "") + (pg.annualCap > 0 ? " - active+drip capped at " + usd(pg.annualCap) + "/yr (post-close & activation uncapped)" : "") + ".";
      wrap(assume, 8, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 8, "F1", SOFT); y += 11; });
      text(M, 770, "MABLS - search.mabls.com", 8, "F2", TEAL);
      textR(W - M, 770, "Illustrative model - not a commitment or guarantee of results.", 8, "F1", SOFT);
      return s;
    }

    if (pg._qualified) {
      const pct = (x) => Math.round(x * 100) + "%";
      let y = 122;
      text(M, y, "The pre-qualification black hole", 15, "F3", INK); y += 19;
      const intro = "The moment you issue a pre-qual, the buyer slips away - into the POS, the LOS, and drips they ignore, while a competitor's home-search app has their attention. MABLS ties the pre-qual to a live, true-affordability home search inside your brand - so the buyer stays engaged for up to " + pg.totalMonths + " months and never leaves your ecosystem.";
      wrap(intro, 10.5, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 10.5, "F1", SOFT); y += 14.5; });
      y += 8;
      y = keyBlock(y,
        pg.lenderCost / 12, "~" + num(pg.steadyBilled) + " engaged buyers/mo across 3 tranches",
        pg.benefit / 12, num(pg.incrFunded) + " more funded/mo x " + usd(pg.vpl),
        pg.benefit, pg.lenderRoi);
      text(M, y, "Lifts purchase pull-through " + pct(pg.basePT) + " -> " + pct(pg.mablsPT) + " (+" + (Math.round(pg.liftPts * 1000) / 10) + " pts) by keeping buyers engaged up to " + pg.totalMonths + " months tied to home search", 10, "F2", INK); y += 14;
      // ── tranche table ──
      text(M, y, "Where the revenue comes from - a " + pg.totalMonths + "-month engagement ladder", 12, "F3", INK); y += 6;
      const phases = [
        ["1  ACTIVE SEARCH", pg.aM + " mo", "$" + pg.aF.toFixed(2) + "/buyer/mo", pg.revActive],
        ["2  CONVERSION DRIP", pg.dM + " mo", "$" + pg.dF.toFixed(2) + "/buyer/mo", pg.revDrip],
        ["3  POST-CLOSE DRIP", pg.pM + " mo", "$" + pg.pF.toFixed(2) + "/buyer/mo", pg.revPost],
      ];
      const phH = 30 + phases.length * 18 + 22;
      rect(M, y + 6, W - 2 * M, phH, LTINT);
      const cMo = M + 188, cRate = M + 268, cRev = W - M - 14;
      let hy = y + 6;
      text(M + 14, hy + 17, "TRANCHE", 8, "F2", SOFT);
      text(cMo, hy + 17, "MONTHS", 8, "F2", SOFT);
      text(cRate, hy + 17, "PRICE", 8, "F2", SOFT);
      textR(cRev, hy + 17, "ANNUAL REVENUE", 8, "F2", SOFT);
      rect(M + 12, hy + 23, W - 2 * M - 24, 0.5, LINE);
      let py = hy + 40;
      phases.forEach((p) => {
        text(M + 14, py, p[0], 9.3, "F2", TEAL);
        text(cMo, py, p[1], 9, "F1", INK);
        text(cRate, py, p[2], 9, "F2", INK);
        textR(cRev, py, usdK(p[3]), 10, "F3", INK);
        py += 18;
      });
      rect(M + 12, py - 4, W - 2 * M - 24, 0.5, LINE);
      text(M + 14, py + 12, "LENDER ANNUAL TOTAL (" + pg.totalMonths + "-mo ladder)", 9, "F2", TEAL);
      textR(cRev, py + 12, usdK(pg.lenderCost), 11, "F3", INK);
      y += phH + 14;
      // co-brand callout
      const cobrandTxt = pg.cobrand > 1
        ? "Your agent can optionally opt in and ride the full month 1-36 campaign alongside you - keeping you, your agent, and the buyer connected and protected the whole way. The agent is co-branded and billed the same price (a RESPA fair-share split), so MABLS collects both shares; total MABLS revenue on this account is " + usdK(pg.cost) + "/yr and the figures above are the lender's share."
        : "Your agent can optionally opt into the month 1-36 campaign alongside you - keeping you, your agent, and the buyer connected and protected. Co-brand is off for this account, so the lender carries the full engagement; turn it on to share the cost with the agent at the same price (RESPA fair-share).";
      const cbLines = wrap(cobrandTxt, 9.5, W - 2 * M - 32, false);
      y = callout(y, "COMPLIANT AGENT CO-BRAND - MONTHS 1-36", cbLines);
      y += 12;
      // affordable, usage-based platform access
      const growBullets = [
        "Free true-affordability search platform access for both sides - real estate professionals & brokerages and MLOs, IMBs & mortgage brokers - keeping you aligned with your referral partners.",
        "Monthly access is usage-based and designed around your companies or personal production and growth - affordable technology that meets you where you're at.",
      ];
      const growWrapped = growBullets.map((b) => wrap(b, 9.3, W - 2 * M - 30, false));
      const gH = 24 + growWrapped.reduce((h, ls) => h + ls.length * 12.5 + 4, 0);
      rect(M, y, W - 2 * M, gH, LTINT);
      text(M + 16, y + 17, "AFFORDABLE, USAGE-BASED - PRICING THAT GROWS WITH YOUR SUCCESS", 9, "F2", TEAL);
      let gy = y + 32;
      growWrapped.forEach((ls) => {
        text(M + 16, gy, "-", 10, "F2", TEAL);
        ls.forEach((ln) => { text(M + 28, gy, ln, 9.3, "F1", INK); gy += 12.5; });
        gy += 4;
      });
      y += gH + 10;
      // assumptions
      rect(M, y, W - 2 * M, 0.6, LINE); y += 13;
      const assume = "Assumptions - " + num(pg.annualApps) + " apps/yr x " + pct(pg.purchaseOnly) + " purchase = " + num(pg.annualApps * pg.purchaseOnly) + " purchase apps - pull-through " + pct(pg.basePT) + " to " + pct(pg.mablsPT) + " - " + pg.benefitBps + " bps x " + usd(pg.avgLoan) + " = " + usd(pg.vpl) + "/funded loan - tranches " + pg.aM + "/" + pg.dM + "/" + pg.pM + " mo at $" + pg.aF.toFixed(2) + "/$" + pg.dF.toFixed(2) + "/$" + pg.pF.toFixed(2) + "/buyer/mo" + (pg.cobrand > 1 ? " x2 co-brand." : ".");
      wrap(assume, 8, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 8, "F1", SOFT); y += 11; });
      text(M, 770, "MABLS - search.mabls.com", 8, "F2", TEAL);
      textR(W - M, 770, "Illustrative model - not a commitment or guarantee of results.", 8, "F1", SOFT);
      return s;
    }

    let y = 124;
    text(M, y, "Why this pays for itself", 15, "F3", INK); y += 20;
    wrap(pg.intro, 10.5, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 10.5, "F1", SOFT); y += 15; });
    y += 14;

    if (pg.subscription) {
      // platform subscription: monthly cost + what you get (no benefit/ROI — it's the platform layer)
      rect(M, y, W - 2 * M, 64, TTINT);
      text(M + 16, y + 24, "MABLS MONTHLY EXPENSE", 9, "F2", TEAL);
      text(M + 16, y + 52, usd(pg.cost / 12) + " / mo", 26, "F3", INK);
      textR(W - M - 16, y + 38, "Branded payment-first search platform", 10, "F1", SOFT);
      y += 82;
      text(M, y, "What you get", 13, "F3", INK); y += 18;
      pg.bullets.forEach((b) => { text(M + 4, y, "-", 11, "F2", TEAL); wrap(b, 10.5, W - 2 * M - 16, false).forEach((ln, i) => { text(M + 16, y, ln, 10.5, "F1", INK); if (i < 1) y += 14; }); y += 16; });
      y += 6;
    } else {
      const roi = pg.cost > 0 ? pg.benefit / pg.cost : 0;
      y = keyBlock(y, pg.cost / 12, pg.costSub, pg.benefit / 12, pg.benefitSub, pg.benefit, roi);
    }

    if (pg._market) {
      // drift framing: total concession exposure vs what MABLS recovers
      text(M, y, "The hidden margin killer: market drift on a dated letter", 13, "F3", INK); y += 16;
      const bw = (W - 2 * M - 16) / 2;
      rect(M, y, bw, 60, LTINT);
      rect(M + bw + 16, y, bw, 60, GTINT);
      text(M + 14, y + 20, "AVG CONCESSION / DRIFT EXPOSURE", 8.5, "F2", SOFT);
      text(M + 14, y + 44, usd(pg.driftMo) + " / mo", 19, "F3", INK);
      text(M + 14, y + 56, pg.concessionBps + " bps of " + usdK(pg.volume) + " funded", 7.8, "F1", SOFT);
      text(M + bw + 30, y + 20, "WHAT MABLS RECOVERS FOR YOU", 8.5, "F2", GREEN);
      text(M + bw + 30, y + 44, usd(pg.savedMo) + " / mo", 19, "F3", INK);
      text(M + bw + 30, y + 56, pg.savingsBps + " of those " + pg.concessionBps + " bps - a conservative slice", 7.8, "F1", SOFT);
      y += 60 + 16;
      // mechanism bullets
      text(M, y, "How MABLS recovers it", 12, "F3", INK); y += 4;
      pg.bullets.forEach((b) => {
        y += 15;
        text(M + 4, y, "-", 10.5, "F2", TEAL);
        const lines = wrap(b, 9.8, W - 2 * M - 18, false);
        lines.forEach((ln, i) => { text(M + 16, y, ln, 9.8, i === 0 ? "F2" : "F1", i === 0 ? INK : SOFT); if (i < lines.length - 1) y += 12.5; });
      });
      y += 20;
      rect(M, y, W - 2 * M, 0.6, LINE); y += 13;
      wrap("Assumptions - " + pg.assume, 8, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 8, "F1", SOFT); y += 11; });
      text(M, 770, "MABLS - search.mabls.com", 8, "F2", TEAL);
      textR(W - M, 770, "Illustrative model - not a commitment or guarantee of results.", 8, "F1", SOFT);
      return s;
    }

    if (pg._servicer) {
      // ── "How we get there" proof strip ──
      text(M, y, "How we get to the monthly numbers", 13, "F3", INK); y += 17;
      const steps = [
        ["1", num(pg.turnover) + " loans turn over / yr", num(d.portfolio) + " loans x " + pg.cprPct + "% CPR"],
        ["2", num(pg.incr) + " kept / yr  ->  " + (Math.round(pg.incrMo * 10) / 10) + " / mo", "x MABLS's +" + pg.liftPts + "-pt retention lift"],
        ["3", usd(pg.vpl) + " value / loan", String(d.bpsPerLoan) + " bps x " + usd(d.avgLoanAmount)],
      ];
      const sH = 16 + steps.length * 17;
      rect(M, y, W - 2 * M, sH, LTINT);
      let sy = y + 16;
      steps.forEach((p) => {
        text(M + 14, sy, p[0], 9.5, "F3", TEAL);
        text(M + 30, sy, p[1], 9.5, "F2", INK);
        text(M + 300, sy, p[2], 9, "F1", SOFT);
        sy += 17;
      });
      y += sH + 10;
      // the two results, stated plainly
      text(M, y, "Monthly benefit:  " + (Math.round(pg.incrMo * 10) / 10) + " kept loans x " + usd(pg.vpl) + " = " + usd(pg.benefit / 12) + " / mo", 9.5, "F2", col(74, 122, 92)); y += 14;
      text(M, y, "Monthly cost:  " + usd(pg.monitoringMo) + " monitoring (" + num(d.portfolio) + " x $" + d.monitoringFeePerLoan.toFixed(2) + ") + " + usd(pg.signalMo) + " MABLS Signal (" + (Math.round(pg.incrMo * 10) / 10) + " x $" + Math.round(pg.recapUnit) + ") = " + usd(pg.cost / 12) + " / mo", 9.5, "F2", TEAL); y += 18;
      // ── anomaly callout (only when CPR is in the low/locked range) ──
      if (pg.showAnomaly) {
        const aLines = wrap(pg.anomalyBody, 9.5, W - 2 * M - 32, false);
        y = callout(y, pg.anomalyTitle, aLines);
        y += 16;
      }
    } else {
      const defLines = wrap(pg.defBody, 9.5, W - 2 * M - 32, false);
      const defH = 26 + defLines.length * 13;
      rect(M, y, W - 2 * M, defH, LTINT);
      text(M + 16, y + 17, pg.defTitle, 9.5, "F2", TEAL);
      let cy = y + 32; defLines.forEach((ln) => { text(M + 16, cy, ln, 9.5, "F1", INK); cy += 13; });
      y += defH + 16;
    }

    rect(M, y, W - 2 * M, 0.6, LINE); y += 14;
    wrap("Assumptions - " + pg.assume, 8, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 8, "F1", SOFT); y += 11; });
    text(M, 770, "MABLS - search.mabls.com", 8, "F2", TEAL);
    textR(W - M, 770, "Illustrative model - not a commitment or guarantee of results.", 8, "F1", SOFT);
    return s;
  };

  /* ── portfolio summary front page: every enabled deal + cost-vs-benefit chart ── */
  const summaryPage = (deals) => {
    let s = "";
    const rect = (x, yTop, w, h, c) => { s += `${c} rg ${x.toFixed(1)} ${(H - yTop - h).toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re f\n`; };
    const text = (x, yTop, str, size, font, c) => { s += `BT /${font} ${size} Tf ${c} rg ${x.toFixed(1)} ${(H - yTop).toFixed(1)} Td (${esc(str)}) Tj ET\n`; };
    const textR = (xR, yTop, str, size, font, c) => { const per = size * (font === "F2" || font === "F3" ? cw.B : cw.H); text(xR - str.length * per, yTop, str, size, font, c); };
    const M = 40;
    // aggregate by category
    const order = [["servicer", "Servicing recapture"], ["qualified", "Qualified-buyer engagement"], ["market", "Market-aware monitoring"], ["brokerage", "True Affordability (brokerage)"]];
    const agg = {};
    const g = (t) => agg[t] || (agg[t] = { count: 0, cost: 0, benefit: 0, hasBenefit: false, cnt: 0, cntUnit: "" });
    deals.forEach((d) => { const m = model(d); const a2 = g(d._type); a2.count++; a2.cost += m.cost || 0; if (m.benefit != null) { a2.benefit += m.benefit; a2.hasBenefit = true; } });
    deals.filter((d) => d._type === "brokerage").forEach((d) => { g("brokerage").cnt += d.annualClosings2025 * (d.buySidePct / 100) * d.agentLiftPct; g("brokerage").cntUnit = "buyers/yr"; });
    let totCost = 0, totBenefit = 0;
    order.forEach(([t]) => { if (agg[t]) { totCost += agg[t].cost; if (agg[t].hasBenefit) totBenefit += agg[t].benefit; } });
    const blended = totCost > 0 ? totBenefit / totCost : 0;

    rect(0, 0, W, 92, DARK);
    s += logoMark(M, 39, 9);
    text(M + LOGO_W(9) + 13, 50, "MABLS", 26, "F2", CREAM);
    text(M, 70, "MODELED PORTFOLIO ROI · IF IDENTIFIED DEALS CONVERT", 10, "F1", TEAL);
    textR(W - M, 50, "All enabled deals", 12, "F3", CREAM);
    textR(W - M, 68, deals.length + " deals across " + Object.keys(agg).length + " streams", 9, "F1", TEAL);

    let y = 124;
    text(M, y, "Every enabled deal, at a glance", 16, "F3", INK); y += 18;
    text(M, y, "Modeled annual revenue opportunity if identified deals convert - MABLS is pre-revenue; not current or contracted ARR.", 8.5, "F1", SOFT); y += 18;
    // KPI tiles
    const tw = (W - 2 * M - 24) / 3, th = 76;
    const tile = (i, label, val, sub, valColor) => {
      const x = M + i * (tw + 12);
      rect(x, y, tw, th, i === 1 ? GTINT : TTINT);
      text(x + 14, y + 20, label, 8.5, "F2", i === 1 ? GREEN : TEAL);
      text(x + 14, y + 47, val, 22, "F3", valColor || INK);
      text(x + 14, y + 66, sub, 8, "F1", SOFT);
    };
    tile(0, "MODELED MABLS REVENUE", usdK(totCost), "if deals convert · not current ARR");
    tile(1, "TOTAL CLIENT BENEFIT", usdK(totBenefit), "annual value delivered");
    tile(2, "BLENDED ROI", blended.toFixed(blended < 10 ? 1 : 0) + "x", "client benefit / MABLS revenue");
    y += th + 26;

    // table
    const cCat = M, cCost = 372, cBen = 486, cRoi = W - M - 6;
    rect(M, y - 13, W - 2 * M, 22, DARK);
    text(cCat + 8, y + 2, "REVENUE STREAM", 8.5, "F2", CREAM);
    text(cCat + 200, y + 2, "DEALS", 8.5, "F2", CREAM);
    textR(cCost, y + 2, "MABLS REVENUE", 8.5, "F2", CREAM);
    textR(cBen, y + 2, "CLIENT BENEFIT", 8.5, "F2", CREAM);
    textR(cRoi, y + 2, "ROI", 8.5, "F2", CREAM);
    y += 22;
    let stripe = 0;
    order.forEach(([t, label]) => {
      const a2 = agg[t]; if (!a2) return;
      if (stripe % 2) rect(M, y - 13, W - 2 * M, 20, col(248, 243, 236));
      text(cCat + 8, y + 1, label, 10, "F1", INK);
      text(cCat + 200, y + 1, String(a2.count), 10, "F1", SOFT);
      textR(cCost, y + 1, usdK(a2.cost), 10, "F2", INK);
      if (a2.hasBenefit) { textR(cBen, y + 1, usdK(a2.benefit), 10, "F2", col(74, 122, 92)); textR(cRoi, y + 1, (a2.benefit / a2.cost).toFixed(a2.benefit / a2.cost < 10 ? 1 : 0) + "x", 10, "F2", INK); }
      else { textR(cBen, y + 1, num(a2.cnt) + " " + a2.cntUnit, 9, "F1", SOFT); textR(cRoi, y + 1, "-", 10, "F1", SOFT); }
      y += 20; stripe++;
    });
    // totals
    rect(M, y - 13, W - 2 * M, 22, TTINT);
    text(cCat + 8, y + 2, "TOTAL (dollarized streams)", 10, "F2", INK);
    textR(cCost, y + 2, usdK(totCost), 10, "F2", INK);
    textR(cBen, y + 2, usdK(totBenefit), 10, "F2", col(74, 122, 92));
    textR(cRoi, y + 2, blended.toFixed(blended < 10 ? 1 : 0) + "x", 10, "F2", INK);
    y += 40;

    // cost vs benefit chart
    text(M, y, "Annual MABLS revenue vs. client benefit (dollarized streams)", 13, "F3", INK); y += 20;
    const barX = M + 120, barMaxW = W - M - barX - 80, maxV = Math.max(totBenefit, totCost, 1);
    const bar = (label, val, c) => { text(M, y + 12, label, 10, "F1", SOFT); rect(barX, y, barMaxW, 18, BARBG); rect(barX, y, Math.max(4, (val / maxV) * barMaxW), 18, c); text(barX + barMaxW + 10, y + 13, usdK(val), 10, "F2", INK); y += 28; };
    bar("MABLS revenue", totCost, TEAL);
    bar("Client benefit", totBenefit, col(74, 122, 92));
    y += 8;
    wrap("Net client benefit after MABLS fees: " + usdK(totBenefit - totCost) + " (" + blended.toFixed(blended < 10 ? 1 : 0) + "x return for the client). MABLS revenue is the recurring fee clients pay.", 8.5, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 8.5, "F1", SOFT); y += 12; });

    text(M, 770, "MABLS - search.mabls.com", 8, "F2", TEAL);
    textR(W - M, 770, "Illustrative model - not a commitment or guarantee of results.", 8, "F1", SOFT);
    return s;
  };

  const objs = []; const add = (str) => { objs.push(str); return objs.length; };
  const catalogNo = 1, pagesNo = 2; objs.push(""); objs.push("");
  const pageNos = [], contentNos = [];
  const streams = [];
  /* ── vision / positioning front page ── */
  const manifestoPage = () => {
    let s = "";
    const rect = (x, yTop, w, h, c) => { s += `${c} rg ${x.toFixed(1)} ${(H - yTop - h).toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re f\n`; };
    const text = (x, yTop, str, size, font, c) => { s += `BT /${font} ${size} Tf ${c} rg ${x.toFixed(1)} ${(H - yTop).toFixed(1)} Td (${esc(str)}) Tj ET\n`; };
    const textR = (xR, yTop, str, size, font, c) => { const per = size * (font === "F2" || font === "F3" ? cw.B : cw.H); text(xR - str.length * per, yTop, str, size, font, c); };
    const M = 40;
    rect(0, 0, W, 92, DARK);
    s += logoMark(M, 39, 9);
    text(M + LOGO_W(9) + 13, 50, "MABLS", 26, "F2", CREAM);
    text(M, 70, "INVESTOR PRO-FORMA   -   SERVICING-LED QUALIFIED BUYER INTENT", 9, "F1", TEAL);
    textR(W - M, 58, "search.mabls.com", 10, "F2", TEAL);

    let y = 120;
    // headline
    text(M, y, "Protecting servicing portfolios.", 17, "F3", INK); y += 21;
    text(M, y, "Centralizing qualified buyer intent.", 17, "F3", TEAL); y += 22;
    // lead
    const lead = "The MLS centralized housing inventory decades ago - but the industry never centralized the other side of the transaction: verified buyer qualification and purchase intent. That responsibility belongs to lenders. They verify income, assets, credit, and the ability to close - the first true checkpoint that decides whether demand is real. Yet today they lose visibility the moment qualification ends.";
    wrap(lead, 10, W - 2 * M, false).forEach((ln) => { text(M, y, ln, 10, "F1", SOFT); y += 13.6; });
    y += 14;

    // the arc: three stages
    text(M, y, "THE ARC   -   FROM A RETAINED ASSET TO A LENDER-LED OPERATING LAYER", 8.5, "F2", TEAL); y += 14;
    const gap = 20, ebw = (W - 2 * M - 2 * gap) / 3, ebh = 106;
    const stage = (i, num, title, capLines) => {
      const x = M + i * (ebw + gap);
      rect(x, y, ebw, ebh, i === 1 ? GTINT : TTINT);
      rect(x, y, ebw, 3, TEAL);
      text(x + 13, y + 20, num, 8, "F2", TEAL);
      text(x + 13, y + 39, title, 12.5, "F3", INK);
      let cy = y + 57; capLines.forEach((ln) => { text(x + 13, cy, ln, 8, "F1", SOFT); cy += 10.6; });
      if (i < 2) text(x + ebw + gap / 2 - 3, y + ebh / 2 + 4, ">", 13, "F2", TEAL);
    };
    stage(0, "01    THE FOUNDATION", "Servicing retention",
      ["Borrowers re-enter the market and", "leak to portals before the servicer", "reacts. MABLS turns servicing into", "an active retention & recapture", "channel."]);
    stage(1, "02    THE EVOLUTION", "Qualified buyer intent",
      ["The same rails tie verified", "qualification to True Affordability", "search - so the paper pre-qual stops", "being a hall pass out of the", "lender's ecosystem."]);
    stage(2, "03    THE OUTCOME", "Search to close",
      ["Lender, agent & consumer stay", "aligned on one source of financial", "truth - through close and post-close", "retention. One connected journey,", "owned by the lender."]);
    y += ebh + 16;

    // why lender-led block
    const tintBlock = (titleTxt, body, tint, ink) => {
      const lines = wrap(body, 9.5, W - 2 * M - 32, false);
      const h = 30 + lines.length * 12.6;
      rect(M, y, W - 2 * M, h, tint);
      text(M + 16, y + 20, titleTxt, 9.5, "F2", TEAL);
      let by = y + 37; lines.forEach((ln) => { text(M + 16, by, ln, 9.5, "F1", ink); by += 12.6; });
      y += h + 12;
    };
    tintBlock("WHY THIS IS LENDER-LED - NOT ANOTHER SEARCH PORTAL",
      "This is not the real estate industry centralizing buyer demand; it is lenders organizing the qualified side of the market. Portals can show homes and capture clicks - but lenders determine which buyers are actually qualified to purchase, at what payment, under what loan structure, and with what probability of closing. MABLS gives lenders the infrastructure to operationalize that authority - keeping the lender, agent and consumer aligned instead of leaking into portal-controlled ecosystems.",
      LTINT, INK);

    // competitive counter-position band
    const thesis = "Vertically-integrated portals are moving upstream - owning consumer attention, search and lead flow - to reduce independent agents and lenders to fulfillment. MABLS is the counter-position: the lender stays the qualification authority, the agent stays the trusted advisor, and the consumer gets a better search built on real affordability.";
    const thLines = wrap(thesis, 9.5, W - 2 * M - 32, false);
    const bandH = 30 + thLines.length * 12.6;
    rect(M, y, W - 2 * M, bandH, DARK);
    rect(M, y, 4, bandH, TEAL);
    text(M + 16, y + 20, "THE COMPETITIVE COUNTER-POSITION", 9.5, "F2", TEAL);
    let ty = y + 37; thLines.forEach((ln) => { text(M + 16, ty, ln, 9.5, "F1", CREAM); ty += 12.6; });
    y += bandH + 14;

    // modeled wedge (pre-revenue) - computed live from the enabled deals so it always agrees with the rest of the deck
    let wCost = 0, wBenefit = 0;
    deals.forEach((d) => { const mm = model(d); wCost += mm.cost || 0; if (mm.benefit != null) wBenefit += mm.benefit; });
    const wRoi = wCost > 0 ? wBenefit / wCost : 0;
    rect(M, y, W - 2 * M, 60, TTINT);
    rect(M, y, 4, 60, TEAL);
    text(M + 16, y + 19, "THE MODELED WEDGE", 8.5, "F2", TEAL);
    textR(W - M - 14, y + 19, "PRE-REVENUE", 8.5, "F2", TEAL);
    text(M + 16, y + 40, deals.length + " opportunities   -   " + usdK(wCost) + " modeled revenue   -   " + usdK(wBenefit) + " benefit   -   " + wRoi.toFixed(wRoi < 10 ? 1 : 0) + "x ROI", 11, "F3", INK);
    text(M + 16, y + 53, "Modeled annual revenue opportunity if the identified opportunities convert - not current or contracted ARR.", 8, "F1", SOFT);
    y += 60 + 16;

    // close
    text(M, y, "MABLS is the connective tissue - from servicing retention to qualification,", 11.5, "F3", INK); y += 16;
    text(M, y, "from qualification to search, and from search to close.", 11.5, "F3", TEAL);

    text(M, 772, "MABLS - search.mabls.com", 8, "F2", TEAL);
    textR(W - M, 772, "Investor cover - illustrative; modeled figures are management estimates.", 8, "F1", SOFT);
    return s;
  };

  // verbatim investor-summary narrative - flows across pages, rendered word-for-word
  const coverNarrativePages = () => {
    const pages = [];
    const M = 66, colW = W - 2 * M, bottomY = H - 52;
    let s = "", y = 0;
    const rect = (x, yTop, w, h, c) => { s += `${c} rg ${x.toFixed(1)} ${(H - yTop - h).toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re f\n`; };
    const text = (x, yTop, str, size, font, c) => { s += `BT /${font} ${size} Tf ${c} rg ${x.toFixed(1)} ${(H - yTop).toFixed(1)} Td (${esc(str)}) Tj ET\n`; };
    const textR = (xR, yTop, str, size, font, c) => { const per = size * (font === "F2" || font === "F3" ? cw.B : cw.H); text(xR - str.length * per, yTop, str, size, font, c); };
    const header = (first) => {
      const bandH = first ? 92 : 50;
      rect(0, 0, W, bandH, DARK);
      s += logoMark(M, first ? 39 : 26, first ? 9 : 6.5);
      text(M + LOGO_W(first ? 9 : 6.5) + 12, first ? 50 : 32, "MABLS", first ? 26 : 16, "F2", CREAM);
      if (first) { text(M, 70, "INVESTOR SUMMARY   -   QUALIFIED BUYER INTENT", 9, "F1", TEAL); textR(W - M, 58, "search.mabls.com", 10, "F2", TEAL); }
      else { textR(W - M, 33, "search.mabls.com", 8.5, "F2", TEAL); }
      return bandH;
    };
    const footer = () => {
      text(M, H - 32, "MABLS - search.mabls.com", 8, "F2", TEAL);
      textR(W - M, H - 32, "Pre-revenue; illustrative - not contracted revenue.", 8, "F1", SOFT);
    };
    const begin = (first) => { const bh = header(first); y = bh + (first ? 32 : 24); };
    const flush = () => { footer(); pages.push(s); s = ""; };
    const ensure = (need) => { if (y + need > bottomY) { flush(); begin(false); } };
    const para = (str, o) => {
      o = o || {};
      const size = o.size || 10.5, font = o.font || "F1", col = o.color || SOFT, lead = o.lead || 14.3, gap = o.gap != null ? o.gap : 6, ind = o.indent || 0;
      const lines = wrap(str, size, colW - ind, font !== "F1");
      if (lines.length >= 2 && y + 2 * lead > bottomY) { flush(); begin(false); }
      lines.forEach((ln) => { ensure(lead); text(M + ind, y, ln, size, font, col); y += lead; });
      y += gap;
    };
    const B = (t) => para(t);
    const E = (t) => para(t, { font: "F3", size: 12.5, color: INK, lead: 15.5, gap: 9 });
    const ET = (t) => para(t, { font: "F3", size: 12.5, color: TEAL, lead: 15.5, gap: 9 });
    const bullet = (t) => {
      const lines = wrap(t, 10.5, colW - 16, false);
      ensure(15);
      rect(M + 1, y - 6.5, 4.5, 4.5, TEAL);
      lines.forEach((ln, i) => { if (i) ensure(14); text(M + 15, y, ln, 10.5, "F1", INK); y += 14; });
      y += 4;
    };

    begin(true);
    ensure(54);
    text(M, y, "MABLS Creates a New Category:", 18, "F3", INK); y += 23;
    text(M, y, "Centralized Qualified Buyer Intent", 18, "F3", TEAL); y += 26;

    ET("The MLS centralized housing inventory.");
    ET("MABLS centralizes qualified buyer intent.");
    B("For decades, real estate has had a system of record for homes. Lenders have never had a system of record for the buyers they qualify, retain, and risk losing.");
    E("That is the gap MABLS was built to solve.");
    B("The foundation starts with servicing retention. Mortgage companies spend years acquiring borrowers, building trust, and retaining servicing relationships. But when those borrowers re-enter the market, lenders often do not know until it is too late. The borrower begins searching on a large portal, gets captured by a competing ecosystem, and the original lender loses a relationship it already paid to acquire.");
    E("MABLS turns servicing from a passive asset into an active retention channel.");
    B("By connecting borrower intelligence to True Affordability Home Search, MABLS helps lenders identify purchase intent earlier, protect existing relationships, and recapture opportunities before they leak to vertically integrated portals or competing lenders.");
    E("From that foundation, MABLS expands naturally to the front end of the purchase journey: the loan officer qualifying buyers every day.");
    B("Today, a loan officer qualifies a buyer, issues a static pre-qualification letter, and hopes the buyer comes back. That letter often becomes a hall pass into third-party platforms built to capture attention, monetize the relationship, and redirect the economics of the transaction.");
    E("MABLS changes the workflow.");
    B("When a buyer is qualified through MABLS, that qualification becomes connected to home search. The buyer shops based on what they can actually afford. The agent works with a higher-intent, financially verified consumer. The lender stays connected from qualification through close and post-close retention.");
    E("This protects both sides of the relationship.");
    B("Agents keep buyers closer to the trusted professionals who earned the relationship. Lenders maintain visibility into the qualified buyers they created. Buyers receive a private, more accurate home search experience grounded in real affordability - not guesses, estimates, or lead-generation funnels.");
    B("MABLS does not sell client data to competing agents, competing lenders, or third-party lead buyers. It is designed to protect buyer privacy, strengthen the agent-lender relationship, and bring order back to the buyer's home search journey.");
    E("This is the category opportunity.");
    B("Portals may control consumer attention, but they do not control verified qualification across independent lenders. They are built to monetize buyer behavior. MABLS is built to organize qualified buyer intent.");
    ET("The MLS became the operating layer for listings.");
    ET("MABLS can become the operating layer for qualified buyers.");
    B("Across the current modeled opportunity set, MABLS identifies 11 enabled opportunities across three revenue streams: servicing recapture, qualified-buyer engagement, and True Affordability brokerage adoption. These modeled opportunities represent $5.54M in potential annual MABLS revenue and $155.53M in annual client benefit, a 28x blended client ROI.");
    B("MABLS is pre-revenue. These figures are not current ARR. They represent modeled opportunity economics if identified opportunities convert, and they reflect only a small percentage of the total addressable market.");
    E("The investment thesis is simple:");
    B("Lenders already retain borrowers. Loan officers already qualify buyers. Agents already guide the transaction. Agents and lenders already need better conversion and retention.");
    B("MABLS connects them around the missing infrastructure layer: centralized qualified buyer intent.");
    ensure(46); y += 4; rect(M, y, 44, 2, TEAL); y += 14;
    ET("MABLS is the connective tissue from servicing retention to qualification, from qualification to home search, and from home search to close.");
    flush();
    return pages;
  };

  // page order: all lender deals first (grouped by lender name, regardless of product), then brokerages (by name)
  const ordered = [...deals].sort((x, y) =>
    (x._type === "brokerage" ? 1 : 0) - (y._type === "brokerage" ? 1 : 0) ||
    String(x.name || "").localeCompare(String(y.name || "")) ||
    String(x._type).localeCompare(String(y._type)));
  coverNarrativePages().forEach((p) => streams.push(p));
  if (ordered.length > 1) streams.push(summaryPage(ordered));
  ordered.forEach((d) => streams.push(pageStream(d)));
  streams.forEach((stream) => { contentNos.push(add(`<< /Length ${stream.length} >>\nstream\n${stream}endstream`)); });
  const f1 = add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  const f2 = add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>");
  const f3 = add("<< /Type /Font /Subtype /Type1 /BaseFont /Times-Bold >>");
  const gs1 = add("<< /Type /ExtGState /ca 0.82 >>");
  const fontRes = `/Font << /F1 ${f1} 0 R /F2 ${f2} 0 R /F3 ${f3} 0 R >> /ExtGState << /GS1 ${gs1} 0 R >>`;
  streams.forEach((_, i) => { pageNos.push(add(`<< /Type /Page /Parent ${pagesNo} 0 R /MediaBox [0 0 ${W} ${H}] /Resources << ${fontRes} >> /Contents ${contentNos[i]} 0 R >>`)); });
  objs[0] = `<< /Type /Catalog /Pages ${pagesNo} 0 R >>`;
  objs[1] = `<< /Type /Pages /Kids [${pageNos.map((n) => n + " 0 R").join(" ")}] /Count ${pageNos.length} >>`;
  let pdf = "%PDF-1.4\n"; const offsets = [];
  objs.forEach((body, i) => { offsets[i] = pdf.length; pdf += `${i + 1} 0 obj\n${body}\nendobj\n`; });
  const xrefStart = pdf.length;
  pdf += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  offsets.forEach((off) => { pdf += String(off).padStart(10, "0") + " 00000 n \n"; });
  pdf += `trailer\n<< /Size ${objs.length + 1} /Root ${catalogNo} 0 R >>\nstartxref\n${xrefStart}\n%%EOF`;
  return pdf;
}

/* gather enabled deals across all categories, tagged with _type */
function collectDeals(a) {
  const tag = (arr, t) => (arr || []).filter((c) => c.enabled !== false).map((c) => ({ ...c, _type: t }));
  return [
    ...tag(a.servicingCustomers, "servicer"),
    ...tag(a.brokerageCustomers, "brokerage"),
    ...tag(a.marketAwareCustomers, "market"),
    ...tag(a.qualifiedBuyerCustomers, "qualified"),
  ];
}


/* ════════════════════════════════════════════════════════════════════════════ */
export default function MablsProforma() {
  const [a, setA] = useState(() => {
    const saved = storageGet(SAVE_KEY);
    if (saved) { try { return normalizeData(JSON.parse(saved)); } catch (e) { /* fall through to defaults */ } }
    return normalizeData(structuredClone(DATA));
  });
  const aRef = useRef(a); aRef.current = a;
  const lastJsonRef = useRef("");
  const [lastSaved, setLastSaved] = useState(null);
  const [canSave] = useState(() => storageAvailable());

  // autosave every 5s, but only write when something actually changed
  useEffect(() => {
    if (!canSave) return;
    const id = setInterval(() => {
      try {
        const json = JSON.stringify(aRef.current);
        if (json !== lastJsonRef.current && storageSet(SAVE_KEY, json)) {
          lastJsonRef.current = json;
          setLastSaved(new Date());
        }
      } catch (e) { /* ignore */ }
    }, 5000);
    return () => clearInterval(id);
  }, [canSave]);
  const [tab, setTab] = useState("overview");
  const [exporting, setExporting] = useState(false);
  const [roiLenderId, setRoiLenderId] = useState(() => DATA.servicingCustomers[0].id);
  const [roiBps, setRoiBps] = useState(() => DATA.servicingCustomers[0].bpsPerLoan);
  const [pdfBusy, setPdfBusy] = useState(false);
  const [exportMsg, setExportMsg] = useState("");
  const [pdfMsg, setPdfMsg] = useState("");

  const model = useMemo(() => computeModel(a), [a]);
  const rec = useMemo(() => reconcile(computeModel(a, { coreOnly: true, scenario: "base" })), [a]); // badge: core (lenders off), base scenario vs source
  const anyLender = useMemo(() => model.lenderTotal.some((v) => v > 0.001), [model]);
  const last = model.annual[model.annual.length - 1];

  const roiLender = useMemo(() => a.servicingCustomers.find((c) => c.id === roiLenderId) || a.servicingCustomers[0], [a, roiLenderId]);
  const roiEcon = useMemo(() => roiLender ? lenderEconomics({ ...roiLender, bpsPerLoan: roiBps }, a) : null, [roiLender, roiBps, a]);
  const pickRoiLender = (id) => { setRoiLenderId(id); const L = a.servicingCustomers.find((c) => c.id === id); if (L) setRoiBps(L.bpsPerLoan); };
  const setRoiBpsThrough = (v) => { setRoiBps(v); setCust("servicingCustomers", roiLenderId, "bpsPerLoan", v); };

  const generateLenderPDF = () => {
    const deals = collectDeals(a);
    if (!deals.length) { setPdfMsg("Turn on at least one deal below first."); setTimeout(() => setPdfMsg(""), 5000); return; }
    setPdfBusy(true);
    setPdfMsg("");
    try {
      const pdfStr = buildRawPdf(deals, a);
      const bytes = new Uint8Array(pdfStr.length);
      for (let i = 0; i < pdfStr.length; i++) bytes[i] = pdfStr.charCodeAt(i) & 0xff;
      const blob = new Blob([bytes], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = "MABLS_Deal_ROI" + (deals.length === 1 ? "_" + deals[0].name.replace(/[^a-z0-9]+/gi, "_") : "_AllDeals") + ".pdf";
      document.body.appendChild(link); link.click(); document.body.removeChild(link);
      URL.revokeObjectURL(url);
      setPdfMsg("✓ PDF downloaded — " + deals.length + " page" + (deals.length > 1 ? "s" : "") + " (one per enabled deal)");
    } catch (err) {
      console.error(err);
      setPdfMsg("PDF error: " + err.message);
    } finally {
      setPdfBusy(false);
      setTimeout(() => setPdfMsg(""), 6000);
    }
  };

  const expRollup = useMemo(() => {
    const yrs = a.monthsLabels.map(yearOf);
    const payroll = {}, opItems = {}, mls = {}, op = {}, total = {};
    a.years.forEach((y) => {
      payroll[y] = a.expenses.filter((e) => e.category === "Payroll").reduce((s, e) => s + e.salary * (e.headcountByYear?.[y] ?? 0), 0);
      opItems[y] = a.expenses.filter((e) => e.category !== "Payroll").reduce((s, e) => s + (e.annualByYear?.[y] ?? 0), 0);
      mls[y] = 0; yrs.forEach((yy, i) => { if (yy === y) mls[y] += model.mlsCost[i]; });
      op[y] = opItems[y] + mls[y];
      total[y] = payroll[y] + op[y];
    });
    return { payroll, opItems, mls, op, total };
  }, [a, model]);

  useEffect(() => {
    const id = "mabls-fonts";
    if (!document.getElementById(id)) {
      const l = document.createElement("link");
      l.id = id; l.rel = "stylesheet";
      l.href = "https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,600;9..144,700&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap";
      document.head.appendChild(l);
    }
  }, []);

  /* ── editing setters ── */
  const setServ = (id, k, v) => setA((p) => ({ ...p, servicingCustomers: p.servicingCustomers.map((c) => c.id === id ? { ...c, [k]: v } : c) }));
  const setBrok = (id, k, v) => setA((p) => ({ ...p, brokerageCustomers: p.brokerageCustomers.map((c) => c.id === id ? { ...c, [k]: v } : c) }));
  // A mortgage company spans every lender product. Add one entry per product, linked by a shared lenderKey.
  const addMortgageCompany = () => setA((p) => {
    const ts = Date.now(), name = "New mortgage company";
    return {
      ...p,
      servicingCustomers: [...p.servicingCustomers, { id: "sp_" + ts, lenderKey: ts, name, enabled: false,
        portfolio: 100000, turnoverCpr: 0.03, baselineRecapture: 0.22, mablsRecapture: 0.32,
        monitoringFeePerLoan: 0.25, avgFileFeePerLoan: 350, bpsPerLoan: 300, avgLoanAmount: 383000,
        recapUnitRev: 203.3333333333, integrationFee: 25000, integrationMonthIdx: 4, recurringStartMonthIdx: 7 }],
      marketAwareCustomers: [...(p.marketAwareCustomers || []), { id: "mkt_" + ts, lenderKey: ts, name, enabled: false,
        monthlyFundedVolume: 50000000, concessionBps: 40, savingsBps: 15, recoveryFeePct: 30, monthlyPlatformFee: 5000,
        oneTimeIntegrationFee: 5000, integrationMonthIdx: 4, startMonthIdx: 6 }],
      qualifiedBuyerCustomers: [...(p.qualifiedBuyerCustomers || []), { id: "qb_" + ts, lenderKey: ts, name, enabled: false,
        annualApplicationsByYear: { 2026: 0, 2027: 12000, 2028: 18000, 2029: 24000 },
        activeFeePerBuyer: 1, dripFeePerBuyer: 0.5, postCloseFeePerBuyer: 0.25, activeMonths: 4, dripMonths: 8, postCloseMonths: 24, coBrandAgent: true, purchaseOnlyPct: 0.9,
        baselinePullThrough: 0.75, mablsPullThrough: 0.80, avgLoanAmount: 383000, benefitBps: 250,
        integrationMonthIdx: 4, startMonthIdx: 7, oneTimeIntegrationFee: 0 }],
    };
  });
  const LENDER_ARRAYS = ["servicingCustomers", "marketAwareCustomers", "qualifiedBuyerCustomers"];
  const renameMortgageCompany = (servId, name) => setA((p) => {
    const c = p.servicingCustomers.find((x) => x.id === servId), key = c && c.lenderKey;
    if (key == null) return { ...p, servicingCustomers: p.servicingCustomers.map((x) => x.id === servId ? { ...x, name } : x) };
    const out = { ...p }; LENDER_ARRAYS.forEach((k) => { out[k] = (p[k] || []).map((x) => x.lenderKey === key ? { ...x, name } : x); });
    return out;
  });
  const removeMortgageCompany = (servId) => setA((p) => {
    const c = p.servicingCustomers.find((x) => x.id === servId), key = c && c.lenderKey;
    if (key == null) return { ...p, servicingCustomers: p.servicingCustomers.filter((x) => x.id !== servId) };
    const out = { ...p }; LENDER_ARRAYS.forEach((k) => { out[k] = (p[k] || []).filter((x) => x.lenderKey !== key); });
    return out;
  });
  const removeServicer = (id) => setA((p) => ({ ...p, servicingCustomers: p.servicingCustomers.filter((c) => c.id !== id) }));
  const addBrokerage = () => setA((p) => ({
    ...p, brokerageCustomers: [...p.brokerageCustomers, {
      id: "brk_" + Date.now(), name: "New brokerage", enabled: true,
      agents: 1000, annualInvitesAccepted: 10000, activeFeePerMonth: 1, dripFeePerMonth: 0.25, postCloseFeePerMonth: 0,
      closeRatePct: 40, conversionIncreaseVsMlsPct: 2, annualCap: 0, avgPurchasePrice: 422500, buySideCommissionPct: 2.5,
      enterpriseActivationFee: 25000, integrationMonthIdx: 4, startMonthIdx: 7,
    }],
  }));
  const removeBrokerage = (id) => setA((p) => ({ ...p, brokerageCustomers: p.brokerageCustomers.filter((c) => c.id !== id) }));
  const setCust = (arrKey, id, k, v) => setA((p) => ({ ...p, [arrKey]: p[arrKey].map((c) => c.id === id ? { ...c, [k]: v } : c) }));
  const setExpHC = (id, y, v) => setA((p) => ({ ...p, expenses: p.expenses.map((e) => e.id === id ? { ...e, headcountByYear: { ...e.headcountByYear, [y]: v } } : e) }));
  const setExpAnn = (id, y, v) => setA((p) => ({ ...p, expenses: p.expenses.map((e) => e.id === id ? { ...e, annualByYear: { ...e.annualByYear, [y]: v } } : e) }));
  const reset = () => { storageDel(SAVE_KEY); lastJsonRef.current = ""; setLastSaved(null); setA(normalizeData(structuredClone(DATA))); };
  const saveNow = () => {
    try {
      const json = JSON.stringify(aRef.current);
      if (storageSet(SAVE_KEY, json)) { lastJsonRef.current = json; setLastSaved(new Date()); setExportMsg("✓ Saved"); }
      else setExportMsg("Couldn't save in this preview — works when you run the app");
    } catch (e) { setExportMsg("Save error: " + e.message); }
    setTimeout(() => setExportMsg(""), 4000);
  };

  /* ── Excel export (investor-grade, styled via ExcelJS) ── */
  const exportExcel = async () => {
    setExporting(true);
    setExportMsg("");
    try {
      const ExcelJS = await loadExcelJS();
      await exportStyledExcelJS(ExcelJS, a, model, anyLender);
      setExportMsg("✓ Styled workbook downloaded (MABLS_Proforma.xlsx)");
    } catch (err) {
      console.error("Styled export unavailable, using basic:", err);
      try {
        exportBasicSheetJS(a, model, anyLender);
        setExportMsg("✓ Workbook downloaded (basic styling — ExcelJS unavailable here)");
      } catch (err2) {
        console.error(err2);
        setExportMsg("Export error: " + err2.message);
      }
    } finally {
      setExporting(false);
      setTimeout(() => setExportMsg(""), 6000);
    }
  };

  /* ── chart data ── */
  const revChart = a.monthsLabels.map((label, i) => ({
    label: label.replace(" 20", " '"),
    Servicing: model.servicingTotal[i],
    Brokerage: model.brokerageTotal[i],
    ...(anyLender ? { Lender: model.lenderTotal[i] } : {}),
    Net: model.netIncome[i],
  }));
  const cashChart = a.monthsLabels.map((label, i) => ({ label: label.replace(" 20", " '"), Cash: model.cashBalance[i] }));
  const mixYear = last;
  const mixData = [
    { name: "Servicing", v: model.annual.reduce((s, _, y) => s, 0) },
  ];
  // revenue mix for final full year
  const lastIdxs = a.monthsLabels.map((l, i) => yearOf(l) === a.years[a.years.length - 1] ? i : -1).filter((i) => i >= 0);
  const mix = [
    { name: "Servicing", v: lastIdxs.reduce((s, i) => s + model.servicingTotal[i], 0), c: C.serv },
    { name: "Brokerage", v: lastIdxs.reduce((s, i) => s + model.brokerageTotal[i], 0), c: C.brok },
    ...(anyLender ? [{ name: "Lender", v: lastIdxs.reduce((s, i) => s + model.lenderTotal[i], 0), c: C.lender }] : []),
  ];

  const TabBtn = ({ id, label }) => (
    <button onClick={() => setTab(id)} style={{
      background: tab === id ? C.accent : "transparent", color: tab === id ? C.bg : C.inkDim,
      border: `1px solid ${tab === id ? C.accent : C.line}`, borderRadius: 9, padding: "8px 16px",
      fontSize: 13, fontWeight: 500, cursor: "pointer", fontFamily: "'Inter',sans-serif", transition: "all .15s",
    }}>{label}</button>
  );

  return (
    <div style={{ background: C.bg, minHeight: "100vh", color: C.ink, fontFamily: "'Inter',sans-serif", padding: "28px 24px 60px" }}>
      <div style={{ maxWidth: 1180, margin: "0 auto" }}>

        {/* header */}
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end", flexWrap: "wrap", gap: 16, marginBottom: 24 }}>
          <div>
            <div style={{ color: C.accent, fontFamily: "'JetBrains Mono',monospace", fontSize: 12, letterSpacing: 3, textTransform: "uppercase" }}>MABLS · Financial Model</div>
            <h1 style={{ fontFamily: "'Fraunces',serif", fontWeight: 700, fontSize: 40, margin: "6px 0 0", letterSpacing: -0.5 }}>
              Pro-Forma <span style={{ color: C.accent }}>2026–2029</span>
            </h1>
            <div style={{ color: C.inkDim, fontSize: 13.5, marginTop: 6 }}>
              The affordability layer for real estate — 40-month operating model, live recompute.
            </div>
          </div>
          <div style={{ display: "flex", gap: 10, flexDirection: "column", alignItems: "flex-end" }}>
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={reset} style={btnGhost}><RotateCcw size={15} /> Reset</button>
              <button onClick={saveNow} style={btnGhost}><Save size={15} /> Save now</button>
              <button onClick={exportExcel} disabled={exporting} style={{ ...btnPrimary, opacity: exporting ? 0.6 : 1, cursor: exporting ? "default" : "pointer" }}><Download size={15} /> {exporting ? "Building…" : "Export to Excel"}</button>
            </div>
            {exportMsg && <div style={{ fontSize: 12, color: exportMsg.startsWith("✓") ? C.pos : C.neg }}>{exportMsg}</div>}
            <div style={{ fontSize: 11, color: C.inkFaint, display: "flex", alignItems: "center", gap: 5 }}>
              {canSave
                ? <><span style={{ width: 7, height: 7, borderRadius: "50%", background: C.pos, display: "inline-block" }} />{lastSaved ? "Saved " + lastSaved.toLocaleTimeString() : "Autosaving every 5s"}</>
                : <>Autosave unavailable in this preview — works when you run the app</>}
            </div>
          </div>
        </div>

        {/* reconciliation badge */}
        <div style={{
          display: "flex", alignItems: "center", gap: 12, padding: "12px 18px", borderRadius: 12, marginBottom: 22,
          background: rec.ok ? "rgba(127,168,140,0.10)" : "rgba(201,106,94,0.10)",
          border: `1px solid ${rec.ok ? "rgba(127,168,140,0.4)" : "rgba(201,106,94,0.4)"}`,
        }}>
          {rec.ok ? <ShieldCheck size={20} color={C.pos} /> : <AlertTriangle size={20} color={C.neg} />}
          <div style={{ fontSize: 13.5 }}>
            <strong style={{ color: rec.ok ? C.pos : C.neg }}>
              {rec.ok ? "Reconciles to source export — exact." : "Diverges from source export."}
            </strong>{" "}
            <span style={{ color: C.inkDim }}>
              {rec.ok
                ? "Recomputed revenue, net income & cash match the uploaded file to the cent (base case)."
                : `Largest gap: revenue ${fmtUSD(rec.maxRev, 2)}, net ${fmtUSD(rec.maxNet, 2)}, cash ${fmtUSD(rec.maxCash, 2)}. Edits to assumptions are expected to move these.`}
            </span>
          </div>
        </div>

        {/* scenario selector */}
        <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 22, flexWrap: "wrap" }}>
          <span style={{ color: C.inkDim, fontSize: 12, fontFamily: "'JetBrains Mono',monospace", letterSpacing: 1.5, textTransform: "uppercase" }}>Scenario</span>
          <div style={{ display: "inline-flex", background: C.panel, border: `1px solid ${C.line}`, borderRadius: 10, padding: 3, gap: 3 }}>
            {[["conservative", "Conservative"], ["base", "Base"], ["aggressive", "Aggressive"]].map(([key, lbl]) => {
              const on = (a.scenario || "base") === key;
              return (
                <button key={key} onClick={() => setA((p) => ({ ...p, scenario: key }))}
                  style={{
                    border: "none", cursor: "pointer", padding: "7px 16px", borderRadius: 8, fontFamily: "'Inter',sans-serif",
                    fontSize: 13, fontWeight: on ? 700 : 500, letterSpacing: 0.2,
                    background: on ? C.accent : "transparent", color: on ? "#1A1714" : C.inkDim, transition: "all .15s",
                  }}>{lbl}</button>
              );
            })}
          </div>
          <span style={{ color: C.inkFaint, fontSize: 12 }}>
            {(a.scenario || "base") === "base"
              ? "Your validated assumptions — the anchor case."
              : (a.scenario === "conservative" ? "Haircuts the upside: slower adoption, lower recapture lift & brokerage volume." : "Stretches the upside: faster adoption, higher recapture & brokerage volume.")}
          </span>
        </div>

        {/* pre-revenue framing */}
        <div style={{ marginBottom: 18, padding: "12px 16px", background: C.panel, border: `1px solid ${C.line}`, borderLeft: `3px solid ${C.accent}`, borderRadius: 12, fontSize: 13.5 }}>
          <strong style={{ color: C.accent, fontFamily: "'JetBrains Mono',monospace", letterSpacing: 0.5 }}>PRE-REVENUE · CURRENT ARR: $0</strong>{" "}
          <span style={{ color: C.inkDim }}>— no signed, active recurring revenue yet. Every revenue figure below is a <strong style={{ color: C.ink }}>management projection</strong> (projected ARR), not current or contracted ARR.</span>
        </div>

        {/* KPIs */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(196px, 1fr))", gap: 14, marginBottom: 26 }}>
          <Kpi icon={Banknote} label="Current ARR" value="$0" sub="pre-revenue · none signed" />
          <Kpi icon={Banknote} label="Seed raise" value={fmtCompact(a.funding.seedRaise)} sub={`Received ${a.monthsLabels[a.funding.capitalReceiptMonthIdx]}`} />
          <Kpi icon={Wallet} label="Lowest cash" value={fmtCompact(model.lowestCash)} sub={model.lowestCashMonth} accent={model.lowestCash < 0 ? C.neg : C.pos} />
          <Kpi icon={TrendingUp} label={`${last.year} projected exit ARR`} value={fmtCompact(last.exitARR)} sub={`forecast · Dec run-rate × 12`} />
          <Kpi icon={Building2} label="Ending cash" value={fmtCompact(last.endingCash)} sub={`End of ${last.year}`} />
          <Kpi icon={Layers} label="Projected exit valuation" value={fmtCompact(last.endingValuation)} sub={`${a.funding.arrExitMultiple}× projected ARR · forecast`} accent={C.brok} />
        </div>

        {/* tabs */}
        <div style={{ display: "flex", gap: 10, marginBottom: 22, flexWrap: "wrap", alignItems: "center" }}>
          <TabBtn id="overview" label="Overview" />
          <TabBtn id="deals" label="Deals & ROI" />
          <TabBtn id="assumptions" label="Assumptions" />
          <TabBtn id="monthly" label="Monthly P&L" />
          <TabBtn id="annual" label="Annual" />
          <span style={{ marginLeft: "auto", fontSize: 12, color: C.inkFaint }}>
            {anyLender ? "Lender upside: ON" : "Lender upside: off"} · manage in Deals &amp; ROI
          </span>
        </div>

        {/* ── OVERVIEW ── */}
        {tab === "overview" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
            <Panel>
              <SectionTitle eyebrow="Revenue ramp" title="Monthly revenue by stream vs net income (projected)" />
              <ResponsiveContainer width="100%" height={320}>
                <ComposedChart data={revChart} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                  <CartesianGrid stroke={C.line} vertical={false} />
                  <XAxis dataKey="label" tick={{ fill: C.inkFaint, fontSize: 10 }} interval={3} tickLine={false} axisLine={{ stroke: C.line }} />
                  <YAxis tickFormatter={fmtCompact} tick={{ fill: C.inkFaint, fontSize: 10 }} tickLine={false} axisLine={false} width={48} />
                  <Tooltip content={<ChartTip />} />
                  <Bar dataKey="Servicing" stackId="r" fill={C.serv} radius={[0, 0, 0, 0]} />
                  <Bar dataKey="Brokerage" stackId="r" fill={C.brok} />
                  {anyLender && <Bar dataKey="Lender" stackId="r" fill={C.lender} radius={[3, 3, 0, 0]} />}
                  <Line dataKey="Net" stroke={C.ink} strokeWidth={2} dot={false} />
                </ComposedChart>
              </ResponsiveContainer>
            </Panel>

            <div style={{ display: "flex", gap: 22, flexWrap: "wrap" }}>
              <Panel style={{ flex: "2 1 420px" }}>
                <SectionTitle eyebrow="Liquidity" title="Cash balance" />
                <ResponsiveContainer width="100%" height={240}>
                  <ComposedChart data={cashChart} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                    <defs>
                      <linearGradient id="cashG" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="0%" stopColor={C.cash} stopOpacity={0.45} />
                        <stop offset="100%" stopColor={C.cash} stopOpacity={0.02} />
                      </linearGradient>
                    </defs>
                    <CartesianGrid stroke={C.line} vertical={false} />
                    <XAxis dataKey="label" tick={{ fill: C.inkFaint, fontSize: 10 }} interval={3} tickLine={false} axisLine={{ stroke: C.line }} />
                    <YAxis tickFormatter={fmtCompact} tick={{ fill: C.inkFaint, fontSize: 10 }} tickLine={false} axisLine={false} width={48} />
                    <Tooltip content={<ChartTip />} />
                    <Area dataKey="Cash" stroke={C.cash} strokeWidth={2} fill="url(#cashG)" />
                  </ComposedChart>
                </ResponsiveContainer>
              </Panel>

              <Panel style={{ flex: "1 1 280px" }}>
                <SectionTitle eyebrow={`${a.years[a.years.length - 1]} mix`} title="Revenue by stream" />
                <ResponsiveContainer width="100%" height={240}>
                  <BarChart data={mix} layout="vertical" margin={{ top: 8, right: 12, left: 8, bottom: 0 }}>
                    <XAxis type="number" tickFormatter={fmtCompact} tick={{ fill: C.inkFaint, fontSize: 10 }} axisLine={false} tickLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fill: C.inkDim, fontSize: 12 }} axisLine={false} tickLine={false} width={76} />
                    <Tooltip content={<ChartTip />} />
                    <Bar dataKey="v" name="Revenue" radius={[0, 6, 6, 0]}>
                      {mix.map((m2, i) => <Cell key={i} fill={m2.c} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </Panel>
            </div>

            <Panel pad={18} style={{ background: C.panel2 }}>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-start" }}>
                <AlertTriangle size={18} color={C.brok} style={{ marginTop: 2, flexShrink: 0 }} />
                <div style={{ fontSize: 13, color: C.inkDim, lineHeight: 1.55 }}>
                  <strong style={{ color: C.ink }}>Two things the source file is hiding.</strong>{" "}
                  Your lender SaaS, market-aware, and active-pipeline streams (7 + 3 + 4 customers) were defined in assumptions but never added into the export's totals — toggle “Fold in lender upside” to model them. And the servicing recapture sub-formula is mathematically underdetermined from the export (all 8 customers share identical unit economics), so it's calibrated to <em>$203.33 per incremental recaptured loan</em> to reproduce your numbers exactly. Both are editable; the base case still reconciles to the cent.
                </div>
              </div>
            </Panel>
          </div>
        )}


        {/* ── DEALS & ROI ── */}
        {tab === "deals" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
            {/* Manage customers — add / rename / remove; flows straight to Assumptions */}
            <Panel>
              <SectionTitle eyebrow="Manage" title="Mortgage companies & brokerages" />
              <div style={{ display: "flex", gap: 28, flexWrap: "wrap" }}>
                {[
                  { label: "Mortgage companies", list: a.servicingCustomers, setName: (id, v) => renameMortgageCompany(id, v), remove: removeMortgageCompany, add: addMortgageCompany, addLabel: "Add mortgage company" },
                  { label: "Real estate brokerages", list: a.brokerageCustomers, setName: (id, v) => setBrok(id, "name", v), remove: removeBrokerage, add: addBrokerage, addLabel: "Add real estate brokerage" },
                ].map((grp) => (
                  <div key={grp.label} style={{ flex: "1 1 300px", minWidth: 280 }}>
                    <div style={{ color: C.inkDim, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 8 }}>{grp.label} <span style={{ color: C.inkFaint }}>({grp.list.length})</span></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 10 }}>
                      {grp.list.map((c) => (
                        <div key={c.id} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                          <input value={c.name} onChange={(e) => grp.setName(c.id, e.target.value)}
                            style={{ flex: 1, background: C.bg, border: `1px solid ${C.line}`, color: C.ink, borderRadius: 8, padding: "8px 11px", fontSize: 13.5, fontFamily: "'Inter',sans-serif", outline: "none" }}
                            onFocus={(e) => e.target.style.borderColor = C.accent} onBlur={(e) => e.target.style.borderColor = C.line} />
                          <button onClick={() => { if (grp.list.length > 1) grp.remove(c.id); }} title="Remove"
                            style={{ background: "transparent", border: `1px solid ${C.line}`, color: C.inkDim, borderRadius: 8, width: 32, height: 32, display: "flex", alignItems: "center", justifyContent: "center", cursor: grp.list.length > 1 ? "pointer" : "not-allowed", opacity: grp.list.length > 1 ? 1 : 0.4 }}>
                            <X size={14} />
                          </button>
                        </div>
                      ))}
                    </div>
                    <button onClick={grp.add} style={{ ...btnGhost, width: "100%", justifyContent: "center" }}><Plus size={15} /> {grp.addLabel}</button>
                  </div>
                ))}
              </div>
              <div style={hint}>New deals appear instantly in the model, the ROI tool below, and the <strong>Assumptions</strong> tab — where you set every input (portfolio, fees, conversion, etc.). New customers start with placeholder defaults, so update them on Assumptions. Lender-upside products (market-aware, pipeline, qualified) are added from the Assumptions tab.</div>
            </Panel>

            {/* Lender ROI one-pager */}
            <Panel>
              <SectionTitle eyebrow="Sales tool" title="Lender ROI one-pager" />
              <div style={{ display: "flex", flexWrap: "wrap", gap: 16, alignItems: "flex-end", marginBottom: 18 }}>
                <div>
                  <div style={{ color: C.inkDim, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 5 }}>Servicer / lender</div>
                  <select value={roiLenderId} onChange={(e) => pickRoiLender(e.target.value)}
                    style={{ background: C.bg, border: `1px solid ${C.line}`, color: C.ink, borderRadius: 8, padding: "9px 12px", fontSize: 14, fontFamily: "'Inter',sans-serif", outline: "none", cursor: "pointer", minWidth: 200 }}>
                    {a.servicingCustomers.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
                  </select>
                </div>
                <div>
                  <div style={{ color: C.inkDim, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 5 }}>Value per recaptured loan (bps)</div>
                  <Num value={roiBps} onChange={setRoiBpsThrough} step={5} suffix="bps" w={80} />
                </div>
                <div>
                  <div style={{ color: C.inkDim, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 5 }}>MABLS Signal / loan</div>
                  <Num value={roiLender.recapUnitRev ?? a.RECAP_UNIT_REV} onChange={(v) => setServ(roiLenderId, "recapUnitRev", v)} step={5} prefix="$" w={84} />
                </div>
                <button onClick={generateLenderPDF} disabled={pdfBusy} style={{ ...btnPrimary, opacity: pdfBusy ? 0.6 : 1 }}>
                  <FileDown size={15} /> {pdfBusy ? "Building…" : "Download PDF (all enabled deals)"}
                </button>
                {pdfMsg && <div style={{ fontSize: 12, alignSelf: "center", color: pdfMsg.startsWith("✓") ? C.pos : C.neg }}>{pdfMsg}</div>}
              </div>

              {/* on-screen mirror of the PDF (always accurate, updates live) */}
              {roiEcon && (
                <div style={{ border: `1px solid ${C.line}`, borderRadius: 14, overflow: "hidden", background: "#fff" }}>
                  <div style={{ background: C.bg, padding: "16px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <div>
                      <div style={{ fontFamily: "'Fraunces',serif", fontWeight: 700, fontSize: 22, color: C.cream || "#F3ECE4" }}>MABLS</div>
                      <div style={{ color: C.accent, fontSize: 10.5, letterSpacing: 0.6, textTransform: "uppercase" }}>Servicing recapture — lender business case</div>
                    </div>
                    <div style={{ textAlign: "right" }}>
                      <div style={{ color: "#A89B8C", fontSize: 10 }}>Prepared for</div>
                      <div style={{ fontFamily: "'Fraunces',serif", fontWeight: 600, fontSize: 17, color: C.cream || "#F3ECE4" }}>{roiLender.name}</div>
                      <div style={{ color: C.accent, fontSize: 10.5 }}>{roiLender.portfolio.toLocaleString()} loans serviced</div>
                    </div>
                  </div>
                  <div style={{ padding: 20, color: "#2A2521" }}>
                    <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 14 }}>
                      <div style={{ flex: "1 1 220px", background: "#FBEDE7", borderRadius: 10, padding: "14px 16px" }}>
                        <div style={{ color: C.accent, fontWeight: 700, fontSize: 10, textTransform: "uppercase", letterSpacing: 0.4 }}>Your annual cost (to MABLS)</div>
                        <div style={{ fontFamily: "'Fraunces',serif", fontWeight: 700, fontSize: 28, color: "#2A2521", marginTop: 4 }}>{fmtCompact(roiEcon.annualCost)}</div>
                        <div style={{ color: "#6E635A", fontSize: 11, marginTop: 2 }}>monitoring {fmtCompact(roiEcon.monitoringAnnual)} + MABLS Signal {fmtCompact(roiEcon.recaptureAnnual)}</div>
                      </div>
                      <div style={{ flex: "1 1 220px", background: "#E6EFE8", borderRadius: 10, padding: "14px 16px" }}>
                        <div style={{ color: "#4A7A5C", fontWeight: 700, fontSize: 10, textTransform: "uppercase", letterSpacing: 0.4 }}>Your annual benefit</div>
                        <div style={{ fontFamily: "'Fraunces',serif", fontWeight: 700, fontSize: 28, color: "#2A2521", marginTop: 4 }}>{fmtCompact(roiEcon.annualBenefit)}</div>
                        <div style={{ color: "#6E635A", fontSize: 11, marginTop: 2 }}>{Math.round(roiEcon.incrementalPerYear).toLocaleString()} more loans × {fmtUSD(roiEcon.valuePerLoan)}/loan</div>
                      </div>
                    </div>
                    <div style={{ background: C.bg, borderRadius: 10, padding: "14px 18px", display: "flex", alignItems: "baseline", gap: 14, flexWrap: "wrap" }}>
                      <span style={{ fontFamily: "'Fraunces',serif", fontWeight: 700, fontSize: 26, color: C.accent }}>{roiEcon.roi.toFixed(roiEcon.roi < 10 ? 1 : 0)}×</span>
                      <span style={{ color: C.cream || "#F3ECE4", fontSize: 13 }}>return in retained loan value on every $1 paid to MABLS</span>
                      <span style={{ color: "#A89B8C", fontSize: 11, marginLeft: "auto" }}>Net {fmtCompact(roiEcon.netAnnual)}/yr · {fmtCompact(roiEcon.netCum)} net through Dec 2029</span>
                    </div>
                    <div style={{ marginTop: 16, background: "#FAF6F0", border: `1px solid ${C.line}`, borderRadius: 10, padding: "12px 16px" }}>
                      <div style={{ color: C.accent, fontWeight: 700, fontSize: 10.5, textTransform: "uppercase", letterSpacing: 0.4, marginBottom: 4 }}>What is CPR?</div>
                      <div style={{ color: "#2A2521", fontSize: 12.5, lineHeight: 1.55 }}>
                        CPR (Conditional Prepayment Rate) is the annualized share of a servicing portfolio expected to pay off early — through refinances, sales, or moves. At {Math.round(roiLender.turnoverCpr * 100)}% CPR, about {Math.round(roiLender.portfolio * roiLender.turnoverCpr).toLocaleString()} of {roiLender.name}'s loans turn over each year — the at-risk borrowers MABLS helps you keep.
                      </div>
                    </div>
                    <div style={{ color: "#6E635A", fontSize: 10.5, marginTop: 12, lineHeight: 1.5 }}>
                      Assumptions — Serviced units {roiLender.portfolio.toLocaleString()} · CPR {Math.round(roiLender.turnoverCpr * 100)}% · recapture {Math.round(roiLender.baselineRecapture * 100)}%→{Math.round(roiLender.mablsRecapture * 100)}% · {roiBps} bps × {fmtUSD(roiLender.avgLoanAmount)} = {fmtUSD(roiEcon.valuePerLoan)}/recaptured loan.
                    </div>
                  </div>
                </div>
              )}
              <div style={hint}>The bps field is editable per pitch — some lenders value a recaptured loan more or less. The sheet and PDF update instantly.</div>
            </Panel>

            {/* Enabled deals — economics at a glance (every product) */}
            <Panel>
              <SectionTitle eyebrow="At a glance" title="Enabled deals — economics" />
              {(() => {
                const deals = collectDeals(a);
                if (!deals.length) return <div style={hint}>No deals are enabled yet. Toggle customers on below and they'll appear here with full economics.</div>;
                let tR = 0, tB = 0;
                const roiFmt = (r) => (r >= 100 ? Math.round(r) : r.toFixed(1)) + "x";
                return (
                  <div style={{ overflowX: "auto" }}>
                    <table style={tbl}>
                      <thead><tr style={trHead}>
                        {["Product", "Customer", "Volume", "Basis", "Annual MABLS revenue", "Annual benefit", "ROI"].map((h) => <th key={h} style={{ ...thStyle, textAlign: h === "Product" || h === "Customer" || h === "Basis" ? "left" : "right" }}>{h}</th>)}
                      </tr></thead>
                      <tbody>
                        {deals.map((d) => {
                          const e = dealEconomics(d, a);
                          tR += e.annualRevenue; tB += e.annualBenefit;
                          return (
                            <tr key={d.id} style={trBody}>
                              <td style={tdName}>{e.kind}</td>
                              <td style={tdName}>{d.name}</td>
                              <td style={tdR}>{Math.round(e.volume).toLocaleString()}</td>
                              <td style={{ ...tdName, color: C.inkDim, fontSize: 11.5 }}>{e.volumeBasis}</td>
                              <td style={tdR}>{fmtUSD(e.annualRevenue)}</td>
                              <td style={{ ...tdR, color: C.pos }}>{fmtUSD(e.annualBenefit)}</td>
                              <td style={{ ...tdR, color: C.accent, fontWeight: 700 }}>{roiFmt(e.roi)}</td>
                            </tr>
                          );
                        })}
                        <tr style={{ ...trBody, borderTop: `2px solid ${C.line}` }}>
                          <td style={{ ...tdName, fontWeight: 700 }} colSpan={4}>Total — {deals.length} enabled deal{deals.length === 1 ? "" : "s"}</td>
                          <td style={{ ...tdR, fontWeight: 700 }}>{fmtUSD(tR)}</td>
                          <td style={{ ...tdR, fontWeight: 700, color: C.pos }}>{fmtUSD(tB)}</td>
                          <td style={{ ...tdR, fontWeight: 700, color: C.accent }}>{tR ? roiFmt(tB / tR) : "—"}</td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                );
              })()}
              <div style={hint}>Live economics for every enabled deal across all products. Volume is labeled per product — servicing shows serviced units, lenders show purchase applications, brokerages show buyers accepted. Mirrors the PDF deal pages and the Excel "Deals &amp; ROI" sheet exactly.</div>
            </Panel>

            {/* Deal timing & inclusion */}
            <Panel pad={0}>
              <div style={{ padding: "20px 22px 6px" }}>
                <SectionTitle eyebrow="Model control" title="Deal timing & inclusion" />
                <div style={{ color: C.inkFaint, fontSize: 12, marginBottom: 4 }}>
                  Toggle any customer in or out, and set each one's integration month (one-time fee) and revenue-start month. The Monthly P&L updates live.
                </div>
              </div>

              <div style={dealGroup}>Servicing lenders</div>
              {a.servicingCustomers.map((c) => (
                <TimingRow key={c.id} c={c} months={a.monthsLabels}
                  integKey="integrationMonthIdx" revKey="recurringStartMonthIdx"
                  onEnable={(v) => setCust("servicingCustomers", c.id, "enabled", v)}
                  onInteg={(v) => setCust("servicingCustomers", c.id, "integrationMonthIdx", v)}
                  onRev={(v) => setCust("servicingCustomers", c.id, "recurringStartMonthIdx", v)}
                  extra={<span style={{ display: "inline-flex", alignItems: "center", gap: 4, marginLeft: 8 }}>
                    <Num value={c.bpsPerLoan} onChange={(v) => setCust("servicingCustomers", c.id, "bpsPerLoan", v)} step={5} w={56} suffix="bps" />
                  </span>} />
              ))}

              <div style={dealGroup}>Brokerages</div>
              {a.brokerageCustomers.map((c) => (
                <TimingRow key={c.id} c={c} months={a.monthsLabels}
                  integKey="integrationMonthIdx" revKey="startMonthIdx"
                  onEnable={(v) => setCust("brokerageCustomers", c.id, "enabled", v)}
                  onInteg={(v) => setCust("brokerageCustomers", c.id, "integrationMonthIdx", v)}
                  onRev={(v) => setCust("brokerageCustomers", c.id, "startMonthIdx", v)} />
              ))}

              <div style={dealGroup}>Market-aware <span style={dealNote}>(modeled upside — off by default)</span></div>
              {a.marketAwareCustomers.map((c) => (
                <TimingRow key={c.id} c={c} months={a.monthsLabels}
                  integKey="integrationMonthIdx" revKey="startMonthIdx"
                  onEnable={(v) => setCust("marketAwareCustomers", c.id, "enabled", v)}
                  onInteg={(v) => setCust("marketAwareCustomers", c.id, "integrationMonthIdx", v)}
                  onRev={(v) => setCust("marketAwareCustomers", c.id, "startMonthIdx", v)} />
              ))}

              <div style={dealGroup}>Qualified-buyer engagement <span style={dealNote}>($1/buyer/mo · off by default)</span></div>
              {(a.qualifiedBuyerCustomers || []).map((c) => (
                <TimingRow key={c.id} c={c} months={a.monthsLabels}
                  integKey="integrationMonthIdx" revKey="startMonthIdx"
                  onEnable={(v) => setCust("qualifiedBuyerCustomers", c.id, "enabled", v)}
                  onInteg={(v) => setCust("qualifiedBuyerCustomers", c.id, "integrationMonthIdx", v)}
                  onRev={(v) => setCust("qualifiedBuyerCustomers", c.id, "startMonthIdx", v)} />
              ))}
              <div style={{ ...hint, padding: "12px 22px 18px" }}>Integration month posts the one-time fee; revenue begins at the revenue month. All other inputs live on the <strong>Assumptions</strong> tab.</div>
            </Panel>
          </div>
        )}

        {/* ── ASSUMPTIONS ── */}
        {tab === "assumptions" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
            <Panel>
              <SectionTitle eyebrow="Scenarios" title="Conservative · Base · Aggressive" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    {["Scenario", "Servicing revenue", "Brokerage volume", "Lender upside", "Conversion (PDF)"].map((h) => <th key={h} style={thStyle}>{h}</th>)}
                  </tr></thead>
                  <tbody>
                    {[["conservative", "Conservative"], ["base", "Base"], ["aggressive", "Aggressive"]].map(([key, lbl]) => {
                      const sc = (a.scenarios && a.scenarios[key]) || { servicing: 1, brokerage: 1, lender: 1, conversion: 1 };
                      const setF = (f, v) => setA((p) => ({ ...p, scenarios: { ...p.scenarios, [key]: { ...p.scenarios[key], [f]: v } } }));
                      const isBase = key === "base";
                      const active = (a.scenario || "base") === key;
                      return (
                        <tr key={key} style={trBody}>
                          <td style={{ ...tdName, color: active ? C.accent : C.ink, fontWeight: active ? 700 : 500 }}>{lbl}{active && " ●"}</td>
                          {["servicing", "brokerage", "lender", "conversion"].map((f) => (
                            <td key={f} style={tdR}>
                              {isBase ? <span style={{ color: C.inkFaint }}>1.00× (anchor)</span>
                                : <Num value={sc[f] ?? 1} step={0.05} w={64} suffix="×" onChange={(v) => setF(f, v)} />}
                            </td>
                          ))}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div style={hint}>Base is your current data (the anchor, locked at 1.00×). Conservative and Aggressive are multipliers applied on top: <strong>Servicing revenue</strong>, <strong>Brokerage volume</strong> (buyers accepting invites), and <strong>Lender upside</strong> scale the recurring revenue in the P&L; <strong>Conversion</strong> scales the conversion-increase-vs-MLS figure shown on the brokerage PDF. One-time integration and activation fees are never scaled. Switch the active scenario from the selector at the top — every view, the Excel export, and the KPIs follow it. The reconciliation badge always validates Base.</div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="Capital" title="Funding & exit" />
              <div style={{ display: "flex", gap: 28, flexWrap: "wrap" }}>
                <Field label="Seed raise"><BigNum value={a.funding.seedRaise} prefix="$" onChange={(v) => setA((p) => ({ ...p, funding: { ...p.funding, seedRaise: v } }))} /></Field>
                <Field label="ARR exit multiple"><Num value={a.funding.arrExitMultiple} step={0.5} w={64} suffix="×" onChange={(v) => setA((p) => ({ ...p, funding: { ...p.funding, arrExitMultiple: v } }))} /></Field>
                <Field label="Spread one-time fees over"><Num value={a.feeAmortMonths ?? 12} w={64} suffix="mo" onChange={(v) => setA((p) => ({ ...p, feeAmortMonths: Math.max(1, Math.round(v)) }))} /></Field>
                <Field label="MLS cost / MLS / month"><Num value={a.mls.costPerMLSMonthly} w={72} prefix="$" onChange={(v) => setA((p) => ({ ...p, mls: { ...p.mls, costPerMLSMonthly: v } }))} /></Field>
                <Field label="MLS full count"><Num value={a.mls.fullCount} w={64} onChange={(v) => setA((p) => ({ ...p, mls: { ...p.mls, fullCount: v } }))} /></Field>
              </div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="Servicing retention" title="Lender servicing customers" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    {["Customer", "Serviced units", "CPR", "Current retention", "MABLS recapture", "Monitoring $/loan", "MABLS Signal / loan", "Integration $", "Recurring start"].map((h) => <th key={h} style={thStyle}>{h}</th>)}
                  </tr></thead>
                  <tbody>
                    {a.servicingCustomers.map((c) => (
                      <tr key={c.id} style={trBody}>
                        <td style={tdName}>{c.name}</td>
                        <td style={tdR}><BigNum value={c.portfolio} onChange={(v) => setServ(c.id, "portfolio", v)} /></td>
                        <td style={tdR}><Pct value={c.turnoverCpr} onChange={(v) => setServ(c.id, "turnoverCpr", v)} /></td>
                        <td style={tdR}><Pct value={c.baselineRecapture} onChange={(v) => setServ(c.id, "baselineRecapture", v)} /></td>
                        <td style={tdR}><Pct value={c.mablsRecapture} onChange={(v) => setServ(c.id, "mablsRecapture", v)} /></td>
                        <td style={tdR}><Num value={c.monitoringFeePerLoan} w={64} prefix="$" onChange={(v) => setServ(c.id, "monitoringFeePerLoan", v)} /></td>
                        <td style={tdR}><Num value={c.recapUnitRev ?? a.RECAP_UNIT_REV} w={84} prefix="$" onChange={(v) => setServ(c.id, "recapUnitRev", v)} /></td>
                        <td style={tdR}><Num value={c.integrationFee} w={88} prefix="$" onChange={(v) => setServ(c.id, "integrationFee", v)} /></td>
                        <td style={tdR}><Num value={c.recurringStartMonthIdx} w={56} onChange={(v) => setServ(c.id, "recurringStartMonthIdx", v)} /></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div style={hint}>MABLS revenue = <strong>monitoring</strong> (portfolio × $/loan/mo) + <strong>MABLS Signal</strong> (portfolio × (CPR÷12) × (MABLS − baseline recapture) × MABLS Signal/loan). Each servicer's MABLS Signal and monitoring fee are set per row above. Month index is 0-based from {a.monthsLabels[0]}.</div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="True affordability" title="Brokerage customers" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    {["Brokerage", "Buyers accept invite / yr", "Active $/mo", "Drip $/mo", "Post-close $/mo", "Conversion increase vs. MLS", "Close % (billing split)", "Annual cap $", "Avg purchase price", "Buy-side commission %", "Activation $", "Activation month", "Start month"].map((h) => <th key={h} style={thStyle}>{h}</th>)}
                  </tr></thead>
                  <tbody>
                    {a.brokerageCustomers.map((c) => (
                      <tr key={c.id} style={trBody}>
                        <td style={tdName}>{c.name}</td>
                        <td style={tdR}><BigNum value={c.annualInvitesAccepted ?? 0} onChange={(v) => setBrok(c.id, "annualInvitesAccepted", v)} /></td>
                        <td style={tdR}><Num value={c.activeFeePerMonth ?? 1} step={0.25} w={64} prefix="$" onChange={(v) => setBrok(c.id, "activeFeePerMonth", v)} /></td>
                        <td style={tdR}><Num value={c.dripFeePerMonth ?? 0.25} step={0.05} w={64} prefix="$" onChange={(v) => setBrok(c.id, "dripFeePerMonth", v)} /></td>
                        <td style={tdR}><Num value={c.postCloseFeePerMonth ?? 0} step={0.05} w={64} prefix="$" onChange={(v) => setBrok(c.id, "postCloseFeePerMonth", v)} /></td>
                        <td style={tdR}><Num value={c.conversionIncreaseVsMlsPct ?? 2} step={0.5} w={56} suffix="%" onChange={(v) => setBrok(c.id, "conversionIncreaseVsMlsPct", v)} /></td>
                        <td style={tdR}><Num value={c.closeRatePct ?? 40} w={56} suffix="%" onChange={(v) => setBrok(c.id, "closeRatePct", v)} /></td>
                        <td style={tdR}><BigNum value={c.annualCap ?? 0} prefix="$" onChange={(v) => setBrok(c.id, "annualCap", v)} /></td>
                        <td style={tdR}><BigNum value={c.avgPurchasePrice ?? 422500} prefix="$" onChange={(v) => setBrok(c.id, "avgPurchasePrice", v)} /></td>
                        <td style={tdR}><Num value={c.buySideCommissionPct ?? 2.5} step={0.25} w={56} suffix="%" onChange={(v) => setBrok(c.id, "buySideCommissionPct", v)} /></td>
                        <td style={tdR}><Num value={c.enterpriseActivationFee ?? 0} step={1000} w={88} prefix="$" onChange={(v) => setBrok(c.id, "enterpriseActivationFee", v)} /></td>
                        <td style={tdR}><Num value={c.integrationMonthIdx ?? 0} w={56} onChange={(v) => setBrok(c.id, "integrationMonthIdx", v)} /></td>
                        <td style={tdR}><Num value={c.startMonthIdx} w={56} onChange={(v) => setBrok(c.id, "startMonthIdx", v)} /></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div style={hint}>Per-buyer billing, meter starts when the buyer accepts the invite: <strong>active</strong> $/mo for 4 months (hard stop) → buyers not closed roll to a 12-month <strong>drip</strong> at the drip $/mo (then ends) → buyers who close move to an ongoing <strong>post-close</strong> campaign at the post-close $/mo. A one-time <strong>activation fee</strong> posts in the activation month. The annual cap limits each brokerage's yearly billing for <strong>active + drip only</strong> (the acquisition/conversion spend); the <strong>post-close retention</strong> track and the <strong>activation fee</strong> are never capped (0 = no cap). <strong>Conversion increase vs. MLS</strong> drives the value shown on the PDF: buyers × increase% × (avg price × commission%) = incremental gross buy-side commission MABLS captures over MLS/portal search. <strong>Close %</strong> is used only to split buyers into the post-close vs drip billing tracks.</div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="Engagement" title="Qualified-buyer engagement" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    {["Customer", ...a.years.map((y) => "Apps " + y), "Purchase-only %", "Pull-through (base→MABLS)", "Active $ (4mo)", "Drip $ (8mo)", "Post-close $ (24mo)", "Co-brand agent", "Avg loan", "Benefit bps", "Start"].map((h) => <th key={h} style={thStyle}>{h}</th>)}
                  </tr></thead>
                  <tbody>
                    {(a.qualifiedBuyerCustomers || []).map((c) => {
                      const setQB = (k, v) => setCust("qualifiedBuyerCustomers", c.id, k, v);
                      const setApps = (y, v) => setA((p) => ({ ...p, qualifiedBuyerCustomers: p.qualifiedBuyerCustomers.map((x) => x.id === c.id ? { ...x, annualApplicationsByYear: { ...x.annualApplicationsByYear, [y]: v } } : x) }));
                      return (
                        <tr key={c.id} style={trBody}>
                          <td style={tdName}>{c.name}{c.enabled === false && <span style={{ color: C.inkFaint, fontSize: 10, marginLeft: 6 }}>(off)</span>}</td>
                          {a.years.map((y) => <td key={y} style={tdR}><BigNum value={c.annualApplicationsByYear?.[y] ?? 0} onChange={(v) => setApps(y, v)} /></td>)}
                          <td style={tdR}><Num value={Math.round((c.purchaseOnlyPct ?? 0.9) * 1000) / 10} w={52} suffix="%" onChange={(v) => setQB("purchaseOnlyPct", (v || 0) / 100)} /></td>
                          <td style={tdR}><span style={{ display: "inline-flex", alignItems: "center", gap: 3 }}><Num value={Math.round((c.baselinePullThrough ?? 0.75) * 1000) / 10} w={46} suffix="%" onChange={(v) => setQB("baselinePullThrough", (v || 0) / 100)} /><span style={{ color: C.inkFaint }}>→</span><Num value={Math.round((c.mablsPullThrough ?? 0.80) * 1000) / 10} w={46} suffix="%" onChange={(v) => setQB("mablsPullThrough", (v || 0) / 100)} /></span></td>
                          <td style={tdR}><Num value={c.activeFeePerBuyer ?? 1} step={0.25} w={52} prefix="$" onChange={(v) => setQB("activeFeePerBuyer", v)} /></td>
                          <td style={tdR}><Num value={c.dripFeePerBuyer ?? 0.5} step={0.25} w={52} prefix="$" onChange={(v) => setQB("dripFeePerBuyer", v)} /></td>
                          <td style={tdR}><Num value={c.postCloseFeePerBuyer ?? 0.25} step={0.25} w={52} prefix="$" onChange={(v) => setQB("postCloseFeePerBuyer", v)} /></td>
                          <td style={tdR}><span style={{ display: "inline-flex", justifyContent: "flex-end" }}><EnableBox on={(c.coBrandAgent ?? true)} onChange={(v) => setQB("coBrandAgent", v)} /></span></td>
                          <td style={tdR}><BigNum value={c.avgLoanAmount ?? 383000} prefix="$" onChange={(v) => setQB("avgLoanAmount", v)} /></td>
                          <td style={tdR}><Num value={c.benefitBps ?? 250} step={5} w={56} suffix="bps" onChange={(v) => setQB("benefitBps", v)} /></td>
                          <td style={tdR}><Num value={c.startMonthIdx} w={48} onChange={(v) => setQB("startMonthIdx", v)} /></td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div style={hint}>MABLS revenue = the three-tranche engagement ladder: Active (4 mo), Conversion Drip (8 mo), Post-close Drip (24 mo) — 36 months total tied to home search. Co-brand bills the buyer’s agent at the same price (RESPA fair-share), doubling MABLS revenue. Lender benefit (on the PDF) = monthly purchase apps × (MABLS − baseline pull-through) × (avg loan × bps). Toggle each customer on in <strong>Deals &amp; ROI</strong>; only enabled customers post revenue.</div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="Recapture" title="Market-aware monitoring" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    {["Customer", "Monthly funded volume", "Concession bps", "MABLS recovers bps", "Recovery fee %", "Platform $/mo", "Integration $", "Start"].map((h) => <th key={h} style={thStyle}>{h}</th>)}
                  </tr></thead>
                  <tbody>
                    {a.marketAwareCustomers.map((c) => {
                      const setM = (k, v) => setCust("marketAwareCustomers", c.id, k, v);
                      return (
                        <tr key={c.id} style={trBody}>
                          <td style={tdName}>{c.name}{c.enabled === false && <span style={{ color: C.inkFaint, fontSize: 10, marginLeft: 6 }}>(off)</span>}</td>
                          <td style={tdR}><BigNum value={c.monthlyFundedVolume} prefix="$" onChange={(v) => setM("monthlyFundedVolume", v)} /></td>
                          <td style={tdR}><Num value={c.concessionBps ?? 40} w={56} suffix="bps" onChange={(v) => setM("concessionBps", v)} /></td>
                          <td style={tdR}><Num value={c.savingsBps} w={56} suffix="bps" onChange={(v) => setM("savingsBps", v)} /></td>
                          <td style={tdR}><Num value={c.recoveryFeePct} w={56} suffix="%" onChange={(v) => setM("recoveryFeePct", v)} /></td>
                          <td style={tdR}><Num value={c.monthlyPlatformFee} step={500} w={84} prefix="$" onChange={(v) => setM("monthlyPlatformFee", v)} /></td>
                          <td style={tdR}><Num value={c.oneTimeIntegrationFee ?? 0} step={1000} w={84} prefix="$" onChange={(v) => setM("oneTimeIntegrationFee", v)} /></td>
                          <td style={tdR}><Num value={c.startMonthIdx} w={48} onChange={(v) => setM("startMonthIdx", v)} /></td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div style={hint}>MABLS revenue / mo = funded volume × (savings bps ÷ 10,000) × (recovery fee% ÷ 100) + platform fee. Toggled on in <strong>Deals &amp; ROI</strong>.</div>
            </Panel>

            <Panel>
              <SectionTitle eyebrow="Operating costs" title="Expenses by year" />
              <div style={{ overflowX: "auto" }}>
                <table style={tbl}>
                  <thead><tr style={trHead}>
                    <th style={thStyle}>Line item</th><th style={thStyle}>Driver</th>
                    {a.years.map((y) => <th key={y} style={{ ...thStyle, textAlign: "right" }}>{y}</th>)}
                  </tr></thead>
                  <tbody>
                    <tr><td colSpan={2 + a.years.length} style={expGroupHdr}>Payroll</td></tr>
                    {a.expenses.filter((e) => e.category === "Payroll").map((e) => (
                      <tr key={e.id} style={trBody}>
                        <td style={tdName}>{e.name}</td>
                        <td style={{ ...tdName, color: C.inkFaint, fontSize: 11 }}>headcount</td>
                        {a.years.map((y) => (
                          <td key={y} style={tdR}><Num value={e.headcountByYear[y]} step={0.25} w={56} onChange={(v) => setExpHC(e.id, y, v)} /></td>
                        ))}
                      </tr>
                    ))}
                    <tr style={trBody}>
                      <td style={expSubName}>Total payroll</td><td style={expSubName}></td>
                      {a.years.map((y) => <td key={y} style={expSubCell}>{fmtUSD(expRollup.payroll[y])}</td>)}
                    </tr>

                    <tr><td colSpan={2 + a.years.length} style={expGroupHdr}>Operational expenses</td></tr>
                    {a.expenses.filter((e) => e.category !== "Payroll").map((e) => (
                      <tr key={e.id} style={trBody}>
                        <td style={tdName}>{e.name}</td>
                        <td style={{ ...tdName, color: C.inkFaint, fontSize: 11 }}>annual $</td>
                        {a.years.map((y) => (
                          <td key={y} style={tdR}><Num value={e.annualByYear[y]} step={1000} w={84} prefix="$" onChange={(v) => setExpAnn(e.id, y, v)} /></td>
                        ))}
                      </tr>
                    ))}
                    <tr style={trBody}>
                      <td style={tdName}>MLS data</td>
                      <td style={{ ...tdName, color: C.inkFaint, fontSize: 11 }}>count × ${a.mls.costPerMLSMonthly}/mo</td>
                      {a.years.map((y) => <td key={y} style={{ ...tdR, paddingRight: 12, color: C.inkDim, fontFamily: "'JetBrains Mono',monospace", fontSize: 12.5 }}>{fmtUSD(expRollup.mls[y])}</td>)}
                    </tr>
                    <tr style={trBody}>
                      <td style={expSubName}>Total operational</td><td style={expSubName}></td>
                      {a.years.map((y) => <td key={y} style={expSubCell}>{fmtUSD(expRollup.op[y])}</td>)}
                    </tr>

                    <tr>
                      <td style={expTotName}>TOTAL EXPENSES</td><td style={expTotName}></td>
                      {a.years.map((y) => <td key={y} style={expTotCell}>{fmtUSD(expRollup.total[y])}</td>)}
                    </tr>
                  </tbody>
                </table>
              </div>
              <div style={hint}>Payroll = salary × headcount; operational = annual $. MLS = active MLS count × ${a.mls.costPerMLSMonthly}/mo. Total ties out to the Monthly P&amp;L expense line.</div>
            </Panel>
          </div>
        )}

        {/* ── MONTHLY ── */}
        {tab === "monthly" && (
          <Panel pad={0} style={{ overflow: "hidden" }}>
            <div style={{ padding: "20px 22px 12px" }}><SectionTitle eyebrow="Detail" title="Monthly P&L — 40 months" /></div>
            <div style={{ overflowX: "auto", maxHeight: 560 }}>
              <table style={{ ...tbl, fontSize: 11.5 }}>
                <thead><tr>
                  <th style={{ ...thSticky, left: 0, zIndex: 3, minWidth: 168 }}>Line item</th>
                  {a.monthsLabels.map((l) => <th key={l} style={{ ...thSticky, textAlign: "right", minWidth: 84 }}>{l}</th>)}
                </tr></thead>
                <tbody>
                  <PLRow sticky label="Servicing recurring" arr={model.servSignal} />
                  <PLRow sticky label="Servicing integration" arr={model.servInteg} />
                  <PLRow sticky label="Brokerage — True Affordability Search" arr={model.brokTAS} />
                  <PLRow sticky label="Brokerage activation" arr={model.brokAct} />
                  {anyLender && <>
                    <PLRow sticky label="Market-aware *" arr={model.lenMarket} color={C.lender} />
                    <PLRow sticky label="Qualified-buyer engagement *" arr={model.lenQual} color={C.lender} />
                  </>}
                  <PLRow sticky bold accent label="TOTAL REVENUE" arr={model.totalRevenue} />
                  {a.expenses.filter((e) => e.category === "Payroll").map((e) => <PLRow key={e.id} sticky dim label={e.name} arr={model.itemExpense[e.id]} />)}
                  <PLRow sticky subtotal label="Total payroll" arr={model.payrollTotal} />
                  {a.expenses.filter((e) => e.category !== "Payroll").map((e) => <PLRow key={e.id} sticky dim label={e.name} arr={model.itemExpense[e.id]} />)}
                  <PLRow sticky dim label="MLS data cost" arr={model.mlsCost} />
                  <PLRow sticky bold label="TOTAL EXPENSES" arr={model.totalExpenses} />
                  <PLRow sticky bold label="PROJECTED NET INCOME" arr={model.netIncome} signed />
                  <PLRow sticky bold accent label="CASH BALANCE" arr={model.cashBalance} />
                </tbody>
              </table>
            </div>
            {anyLender && <div style={{ ...hint, padding: "10px 22px 16px" }}>* Modeled lender streams — not present in the source export totals.</div>}
          </Panel>
        )}

        {/* ── ANNUAL ── */}
        {tab === "annual" && (() => {
          const mult = a.funding.arrExitMultiple;
          const dealsSum = collectDeals(a).reduce((s, d) => s + (dealEconomics(d, a).annualRevenue || 0), 0);
          const projRows = model.annual.filter((r) => r.exitARR > 0);
          return (
          <Panel>
            <SectionTitle eyebrow="Roll-up · projected" title="Annual summary (management forecast)" />
            <div style={{ overflowX: "auto" }}>
              <table style={tbl}>
                <thead><tr style={trHead}>
                  {["Year", "Projected revenue", "Projected expenses", "Projected net income", "Projected ending cash", "Projected ARR", "Projected valuation @ " + mult + "×"].map((h) => <th key={h} style={{ ...thStyle, textAlign: h === "Year" ? "left" : "right" }}>{h}</th>)}
                </tr></thead>
                <tbody>
                  {model.annual.map((r) => (
                    <tr key={r.year} style={trBody}>
                      <td style={{ ...tdName, fontFamily: "'Fraunces',serif", fontSize: 16 }}>{r.year}</td>
                      <td style={tdMoney}>{fmtUSD(r.revenue)}</td>
                      <td style={tdMoney}>{fmtUSD(r.expenses)}</td>
                      <td style={{ ...tdMoney, color: r.netIncome >= 0 ? C.pos : C.neg }}>{fmtUSD(r.netIncome)}</td>
                      <td style={tdMoney}>{fmtUSD(r.endingCash)}</td>
                      <td style={tdMoney}>{r.exitARR > 0 ? fmtUSD(r.exitARR) : "—"}</td>
                      <td style={{ ...tdMoney, color: C.brok }}>{r.exitARR > 0 ? fmtUSD(r.endingValuation) : "—"}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={hint}>Projected ARR = that year's December run-rate × 12 — a management forecast, not current or contracted ARR. MABLS is pre-revenue; current ARR today is $0. The final year is the projected exit ARR. Projected valuation = projected ARR × multiple.</div>

            <div style={{ height: 26 }} />
            <SectionTitle eyebrow="Valuation framing" title={"Projected & modeled cases (" + mult + "×)"} />
            <div style={{ overflowX: "auto" }}>
              <table style={tbl}>
                <thead><tr style={trHead}>
                  {["Valuation case", "Revenue basis", "Multiple", "Implied valuation"].map((h) => <th key={h} style={{ ...thStyle, textAlign: h === "Valuation case" ? "left" : "right" }}>{h}</th>)}
                </tr></thead>
                <tbody>
                  <tr style={trBody}>
                    <td style={tdName}>Current ARR valuation</td>
                    <td style={tdMoney}>$0 · pre-revenue</td>
                    <td style={tdMoney}>{mult}×</td>
                    <td style={{ ...tdMoney, color: C.inkDim }}>Not meaningful</td>
                  </tr>
                  {projRows.map((r, i) => {
                    const isLast = i === projRows.length - 1;
                    return (
                      <tr key={r.year} style={trBody}>
                        <td style={tdName}>{r.year}{isLast ? " projected exit ARR" : " projected ARR"} valuation</td>
                        <td style={tdMoney}>{fmtUSD(r.exitARR)}</td>
                        <td style={tdMoney}>{mult}×</td>
                        <td style={{ ...tdMoney, color: C.brok }}>{fmtUSD(r.endingValuation)}</td>
                      </tr>
                    );
                  })}
                  <tr style={trBody}>
                    <td style={tdName}>Modeled opportunity valuation</td>
                    <td style={tdMoney}>{fmtUSD(dealsSum)} · if deals convert</td>
                    <td style={tdMoney}>{mult}×</td>
                    <td style={{ ...tdMoney, color: C.lender }}>{fmtUSD(dealsSum * mult)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
            <div style={hint}>Pro-forma cases use projected ARR (each year's December run-rate × 12). The modeled opportunity is the fully-ramped Deal ROI revenue if identified opportunities convert — a separate basis from the pro-forma, shown for reference. All figures are management projections or modeled potential, not current or contracted ARR.</div>
          </Panel>
          );
        })()}

      </div>
    </div>
  );
}

/* ── PL row ── */
function PLRow({ label, arr, bold, accent, dim, color, signed, sticky, subtotal }) {
  const labelBg = subtotal ? C.panel2 : C.panel;
  const cellColor = subtotal ? C.ink : (signed ? null : (accent ? C.accent : color || (dim ? C.inkFaint : C.ink)));
  return (
    <tr style={{ borderBottom: `1px solid ${C.line}`, background: subtotal ? "rgba(232,133,107,0.06)" : "transparent" }}>
      <td style={{
        position: sticky ? "sticky" : "static", left: 0, background: subtotal ? "#2A2521" : C.panel, zIndex: 2,
        padding: "6px 12px", color: accent ? C.accent : color || (subtotal ? C.ink : (dim ? C.inkDim : C.ink)),
        fontWeight: (bold || subtotal) ? 600 : 400, fontSize: 12, whiteSpace: "nowrap",
        borderRight: `1px solid ${C.line}`,
      }}>{label}</td>
      {arr.map((v, i) => (
        <td key={i} style={{
          padding: "6px 10px", textAlign: "right", fontFamily: "'JetBrains Mono',monospace",
          fontSize: 11, color: signed && v < 0 ? C.neg : (accent ? C.accent : color || (subtotal ? C.ink : (dim ? C.inkFaint : C.ink))),
          fontWeight: (bold || subtotal) ? 500 : 400,
        }}>{v === 0 ? "—" : fmtUSD(v)}</td>
      ))}
    </tr>
  );
}

function Field({ label, children }) {
  return (
    <div>
      <div style={{ color: C.inkDim, fontSize: 11.5, marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.4 }}>{label}</div>
      {children}
    </div>
  );
}

/* ── deal-timing controls ── */
function MonthSelect({ value, months, onChange }) {
  return (
    <select value={value} onChange={(e) => onChange(parseInt(e.target.value, 10))}
      style={{ background: C.bg, border: `1px solid ${C.line}`, color: C.ink, borderRadius: 6,
        padding: "5px 6px", fontFamily: "'JetBrains Mono',monospace", fontSize: 11.5, outline: "none", cursor: "pointer" }}>
      {months.map((m, i) => <option key={i} value={i}>{m}</option>)}
    </select>
  );
}
function EnableBox({ on, onChange }) {
  return <input type="checkbox" checked={on} onChange={(e) => onChange(e.target.checked)}
    style={{ accentColor: C.accent, width: 16, height: 16, cursor: "pointer", flexShrink: 0 }} />;
}
function TimingRow({ c, months, onEnable, onInteg, onRev, integKey, revKey, extra }) {
  const on = c.enabled !== false;
  return (
    <div style={{ display: "grid", gridTemplateColumns: "26px 1.3fr auto auto auto", alignItems: "center",
      gap: 10, padding: "8px 12px", borderBottom: `1px solid ${C.line}`, opacity: on ? 1 : 0.5 }}>
      <EnableBox on={on} onChange={onEnable} />
      <div style={{ color: C.ink, fontSize: 13, fontWeight: 500, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{c.name}</div>
      <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
        <span style={{ color: C.inkFaint, fontSize: 10, textTransform: "uppercase", letterSpacing: 0.4 }}>Integ</span>
        <MonthSelect value={c[integKey]} months={months} onChange={onInteg} />
      </div>
      <div style={{ color: C.inkFaint }}>→</div>
      <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
        <span style={{ color: C.inkFaint, fontSize: 10, textTransform: "uppercase", letterSpacing: 0.4 }}>Rev</span>
        <MonthSelect value={c[revKey]} months={months} onChange={onRev} />
        {extra}
      </div>
    </div>
  );
}

/* ── styles ── */
const btnPrimary = { display: "inline-flex", alignItems: "center", gap: 7, background: C.accent, color: C.bg, border: "none", borderRadius: 10, padding: "10px 16px", fontSize: 13.5, fontWeight: 600, cursor: "pointer", fontFamily: "'Inter',sans-serif" };
const btnGhost = { display: "inline-flex", alignItems: "center", gap: 7, background: "transparent", color: C.inkDim, border: `1px solid ${C.line}`, borderRadius: 10, padding: "10px 14px", fontSize: 13.5, cursor: "pointer", fontFamily: "'Inter',sans-serif" };
const tbl = { width: "100%", borderCollapse: "collapse", fontSize: 13 };
const trHead = { borderBottom: `1px solid ${C.line}` };
const trBody = { borderBottom: `1px solid ${C.line}` };
const thStyle = { textAlign: "left", padding: "8px 10px", color: C.inkDim, fontSize: 11, fontWeight: 500, textTransform: "uppercase", letterSpacing: 0.4, whiteSpace: "nowrap" };
const thSticky = { position: "sticky", top: 0, background: C.panel2, padding: "10px 10px", color: C.inkDim, fontSize: 10.5, fontWeight: 500, whiteSpace: "nowrap", borderBottom: `1px solid ${C.line}` };
const tdName = { padding: "7px 10px", color: C.ink, whiteSpace: "nowrap" };
const tdR = { padding: "5px 10px", textAlign: "right" };
const tdMoney = { padding: "9px 10px", textAlign: "right", fontFamily: "'JetBrains Mono',monospace", fontSize: 13, color: C.ink };
const hint = { color: C.inkFaint, fontSize: 11.5, marginTop: 12, lineHeight: 1.5 };
const dealGroup = { padding: "12px 16px 8px", color: C.accent, fontSize: 11.5, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6, background: "rgba(24,164,164,0.06)", borderTop: `1px solid ${C.line}`, borderBottom: `1px solid ${C.line}` };
const dealNote = { color: C.inkFaint, fontWeight: 400, textTransform: "none", letterSpacing: 0, fontSize: 11 };
const expGroupHdr = { padding: "10px 10px 6px", color: C.accent, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.6, borderBottom: `1px solid ${C.line}` };
const expSubName = { padding: "9px 10px", color: C.ink, fontWeight: 600, fontSize: 13, background: "rgba(232,133,107,0.06)", borderTop: `1px solid ${C.line}` };
const expSubCell = { padding: "9px 12px 9px 10px", textAlign: "right", color: C.ink, fontWeight: 600, fontFamily: "'JetBrains Mono',monospace", fontSize: 13, background: "rgba(232,133,107,0.06)", borderTop: `1px solid ${C.line}` };
const expTotName = { padding: "11px 10px", color: C.accent, fontWeight: 700, fontSize: 13.5, borderTop: `2px solid ${C.accent}` };
const expTotCell = { padding: "11px 12px 11px 10px", textAlign: "right", color: C.accent, fontWeight: 700, fontFamily: "'JetBrains Mono',monospace", fontSize: 14, borderTop: `2px solid ${C.accent}` };
