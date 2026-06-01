const fs = require("fs");

const OUT = process.env.OUT || "tools/huatian-data.json";
const CODE = process.env.CODE || "002185";
const EAST_CODE = process.env.EAST_CODE || `SZ${CODE}`;
const SECUCODE = process.env.SECUCODE || `${CODE}.SZ`;
const SECI = process.env.SECI || `0.${CODE}`;
const COMPANY = process.env.COMPANY || "华天科技";
const THS_CODE = process.env.THS_CODE || CODE;
const EAST_F10 = "https://emweb.eastmoney.com/PC_HSF10/NewFinanceAnalysis/";
const EAST_F10_SEC = "https://emweb.securities.eastmoney.com/PC_HSF10/NewFinanceAnalysis/";

function fmtDate(d) {
  return d.toISOString().slice(0, 10);
}

function excelSerial(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  const utc = Date.UTC(y, m - 1, d);
  return Math.floor(utc / 86400000) + 25569;
}

function addMonths(date, months) {
  const d = new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + months + 1, 0));
  return d;
}

function quarterEndDates() {
  const out = [];
  let d = new Date(Date.UTC(2026, 2, 31));
  while (fmtDate(d) >= "2018-06-30") {
    out.push(fmtDate(d));
    d = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() - 2, 0));
  }
  return out;
}

function monthlyDates() {
  const out = ["2026-05-29", "2026-04-30"];
  let d = new Date(Date.UTC(2026, 2, 31));
  while (fmtDate(d) >= "2018-06-30") {
    out.push(fmtDate(d));
    d = addMonths(d, -1);
  }
  return out;
}

function assignedQuarterReportDate(monthDate) {
  const [year, month] = monthDate.split("-").map(Number);
  if (month <= 3) return `${year - 1}-12-31`;
  if (month <= 6) return `${year}-03-31`;
  if (month <= 9) return `${year}-06-30`;
  return `${year}-09-30`;
}

async function getText(url, options = {}) {
  const res = await fetch(url, {
    headers: {
      Referer: "https://emweb.eastmoney.com/",
      "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
      ...options.headers,
    },
  });
  if (!res.ok) throw new Error(`${res.status} ${url}`);
  return await res.text();
}

async function getJson(url) {
  return JSON.parse(await getText(url));
}

async function fetchKlines() {
  const url =
    `https://push2his.eastmoney.com/api/qt/stock/kline/get?secid=${SECI}` +
    "&klt=101&fqt=0&beg=20180601&end=20260601" +
    "&fields1=f1,f2,f3,f4,f5,f6&fields2=f51,f52,f53,f54,f55,f56";
  const json = await getJson(url);
  const rows = json.data.klines.map((line) => {
    const [date, open, close, high, low, volume] = line.split(",");
    return { date, open: +open, close: +close, high: +high, low: +low, volume: +volume };
  });
  return rows;
}

async function fetchFinanceDates(tab, reportDateType = "0") {
  const url =
    EAST_F10 +
    `${tab}DateAjaxNew?` +
    new URLSearchParams({ companyType: "4", reportDateType, code: EAST_CODE });
  const json = await getJson(url);
  return json.data.map((x) => x.REPORT_DATE.slice(0, 10));
}

async function fetchReport(tab, dates, reportType = "1") {
  const out = [];
  for (let i = 0; i < dates.length; i += 5) {
    const chunk = dates.slice(i, i + 5);
    const url =
      EAST_F10 +
      `${tab}AjaxNew?` +
      new URLSearchParams({
        companyType: "4",
        reportDateType: "0",
        reportType,
        dates: chunk.join(","),
        code: EAST_CODE,
      });
    const json = await getJson(url);
    out.push(...json.data);
  }
  return out;
}

async function fetchZyzbNotice() {
  const out = [];
  for (const type of ["0"]) {
    const url = `${EAST_F10_SEC}ZYZBAjaxNew?code=${EAST_CODE}&type=${type}`;
    const json = await getJson(url);
    out.push(...json.data);
  }
  return out;
}

function parseCnNumber(text) {
  const n = parseFloat(text.replace(/,/g, ""));
  if (text.includes("亿")) return n;
  if (text.includes("万")) return n / 10000;
  return n / 1e8;
}

async function fetchEquityChanges() {
  const res = await fetch(`https://basic.10jqka.com.cn/${THS_CODE}/equity.html`, {
    headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" },
  });
  const buf = await res.arrayBuffer();
  const text = new TextDecoder("gb18030").decode(buf);
  const start = text.indexOf("A股历次股本变动");
  const section = text.slice(start, text.indexOf("</tbody>", start) + 8);
  const rows = [];
  for (const row of section.matchAll(/<tr class="J_pageritem[^>]*>([\s\S]*?)<\/tr>/g)) {
    const cells = Array.from(row[1].matchAll(/<td[^>]*>([\s\S]*?)<\/td>/g), (m) =>
      m[1].replace(/<[^>]+>/g, "").replace(/\s+/g, "").trim()
    );
    if (cells.length >= 5) {
      rows.push({
        date: cells[0],
        reason: cells[1],
        total: parseCnNumber(cells[2]),
        floatA: parseCnNumber(cells[3]),
        restrictedA: parseCnNumber(cells[4]),
      });
    }
  }
  rows.sort((a, b) => a.date.localeCompare(b.date));
  return rows;
}

async function fetchForecast() {
  const res = await fetch(`https://basic.10jqka.com.cn/${THS_CODE}/worth.html`, {
    headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" },
  });
  const buf = await res.arrayBuffer();
  const text = new TextDecoder("gb18030").decode(buf);
  const netProfitMatch = text.match(/预测2026年净利润\s*<strong>([^<]+)<\/strong>\s*亿元/);
  const revenueMatch = text.match(/预测2026（平均）[\s\S]*?营业收入\(元\)[\s\S]*?<span>\s*([^<]+)\s*<\/span>/);
  return {
    netProfit2026: netProfitMatch ? parseFloat(netProfitMatch[1]) : null,
    revenue2026: revenueMatch ? parseCnNumber(revenueMatch[1]) : null,
    sourceDate: "2026-05-31",
    source: "同花顺F10-盈利预测/详细指标预测",
  };
}

function latestTradingOnOrBefore(klines, date) {
  let last = null;
  for (const k of klines) {
    if (k.date <= date) last = k;
    else break;
  }
  if (!last) throw new Error(`No trading day before ${date}`);
  return last;
}

function sharesOnOrBefore(changes, date) {
  let last = null;
  for (const row of changes) {
    if (row.date <= date) last = row;
    else break;
  }
  if (!last) throw new Error(`No share capital before ${date}`);
  return last;
}

function mean(values) {
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function stdPopulation(values) {
  const avg = mean(values);
  return Math.sqrt(values.reduce((sum, value) => sum + (value - avg) ** 2, 0) / values.length);
}

function percentileRank(values, value) {
  const xs = values.filter((x) => Number.isFinite(x)).sort((a, b) => a - b);
  if (!xs.length || !Number.isFinite(value)) return null;
  if (value <= xs[0]) return 0;
  if (value >= xs[xs.length - 1]) return 1;
  for (let i = 0; i < xs.length - 1; i++) {
    if (value >= xs[i] && value <= xs[i + 1]) {
      if (xs[i] === xs[i + 1]) return i / (xs.length - 1);
      return (i + (value - xs[i]) / (xs[i + 1] - xs[i])) / (xs.length - 1);
    }
  }
  return null;
}

function makeStats(values) {
  const xs = values.filter((x) => Number.isFinite(x) && x > 0);
  if (!xs.length) return { mean: null, std: null, high: null, low: null, high05: null, low05: null, halfStd: null };
  const avg = mean(xs);
  const std = stdPopulation(xs);
  return {
    mean: round(avg, 6),
    std: round(std, 6),
    halfStd: round(std * 0.5, 6),
    high05: round(avg + std * 0.5, 6),
    low05: round(avg - std * 0.5, 6),
    high: round(avg + std, 6),
    low: round(avg - std, 6),
  };
}

function disclosureTtm(financeRecords, date) {
  const latestFour = financeRecords
    .filter((row) => row.noticeDate && row.noticeDate <= date)
    .sort((a, b) => b.reportDate.localeCompare(a.reportDate))
    .slice(0, 4);
  if (latestFour.length < 4) {
    return {
      disclosureReportDates: latestFour.map((row) => row.reportDate),
      ttmRevenueDisclosure: null,
      ttmProfitDisclosure: null,
    };
  }
  return {
    disclosureReportDates: latestFour.map((row) => row.reportDate),
    ttmRevenueDisclosure: round(latestFour.reduce((sum, row) => sum + row.revenue, 0), 6),
    ttmProfitDisclosure: round(latestFour.reduce((sum, row) => sum + row.parentProfit, 0), 6),
  };
}

function pct(values, p) {
  const xs = values.filter((x) => Number.isFinite(x) && x > 0).sort((a, b) => a - b);
  if (!xs.length) return null;
  const pos = (xs.length - 1) * p;
  const lo = Math.floor(pos);
  const hi = Math.ceil(pos);
  if (lo === hi) return xs[lo];
  return xs[lo] + (xs[hi] - xs[lo]) * (pos - lo);
}

function round(x, n = 6) {
  return x == null || !Number.isFinite(x) ? null : +x.toFixed(n);
}

(async () => {
  const [klines, lrbDates, balanceDates, equityChanges, forecast] = await Promise.all([
    fetchKlines(),
    fetchFinanceDates("lrb", "2"),
    fetchFinanceDates("zcfzb", "0"),
    fetchEquityChanges(),
    fetchForecast(),
  ]);
  const quarterDates = quarterEndDates();
  const neededDates = lrbDates.filter((d) => d >= "2018-03-31" && d <= "2026-03-31");
  const [lrbRows, balanceRows, noticeRows] = await Promise.all([
    fetchReport("lrb", neededDates, "2"),
    fetchReport("zcfzb", balanceDates.filter((d) => d >= "2018-03-31" && d <= "2026-03-31"), "1"),
    fetchZyzbNotice(),
  ]);

  const lrb = Object.fromEntries(lrbRows.map((x) => [x.REPORT_DATE.slice(0, 10), x]));
  const bal = Object.fromEntries(balanceRows.map((x) => [x.REPORT_DATE.slice(0, 10), x]));
  const notice = Object.fromEntries(noticeRows.map((x) => [x.REPORT_DATE.slice(0, 10), x.NOTICE_DATE?.slice(0, 10)]));

  function quarterFinancial(date) {
    const inc = lrb[date];
    const bs = bal[date];
    if (!inc || !bs) throw new Error(`Missing financial row ${date}`);
    const revenue = inc.TOTAL_OPERATE_INCOME / 1e8;
    const parentProfit = inc.PARENT_NETPROFIT / 1e8;
    const grossProfit = (inc.TOTAL_OPERATE_INCOME - inc.OPERATE_COST) / 1e8;
    return {
      reportDate: date,
      noticeDate: notice[date] || inc.NOTICE_DATE?.slice(0, 10) || bs.NOTICE_DATE?.slice(0, 10),
      revenue: round(revenue, 6),
      parentProfit: round(parentProfit, 6),
      deductProfit: round(inc.DEDUCT_PARENT_NETPROFIT / 1e8, 6),
      netMargin: round((inc.NETPROFIT || inc.PARENT_NETPROFIT) / inc.TOTAL_OPERATE_INCOME, 6),
      grossMargin: round(grossProfit / revenue, 6),
      operatingCost: round(inc.OPERATE_COST / 1e8, 6),
      sellingExpense: round((inc.SALE_EXPENSE || 0) / 1e8, 6),
      rdExpense: round((inc.RESEARCH_EXPENSE || inc.ME_RESEARCH_EXPENSE || 0) / 1e8, 6),
      accountsReceivable: round(bs.ACCOUNTS_RECE / 1e8, 6),
      inventory: round(bs.INVENTORY / 1e8, 6),
    };
  }

  const financeRecords = neededDates.map((date) => quarterFinancial(date));
  const financeByReportDate = Object.fromEntries(financeRecords.map((row) => [row.reportDate, row]));

  function assignedFinanceForMonth(date) {
    const targetReportDate = assignedQuarterReportDate(date);
    const direct = financeByReportDate[targetReportDate];
    if (direct) {
      return {
        ...direct,
        targetReportDate,
        fallbackUsed: false,
        mappingNote: `${targetReportDate}报告期归属`,
      };
    }
    const fallback = financeRecords
      .filter((row) => row.reportDate < targetReportDate && row.noticeDate && row.noticeDate <= date)
      .sort((a, b) => b.reportDate.localeCompare(a.reportDate))[0];
    if (!fallback) throw new Error(`No fallback financial report for ${date}`);
    return {
      ...fallback,
      targetReportDate,
      fallbackUsed: true,
      mappingNote: `${targetReportDate}未披露，沿用${fallback.reportDate}`,
    };
  }

  const quarterRows = quarterDates.map((date) => {
    const trading = latestTradingOnOrBefore(klines, date);
    const shares = sharesOnOrBefore(equityChanges, trading.date);
    const totalMarketCap = shares.total * trading.close;
    return {
      rowDate: date,
      rowSerial: excelSerial(date),
      closeDate: trading.date,
      closeSerial: excelSerial(trading.date),
      close: trading.close,
      shares: round(shares.floatA, 6),
      totalShares: round(shares.total, 6),
      marketCap: round(shares.floatA * trading.close, 6),
      totalMarketCap: round(totalMarketCap, 6),
      ...quarterFinancial(date),
    };
  });

  for (let i = 0; i < quarterRows.length; i++) {
    const ttmRows = quarterRows.slice(i, i + 4);
    if (ttmRows.length === 4) {
      const ttmRevenue = ttmRows.reduce((sum, row) => sum + row.revenue, 0);
      const ttmProfit = ttmRows.reduce((sum, row) => sum + row.parentProfit, 0);
      quarterRows[i].ttmRevenueQuarter = round(ttmRevenue, 6);
      quarterRows[i].ttmProfitQuarter = round(ttmProfit, 6);
      quarterRows[i].peTtmQuarter = ttmProfit > 0 ? round(quarterRows[i].totalMarketCap / ttmProfit, 6) : null;
      quarterRows[i].psTtmQuarter = ttmRevenue > 0 ? round(quarterRows[i].totalMarketCap / ttmRevenue, 6) : null;
    }
  }

  const monthlyRows = monthlyDates().map((date) => {
    const trading = latestTradingOnOrBefore(klines, date);
    const shares = sharesOnOrBefore(equityChanges, trading.date);
    const available = assignedFinanceForMonth(date);
    const disclosure = disclosureTtm(financeRecords, trading.date);
    const totalMarketCap = shares.total * trading.close;
    return {
      rowDate: date,
      rowSerial: excelSerial(date),
      closeDate: trading.date,
      closeSerial: excelSerial(trading.date),
      close: trading.close,
      shares: round(shares.floatA, 6),
      totalShares: round(shares.total, 6),
      marketCap: round(shares.floatA * trading.close, 6),
      totalMarketCap: round(totalMarketCap, 6),
      ...quarterFinancial(available.reportDate),
      targetReportDate: available.targetReportDate,
      usedReportDate: available.reportDate,
      usedNoticeDate: available.noticeDate,
      fallbackUsed: available.fallbackUsed,
      mappingNote: available.mappingNote,
      ...disclosure,
      peTtmDisclosure:
        disclosure.ttmProfitDisclosure && disclosure.ttmProfitDisclosure > 0
          ? round(totalMarketCap / disclosure.ttmProfitDisclosure, 6)
          : null,
      psTtmDisclosure:
        disclosure.ttmRevenueDisclosure && disclosure.ttmRevenueDisclosure > 0
          ? round(totalMarketCap / disclosure.ttmRevenueDisclosure, 6)
          : null,
    };
  });

  const monthlyPeSample = monthlyRows.map((row) => row.peTtmDisclosure).filter((x) => Number.isFinite(x) && x > 0).slice(0, 36);
  const monthlyPsSample = monthlyRows.map((row) => row.psTtmDisclosure).filter((x) => Number.isFinite(x) && x > 0).slice(0, 36);
  const monthlyStats = {
    pe: makeStats(monthlyPeSample),
    ps: makeStats(monthlyPsSample),
  };
  for (const row of monthlyRows) {
    row.peMean3Y = monthlyStats.pe.mean;
    row.peStd3Y = monthlyStats.pe.std;
    row.peHalfStd3Y = monthlyStats.pe.halfStd;
    row.peHighHalf3Y = monthlyStats.pe.high05;
    row.peLowHalf3Y = monthlyStats.pe.low05;
    row.peHigh3Y = monthlyStats.pe.high;
    row.peLow3Y = monthlyStats.pe.low;
    row.pePercentile3Y = round(percentileRank(monthlyPeSample, row.peTtmDisclosure), 6);
    row.psMean3Y = monthlyStats.ps.mean;
    row.psStd3Y = monthlyStats.ps.std;
    row.psHalfStd3Y = monthlyStats.ps.halfStd;
    row.psHighHalf3Y = monthlyStats.ps.high05;
    row.psLowHalf3Y = monthlyStats.ps.low05;
    row.psHigh3Y = monthlyStats.ps.high;
    row.psLow3Y = monthlyStats.ps.low;
    row.psPercentile3Y = round(percentileRank(monthlyPsSample, row.psTtmDisclosure), 6);
  }

  const quarterPeSample = quarterRows.map((row) => row.peTtmQuarter).filter((x) => Number.isFinite(x) && x > 0).slice(0, 12);
  const quarterPsSample = quarterRows.map((row) => row.psTtmQuarter).filter((x) => Number.isFinite(x) && x > 0).slice(0, 12);
  const quarterStats = {
    pe: makeStats(quarterPeSample),
    ps: makeStats(quarterPsSample),
  };
  for (const row of quarterRows) {
    row.peMean3Y = quarterStats.pe.mean;
    row.peStd3Y = quarterStats.pe.std;
    row.peHalfStd3Y = quarterStats.pe.halfStd;
    row.peHighHalf3Y = quarterStats.pe.high05;
    row.peLowHalf3Y = quarterStats.pe.low05;
    row.peHigh3Y = quarterStats.pe.high;
    row.peLow3Y = quarterStats.pe.low;
    row.pePercentile3Y = round(percentileRank(quarterPeSample, row.peTtmQuarter), 6);
    row.psMean3Y = quarterStats.ps.mean;
    row.psStd3Y = quarterStats.ps.std;
    row.psHalfStd3Y = quarterStats.ps.halfStd;
    row.psHighHalf3Y = quarterStats.ps.high05;
    row.psLowHalf3Y = quarterStats.ps.low05;
    row.psHigh3Y = quarterStats.ps.high;
    row.psLow3Y = quarterStats.ps.low;
    row.psPercentile3Y = round(percentileRank(quarterPsSample, row.psTtmQuarter), 6);
  }

  const byDate = Object.fromEntries(quarterRows.map((q) => [q.reportDate, q]));
  const q2025 = ["2025-06-30", "2025-09-30", "2025-12-31"].map((d) => byDate[d]);
  const q1_2026 = byDate["2026-03-31"];
  const annual2025Rows = ["2025-03-31", "2025-06-30", "2025-09-30", "2025-12-31"].map((d) => byDate[d]).filter(Boolean);
  const annualRevenue2025 = annual2025Rows.reduce((s, q) => s + q.revenue, 0);
  const annualProfit2025 = annual2025Rows.reduce((s, q) => s + q.parentProfit, 0);
  const annualDeductProfit2025 = annual2025Rows.reduce((s, q) => s + q.deductProfit, 0);
  const revenueQ2Share = q2025[0].revenue / q2025.reduce((s, q) => s + q.revenue, 0);
  const profitQ2Share = q2025[0].parentProfit / q2025.reduce((s, q) => s + q.parentProfit, 0);
  const expectedRevenueQ2 = (forecast.revenue2026 - q1_2026.revenue) * revenueQ2Share;
  const expectedProfitQ2 = (forecast.netProfit2026 - q1_2026.parentProfit) * profitQ2Share;

  function ttm(metric, dates) {
    return dates.reduce((s, d) => s + byDate[d][metric], 0);
  }
  const current = monthlyRows[0];
  const q1Dates = ["2026-03-31", "2025-12-31", "2025-09-30", "2025-06-30"];
  const expectedDatesBase = ["2026-03-31", "2025-12-31", "2025-09-30"];
  const revenueTtmQ1 = ttm("revenue", q1Dates);
  const profitTtmQ1 = ttm("parentProfit", q1Dates);
  const revenueTtmQ2Expected = expectedDatesBase.reduce((s, d) => s + byDate[d].revenue, 0) + expectedRevenueQ2;
  const profitTtmQ2Expected = expectedDatesBase.reduce((s, d) => s + byDate[d].parentProfit, 0) + expectedProfitQ2;

  const historical = monthlyRows
    .map((m) => {
      if (!m.peTtmDisclosure || !m.psTtmDisclosure) return null;
      return { date: m.rowDate, pe: m.peTtmDisclosure, ps: m.psTtmDisclosure };
    })
    .filter(Boolean);
  const peVals = historical.map((x) => x.pe).filter((x) => x > 0 && x < 300);
  const psVals = historical.map((x) => x.ps).filter((x) => x > 0 && x < 10);
  const pe = { low: pct(peVals, 0.2), mean: peVals.reduce((a, b) => a + b, 0) / peVals.length, high: pct(peVals, 0.8) };
  const ps = { low: pct(psVals, 0.2), mean: psVals.reduce((a, b) => a + b, 0) / psVals.length, high: pct(psVals, 0.8) };

  const data = {
    company: COMPANY,
    code: SECUCODE,
    asOf: "2026-06-01",
    closeDate: current.closeDate,
    currentClose: current.close,
    currentMarketCap: current.totalMarketCap,
    currentShares: current.totalShares,
    currentFloatMarketCap: current.marketCap,
    currentFloatShares: current.shares,
    forecast: {
      ...forecast,
      expectedRevenueQ2: round(expectedRevenueQ2, 6),
      expectedProfitQ2: round(expectedProfitQ2, 6),
      revenueQ2Share2025: round(revenueQ2Share, 6),
      profitQ2Share2025: round(profitQ2Share, 6),
      revenueTtmQ1: round(revenueTtmQ1, 6),
      profitTtmQ1: round(profitTtmQ1, 6),
      revenueTtmQ2Expected: round(revenueTtmQ2Expected, 6),
      profitTtmQ2Expected: round(profitTtmQ2Expected, 6),
      annualRevenue2025: round(annualRevenue2025, 6),
      annualProfit2025: round(annualProfit2025, 6),
      annualDeductProfit2025: round(annualDeductProfit2025, 6),
      forecastRevenueGrowth: round(forecast.revenue2026 / annualRevenue2025 - 1, 6),
      forecastProfitGrowth: round(forecast.netProfit2026 / annualProfit2025 - 1, 6),
      forecastDeductBaseProfitGrowth: round(forecast.netProfit2026 / annualDeductProfit2025 - 1, 6),
    },
    valuationMultiples: {
      pe: { low05: round(monthlyStats.pe.low05, 3), low: round(monthlyStats.pe.low, 3), mean: round(monthlyStats.pe.mean, 3), high05: round(monthlyStats.pe.high05, 3), high: round(monthlyStats.pe.high, 3), doubleLow: round(monthlyStats.pe.low * 2, 3) },
      ps: { low05: round(monthlyStats.ps.low05, 3), low: round(monthlyStats.ps.low, 3), mean: round(monthlyStats.ps.mean, 3), high05: round(monthlyStats.ps.high05, 3), high: round(monthlyStats.ps.high, 3), doubleLow: round(monthlyStats.ps.low * 2, 3) },
      monthly: {
        pe: { low05: round(monthlyStats.pe.low05, 3), low: round(monthlyStats.pe.low, 3), mean: round(monthlyStats.pe.mean, 3), high05: round(monthlyStats.pe.high05, 3), high: round(monthlyStats.pe.high, 3), std: round(monthlyStats.pe.std, 3), halfStd: round(monthlyStats.pe.halfStd, 3) },
        ps: { low05: round(monthlyStats.ps.low05, 3), low: round(monthlyStats.ps.low, 3), mean: round(monthlyStats.ps.mean, 3), high05: round(monthlyStats.ps.high05, 3), high: round(monthlyStats.ps.high, 3), std: round(monthlyStats.ps.std, 3), halfStd: round(monthlyStats.ps.halfStd, 3) },
      },
      quarterly: {
        pe: { low05: round(quarterStats.pe.low05, 3), low: round(quarterStats.pe.low, 3), mean: round(quarterStats.pe.mean, 3), high05: round(quarterStats.pe.high05, 3), high: round(quarterStats.pe.high, 3), std: round(quarterStats.pe.std, 3), halfStd: round(quarterStats.pe.halfStd, 3) },
        ps: { low05: round(quarterStats.ps.low05, 3), low: round(quarterStats.ps.low, 3), mean: round(quarterStats.ps.mean, 3), high05: round(quarterStats.ps.high05, 3), high: round(quarterStats.ps.high, 3), std: round(quarterStats.ps.std, 3), halfStd: round(quarterStats.ps.halfStd, 3) },
      },
    },
    monthlyRows,
    quarterRows,
    equityChanges,
    sources: [
      "东方财富历史K线接口：不复权日线收盘价",
      "东方财富F10：主要指标、利润表、资产负债表及财报发布日期",
      "同花顺F10：股本结构/历次股本变动、盈利预测",
      "小乐财报：历史PE TTM抽样校验",
    ],
  };
  fs.writeFileSync(OUT, JSON.stringify(data, null, 2), "utf8");
  console.log(`wrote ${OUT}`);
  console.log({
    currentClose: data.currentClose,
    currentMarketCap: data.currentMarketCap,
    forecast: data.forecast,
    valuationMultiples: data.valuationMultiples,
  });
})();
