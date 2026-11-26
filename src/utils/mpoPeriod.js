// Campaign periods that can cross a year boundary (e.g. Nov 2026 – Jan 2027).
//
// Storage model (unchanged columns): `months` holds month names in campaign order and
// `year` is the year of the FIRST month. Each time the list wraps (a month that is not
// later than the previous one), the following months belong to the next year.
// Existing single-year MPOs store months in calendar order, so they resolve unchanged.

export const MPO_MONTH_NAMES = ["January","February","March","April","May","June","July","August","September","October","November","December"];

const currentYear = () => new Date().getFullYear();

/** Month index (0-11) from "January", "Jan", "January 2027", "JAN-27"; -1 when unknown. */
export const mpoMonthIndex = (value = "") => {
  const word = String(value ?? "").trim().toLowerCase().split(/[\s\-/,]+/)[0] || "";
  if (word.length < 3) return -1;
  return MPO_MONTH_NAMES.findIndex((name) => name.toLowerCase() === word || name.slice(0, 3).toLowerCase() === word.slice(0, 3));
};

export const canonicalMpoMonth = (value = "") => {
  const index = mpoMonthIndex(value);
  return index >= 0 ? MPO_MONTH_NAMES[index] : "";
};

/** Year written in a schedule label ("January 2027" -> 2027, "Jan-27" -> 2027); null when absent. */
export const scheduleLabelYear = (value = "") => {
  const text = String(value ?? "");
  const full = text.match(/\b(19|20)\d{2}\b/);
  if (full) return Number(full[0]);
  const short = text.match(/^[A-Za-z]{3,9}[\s\-/']+(\d{2})$/);
  return short ? 2000 + Number(short[1]) : null;
};

const toPeriod = (monthIndex, year) => ({
  month: MPO_MONTH_NAMES[monthIndex],
  monthIndex,
  year,
  label: `${MPO_MONTH_NAMES[monthIndex]} ${year}`,
  sortKey: year * 12 + monthIndex,
});

/** ["November","December","January"], 2026 -> Nov 2026, Dec 2026, Jan 2027. */
export const resolveMpoPeriods = (months = [], startYear = "") => {
  let year = Number(startYear) || currentYear();
  let previous = -1;
  const periods = [];
  (Array.isArray(months) ? months : []).forEach((value) => {
    const index = mpoMonthIndex(value);
    if (index < 0) return;
    if (previous >= 0 && index <= previous) year += 1;
    previous = index;
    periods.push(toPeriod(index, year));
  });
  return periods;
};

export const getMpoPeriods = (mpo = {}) => {
  const months = Array.isArray(mpo?.months) && mpo.months.length ? mpo.months : (mpo?.month ? [mpo.month] : []);
  return resolveMpoPeriods(months, mpo?.year);
};

/** Year a given month falls in for this MPO; falls back to the MPO start year. */
export const getMpoMonthYear = (mpo = {}, monthValue = "") => {
  const index = mpoMonthIndex(monthValue);
  const match = getMpoPeriods(mpo).find((period) => period.monthIndex === index);
  return match ? match.year : (Number(mpo?.year) || currentYear());
};

/** Month + year for a spot, using the year in its label when present. */
export const resolveSpotPeriod = (spot = {}, mpo = {}) => {
  const label = spot?.scheduleMonth || "";
  const index = mpoMonthIndex(label);
  if (index < 0) return null;
  const year = scheduleLabelYear(label) ?? getMpoMonthYear(mpo, label);
  return toPeriod(index, year);
};

export const sortMpoPeriods = (periods = []) => {
  const seen = new Map();
  (periods || []).forEach((period) => {
    if (!period || !(period.monthIndex >= 0)) return;
    const normalized = toPeriod(period.monthIndex, Number(period.year) || currentYear());
    seen.set(normalized.sortKey, normalized);
  });
  return [...seen.values()].sort((a, b) => a.sortKey - b.sortKey);
};

/** Periods -> the stored fields { months, month, year }. */
export const periodsToMpoFields = (periods = []) => {
  const sorted = sortMpoPeriods(periods);
  return {
    months: sorted.map((period) => period.month),
    month: sorted[0]?.month || "",
    year: sorted.length ? String(sorted[0].year) : "",
  };
};

/** A campaign can cover at most 12 consecutive months, so month names stay unique. */
export const periodsFitOneCampaign = (periods = []) => {
  const sorted = sortMpoPeriods(periods);
  return !sorted.length || (sorted[sorted.length - 1].sortKey - sorted[0].sortKey) < 12;
};

/** "November, December 2026" or "November, December 2026, January 2027". */
export const formatMpoPeriods = (periods = [], { short = false } = {}) => {
  const sorted = sortMpoPeriods(periods);
  const name = (period) => (short ? period.month.slice(0, 3) : period.month);
  const byYear = [];
  sorted.forEach((period) => {
    const last = byYear[byYear.length - 1];
    if (last && last.year === period.year) last.names.push(name(period));
    else byYear.push({ year: period.year, names: [name(period)] });
  });
  return byYear.map((group) => `${group.names.join(short ? "/" : ", ")} ${group.year}`).join(short ? " – " : ", ");
};

export const formatMpoPeriod = (mpo = {}, options = {}) => {
  const periods = getMpoPeriods(mpo);
  if (periods.length) return formatMpoPeriods(periods, options);
  return [mpo?.month, mpo?.year].filter(Boolean).join(" ");
};
