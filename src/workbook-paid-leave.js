import { extractDetailedReportEmployees } from "./reports.js";
import { calculatePaidLeaveBalances, firstPaidLeaveApril, hasPaidLeaveStatus, findAnnualPaidLeaveViolations, getFinancialYearStartYear } from "./paid-leaves.js";

export async function applyWorkbookPaidLeaveBalances(workbook, reportMonth, {
  records, closingBalances, probationEnds, loadWorkbook, validate = false,
}) {
  const financialYearStart = getFinancialYearStartYear(reportMonth);
  const firstFinancialMonth = `${financialYearStart}-04`;
  const lastFinancialMonth = `${financialYearStart + 1}-03`;
  const reportsByMonth = new Map();
  for (const record of records) {
    if (
      record.kind !== "detailed" ||
      !/^\d{4}-(0[1-9]|1[0-2])$/.test(record.reportMonth) ||
      record.reportMonth === reportMonth ||
      record.reportMonth < firstFinancialMonth ||
      record.reportMonth > lastFinancialMonth
    ) {
      continue;
    }
    const previous = reportsByMonth.get(record.reportMonth);
    const recordUpdatedAt = record.updatedAt || record.createdAt;
    const previousUpdatedAt = previous ? previous.updatedAt || previous.createdAt : "";
    if (!previous || recordUpdatedAt > previousUpdatedAt) {
      reportsByMonth.set(record.reportMonth, record);
    }
  }

  const historicalReports = await Promise.all([...reportsByMonth.values()].map(async (record) => ({
    month: record.reportMonth,
    employees: extractDetailedReportEmployees(await loadWorkbook(record.id)),
  })));
  const current = extractDetailedReportEmployees(workbook);
  if (validate) {
    const ineligible = current.find((employee) => firstPaidLeaveApril(probationEnds[employee.personId]) > reportMonth &&
      employee.dailyAttendance.some((day) => hasPaidLeaveStatus(day.status)));
    if (ineligible) throw new Error(`${ineligible.name} has paid leave before their first April allowance. Update the attendance status before saving.`);
  }
  const violations = validate ? findAnnualPaidLeaveViolations(current, historicalReports.flatMap((report) => report.employees)) : [];
  if (violations.length === 0) {
    const earlier = historicalReports.filter((report) => report.month < reportMonth)
      .flatMap((report) => report.employees);
    for (const { employee, remaining } of calculatePaidLeaveBalances(current, earlier, reportMonth, closingBalances, probationEnds)) {
      const { row, column } = employee.cellLocations.leaveBalance;
      workbook.worksheets[0].getCell(row, column).value = remaining;
    }
    return probationEnds;
  }

  const yearLabel = `${financialYearStart}-${financialYearStart + 1}`;
  const details = violations
    .map(({ employeeName, category, code, used, limit }) =>
      `${employeeName}: ${category} (${code}) ${used}/${limit}`,
    )
    .join("; ");
  throw new Error(
    `Annual paid-leave limits exceeded for FY ${yearLabel}: ${details}. Correct the status codes before saving.`,
  );
}
