export const PAID_LEAVE_ALLOWANCES = Object.freeze({
  SL: Object.freeze({ name: "Sick Leave", days: 4 }),
  PL: Object.freeze({ name: "Planned Leave", days: 8 }),
  CL: Object.freeze({ name: "Casual Leave", days: 8 }),
  DL: Object.freeze({ name: "Declared Holiday", days: 8 }),
});

export const APPROVED_HALF_DAY = "PHD";
export const TOTAL_PAID_LEAVE_ALLOWANCE = Object.values(PAID_LEAVE_ALLOWANCES)
  .reduce((total, { days }) => total + days, 0);

export function getFinancialYearStartYear(reportMonth) {
  const match = String(reportMonth ?? "").match(/^(\d{4})-(0[1-9]|1[0-2])$/);
  if (!match) throw new Error("The report month is invalid for annual paid-leave validation.");
  const year = Number(match[1]);
  return Number(match[2]) < 4 ? year - 1 : year;
}

function employeeKey(employee) {
  const personId = String(employee.personId ?? "").trim().toUpperCase();
  if (personId) return `id:${personId}`;
  const name = String(employee.name ?? "").trim().toLowerCase();
  if (name) return `name:${name}`;
  throw new Error("An employee has no ID or name for paid-leave tracking.");
}

function paidLeaveUsage(employees) {
  const usageByEmployee = new Map();
  for (const employee of employees) {
    const key = employeeKey(employee);
    let usage = usageByEmployee.get(key);
    if (!usage) {
      usage = {
        employeeName: employee.name || employee.personId || "Employee",
        approvedHalfDays: 0,
        counts: Object.fromEntries(Object.keys(PAID_LEAVE_ALLOWANCES).map((code) => [code, 0])),
      };
      usageByEmployee.set(key, usage);
    }

    for (const day of employee.dailyAttendance ?? []) {
      const enteredCode = String(day.status ?? "").trim().toUpperCase();
      const code = enteredCode === "DH" ? "DL" : enteredCode;
      if (code === APPROVED_HALF_DAY) usage.approvedHalfDays += 1;
      else if (Object.hasOwn(PAID_LEAVE_ALLOWANCES, code)) usage.counts[code] += 1;
    }
  }
  return usageByEmployee;
}

function daysUsed(usage) {
  if (!usage) return 0;
  return Object.values(usage.counts).reduce((total, days) => total + days, 0) + usage.approvedHalfDays / 2;
}

export function approvedHalfDayBalanceUpdates(before, current, earlier) {
  const previousUsage = paidLeaveUsage(before);
  const currentUsage = paidLeaveUsage(current);
  const earlierUsage = paidLeaveUsage(earlier);
  return current.flatMap((employee) => {
    const key = employeeKey(employee);
    const currentMonth = currentUsage.get(key);
    const earlierMonths = earlierUsage.get(key);
    const difference = (currentMonth.approvedHalfDays - (previousUsage.get(key)?.approvedHalfDays ?? 0)) / 2;
    let remaining;
    if (employee.leaveBalance != null && difference !== 0) {
      remaining = employee.leaveBalance - difference;
    } else if (employee.leaveBalance == null &&
        (currentMonth.approvedHalfDays || earlierMonths?.approvedHalfDays)) {
      remaining = TOTAL_PAID_LEAVE_ALLOWANCE - daysUsed(currentMonth) - daysUsed(earlierMonths);
    } else {
      return [];
    }
    if (remaining < 0) {
      throw new Error((employee.name || employee.personId) + " has insufficient paid leave for an approved half-day.");
    }
    return [{ employee, remaining: Math.min(remaining, TOTAL_PAID_LEAVE_ALLOWANCE) }];
  });
}

export function findAnnualPaidLeaveViolations(currentEmployees, historicalEmployees) {
  const currentUsage = paidLeaveUsage(currentEmployees);
  const historicalUsage = paidLeaveUsage(historicalEmployees);
  const violations = [];

  for (const [key, current] of currentUsage) {
    const historical = historicalUsage.get(key);
    const totalUsed = daysUsed(current) + daysUsed(historical);
    if ((current.approvedHalfDays || historical?.approvedHalfDays) && totalUsed > TOTAL_PAID_LEAVE_ALLOWANCE) {
      violations.push({
        employeeName: current.employeeName,
        code: "TOTAL",
        category: "Total paid leave",
        used: totalUsed,
        limit: TOTAL_PAID_LEAVE_ALLOWANCE,
      });
    }
    for (const [code, allowance] of Object.entries(PAID_LEAVE_ALLOWANCES)) {
      const used = current.counts[code] + (historical?.counts[code] ?? 0);
      if (used > allowance.days) {
        violations.push({
          employeeName: current.employeeName,
          code,
          category: allowance.name,
          used,
          limit: allowance.days,
        });
      }
    }
  }
  return violations;
}

export function probationEndFromJoiningDate(joiningDate) {
  const timestamp = typeof joiningDate === "string" ? Date.parse(joiningDate + "T00:00:00Z") : NaN;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(joiningDate) || !Number.isFinite(timestamp) ||
      new Date(timestamp).toISOString().slice(0, 10) !== joiningDate) {
    throw new TypeError("Enter a valid joining date in YYYY-MM-DD format.");
  }
  const date = new Date(timestamp);
  const day = date.getUTCDate();
  date.setUTCDate(1);
  date.setUTCMonth(date.getUTCMonth() + 7, 0);
  date.setUTCDate(Math.min(day, date.getUTCDate()));
  return date.toISOString().slice(0, 10);
}

export function firstPaidLeaveApril(probationEnd) {
  if (!probationEnd) return null;
  const year = Number(probationEnd.slice(0, 4));
  return probationEnd <= `${year}-04-01` ? `${year}-04` : `${year + 1}-04`;
}

export function hasPaidLeaveStatus(status) {
  const code = String(status ?? "").trim().toUpperCase();
  return code === APPROVED_HALF_DAY || code === "DH" || Object.hasOwn(PAID_LEAVE_ALLOWANCES, code);
}

export function calculatePaidLeaveBalances(current, earlier, reportMonth, closingBalances = [], probationEnds = {}) {
  const financialYear = getFinancialYearStartYear(reportMonth);
  const latestById = new Map();
  for (const balance of closingBalances) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(balance.month) || balance.month > reportMonth ||
        getFinancialYearStartYear(balance.month) !== financialYear ||
        !Number.isFinite(balance.remaining) || balance.remaining < 0 || balance.remaining > TOTAL_PAID_LEAVE_ALLOWANCE) continue;
    if (!latestById.has(balance.personId) || latestById.get(balance.personId).month < balance.month) {
      latestById.set(balance.personId, balance);
    }
  }
  const employees = [...earlier, ...current];
  const usage = paidLeaveUsage(employees.map((employee) => {
    const closing = latestById.get(employee.personId);
    if (!closing) return employee;
    return { ...employee, dailyAttendance: (employee.dailyAttendance ?? []).filter((day) => day.date?.slice(0, 7) > closing.month) };
  }));
  return current.map((employee) => ({
    employee,
    remaining: firstPaidLeaveApril(probationEnds[employee.personId]) > reportMonth ? 0
      : Math.max(0, (latestById.get(employee.personId)?.remaining ?? TOTAL_PAID_LEAVE_ALLOWANCE) - daysUsed(usage.get(employeeKey(employee)))),
  }));
}
