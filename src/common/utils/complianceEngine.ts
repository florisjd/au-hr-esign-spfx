import {
  IComplianceAlert,
  IEmployeeComplianceCheck,
  IModernAward,
  IOnboardingEnvelopeRecord
} from '../../webparts/hrOnboardingBuilder/models/IOnboardingModels';
import { calculateRetentionDateIso, formatAustralianDate } from './validationUtils';

function parseIsoDate(iso?: string): Date | undefined {
  if (!iso) {
    return undefined;
  }
  const d = new Date(`${iso.slice(0, 10)}T00:00:00`);
  return isNaN(d.getTime()) ? undefined : d;
}

function addMonths(date: Date, months: number): Date {
  const next = new Date(date.getTime());
  next.setMonth(next.getMonth() + months);
  return next;
}

function toIsoDate(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function diffDays(target: Date, today: Date): number {
  const msPerDay = 1000 * 60 * 60 * 24;
  return Math.round((target.getTime() - today.getTime()) / msPerDay);
}

/**
 * Computes real-time Australian Fair Work statutory milestones & licence expiry alerts.
 */
export function evaluateComplianceAlerts(
  envelopes: IOnboardingEnvelopeRecord[],
  checks: IEmployeeComplianceCheck[],
  isSmallBusinessEmployer: boolean,
  referenceDate: Date = new Date()
): IComplianceAlert[] {
  const today = new Date(
    referenceDate.getFullYear(),
    referenceDate.getMonth(),
    referenceDate.getDate()
  );
  const alerts: IComplianceAlert[] = [];

  for (const env of envelopes) {
    const start = parseIsoDate(env.startDate);

    // 1. Unsigned / Incomplete Pack reminder
    if (env.packStatus === 'Draft' || env.packStatus === 'Saved to SharePoint') {
      const due = start || today;
      const days = diffDays(due, today);
      if (days <= 14) {
        alerts.push({
          id: `sign-${env.envelopeId}`,
          envelopeId: env.envelopeId,
          employeeName: env.employeeName,
          employeeEmail: env.employeeEmail,
          category: 'Missing Signature',
          severity: days < 0 ? 'Critical' : 'Warning',
          title: `Onboarding pack not yet completed (${env.packStatus})`,
          detail:
            days < 0
              ? `Employee commenced ${Math.abs(days)} day(s) ago (${formatAustralianDate(env.startDate)}) without a completed pack status.`
              : `Employee commences in ${days} day(s) (${formatAustralianDate(env.startDate)}). Send pack for signing.`,
          dueDateIso: toIsoDate(due),
          daysRemaining: days,
          statutoryRef: 'Fair Work Act 2009 (Cth) - Pre-commencement records',
          folderAbsoluteUrl: env.folderAbsoluteUrl
        });
      }
    }

    if (!start) {
      continue;
    }

    // 2. Casual Conversion & CEIS Re-Issue Milestone (6 months, or 12 months for small business < 15 staff)
    if (env.employmentType === 'Casual') {
      const milestoneMonths = isSmallBusinessEmployer ? 12 : 6;
      const due = addMonths(start, milestoneMonths);
      const days = diffDays(due, today);
      if (days <= 45) {
        alerts.push({
          id: `ceis-${env.envelopeId}`,
          envelopeId: env.envelopeId,
          employeeName: env.employeeName,
          employeeEmail: env.employeeEmail,
          category: 'Casual Conversion / CEIS',
          severity: days <= 0 ? 'Critical' : days <= 21 ? 'Warning' : 'Info',
          title: `${milestoneMonths}-Month Casual CEIS Re-Issue & Conversion Milestone`,
          detail:
            days <= 0
              ? `Casual employee reached ${milestoneMonths} months on ${formatAustralianDate(toIsoDate(due))}. Re-issue the Casual Employment Information Statement (CEIS).`
              : `Reaches ${milestoneMonths} months on ${formatAustralianDate(toIsoDate(due))} (${days} days). Prepare CEIS re-issue and conversion review.`,
          dueDateIso: toIsoDate(due),
          daysRemaining: days,
          statutoryRef: 'Fair Work Act 2009 (Cth) s 125B & s 66AAB',
          folderAbsoluteUrl: env.folderAbsoluteUrl
        });
      }
    }

    // 3. Probation Review Milestone (Permanent / Fixed-Term)
    if (env.employmentType !== 'Contractor' && env.employmentType !== 'Casual') {
      const probationMonths = env.probationMonths && env.probationMonths > 0 ? env.probationMonths : 6;
      const probEnd = addMonths(start, probationMonths);
      const days = diffDays(probEnd, today);
      if (days >= -14 && days <= 30) {
        alerts.push({
          id: `prob-${env.envelopeId}`,
          envelopeId: env.envelopeId,
          employeeName: env.employeeName,
          employeeEmail: env.employeeEmail,
          category: 'Probation Review',
          severity: days <= 7 ? 'Critical' : 'Warning',
          title: `${probationMonths}-Month Probation Review Due`,
          detail:
            days < 0
              ? `Probation period ended ${Math.abs(days)} day(s) ago (${formatAustralianDate(toIsoDate(probEnd))}). Confirm completion in writing.`
              : `Probation ends on ${formatAustralianDate(toIsoDate(probEnd))} (${days} day(s) remaining) — review before unfair dismissal qualifying period ends.`,
          dueDateIso: toIsoDate(probEnd),
          daysRemaining: days,
          statutoryRef: 'Fair Work Act 2009 (Cth) s 383 (Minimum Employment Period)',
          folderAbsoluteUrl: env.folderAbsoluteUrl
        });
      }
    }

    // 4. Fixed-Term Contract Expiry & 2-Year Cap Check
    if (env.employmentType === 'Fixed-Term' && env.endDate) {
      const end = parseIsoDate(env.endDate);
      if (end) {
        const twoYearCap = addMonths(start, 24);
        if (end.getTime() > twoYearCap.getTime()) {
          alerts.push({
            id: `ftcap-${env.envelopeId}`,
            envelopeId: env.envelopeId,
            employeeName: env.employeeName,
            employeeEmail: env.employeeEmail,
            category: 'Fixed-Term Cap / Expiry',
            severity: 'Critical',
            title: 'Fixed-Term Contract Exceeds 2-Year Statutory Cap',
            detail: `Contract runs from ${formatAustralianDate(env.startDate)} to ${formatAustralianDate(env.endDate)} (>24 months). Verify a statutory exception applies.`,
            dueDateIso: env.endDate,
            daysRemaining: diffDays(end, today),
            statutoryRef: 'Fair Work Act 2009 (Cth) s 333E',
            folderAbsoluteUrl: env.folderAbsoluteUrl
          });
        }

        const daysToEnd = diffDays(end, today);
        if (daysToEnd <= 45) {
          alerts.push({
            id: `ftend-${env.envelopeId}`,
            envelopeId: env.envelopeId,
            employeeName: env.employeeName,
            employeeEmail: env.employeeEmail,
            category: 'Fixed-Term Cap / Expiry',
            severity: daysToEnd <= 14 ? 'Critical' : 'Warning',
            title: 'Fixed-Term Contract Expiring Soon',
            detail:
              daysToEnd < 0
                ? `Fixed-term contract expired ${Math.abs(daysToEnd)} day(s) ago (${formatAustralianDate(env.endDate)}).`
                : `Contract expires on ${formatAustralianDate(env.endDate)} (${daysToEnd} day(s) remaining).`,
            dueDateIso: env.endDate,
            daysRemaining: daysToEnd,
            statutoryRef: 'Fair Work Act 2009 (Cth) s 333E-333K',
            folderAbsoluteUrl: env.folderAbsoluteUrl
          });
        }
      }
    }
  }

  // 5. Licence, WWCC, Police Check & VEVO Visa Expiries
  for (const check of checks) {
    if (check.status === 'Verified / Resolved') {
      continue;
    }
    const exp = parseIsoDate(check.expiryDate);
    if (!exp) {
      continue;
    }
    const days = diffDays(exp, today);
    if (days <= 60) {
      alerts.push({
        id: `chk-${check.id || check.referenceNumber}`,
        envelopeId: check.envelopeId,
        employeeName: check.employeeName,
        employeeEmail: check.employeeEmail,
        category: 'Licence / Visa Expiry',
        severity: days <= 0 ? 'Critical' : days <= 30 ? 'Warning' : 'Info',
        title: `${check.checkType} ${days <= 0 ? 'Expired' : 'Expiring Soon'}`,
        detail:
          days <= 0
            ? `Ref ${check.referenceNumber || 'N/A'} expired ${Math.abs(days)} day(s) ago (${formatAustralianDate(check.expiryDate)}). Immediate renewal required.`
            : `Ref ${check.referenceNumber || 'N/A'} expires on ${formatAustralianDate(check.expiryDate)} (${days} day(s) remaining).`,
        dueDateIso: check.expiryDate,
        daysRemaining: days,
        statutoryRef:
          check.checkType === 'Visa / VEVO Right-to-Work'
            ? 'Migration Act 1958 (Cth) s 245AB'
            : 'State WHS / Industry Licensing Requirements',
        checkId: check.id
      });
    }
  }

  // Sort: Critical first, then earliest due date
  const severityRank: Record<string, number> = { Critical: 0, Warning: 1, Info: 2 };
  return alerts.sort((a, b) => {
    const rankDiff = severityRank[a.severity] - severityRank[b.severity];
    if (rankDiff !== 0) {
      return rankDiff;
    }
    return a.daysRemaining - b.daysRemaining;
  });
}

function escapeCsv(val: string | number | undefined): string {
  const str = String(val ?? '');
  if (str.includes(',') || str.includes('"') || str.includes('\n')) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

/**
 * Generates a Fair Work 7-Year Record Retention Compliance Audit CSV.
 */
export function buildRetentionAuditCsv(envelopes: IOnboardingEnvelopeRecord[]): string {
  const headers = [
    'EnvelopeId',
    'EmployeeName',
    'EmployeeEmail',
    'EmploymentType',
    'State',
    'StartDate',
    'AwardCode',
    'AwardClassification',
    'PaySummary',
    'DocumentCount',
    'PackStatus',
    'FairWorkRetentionUntil',
    'SharePointFolderUrl'
  ];

  const rows = envelopes.map(env => {
    const retentionIso = calculateRetentionDateIso(env.startDate).slice(0, 10);
    return [
      env.envelopeId,
      env.employeeName,
      env.employeeEmail,
      env.employmentType,
      env.state,
      env.startDate,
      env.awardCode,
      env.awardClassification,
      env.paySummary,
      env.selectedDocCodes.length,
      env.packStatus,
      retentionIso,
      env.folderAbsoluteUrl
    ]
      .map(escapeCsv)
      .join(',');
  });

  return [headers.join(','), ...rows].join('\r\n');
}

export type WageComplianceStatus = 'Below Minimum' | 'Compliant' | 'Manual Review';

export interface IWageReviewResult {
  envelopeId: string;
  employeeName: string;
  employmentType: string;
  awardCode: string;
  awardClassification: string;
  recordedPayText: string;
  recordedRateAud: number | undefined;
  rateUnit: 'Annual' | 'Hourly' | 'Unknown';
  minimumRequiredAud: number | undefined;
  varianceAud: number | undefined; // positive = above min, negative = shortfall
  status: WageComplianceStatus;
  note: string;
}

/**
 * Parses `PaySummary` stored in `Onboarding Envelopes` (e.g. "95000.00 (Annual Salary)" or "32.50 (Hourly Rate)")
 * and compares it against the active Fair Work Modern Award classification minimum.
 */
export function evaluateWageReview(
  envelopes: IOnboardingEnvelopeRecord[],
  awards: IModernAward[]
): IWageReviewResult[] {
  return envelopes.map(env => {
    if (env.employmentType === 'Contractor' || env.awardCode === 'AWARD_FREE') {
      return {
        envelopeId: env.envelopeId,
        employeeName: env.employeeName,
        employmentType: env.employmentType,
        awardCode: env.awardCode || 'AWARD_FREE',
        awardClassification: env.awardClassification || '-',
        recordedPayText: env.paySummary || '-',
        recordedRateAud: undefined,
        rateUnit: 'Unknown',
        minimumRequiredAud: undefined,
        varianceAud: undefined,
        status: 'Manual Review',
        note: 'Award-free or independent contractor — verify against National Minimum Wage / commercial terms.'
      };
    }

    const award = awards.find(a => a.awardCode === env.awardCode);
    const classification = award?.classifications.find(
      c => c.levelName === env.awardClassification
    );

    if (!award || !classification || classification.weeklyRateAud <= 0) {
      return {
        envelopeId: env.envelopeId,
        employeeName: env.employeeName,
        employmentType: env.employmentType,
        awardCode: env.awardCode || '-',
        awardClassification: env.awardClassification || '-',
        recordedPayText: env.paySummary || '-',
        recordedRateAud: undefined,
        rateUnit: 'Unknown',
        minimumRequiredAud: undefined,
        varianceAud: undefined,
        status: 'Manual Review',
        note: 'Award or classification not found in current awards dataset.'
      };
    }

    const numMatch = (env.paySummary || '').replace(/,/g, '').match(/(\d+(?:\.\d+)?)/);
    const recordedNum = numMatch ? parseFloat(numMatch[1]) : undefined;
    const isHourly = /hourly/i.test(env.paySummary || '');
    const isAnnual = /annual/i.test(env.paySummary || '');

    if (recordedNum === undefined || isNaN(recordedNum)) {
      return {
        envelopeId: env.envelopeId,
        employeeName: env.employeeName,
        employmentType: env.employmentType,
        awardCode: env.awardCode,
        awardClassification: env.awardClassification,
        recordedPayText: env.paySummary || '-',
        recordedRateAud: undefined,
        rateUnit: 'Unknown',
        minimumRequiredAud: undefined,
        varianceAud: undefined,
        status: 'Manual Review',
        note: 'Could not parse numeric pay rate from record.'
      };
    }

    let rateUnit: 'Annual' | 'Hourly' = isHourly ? 'Hourly' : 'Annual';
    if (!isHourly && !isAnnual) {
      rateUnit = recordedNum < 250 ? 'Hourly' : 'Annual';
    }

    let minimumRequiredAud: number;
    if (rateUnit === 'Hourly') {
      minimumRequiredAud =
        env.employmentType === 'Casual'
          ? classification.casualHourlyRateAud
          : classification.hourlyRateAud;
    } else {
      minimumRequiredAud = Number((classification.weeklyRateAud * 52).toFixed(2));
    }

    const variance = Number((recordedNum - minimumRequiredAud).toFixed(2));
    const isBelow = variance < 0;

    return {
      envelopeId: env.envelopeId,
      employeeName: env.employeeName,
      employmentType: env.employmentType,
      awardCode: env.awardCode,
      awardClassification: env.awardClassification,
      recordedPayText: env.paySummary,
      recordedRateAud: recordedNum,
      rateUnit,
      minimumRequiredAud,
      varianceAud: variance,
      status: isBelow ? 'Below Minimum' : 'Compliant',
      note: isBelow
        ? `Shortfall of $${Math.abs(variance).toFixed(2)} (${rateUnit}) below ${award.awardCode} minimum.`
        : `+$${variance.toFixed(2)} (${rateUnit}) above ${award.awardCode} minimum.`
    };
  });
}

/**
 * Applies a July 1 Fair Work Annual Wage Review percentage increase across all awards
 * so HR can preview and publish an updated `awards.json` directly to SharePoint.
 */
export function applyPercentageIncreaseToAwards(
  awards: IModernAward[],
  percentIncrease: number,
  effectiveDateIso: string
): IModernAward[] {
  const factor = 1 + percentIncrease / 100;
  return awards.map(award => ({
    ...award,
    effectiveDate: effectiveDateIso,
    classifications: award.classifications.map(c => ({
      ...c,
      weeklyRateAud: Number((c.weeklyRateAud * factor).toFixed(2)),
      hourlyRateAud: Number((c.hourlyRateAud * factor).toFixed(2)),
      casualHourlyRateAud: Number((c.casualHourlyRateAud * factor).toFixed(2))
    }))
  }));
}

export function buildWageReviewCsv(results: IWageReviewResult[]): string {
  const headers = [
    'EnvelopeId',
    'EmployeeName',
    'EmploymentType',
    'AwardCode',
    'Classification',
    'RecordedPay',
    'RateUnit',
    'MinimumRequiredAUD',
    'VarianceAUD',
    'ComplianceStatus',
    'Notes'
  ];

  const rows = results.map(r =>
    [
      r.envelopeId,
      r.employeeName,
      r.employmentType,
      r.awardCode,
      r.awardClassification,
      r.recordedPayText,
      r.rateUnit,
      r.minimumRequiredAud !== undefined ? r.minimumRequiredAud.toFixed(2) : '',
      r.varianceAud !== undefined ? r.varianceAud.toFixed(2) : '',
      r.status,
      r.note
    ]
      .map(escapeCsv)
      .join(',')
  );

  return [headers.join(','), ...rows].join('\r\n');
}
