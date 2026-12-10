export type EmploymentType =
  | 'Full-Time'
  | 'Part-Time'
  | 'Casual'
  | 'Fixed-Term'
  | 'Contractor';

export type AustralianState =
  | 'NSW'
  | 'VIC'
  | 'QLD'
  | 'WA'
  | 'SA'
  | 'TAS'
  | 'ACT'
  | 'NT';

export type DocumentCategory =
  | 'Employment Contract'
  | 'Fair Work Mandatory'
  | 'ATO Mandatory'
  | 'Deed'
  | 'Company Policy';

export type PackStatus =
  | 'Draft'
  | 'Saved to SharePoint'
  | 'Sent for Signature'
  | 'Completed';

export interface ILegalDocumentDefinition {
  code: string;
  title: string;
  shortTitle: string;
  category: DocumentCategory;
  statutoryAuthority: string;
  description: string;
  appliesToTypes: EmploymentType[];
  appliesToStates: Array<AustralianState | 'ALL'>;
  isMandatoryForMatch: boolean;
  requiresSignature: boolean;
  isPrefillable: boolean;
  templateVersion: string;
  legalNote: string;
}

export interface IAwardClassification {
  code: string;
  levelName: string;
  weeklyRateAud: number;
  hourlyRateAud: number;
  casualHourlyRateAud: number;
}

export interface IModernAward {
  awardCode: string;
  awardName: string;
  industry: string;
  effectiveDate: string;
  classifications: IAwardClassification[];
}

export interface ICompanySettings {
  id?: number;
  legalEntityName: string;
  tradingName: string;
  abn: string;
  registeredAddress: string;
  defaultSuperFundName: string;
  defaultSuperFundUsi: string;
  hrContactName: string;
  hrContactTitle: string;
  hrContactEmail: string;
}

export interface IEmployeePrefillData {
  // Hire Profile
  employmentType: EmploymentType;
  state: AustralianState;
  startDate: string; // YYYY-MM-DD
  endDate?: string; // For Fixed-Term / Contractor

  // Employee Details
  firstName: string;
  lastName: string;
  email: string;
  phone: string;
  residentialAddress: string;

  // Role & Remuneration
  jobTitle: string;
  department: string;
  workLocation: string;
  reportingManager: string;
  awardCode: string;
  awardName: string;
  awardClassification: string;
  payFrequency: 'Annual Salary' | 'Hourly Rate';
  payAmountAud: string;
  superRatePercent: string;
  ordinaryHoursPerWeek: string;
  probationMonths: string;
  noticePeriodWeeks: string;
  specialConditions: string;
}

export interface IGeneratedPdfFile {
  docCode: string;
  fileName: string;
  title: string;
  requiresSignature: boolean;
  bytes: Uint8Array;
  sizeBytes: number;
}

export interface IOnboardingEnvelopeRecord {
  id?: number;
  envelopeId: string;
  title: string;
  employeeName: string;
  employeeEmail: string;
  employmentType: EmploymentType;
  state: AustralianState;
  startDate: string;
  awardCode: string;
  awardClassification: string;
  paySummary: string;
  probationMonths?: number;
  endDate?: string;
  selectedDocCodes: string[];
  folderServerRelativeUrl: string;
  folderAbsoluteUrl: string;
  packStatus: PackStatus;
  createdDate?: string;
}

export interface ISavePackResult {
  envelopeId: string;
  folderServerRelativeUrl: string;
  folderAbsoluteUrl: string;
  uploadedFiles: Array<{
    docCode: string;
    fileName: string;
    title: string;
    serverRelativeUrl: string;
    absoluteUrl: string;
    requiresSignature: boolean;
  }>;
}

export interface IProvisioningStatus {
  isChecked: boolean;
  isProvisioned: boolean;
  missingArtifacts: string[];
}

export type ComplianceCheckType =
  | 'Working With Children Check (WWCC)'
  | 'National Police Check'
  | 'Visa / VEVO Right-to-Work'
  | 'White Card (Construction)'
  | 'Driver Licence'
  | 'First Aid / CPR Certificate'
  | 'Professional Registration / Licence';

export type ComplianceCheckStatus = 'Active' | 'Expiring Soon' | 'Expired' | 'Verified / Resolved';

export interface IEmployeeComplianceCheck {
  id?: number;
  title: string;
  envelopeId: string;
  employeeName: string;
  employeeEmail: string;
  checkType: ComplianceCheckType;
  referenceNumber: string;
  issueDate: string; // YYYY-MM-DD
  expiryDate: string; // YYYY-MM-DD
  status: ComplianceCheckStatus;
  notes?: string;
}

export type ComplianceAlertSeverity = 'Critical' | 'Warning' | 'Info';

export type ComplianceAlertCategory =
  | 'Probation Review'
  | 'Casual Conversion / CEIS'
  | 'Fixed-Term Cap / Expiry'
  | 'Licence / Visa Expiry'
  | 'Missing Signature';

export interface ILegalTemplateFileItem {
  id: number;
  fileName: string;
  serverRelativeUrl: string;
  absoluteUrl: string;
  docCode: string;
  templateVersion: string;
  modifiedDate: string;
  sizeBytes: number;
}

export type LifecyclePackType =
  | 'Pay Rise & Contract Variation'
  | 'Casual-to-Permanent Conversion'
  | 'Formal Warning Letter'
  | 'Offboarding & Termination Pack';

export interface ILifecyclePackInput {
  packType: LifecyclePackType;
  linkedEnvelopeId?: string;
  linkedFolderServerRelativeUrl?: string;
  employeeName: string;
  employeeEmail: string;
  state: AustralianState;
  currentJobTitle: string;
  effectiveDate: string; // YYYY-MM-DD

  // Pay Rise / Variation & Casual Conversion
  newJobTitle?: string;
  newEmploymentType?: EmploymentType;
  newPayFrequency?: 'Annual Salary' | 'Hourly Rate';
  newPayAmountAud?: string;
  newOrdinaryHours?: string;
  reasonOrNotes?: string;

  // Formal Warning
  warningLevel?: 'First Written Warning' | 'Final Written Warning';
  meetingDate?: string;
  supportPersonOffered?: boolean;
  issueSummary?: string;
  expectedImprovement?: string;
  reviewDate?: string;

  // Offboarding / Termination
  terminationReason?: 'Resignation Acknowledgement' | 'Redundancy' | 'Termination with Notice' | 'Mutual Separation';
  yearsOfService?: string;
  employeeOver45?: boolean;
  noticeWeeks?: string;
  exGratiaAmountAud?: string;
  includeDeedOfRelease?: boolean;
}

export interface IComplianceAlert {
  id: string;
  envelopeId: string;
  employeeName: string;
  employeeEmail: string;
  category: ComplianceAlertCategory;
  severity: ComplianceAlertSeverity;
  title: string;
  detail: string;
  dueDateIso: string; // YYYY-MM-DD
  daysRemaining: number;
  statutoryRef: string;
  folderAbsoluteUrl?: string;
  checkId?: number;
}
