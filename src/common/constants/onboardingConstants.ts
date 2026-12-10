import {
  AustralianState,
  ComplianceCheckType,
  EmploymentType,
  ILegalDocumentDefinition
} from '../../webparts/hrOnboardingBuilder/models/IOnboardingModels';

export const SP_LIBRARIES = {
  ONBOARDING_PACKS: 'Employee Onboarding Packs',
  LEGAL_TEMPLATES: 'HR Legal Templates'
} as const;

export const SP_LISTS = {
  ONBOARDING_ENVELOPES: 'Onboarding Envelopes',
  COMPANY_SETTINGS: 'Company Settings',
  COMPLIANCE_CHECKS: 'Employee Compliance Checks'
} as const;

export const COMPLIANCE_CHECK_TYPES: ComplianceCheckType[] = [
  'Working With Children Check (WWCC)',
  'National Police Check',
  'Visa / VEVO Right-to-Work',
  'White Card (Construction)',
  'Driver Licence',
  'First Aid / CPR Certificate',
  'Professional Registration / Licence'
];

export const EMPLOYMENT_TYPES: EmploymentType[] = [
  'Full-Time',
  'Part-Time',
  'Casual',
  'Fixed-Term',
  'Contractor'
];

export const AUSTRALIAN_STATES: Array<{ key: AustralianState; text: string; whsAct: string }> = [
  { key: 'NSW', text: 'New South Wales (NSW)', whsAct: 'Work Health and Safety Act 2011 (NSW)' },
  { key: 'VIC', text: 'Victoria (VIC)', whsAct: 'Occupational Health and Safety Act 2004 (Vic)' },
  { key: 'QLD', text: 'Queensland (QLD)', whsAct: 'Work Health and Safety Act 2011 (Qld)' },
  { key: 'WA', text: 'Western Australia (WA)', whsAct: 'Work Health and Safety Act 2020 (WA)' },
  { key: 'SA', text: 'South Australia (SA)', whsAct: 'Work Health and Safety Act 2012 (SA)' },
  { key: 'TAS', text: 'Tasmania (TAS)', whsAct: 'Work Health and Safety Act 2012 (Tas)' },
  { key: 'ACT', text: 'Australian Capital Territory (ACT)', whsAct: 'Work Health and Safety Act 2011 (ACT)' },
  { key: 'NT', text: 'Northern Territory (NT)', whsAct: 'Work Health and Safety (National Uniform Legislation) Act 2011 (NT)' }
];

export const DEFAULT_SUPER_RATE_PERCENT = '12.0';

export const LEGAL_DOCUMENT_CATALOG: ILegalDocumentDefinition[] = [
  {
    code: 'CONTRACT_EMPLOYMENT',
    title: 'Employment Agreement / Letter of Engagement',
    shortTitle: 'Employment Agreement',
    category: 'Employment Contract',
    statutoryAuthority: 'Fair Work Act 2009 (Cth) & Electronic Transactions Act 1999 (Cth)',
    description:
      'Clean, prefilled employment contract covering role, Modern Award classification, remuneration, superannuation, NES entitlements, probation, termination, and electronic execution.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term', 'Contractor'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Recommended/required written record of employment terms (retained for 7 years).'
  },
  {
    code: 'FWIS',
    title: 'Fair Work Information Statement (FWIS) & Acknowledgement',
    shortTitle: 'Fair Work Info Statement',
    category: 'Fair Work Mandatory',
    statutoryAuthority: 'Fair Work Act 2009 (Cth) s 125',
    description:
      'Mandatory statutory notice outlining the National Employment Standards (NES), Modern Awards, flexible working arrangements, and termination rules, with employee receipt acknowledgement.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Legally mandatory for all new national system employees before or as soon as practicable after starting.'
  },
  {
    code: 'CEIS',
    title: 'Casual Employment Information Statement (CEIS) & Acknowledgement',
    shortTitle: 'Casual Info Statement',
    category: 'Fair Work Mandatory',
    statutoryAuthority: 'Fair Work Act 2009 (Cth) s 125B',
    description:
      'Mandatory statutory statement for casual employees detailing the definition of casual employment and the pathway to convert to permanent employment.',
    appliesToTypes: ['Casual'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Legally mandatory for every new casual employee alongside the FWIS.'
  },
  {
    code: 'FTCIS',
    title: 'Fixed Term Contract Information Statement (FTCIS) & Acknowledgement',
    shortTitle: 'Fixed Term Info Statement',
    category: 'Fair Work Mandatory',
    statutoryAuthority: 'Fair Work Act 2009 (Cth) s 333K',
    description:
      'Mandatory statutory statement explaining limitations on fixed-term contracts (2-year cap, renewal limits, and exceptions).',
    appliesToTypes: ['Fixed-Term'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Legally mandatory for employees engaged on a fixed-term contract.'
  },
  {
    code: 'ATO_TFN',
    title: 'ATO Tax File Number (TFN) Declaration – Employer Prefill Pack',
    shortTitle: 'TFN Declaration Pack',
    category: 'ATO Mandatory',
    statutoryAuthority: 'Taxation Administration Act 1953 (Cth) & Privacy (TFN) Rule 2015',
    description:
      'Prefills employer ABN, legal name, and address for PAYG withholding setup. Includes a secure employee completion section and Privacy Rule notice.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: 'NAT-3092-2026',
    legalNote: 'Required by the ATO to determine PAYG withholding rate for payroll / STP Phase 2.'
  },
  {
    code: 'ATO_SUPER',
    title: 'ATO Superannuation Standard Choice Form – Employer Prefill Pack',
    shortTitle: 'Super Choice Form',
    category: 'ATO Mandatory',
    statutoryAuthority: 'Superannuation Guarantee (Administration) Act 1992 (Cth)',
    description:
      'Prefills employer default super fund name, USI, and ABN so the new hire can nominate their chosen super fund or acknowledge stapled fund rules.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: 'NAT-13080-2026',
    legalNote: 'Mandatory for eligible employees within 28 days of starting employment.'
  },
  {
    code: 'WHS_INDUCTION',
    title: 'Work Health & Safety (WHS) Induction & Policy Acknowledgement',
    shortTitle: 'WHS Induction & Policies',
    category: 'Company Policy',
    statutoryAuthority: 'State & Territory Work Health and Safety Legislation',
    description:
      'State-tailored WHS induction record covering hazard reporting, emergency procedures, code of conduct, anti-bullying/harassment, and IT/privacy policies.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term', 'Contractor'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: true,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Required under state WHS laws before commencing active work.'
  },
  {
    code: 'NDA_IP_DEED',
    title: 'Confidentiality & Intellectual Property Assignment Deed (NDA)',
    shortTitle: 'Confidentiality & IP Deed',
    category: 'Deed',
    statutoryAuthority: 'Corporations Act 2001 (Cth) s 127 & State Electronic Transactions Acts',
    description:
      'Clean legal deed protecting company confidential information, assigning work-created IP, and capturing moral rights consent with electronic execution clauses.',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term', 'Contractor'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: false,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Strongly recommended for technology, professional services, executive, and contractor hires.'
  },
  {
    code: 'VEVO_CONSENT',
    title: 'Right-to-Work (VEVO) & Pre-Employment Check Consent',
    shortTitle: 'Right-to-Work / VEVO Consent',
    category: 'Company Policy',
    statutoryAuthority: 'Migration Act 1958 (Cth) s 245AB',
    description:
      'Written consent authorising the employer to verify Australian work entitlements via Home Affairs VEVO and record mandatory licences/checks (WWCC, Police Check).',
    appliesToTypes: ['Full-Time', 'Part-Time', 'Casual', 'Fixed-Term', 'Contractor'],
    appliesToStates: ['ALL'],
    isMandatoryForMatch: false,
    requiresSignature: true,
    isPrefillable: true,
    templateVersion: '2026.1',
    legalNote: 'Required when verifying visa work rights for non-citizen employees.'
  }
];

export function getRecommendedDocumentCodes(
  employmentType: EmploymentType,
  state: AustralianState
): string[] {
  return LEGAL_DOCUMENT_CATALOG.filter(doc => {
    const typeMatches = doc.appliesToTypes.includes(employmentType);
    const stateMatches = doc.appliesToStates.includes('ALL') || doc.appliesToStates.includes(state);
    return typeMatches && stateMatches && doc.isMandatoryForMatch;
  }).map(d => d.code);
}
