import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  Stack,
  TextField
} from '@fluentui/react';
import { formatAbn, validateAbn } from '../../../common/utils/validationUtils';
import {
  ICompanySettings,
  IEmployeePrefillData
} from '../models/IOnboardingModels';
import styles from './HrOnboardingBuilder.module.scss';

export interface IPrefillFormStepProps {
  company: ICompanySettings;
  employee: IEmployeePrefillData;
  isProvisioned: boolean;
  isSavingCompany: boolean;
  isVpsConfigured: boolean;
  companySaveMessage?: string;
  onCompanyChange: (patch: Partial<ICompanySettings>) => void;
  onEmployeeChange: (patch: Partial<IEmployeePrefillData>) => void;
  onSaveCompanyDefaults: () => Promise<void>;
  onLookupAbn: (abn: string) => Promise<void>;
}

const PAY_FREQUENCY_OPTIONS: IDropdownOption[] = [
  { key: 'Annual Salary', text: 'Annual Salary (AUD)' },
  { key: 'Hourly Rate', text: 'Hourly Rate (AUD)' }
];

export const PrefillFormStep: React.FC<IPrefillFormStepProps> = ({
  company,
  employee,
  isProvisioned,
  isSavingCompany,
  isVpsConfigured,
  companySaveMessage,
  onCompanyChange,
  onEmployeeChange,
  onSaveCompanyDefaults,
  onLookupAbn
}) => {
  const [isLookingUpAbn, setIsLookingUpAbn] = React.useState<boolean>(false);
  const [abnLookupMsg, setAbnLookupMsg] = React.useState<string | undefined>(undefined);
  const abnDigits = company.abn.replace(/\D/g, '');
  const abnError =
    abnDigits.length > 0 && !validateAbn(company.abn)
      ? 'Invalid Australian ABN checksum (must be a valid 11-digit ATO ABN).'
      : undefined;

  const handleAbnLookup = async (): Promise<void> => {
    setIsLookingUpAbn(true);
    setAbnLookupMsg(undefined);
    try {
      await onLookupAbn(company.abn);
      setAbnLookupMsg('Company details auto-filled from Australian Business Register (ABR).');
    } catch (err) {
      setAbnLookupMsg(err instanceof Error ? err.message : 'ABN lookup failed.');
    } finally {
      setIsLookingUpAbn(false);
    }
  };

  return (
    <div>
      {/* Employer Details Card */}
      <div className={styles.card}>
        <Stack horizontal horizontalAlign="space-between" verticalAlign="center" wrap tokens={{ childrenGap: 8 }}>
          <div>
            <h3 className={styles.cardTitle}>Employer Details (Prefilled Across All Documents)</h3>
            <p className={styles.cardHint}>
              Save these once to the SharePoint <code>Company Settings</code> list so HR does not re-enter them for future hires.
            </p>
          </div>
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            {isVpsConfigured && (
              <DefaultButton
                text={isLookingUpAbn ? 'Looking up ABN...' : 'Lookup ABN (ABR)'}
                iconProps={{ iconName: 'Search' }}
                disabled={isLookingUpAbn || !validateAbn(company.abn)}
                onClick={() => {
                  handleAbnLookup().catch(() => undefined);
                }}
              />
            )}
            <DefaultButton
              text={isSavingCompany ? 'Saving...' : 'Save Company Defaults'}
              iconProps={{ iconName: 'Save' }}
              disabled={!isProvisioned || isSavingCompany || !!abnError || !company.legalEntityName}
              onClick={() => {
                onSaveCompanyDefaults().catch(() => undefined);
              }}
            />
          </Stack>
        </Stack>

        {abnLookupMsg && (
          <MessageBar messageBarType={MessageBarType.info} styles={{ root: { marginBottom: 12 } }}>
            {abnLookupMsg}
          </MessageBar>
        )}

        {companySaveMessage && (
          <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 12 } }}>
            {companySaveMessage}
          </MessageBar>
        )}

        <div className={styles.grid2}>
          <TextField
            label="Legal Entity Name"
            required
            placeholder="e.g. Acme Pty Ltd"
            value={company.legalEntityName}
            onChange={(_, val) => onCompanyChange({ legalEntityName: val || '' })}
          />
          <TextField
            label="Australian Business Number (ABN)"
            required
            placeholder="e.g. 51 824 753 556"
            value={company.abn}
            errorMessage={abnError}
            onBlur={() => {
              if (validateAbn(company.abn)) {
                onCompanyChange({ abn: formatAbn(company.abn) });
              }
            }}
            onChange={(_, val) => onCompanyChange({ abn: val || '' })}
          />
          <TextField
            label="Registered Business Address"
            required
            placeholder="e.g. Level 5, 100 George St, Sydney NSW 2000"
            value={company.registeredAddress}
            onChange={(_, val) => onCompanyChange({ registeredAddress: val || '' })}
          />
          <TextField
            label="HR / Authorised Signatory Name"
            required
            placeholder="e.g. Jane Smith"
            value={company.hrContactName}
            onChange={(_, val) => onCompanyChange({ hrContactName: val || '' })}
          />
          <TextField
            label="Signatory Title"
            placeholder="e.g. People & Culture Manager"
            value={company.hrContactTitle}
            onChange={(_, val) => onCompanyChange({ hrContactTitle: val || '' })}
          />
          <TextField
            label="HR / Payroll Email"
            placeholder="e.g. hr@company.com.au"
            value={company.hrContactEmail}
            onChange={(_, val) => onCompanyChange({ hrContactEmail: val || '' })}
          />
          <TextField
            label="Default Super Fund Name (ATO Choice Form)"
            placeholder="e.g. AustralianSuper"
            value={company.defaultSuperFundName}
            onChange={(_, val) => onCompanyChange({ defaultSuperFundName: val || '' })}
          />
          <TextField
            label="Default Super Fund USI"
            placeholder="e.g. STA0100AU"
            value={company.defaultSuperFundUsi}
            onChange={(_, val) => onCompanyChange({ defaultSuperFundUsi: val || '' })}
          />
        </div>
      </div>

      {/* Employee & Role Details Card */}
      <div className={styles.card}>
        <h3 className={styles.cardTitle}>New Employee &amp; Role Particulars</h3>
        <p className={styles.cardHint}>
          These values are automatically merged into the Employment Agreement, NDA/IP Deed, WHS Induction, and Fair Work/ATO packs.
        </p>

        <div className={styles.grid2}>
          <TextField
            label="First Name"
            required
            value={employee.firstName}
            onChange={(_, val) => onEmployeeChange({ firstName: val || '' })}
          />
          <TextField
            label="Last Name"
            required
            value={employee.lastName}
            onChange={(_, val) => onEmployeeChange({ lastName: val || '' })}
          />
          <TextField
            label="Email Address (for Review & Signing)"
            required
            type="email"
            value={employee.email}
            onChange={(_, val) => onEmployeeChange({ email: val || '' })}
          />
          <TextField
            label="Mobile Phone"
            placeholder="e.g. 0412 345 678"
            value={employee.phone}
            onChange={(_, val) => onEmployeeChange({ phone: val || '' })}
          />
          <TextField
            label="Residential Address"
            placeholder="e.g. 42 Collins St, Melbourne VIC 3000"
            value={employee.residentialAddress}
            onChange={(_, val) => onEmployeeChange({ residentialAddress: val || '' })}
          />
          <TextField
            label="Job Title / Position"
            required
            placeholder="e.g. Senior Software Engineer"
            value={employee.jobTitle}
            onChange={(_, val) => onEmployeeChange({ jobTitle: val || '' })}
          />
          <TextField
            label="Department"
            placeholder="e.g. Engineering"
            value={employee.department}
            onChange={(_, val) => onEmployeeChange({ department: val || '' })}
          />
          <TextField
            label="Primary Work Location"
            placeholder="e.g. Sydney CBD / Hybrid"
            value={employee.workLocation}
            onChange={(_, val) => onEmployeeChange({ workLocation: val || '' })}
          />
          <TextField
            label="Reporting Manager"
            value={employee.reportingManager}
            onChange={(_, val) => onEmployeeChange({ reportingManager: val || '' })}
          />
          <Dropdown
            label="Pay Frequency"
            selectedKey={employee.payFrequency}
            options={PAY_FREQUENCY_OPTIONS}
            onChange={(_, opt) => {
              if (opt) {
                onEmployeeChange({ payFrequency: opt.key as 'Annual Salary' | 'Hourly Rate' });
              }
            }}
          />
          <TextField
            label={employee.payFrequency === 'Annual Salary' ? 'Base Salary (AUD / Year)' : 'Hourly Rate (AUD / Hour)'}
            required
            placeholder={employee.payFrequency === 'Annual Salary' ? '95000.00' : '38.50'}
            value={employee.payAmountAud}
            onChange={(_, val) => onEmployeeChange({ payAmountAud: val || '' })}
          />
          <TextField
            label="Superannuation Guarantee (%)"
            value={employee.superRatePercent}
            onChange={(_, val) => onEmployeeChange({ superRatePercent: val || '' })}
          />
          <TextField
            label="Ordinary Hours per Week"
            value={employee.ordinaryHoursPerWeek}
            onChange={(_, val) => onEmployeeChange({ ordinaryHoursPerWeek: val || '' })}
          />
          <TextField
            label="Probation Period (Months)"
            value={employee.probationMonths}
            onChange={(_, val) => onEmployeeChange({ probationMonths: val || '' })}
          />
          <TextField
            label="Notice Period (Weeks)"
            value={employee.noticePeriodWeeks}
            onChange={(_, val) => onEmployeeChange({ noticePeriodWeeks: val || '' })}
          />
        </div>

        <TextField
          label="Special Conditions / Additional Clauses (Optional)"
          multiline
          rows={3}
          placeholder="e.g. Work-from-home allowance, bonus eligibility, or vehicle provision..."
          value={employee.specialConditions}
          onChange={(_, val) => onEmployeeChange({ specialConditions: val || '' })}
          styles={{ root: { marginTop: 12 } }}
        />
      </div>
    </div>
  );
};
