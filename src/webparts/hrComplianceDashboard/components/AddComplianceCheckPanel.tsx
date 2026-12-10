import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  Panel,
  PanelType,
  PrimaryButton,
  Stack,
  TextField
} from '@fluentui/react';
import { COMPLIANCE_CHECK_TYPES } from '../../../common/constants/onboardingConstants';
import {
  ComplianceCheckType,
  IEmployeeComplianceCheck,
  IOnboardingEnvelopeRecord
} from '../../hrOnboardingBuilder/models/IOnboardingModels';

export interface IAddComplianceCheckPanelProps {
  isOpen: boolean;
  envelopes: IOnboardingEnvelopeRecord[];
  isSaving: boolean;
  onDismiss: () => void;
  onSave: (check: Omit<IEmployeeComplianceCheck, 'id'>) => Promise<void>;
}

export const AddComplianceCheckPanel: React.FC<IAddComplianceCheckPanelProps> = ({
  isOpen,
  envelopes,
  isSaving,
  onDismiss,
  onSave
}) => {
  const [selectedEnvelopeId, setSelectedEnvelopeId] = React.useState<string>('');
  const [employeeName, setEmployeeName] = React.useState<string>('');
  const [employeeEmail, setEmployeeEmail] = React.useState<string>('');
  const [checkType, setCheckType] = React.useState<ComplianceCheckType>(
    'Working With Children Check (WWCC)'
  );
  const [referenceNumber, setReferenceNumber] = React.useState<string>('');
  const [issueDate, setIssueDate] = React.useState<string>(new Date().toISOString().slice(0, 10));
  const [expiryDate, setExpiryDate] = React.useState<string>('');
  const [notes, setNotes] = React.useState<string>('');

  const employeeOptions: IDropdownOption[] = React.useMemo(
    () => [
      { key: '', text: '-- Enter employee manually --' },
      ...envelopes.map(e => ({
        key: e.envelopeId,
        text: `${e.employeeName} (${e.envelopeId})`
      }))
    ],
    [envelopes]
  );

  const checkTypeOptions: IDropdownOption[] = COMPLIANCE_CHECK_TYPES.map(t => ({
    key: t,
    text: t
  }));

  const handleEmployeePick = (envelopeId: string): void => {
    setSelectedEnvelopeId(envelopeId);
    const match = envelopes.find(e => e.envelopeId === envelopeId);
    if (match) {
      setEmployeeName(match.employeeName);
      setEmployeeEmail(match.employeeEmail);
    }
  };

  const canSave = !!employeeName.trim() && !!expiryDate;

  const handleSubmit = async (): Promise<void> => {
    if (!canSave) {
      return;
    }
    await onSave({
      title: `${employeeName.trim()} - ${checkType}`,
      envelopeId: selectedEnvelopeId || 'MANUAL',
      employeeName: employeeName.trim(),
      employeeEmail: employeeEmail.trim(),
      checkType,
      referenceNumber: referenceNumber.trim(),
      issueDate,
      expiryDate,
      status: 'Active',
      notes: notes.trim()
    });
    setReferenceNumber('');
    setExpiryDate('');
    setNotes('');
    onDismiss();
  };

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onDismiss}
      headerText="Add Employee Licence, Check or VEVO Record"
      type={PanelType.medium}
      onRenderFooterContent={() => (
        <Stack horizontal tokens={{ childrenGap: 10 }}>
          <PrimaryButton
            text={isSaving ? 'Saving...' : 'Save to SharePoint'}
            disabled={!canSave || isSaving}
            onClick={() => {
              handleSubmit().catch(() => undefined);
            }}
          />
          <DefaultButton text="Cancel" onClick={onDismiss} />
        </Stack>
      )}
      isFooterAtBottom
    >
      <Stack tokens={{ childrenGap: 12 }} styles={{ root: { marginTop: 12 } }}>
        <Dropdown
          label="Link to Existing Onboarded Employee (Optional)"
          selectedKey={selectedEnvelopeId}
          options={employeeOptions}
          onChange={(_, opt) => handleEmployeePick(String(opt?.key || ''))}
        />
        <TextField
          label="Employee Full Name"
          required
          value={employeeName}
          onChange={(_, val) => setEmployeeName(val || '')}
        />
        <TextField
          label="Employee Email"
          value={employeeEmail}
          onChange={(_, val) => setEmployeeEmail(val || '')}
        />
        <Dropdown
          label="Check / Licence Type"
          required
          selectedKey={checkType}
          options={checkTypeOptions}
          onChange={(_, opt) => {
            if (opt) {
              setCheckType(opt.key as ComplianceCheckType);
            }
          }}
        />
        <TextField
          label="Reference / Licence / Visa Grant Number"
          placeholder="e.g. WWC1234567E or VEVO Subclass 482"
          value={referenceNumber}
          onChange={(_, val) => setReferenceNumber(val || '')}
        />
        <TextField
          label="Issue / Verification Date"
          type="date"
          value={issueDate}
          onChange={(_, val) => setIssueDate(val || '')}
        />
        <TextField
          label="Expiry Date"
          type="date"
          required
          value={expiryDate}
          onChange={(_, val) => setExpiryDate(val || '')}
          description="Alerts trigger automatically at 60 days, 30 days, and upon expiry."
        />
        <TextField
          label="Notes / Conditions"
          multiline
          rows={3}
          placeholder="e.g. Visa work hour restriction, state issuing body..."
          value={notes}
          onChange={(_, val) => setNotes(val || '')}
        />
      </Stack>
    </Panel>
  );
};
