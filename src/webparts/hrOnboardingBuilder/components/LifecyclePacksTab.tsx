import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  Stack,
  TextField
} from '@fluentui/react';
import { AUSTRALIAN_STATES } from '../../../common/constants/onboardingConstants';
import { generateEnvelopeId } from '../../../common/utils/validationUtils';
import {
  AustralianState,
  EmploymentType,
  ICompanySettings,
  IGeneratedPdfFile,
  ILifecyclePackInput,
  IOnboardingEnvelopeRecord,
  ISavePackResult,
  LifecyclePackType
} from '../models/IOnboardingModels';
import { PdfPrefillService } from '../services/PdfPrefillService';
import { SharePointOnboardingService } from '../services/SharePointOnboardingService';
import styles from './HrOnboardingBuilder.module.scss';

export interface ILifecyclePacksTabProps {
  company: ICompanySettings;
  recentEnvelopes: IOnboardingEnvelopeRecord[];
  isProvisioned: boolean;
  pdfService: PdfPrefillService;
  spService: SharePointOnboardingService;
}

const LIFECYCLE_PACK_OPTIONS: IDropdownOption[] = [
  { key: 'Pay Rise & Contract Variation', text: 'Pay Rise & Contract Variation Letter' },
  { key: 'Casual-to-Permanent Conversion', text: 'Casual-to-Permanent Conversion Offer (Fair Work s 66B)' },
  { key: 'Formal Warning Letter', text: 'Formal Performance / Conduct Warning Letter' },
  { key: 'Offboarding & Termination Pack', text: 'Offboarding, Termination Notice & Deed of Release' }
];

const WARNING_LEVEL_OPTIONS: IDropdownOption[] = [
  { key: 'First Written Warning', text: 'First Written Warning' },
  { key: 'Final Written Warning', text: 'Final Written Warning' }
];

const TERMINATION_REASON_OPTIONS: IDropdownOption[] = [
  { key: 'Resignation Acknowledgement', text: 'Resignation Acknowledgement' },
  { key: 'Redundancy', text: 'Genuine Redundancy' },
  { key: 'Termination with Notice', text: 'Termination with Notice' },
  { key: 'Mutual Separation', text: 'Mutual Separation' }
];

/**
 * Fair Work Act 2009 (Cth) s 117 statutory minimum notice calculator.
 */
function calculateFairWorkMinimumNoticeWeeks(yearsOfService: number, over45: boolean): number {
  let baseWeeks = 1;
  if (yearsOfService > 5) {
    baseWeeks = 4;
  } else if (yearsOfService > 3) {
    baseWeeks = 3;
  } else if (yearsOfService > 1) {
    baseWeeks = 2;
  }
  if (over45 && yearsOfService >= 2) {
    baseWeeks += 1;
  }
  return baseWeeks;
}

export const LifecyclePacksTab: React.FC<ILifecyclePacksTabProps> = ({
  company,
  recentEnvelopes,
  isProvisioned,
  pdfService,
  spService
}) => {
  const today = new Date().toISOString().slice(0, 10);

  const [input, setInput] = React.useState<ILifecyclePackInput>({
    packType: 'Pay Rise & Contract Variation',
    employeeName: '',
    employeeEmail: '',
    state: 'NSW',
    currentJobTitle: '',
    effectiveDate: today,
    newJobTitle: '',
    newEmploymentType: 'Full-Time',
    newPayFrequency: 'Annual Salary',
    newPayAmountAud: '',
    newOrdinaryHours: '38',
    reasonOrNotes: '',
    warningLevel: 'First Written Warning',
    meetingDate: today,
    supportPersonOffered: true,
    issueSummary: '',
    expectedImprovement: '',
    reviewDate: '',
    terminationReason: 'Termination with Notice',
    yearsOfService: '2',
    employeeOver45: false,
    noticeWeeks: '2',
    exGratiaAmountAud: '',
    includeDeedOfRelease: true
  });

  const [isGenerating, setIsGenerating] = React.useState<boolean>(false);
  const [previewFiles, setPreviewFiles] = React.useState<IGeneratedPdfFile[]>([]);
  const [saveResult, setSaveResult] = React.useState<ISavePackResult | undefined>(undefined);
  const [errorMsg, setErrorMsg] = React.useState<string | undefined>(undefined);

  const employeePickOptions: IDropdownOption[] = React.useMemo(
    () => [
      { key: '', text: '-- Enter employee manually --' },
      ...recentEnvelopes.map(e => ({
        key: e.envelopeId,
        text: `${e.employeeName} (${e.employmentType} - ${e.state} | ${e.envelopeId})`
      }))
    ],
    [recentEnvelopes]
  );

  const stateOptions: IDropdownOption[] = AUSTRALIAN_STATES.map(s => ({
    key: s.key,
    text: s.text
  }));

  const handleEmployeePick = (envelopeId: string): void => {
    const match = recentEnvelopes.find(e => e.envelopeId === envelopeId);
    if (!match) {
      setInput(prev => ({
        ...prev,
        linkedEnvelopeId: undefined,
        linkedFolderServerRelativeUrl: undefined
      }));
      return;
    }
    const jobFromTitle = match.title.includes(' - ')
      ? match.title.split(' - ').slice(1).join(' - ')
      : '';
    setInput(prev => ({
      ...prev,
      linkedEnvelopeId: match.envelopeId,
      linkedFolderServerRelativeUrl: match.folderServerRelativeUrl,
      employeeName: match.employeeName,
      employeeEmail: match.employeeEmail,
      state: match.state,
      currentJobTitle: jobFromTitle || prev.currentJobTitle
    }));
    setSaveResult(undefined);
    setPreviewFiles([]);
  };

  const fairWorkMinWeeks = calculateFairWorkMinimumNoticeWeeks(
    parseFloat(input.yearsOfService || '0') || 0,
    !!input.employeeOver45
  );

  const canGenerate =
    !!company.legalEntityName.trim() &&
    !!input.employeeName.trim() &&
    !!input.effectiveDate;

  const handleDownloadLocal = (file: IGeneratedPdfFile): void => {
    const buffer = file.bytes.buffer.slice(
      file.bytes.byteOffset,
      file.bytes.byteOffset + file.bytes.byteLength
    ) as ArrayBuffer;
    const blob = new Blob([buffer], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = file.fileName;
    link.click();
    URL.revokeObjectURL(url);
  };

  const handleGenerateLocal = async (): Promise<void> => {
    setIsGenerating(true);
    setErrorMsg(undefined);
    setSaveResult(undefined);
    try {
      const packId = generateEnvelopeId().replace('ONB-', 'LFC-');
      const files = await pdfService.generateLifecyclePack(packId, company, input);
      setPreviewFiles(files);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to generate lifecycle PDF.');
    } finally {
      setIsGenerating(false);
    }
  };

  const handleGenerateAndSave = async (): Promise<void> => {
    setIsGenerating(true);
    setErrorMsg(undefined);
    try {
      const packId = generateEnvelopeId().replace('ONB-', 'LFC-');
      const files = await pdfService.generateLifecyclePack(packId, company, input);
      setPreviewFiles(files);
      const saved = await spService.saveLifecyclePack(packId, input, files);
      setSaveResult(saved);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to save lifecycle pack to SharePoint.');
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <div>
      {!company.legalEntityName.trim() && (
        <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginBottom: 14 } }}>
          Please enter and save your <strong>Employer Legal Entity Name</strong> in Step 3 of the New Hire Pack Builder first so lifecycle letters include your company header and ABN.
        </MessageBar>
      )}

      {errorMsg && (
        <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 14 } }}>
          {errorMsg}
        </MessageBar>
      )}

      {saveResult && (
        <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 14 } }}>
          <strong>Lifecycle pack saved to SharePoint!</strong> ({saveResult.uploadedFiles.length} PDF(s)) saved into{' '}
          <Link href={saveResult.folderAbsoluteUrl} target="_blank" rel="noopener noreferrer">
            {saveResult.folderServerRelativeUrl}
          </Link>
          .
        </MessageBar>
      )}

      <div className={styles.card}>
        <h3 className={styles.cardTitle}>1. Select Lifecycle Event &amp; Employee</h3>
        <p className={styles.cardHint}>
          Link an existing onboarded employee to save directly into their SharePoint folder, or enter details manually.
        </p>

        <div className={styles.grid2}>
          <Dropdown
            label="HR Lifecycle Document Pack"
            required
            selectedKey={input.packType}
            options={LIFECYCLE_PACK_OPTIONS}
            onChange={(_, opt) => {
              if (opt) {
                setInput(prev => ({ ...prev, packType: opt.key as LifecyclePackType }));
                setSaveResult(undefined);
                setPreviewFiles([]);
              }
            }}
          />
          <Dropdown
            label="Link to Existing Onboarded Employee (Optional)"
            selectedKey={input.linkedEnvelopeId || ''}
            options={employeePickOptions}
            onChange={(_, opt) => handleEmployeePick(String(opt?.key || ''))}
          />
          <TextField
            label="Employee Full Name"
            required
            value={input.employeeName}
            onChange={(_, val) => setInput(prev => ({ ...prev, employeeName: val || '' }))}
          />
          <TextField
            label="Employee Email"
            value={input.employeeEmail}
            onChange={(_, val) => setInput(prev => ({ ...prev, employeeEmail: val || '' }))}
          />
          <TextField
            label="Current Position / Job Title"
            value={input.currentJobTitle}
            onChange={(_, val) => setInput(prev => ({ ...prev, currentJobTitle: val || '' }))}
          />
          <Dropdown
            label="State / Jurisdiction"
            selectedKey={input.state}
            options={stateOptions}
            onChange={(_, opt) => {
              if (opt) {
                setInput(prev => ({ ...prev, state: opt.key as AustralianState }));
              }
            }}
          />
          <TextField
            label={
              input.packType === 'Offboarding & Termination Pack'
                ? 'Final Day of Employment'
                : 'Effective Date'
            }
            type="date"
            required
            value={input.effectiveDate}
            onChange={(_, val) => setInput(prev => ({ ...prev, effectiveDate: val || '' }))}
          />
        </div>
      </div>

      {/* Contextual Fields per Lifecycle Pack */}
      <div className={styles.card}>
        <h3 className={styles.cardTitle}>2. {input.packType} Particulars</h3>

        {(input.packType === 'Pay Rise & Contract Variation' ||
          input.packType === 'Casual-to-Permanent Conversion') && (
          <div className={styles.grid2}>
            <TextField
              label="New / Confirmed Position Title"
              placeholder={input.currentJobTitle || 'e.g. Senior Analyst'}
              value={input.newJobTitle || ''}
              onChange={(_, val) => setInput(prev => ({ ...prev, newJobTitle: val || '' }))}
            />
            {input.packType === 'Casual-to-Permanent Conversion' && (
              <Dropdown
                label="New Permanent Employment Basis"
                selectedKey={input.newEmploymentType || 'Full-Time'}
                options={[
                  { key: 'Full-Time', text: 'Full-Time' },
                  { key: 'Part-Time', text: 'Part-Time' }
                ]}
                onChange={(_, opt) => {
                  if (opt) {
                    setInput(prev => ({
                      ...prev,
                      newEmploymentType: opt.key as EmploymentType
                    }));
                  }
                }}
              />
            )}
            <Dropdown
              label="New Pay Frequency"
              selectedKey={input.newPayFrequency || 'Annual Salary'}
              options={[
                { key: 'Annual Salary', text: 'Annual Salary (AUD)' },
                { key: 'Hourly Rate', text: 'Hourly Rate (AUD)' }
              ]}
              onChange={(_, opt) => {
                if (opt) {
                  setInput(prev => ({
                    ...prev,
                    newPayFrequency: opt.key as 'Annual Salary' | 'Hourly Rate'
                  }));
                }
              }}
            />
            <TextField
              label="New Remuneration Amount (AUD)"
              placeholder="e.g. 105000.00"
              value={input.newPayAmountAud || ''}
              onChange={(_, val) => setInput(prev => ({ ...prev, newPayAmountAud: val || '' }))}
            />
            <TextField
              label="Ordinary Hours per Week"
              value={input.newOrdinaryHours || '38'}
              onChange={(_, val) => setInput(prev => ({ ...prev, newOrdinaryHours: val || '' }))}
            />
            <TextField
              label="Additional Notes / Reason"
              multiline
              rows={2}
              value={input.reasonOrNotes || ''}
              onChange={(_, val) => setInput(prev => ({ ...prev, reasonOrNotes: val || '' }))}
            />
          </div>
        )}

        {input.packType === 'Formal Warning Letter' && (
          <div>
            <div className={styles.grid2}>
              <Dropdown
                label="Warning Level"
                selectedKey={input.warningLevel || 'First Written Warning'}
                options={WARNING_LEVEL_OPTIONS}
                onChange={(_, opt) => {
                  if (opt) {
                    setInput(prev => ({
                      ...prev,
                      warningLevel: opt.key as 'First Written Warning' | 'Final Written Warning'
                    }));
                  }
                }}
              />
              <TextField
                label="Formal Meeting Date"
                type="date"
                value={input.meetingDate || today}
                onChange={(_, val) => setInput(prev => ({ ...prev, meetingDate: val || '' }))}
              />
              <TextField
                label="Follow-up Review Date"
                type="date"
                value={input.reviewDate || ''}
                onChange={(_, val) => setInput(prev => ({ ...prev, reviewDate: val || '' }))}
              />
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: 22 }}>
                <Checkbox
                  label="Support person was offered (Fair Work procedural fairness)"
                  checked={!!input.supportPersonOffered}
                  onChange={(_, checked) =>
                    setInput(prev => ({ ...prev, supportPersonOffered: !!checked }))
                  }
                />
              </div>
            </div>
            <TextField
              label="Summary of Performance / Conduct Concerns"
              multiline
              rows={3}
              value={input.issueSummary || ''}
              onChange={(_, val) => setInput(prev => ({ ...prev, issueSummary: val || '' }))}
              styles={{ root: { marginTop: 12 } }}
            />
            <TextField
              label="Expected Improvement & Support Provided"
              multiline
              rows={3}
              value={input.expectedImprovement || ''}
              onChange={(_, val) => setInput(prev => ({ ...prev, expectedImprovement: val || '' }))}
              styles={{ root: { marginTop: 12 } }}
            />
          </div>
        )}

        {input.packType === 'Offboarding & Termination Pack' && (
          <div>
            <div className={styles.grid2}>
              <Dropdown
                label="Separation Reason"
                selectedKey={input.terminationReason || 'Termination with Notice'}
                options={TERMINATION_REASON_OPTIONS}
                onChange={(_, opt) => {
                  if (opt) {
                    setInput(prev => ({
                      ...prev,
                      terminationReason: opt.key as ILifecyclePackInput['terminationReason']
                    }));
                  }
                }}
              />
              <TextField
                label="Continuous Years of Service"
                type="number"
                min="0"
                step="0.5"
                value={input.yearsOfService || '2'}
                onChange={(_, val) => setInput(prev => ({ ...prev, yearsOfService: val || '0' }))}
              />
              <TextField
                label="Notice Period Provided (Weeks)"
                value={input.noticeWeeks || String(fairWorkMinWeeks)}
                onChange={(_, val) => setInput(prev => ({ ...prev, noticeWeeks: val || '' }))}
              />
              <TextField
                label="Ex-Gratia / Settlement Sum (AUD, Optional)"
                placeholder="e.g. 5000.00"
                value={input.exGratiaAmountAud || ''}
                onChange={(_, val) => setInput(prev => ({ ...prev, exGratiaAmountAud: val || '' }))}
              />
            </div>

            <Stack horizontal wrap tokens={{ childrenGap: 20 }} styles={{ root: { marginTop: 12 } }}>
              <Checkbox
                label="Employee is 45+ years old (adds +1 week statutory notice if >= 2 yrs service)"
                checked={!!input.employeeOver45}
                onChange={(_, checked) =>
                  setInput(prev => ({ ...prev, employeeOver45: !!checked }))
                }
              />
              <Checkbox
                label="Also generate Deed of Release & Separation PDF"
                checked={!!input.includeDeedOfRelease}
                onChange={(_, checked) =>
                  setInput(prev => ({ ...prev, includeDeedOfRelease: !!checked }))
                }
              />
            </Stack>

            <div className={styles.awardRateBanner}>
              <div>
                <strong>Fair Work Act s 117 Statutory Minimum Notice:</strong>{' '}
                {fairWorkMinWeeks} week(s)
              </div>
              <DefaultButton
                text={`Apply ${fairWorkMinWeeks} Week(s)`}
                onClick={() =>
                  setInput(prev => ({ ...prev, noticeWeeks: String(fairWorkMinWeeks) }))
                }
              />
            </div>
          </div>
        )}

        {isGenerating ? (
          <div style={{ padding: '16px 0' }}>
            <Spinner size={SpinnerSize.medium} label="Generating lifecycle PDFs..." />
          </div>
        ) : (
          <Stack horizontal wrap tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 16 } }}>
            <PrimaryButton
              text="Generate & Save to SharePoint"
              iconProps={{ iconName: 'CloudUpload' }}
              disabled={!canGenerate || !isProvisioned}
              onClick={() => {
                handleGenerateAndSave().catch(() => undefined);
              }}
            />
            <DefaultButton
              text="Generate Local PDF Preview"
              iconProps={{ iconName: 'PDF' }}
              disabled={!canGenerate}
              onClick={() => {
                handleGenerateLocal().catch(() => undefined);
              }}
            />
          </Stack>
        )}
      </div>

      {/* Saved / Preview Files */}
      {saveResult && (
        <div className={styles.card}>
          <Stack horizontal horizontalAlign="space-between" verticalAlign="center">
            <h3 className={styles.cardTitle}>Saved to SharePoint</h3>
            <PrimaryButton
              text="Open SharePoint Folder"
              iconProps={{ iconName: 'OpenFolderHorizontal' }}
              href={saveResult.folderAbsoluteUrl}
              target="_blank"
            />
          </Stack>
          {saveResult.uploadedFiles.map(file => (
            <div key={file.docCode} className={styles.fileRow} style={{ marginTop: 8 }}>
              <div>
                <div style={{ fontWeight: 600, fontSize: 13 }}>{file.fileName}</div>
                <div style={{ fontSize: 11.5, color: '#605e5c' }}>{file.title}</div>
              </div>
              <DefaultButton
                text="Open PDF"
                iconProps={{ iconName: 'OpenInNewWindow' }}
                href={file.absoluteUrl}
                target="_blank"
              />
            </div>
          ))}
        </div>
      )}

      {previewFiles.length > 0 && !saveResult && (
        <div className={styles.card}>
          <h3 className={styles.cardTitle}>Local PDF Previews Ready</h3>
          {previewFiles.map(file => (
            <div key={file.docCode} className={styles.fileRow} style={{ marginTop: 8 }}>
              <div>
                <div style={{ fontWeight: 600, fontSize: 13 }}>{file.fileName}</div>
                <div style={{ fontSize: 11.5, color: '#605e5c' }}>
                  {(file.sizeBytes / 1024).toFixed(1)} KB
                </div>
              </div>
              <DefaultButton
                text="Download PDF"
                iconProps={{ iconName: 'Download' }}
                onClick={() => handleDownloadLocal(file)}
              />
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
