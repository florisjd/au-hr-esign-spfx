import * as React from 'react';
import {
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  Stack
} from '@fluentui/react';
import {
  DEFAULT_SUPER_RATE_PERCENT,
  getRecommendedDocumentCodes,
  SP_LIBRARIES
} from '../../../common/constants/onboardingConstants';
import { DEFAULT_AUSTRALIAN_AWARDS } from '../../../common/data/australianAwards';
import {
  generateEnvelopeId,
  validateAbn
} from '../../../common/utils/validationUtils';
import {
  AustralianState,
  EmploymentType,
  ICompanySettings,
  IEmployeePrefillData,
  IGeneratedPdfFile,
  IModernAward,
  IOnboardingEnvelopeRecord,
  IProvisioningStatus,
  ISavePackResult
} from '../models/IOnboardingModels';
import { PdfPrefillService } from '../services/PdfPrefillService';
import { SharePointOnboardingService } from '../services/SharePointOnboardingService';
import { VpsSyncService } from '../services/VpsSyncService';
import { DocumentLookupStep } from './DocumentLookupStep';
import { HireProfileStep } from './HireProfileStep';
import styles from './HrOnboardingBuilder.module.scss';
import { IHrOnboardingBuilderProps } from './IHrOnboardingBuilderProps';
import { LifecyclePacksTab } from './LifecyclePacksTab';
import { PrefillFormStep } from './PrefillFormStep';
import { ReviewAndSaveStep } from './ReviewAndSaveStep';

const WIZARD_STEPS = [
  { index: 0, label: 'Hire Profile & Award' },
  { index: 1, label: 'Legal Doc Lookup' },
  { index: 2, label: 'Prefill Data' },
  { index: 3, label: 'Generate & Save' }
];

function createInitialEmployee(): IEmployeePrefillData {
  const today = new Date().toISOString().slice(0, 10);
  const defaultAward = DEFAULT_AUSTRALIAN_AWARDS[0];
  return {
    employmentType: 'Full-Time',
    state: 'NSW',
    startDate: today,
    endDate: '',
    firstName: '',
    lastName: '',
    email: '',
    phone: '',
    residentialAddress: '',
    jobTitle: '',
    department: '',
    workLocation: '',
    reportingManager: '',
    awardCode: defaultAward.awardCode,
    awardName: defaultAward.awardName,
    awardClassification: defaultAward.classifications[0]?.levelName || '',
    payFrequency: 'Annual Salary',
    payAmountAud: '',
    superRatePercent: DEFAULT_SUPER_RATE_PERCENT,
    ordinaryHoursPerWeek: '38',
    probationMonths: '6',
    noticePeriodWeeks: '4',
    specialConditions: ''
  };
}

function createInitialCompany(userDisplayName: string): ICompanySettings {
  return {
    legalEntityName: '',
    tradingName: '',
    abn: '',
    registeredAddress: '',
    defaultSuperFundName: '',
    defaultSuperFundUsi: '',
    hrContactName: userDisplayName || '',
    hrContactTitle: 'People & Culture Manager',
    hrContactEmail: ''
  };
}

const HrOnboardingBuilder: React.FC<IHrOnboardingBuilderProps> = ({
  context,
  userDisplayName,
  vpsApiUrl,
  vpsApiKey
}) => {
  const spService = React.useMemo(() => new SharePointOnboardingService(context), [context]);
  const pdfService = React.useMemo(() => new PdfPrefillService(), []);
  const vpsService = React.useMemo(() => new VpsSyncService(vpsApiUrl, vpsApiKey), [vpsApiUrl, vpsApiKey]);

  const [activeTab, setActiveTab] = React.useState<'builder' | 'lifecycle' | 'recent'>('builder');
  const [step, setStep] = React.useState<number>(0);

  const [provisioning, setProvisioning] = React.useState<IProvisioningStatus>({
    isChecked: false,
    isProvisioned: false,
    missingArtifacts: []
  });
  const [isProvisioningNow, setIsProvisioningNow] = React.useState<boolean>(false);
  const [provisionError, setProvisionError] = React.useState<string | undefined>(undefined);

  const [awards, setAwards] = React.useState<IModernAward[]>(DEFAULT_AUSTRALIAN_AWARDS);
  const [awardsSource, setAwardsSource] = React.useState<string>('Bundled Snapshot');

  const [company, setCompany] = React.useState<ICompanySettings>(() =>
    createInitialCompany(userDisplayName)
  );
  const [isSavingCompany, setIsSavingCompany] = React.useState<boolean>(false);
  const [companySaveMessage, setCompanySaveMessage] = React.useState<string | undefined>(undefined);

  const [employee, setEmployee] = React.useState<IEmployeePrefillData>(createInitialEmployee);
  const [selectedDocCodes, setSelectedDocCodes] = React.useState<string[]>(() =>
    getRecommendedDocumentCodes('Full-Time', 'NSW')
  );

  const [isGenerating, setIsGenerating] = React.useState<boolean>(false);
  const [generatedFiles, setGeneratedFiles] = React.useState<IGeneratedPdfFile[]>([]);
  const [saveResult, setSaveResult] = React.useState<ISavePackResult | undefined>(undefined);
  const [errorMessage, setErrorMessage] = React.useState<string | undefined>(undefined);

  const [recentEnvelopes, setRecentEnvelopes] = React.useState<IOnboardingEnvelopeRecord[]>([]);
  const [loadingRecent, setLoadingRecent] = React.useState<boolean>(false);

  const loadSharePointData = React.useCallback(async () => {
    const status = await spService.checkProvisioning();
    setProvisioning(status);

    if (status.isProvisioned) {
      const [savedCompany, awardData, envelopes] = await Promise.all([
        spService.getCompanySettings(),
        spService.getModernAwards(),
        spService.getRecentEnvelopes(15)
      ]);
      if (savedCompany) {
        setCompany(savedCompany);
      }
      setAwards(awardData.awards);
      setAwardsSource(awardData.source);
      setRecentEnvelopes(envelopes);
    }
  }, [spService]);

  React.useEffect(() => {
    loadSharePointData().catch(() => undefined);
  }, [loadSharePointData]);

  const handleProvisionSchema = async (): Promise<void> => {
    setIsProvisioningNow(true);
    setProvisionError(undefined);
    try {
      await spService.provisionSchema();
      await loadSharePointData();
    } catch (err) {
      setProvisionError(
        err instanceof Error ? err.message : 'Failed to provision SharePoint libraries and lists.'
      );
    } finally {
      setIsProvisioningNow(false);
    }
  };

  const handleEmploymentContextChange = (
    nextType: EmploymentType,
    nextState: AustralianState
  ): void => {
    setEmployee(prev => ({
      ...prev,
      employmentType: nextType,
      state: nextState,
      payFrequency: nextType === 'Casual' ? 'Hourly Rate' : prev.payFrequency
    }));
    setSelectedDocCodes(getRecommendedDocumentCodes(nextType, nextState));
    setSaveResult(undefined);
    setGeneratedFiles([]);
  };

  const handleToggleDoc = (docCode: string, checked: boolean): void => {
    setSelectedDocCodes(prev => {
      if (checked) {
        return prev.includes(docCode) ? prev : [...prev, docCode];
      }
      return prev.filter(c => c !== docCode);
    });
    setSaveResult(undefined);
    setGeneratedFiles([]);
  };

  const handleSaveCompanyDefaults = async (): Promise<void> => {
    setIsSavingCompany(true);
    setCompanySaveMessage(undefined);
    try {
      const saved = await spService.saveCompanySettings(company);
      setCompany(saved);
      setCompanySaveMessage('Company defaults saved to SharePoint Company Settings list.');
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Could not save company defaults.');
    } finally {
      setIsSavingCompany(false);
    }
  };

  const canProceedToNext = React.useMemo((): boolean => {
    if (step === 0) {
      return !!employee.startDate;
    }
    if (step === 1) {
      return selectedDocCodes.length > 0;
    }
    if (step === 2) {
      const abnValid = !company.abn || validateAbn(company.abn);
      return (
        !!company.legalEntityName.trim() &&
        abnValid &&
        !!employee.firstName.trim() &&
        !!employee.lastName.trim() &&
        !!employee.email.trim() &&
        !!employee.jobTitle.trim() &&
        !!employee.payAmountAud.trim()
      );
    }
    return true;
  }, [step, employee, company, selectedDocCodes]);

  const handleLookupAbn = async (abn: string): Promise<void> => {
    const data = await vpsService.lookupAbn(abn);
    setCompany(prev => ({
      ...prev,
      legalEntityName: data.entityName || prev.legalEntityName,
      tradingName: data.tradingName || prev.tradingName,
      registeredAddress:
        prev.registeredAddress ||
        [data.state, data.postcode].filter(Boolean).join(' ')
    }));
  };

  const handleGeneratePreview = async (): Promise<void> => {
    setIsGenerating(true);
    setErrorMessage(undefined);
    try {
      const envelopeId = generateEnvelopeId();
      const officialOverrides = provisioning.isProvisioned
        ? await spService.getOfficialTemplatePdfMap(selectedDocCodes)
        : undefined;
      const files = await pdfService.generateOnboardingPack(
        envelopeId,
        selectedDocCodes,
        company,
        employee,
        officialOverrides
      );
      setGeneratedFiles(files);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to generate PDF previews.');
    } finally {
      setIsGenerating(false);
    }
  };

  const handleGenerateAndSaveToSharePoint = async (): Promise<void> => {
    setIsGenerating(true);
    setErrorMessage(undefined);
    try {
      const envelopeId = generateEnvelopeId();
      const officialOverrides = await spService.getOfficialTemplatePdfMap(selectedDocCodes);
      const files = await pdfService.generateOnboardingPack(
        envelopeId,
        selectedDocCodes,
        company,
        employee,
        officialOverrides
      );
      setGeneratedFiles(files);

      const saved = await spService.saveOnboardingPack(envelopeId, employee, files);
      setSaveResult(saved);

      setLoadingRecent(true);
      const envelopes = await spService.getRecentEnvelopes(15);
      setRecentEnvelopes(envelopes);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to save onboarding pack to SharePoint.'
      );
    } finally {
      setIsGenerating(false);
      setLoadingRecent(false);
    }
  };

  const handleStartNewHire = (): void => {
    setEmployee(createInitialEmployee());
    setSelectedDocCodes(getRecommendedDocumentCodes('Full-Time', 'NSW'));
    setGeneratedFiles([]);
    setSaveResult(undefined);
    setErrorMessage(undefined);
    setStep(0);
  };

  return (
    <section className={styles.hrOnboarding}>
      <header className={styles.header}>
        <div>
          <h2 className={styles.headerTitle}>Australian HR Legal Onboarding Builder</h2>
          <p className={styles.headerSubtitle}>
            Lookup statutory hiring documents, prefill employee &amp; Modern Award data, and save packs directly to SharePoint.
          </p>
        </div>
        <span className={styles.headerBadge}>Fair Work &amp; ATO Ready</span>
      </header>

      <div className={styles.body}>
        {/* One-Click SharePoint Provisioning Banner */}
        {provisioning.isChecked && !provisioning.isProvisioned && (
          <MessageBar
            messageBarType={MessageBarType.warning}
            styles={{ root: { marginBottom: 16 } }}
            actions={
              <PrimaryButton
                text={isProvisioningNow ? 'Provisioning...' : 'Provision SharePoint Libraries'}
                disabled={isProvisioningNow}
                onClick={() => {
                  handleProvisionSchema().catch(() => undefined);
                }}
              />
            }
          >
            <strong>First-time SharePoint setup required:</strong> Missing{' '}
            {provisioning.missingArtifacts.join(', ')}. Click to create the required Document Libraries and Lists in this site.
          </MessageBar>
        )}

        {provisionError && (
          <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 16 } }}>
            {provisionError}
          </MessageBar>
        )}

        <Pivot
          selectedKey={activeTab}
          onLinkClick={item => {
            if (item?.props.itemKey) {
              setActiveTab(item.props.itemKey as 'builder' | 'lifecycle' | 'recent');
            }
          }}
          styles={{ root: { marginBottom: 16 } }}
        >
          <PivotItem headerText="New Hire Pack Builder" itemKey="builder" itemIcon="AddFriend" />
          <PivotItem
            headerText="Lifecycle Events & Letters"
            itemKey="lifecycle"
            itemIcon="EditNote"
          />
          <PivotItem
            headerText={`Saved SharePoint Packs (${recentEnvelopes.length})`}
            itemKey="recent"
            itemIcon="FabricFolder"
          />
        </Pivot>

        {activeTab === 'lifecycle' && (
          <LifecyclePacksTab
            company={company}
            recentEnvelopes={recentEnvelopes}
            isProvisioned={provisioning.isProvisioned}
            pdfService={pdfService}
            spService={spService}
          />
        )}

        {activeTab === 'builder' ? (
          <div>
            {/* 4-Step Wizard Stepper */}
            <div className={styles.stepper}>
              {WIZARD_STEPS.map(s => {
                const isActive = step === s.index;
                const isDone = step > s.index;
                return (
                  <button
                    key={s.index}
                    type="button"
                    className={`${styles.stepItem} ${isActive ? styles.stepItemActive : ''} ${
                      isDone ? styles.stepItemDone : ''
                    }`}
                    onClick={() => setStep(s.index)}
                  >
                    <span
                      className={`${styles.stepNumber} ${isActive ? styles.stepNumberActive : ''} ${
                        isDone ? styles.stepNumberDone : ''
                      }`}
                    >
                      {isDone ? '✓' : s.index + 1}
                    </span>
                    <span className={styles.stepLabel}>{s.label}</span>
                  </button>
                );
              })}
            </div>

            {step === 0 && (
              <HireProfileStep
                employee={employee}
                awards={awards}
                awardsSource={awardsSource}
                onChange={patch => setEmployee(prev => ({ ...prev, ...patch }))}
                onEmploymentContextChange={handleEmploymentContextChange}
              />
            )}

            {step === 1 && (
              <DocumentLookupStep
                employmentType={employee.employmentType}
                state={employee.state}
                selectedDocCodes={selectedDocCodes}
                onToggleDoc={handleToggleDoc}
                onResetToRecommended={() =>
                  setSelectedDocCodes(
                    getRecommendedDocumentCodes(employee.employmentType, employee.state)
                  )
                }
              />
            )}

            {step === 2 && (
              <PrefillFormStep
                company={company}
                employee={employee}
                isProvisioned={provisioning.isProvisioned}
                isSavingCompany={isSavingCompany}
                isVpsConfigured={vpsService.isConfigured()}
                companySaveMessage={companySaveMessage}
                onCompanyChange={patch => setCompany(prev => ({ ...prev, ...patch }))}
                onEmployeeChange={patch => setEmployee(prev => ({ ...prev, ...patch }))}
                onSaveCompanyDefaults={handleSaveCompanyDefaults}
                onLookupAbn={handleLookupAbn}
              />
            )}

            {step === 3 && (
              <ReviewAndSaveStep
                company={company}
                employee={employee}
                selectedDocCodes={selectedDocCodes}
                isProvisioned={provisioning.isProvisioned}
                isGenerating={isGenerating}
                generatedFiles={generatedFiles}
                saveResult={saveResult}
                errorMessage={errorMessage}
                onGeneratePreview={handleGeneratePreview}
                onGenerateAndSaveToSharePoint={handleGenerateAndSaveToSharePoint}
                onStartNewHire={handleStartNewHire}
              />
            )}

            <div className={styles.footerNav}>
              <DefaultButton
                text="Back"
                iconProps={{ iconName: 'ChevronLeft' }}
                disabled={step === 0}
                onClick={() => setStep(prev => Math.max(0, prev - 1))}
              />
              {step < 3 && (
                <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 10 }}>
                  {!canProceedToNext && step === 2 && (
                    <span style={{ fontSize: 12, color: '#a4262c' }}>
                      Complete required Employer &amp; Employee fields (with valid ABN) to continue.
                    </span>
                  )}
                  <PrimaryButton
                    text="Next Step"
                    iconProps={{ iconName: 'ChevronRight' }}
                    disabled={!canProceedToNext}
                    onClick={() => setStep(prev => Math.min(3, prev + 1))}
                  />
                </Stack>
              )}
            </div>
          </div>
        ) : activeTab === 'recent' ? (
          <div className={styles.card}>
            <Stack horizontal horizontalAlign="space-between" verticalAlign="center" styles={{ root: { marginBottom: 12 } }}>
              <div>
                <h3 className={styles.cardTitle}>Recent Saved Onboarding Packs</h3>
                <p className={styles.cardHint}>
                  Stored in SharePoint Document Library <code>{SP_LIBRARIES.ONBOARDING_PACKS}</code>.
                </p>
              </div>
              <DefaultButton
                text="Refresh"
                iconProps={{ iconName: 'Refresh' }}
                onClick={() => {
                  setLoadingRecent(true);
                  spService
                    .getRecentEnvelopes(15)
                    .then(setRecentEnvelopes)
                    .catch(() => undefined)
                    .finally(() => setLoadingRecent(false));
                }}
              />
            </Stack>

            {loadingRecent ? (
              <Spinner size={SpinnerSize.medium} label="Loading SharePoint onboarding packs..." />
            ) : recentEnvelopes.length === 0 ? (
              <p className={styles.cardHint}>
                No onboarding packs saved yet. Use the New Hire Pack Builder tab to create your first pack.
              </p>
            ) : (
              <div style={{ overflowX: 'auto' }}>
                <table className={styles.envelopeTable}>
                  <thead>
                    <tr>
                      <th>Envelope</th>
                      <th>Employee</th>
                      <th>Type / State</th>
                      <th>Docs</th>
                      <th>Status</th>
                      <th>SharePoint Folder</th>
                    </tr>
                  </thead>
                  <tbody>
                    {recentEnvelopes.map(env => (
                      <tr key={env.envelopeId}>
                        <td><code>{env.envelopeId}</code></td>
                        <td>
                          <strong>{env.employeeName}</strong>
                          <div style={{ fontSize: 11.5, color: '#605e5c' }}>{env.employeeEmail}</div>
                        </td>
                        <td>{env.employmentType} ({env.state})</td>
                        <td>{env.selectedDocCodes.length} PDFs</td>
                        <td><span className={styles.badgeCategory}>{env.packStatus}</span></td>
                        <td>
                          {env.folderAbsoluteUrl ? (
                            <Link href={env.folderAbsoluteUrl} target="_blank" rel="noopener noreferrer">
                              Open Folder
                            </Link>
                          ) : (
                            '-'
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        ) : null}
      </div>
    </section>
  );
};

export default HrOnboardingBuilder;
