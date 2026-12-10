import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  SearchBox,
  Spinner,
  SpinnerSize,
  Stack,
  Toggle
} from '@fluentui/react';
import { DEFAULT_AUSTRALIAN_AWARDS } from '../../../common/data/australianAwards';
import {
  buildRetentionAuditCsv,
  evaluateComplianceAlerts
} from '../../../common/utils/complianceEngine';
import {
  calculateRetentionDateIso,
  formatAustralianDate
} from '../../../common/utils/validationUtils';
import {
  ComplianceAlertSeverity,
  IEmployeeComplianceCheck,
  ILegalTemplateFileItem,
  IModernAward,
  IOnboardingEnvelopeRecord,
  IProvisioningStatus,
  PackStatus
} from '../../hrOnboardingBuilder/models/IOnboardingModels';
import { SharePointOnboardingService } from '../../hrOnboardingBuilder/services/SharePointOnboardingService';
import { VpsSyncService } from '../../hrOnboardingBuilder/services/VpsSyncService';
import { AddComplianceCheckPanel } from './AddComplianceCheckPanel';
import styles from './HrComplianceDashboard.module.scss';
import { IHrComplianceDashboardProps } from './IHrComplianceDashboardProps';
import { TemplateManagerTab } from './TemplateManagerTab';
import { WageReviewTab } from './WageReviewTab';

const SEVERITY_OPTIONS: IDropdownOption[] = [
  { key: 'All', text: 'All Severities' },
  { key: 'Critical', text: 'Critical / Overdue' },
  { key: 'Warning', text: 'Warning (Upcoming)' },
  { key: 'Info', text: 'Info (Advisory)' }
];

const PACK_STATUS_OPTIONS: IDropdownOption[] = [
  { key: 'Draft', text: 'Draft' },
  { key: 'Saved to SharePoint', text: 'Saved to SharePoint' },
  { key: 'Sent for Signature', text: 'Sent for Signature' },
  { key: 'Completed', text: 'Completed' }
];

const HrComplianceDashboard: React.FC<IHrComplianceDashboardProps> = ({
  context,
  vpsApiUrl,
  vpsApiKey
}) => {
  const spService = React.useMemo(() => new SharePointOnboardingService(context), [context]);
  const vpsService = React.useMemo(() => new VpsSyncService(vpsApiUrl, vpsApiKey), [vpsApiUrl, vpsApiKey]);

  const [provisioning, setProvisioning] = React.useState<IProvisioningStatus>({
    isChecked: false,
    isProvisioned: false,
    missingArtifacts: []
  });
  const [isProvisioningNow, setIsProvisioningNow] = React.useState<boolean>(false);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [errorMessage, setErrorMessage] = React.useState<string | undefined>(undefined);

  const [envelopes, setEnvelopes] = React.useState<IOnboardingEnvelopeRecord[]>([]);
  const [checks, setChecks] = React.useState<IEmployeeComplianceCheck[]>([]);
  const [awards, setAwards] = React.useState<IModernAward[]>(DEFAULT_AUSTRALIAN_AWARDS);
  const [awardsSource, setAwardsSource] = React.useState<string>('Bundled Snapshot');
  const [templateFiles, setTemplateFiles] = React.useState<ILegalTemplateFileItem[]>([]);

  const [isSmallBusiness, setIsSmallBusiness] = React.useState<boolean>(false);
  const [activeTab, setActiveTab] = React.useState<'alerts' | 'checks' | 'retention' | 'wage' | 'templates'>('alerts');
  const [severityFilter, setSeverityFilter] = React.useState<ComplianceAlertSeverity | 'All'>('All');
  const [searchQuery, setSearchQuery] = React.useState<string>('');

  const [isAddCheckOpen, setIsAddCheckOpen] = React.useState<boolean>(false);
  const [isSavingCheck, setIsSavingCheck] = React.useState<boolean>(false);

  const loadDashboardData = React.useCallback(async () => {
    setIsLoading(true);
    setErrorMessage(undefined);
    try {
      const status = await spService.checkProvisioning();
      setProvisioning(status);
      if (status.isProvisioned) {
        const [envItems, checkItems, awardData, tplFiles] = await Promise.all([
          spService.getRecentEnvelopes(200),
          spService.getComplianceChecks(200),
          spService.getModernAwards(),
          spService.getLegalTemplateFiles()
        ]);
        setEnvelopes(envItems);
        setChecks(checkItems);
        setAwards(awardData.awards);
        setAwardsSource(awardData.source);
        setTemplateFiles(tplFiles);
      }
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to load HR compliance data from SharePoint.'
      );
    } finally {
      setIsLoading(false);
    }
  }, [spService]);

  React.useEffect(() => {
    loadDashboardData().catch(() => undefined);
  }, [loadDashboardData]);

  const handleProvision = async (): Promise<void> => {
    setIsProvisioningNow(true);
    setErrorMessage(undefined);
    try {
      await spService.provisionSchema();
      await loadDashboardData();
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to provision SharePoint lists/libraries.'
      );
    } finally {
      setIsProvisioningNow(false);
    }
  };

  const allAlerts = React.useMemo(
    () => evaluateComplianceAlerts(envelopes, checks, isSmallBusiness),
    [envelopes, checks, isSmallBusiness]
  );

  const filteredAlerts = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return allAlerts.filter(a => {
      if (severityFilter !== 'All' && a.severity !== severityFilter) {
        return false;
      }
      if (!q) {
        return true;
      }
      return (
        a.employeeName.toLowerCase().includes(q) ||
        a.title.toLowerCase().includes(q) ||
        a.category.toLowerCase().includes(q) ||
        a.statutoryRef.toLowerCase().includes(q)
      );
    });
  }, [allAlerts, severityFilter, searchQuery]);

  const criticalCount = React.useMemo(
    () => allAlerts.filter(a => a.severity === 'Critical').length,
    [allAlerts]
  );
  const warningCount = React.useMemo(
    () => allAlerts.filter(a => a.severity === 'Warning').length,
    [allAlerts]
  );
  const completedPacksCount = React.useMemo(
    () => envelopes.filter(e => e.packStatus === 'Completed').length,
    [envelopes]
  );

  const handleAddCheck = async (check: Omit<IEmployeeComplianceCheck, 'id'>): Promise<void> => {
    setIsSavingCheck(true);
    try {
      await spService.addComplianceCheck(check);
      await loadDashboardData();
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to save compliance check.');
    } finally {
      setIsSavingCheck(false);
    }
  };

  const handleResolveCheck = async (checkId: number): Promise<void> => {
    try {
      await spService.updateComplianceCheckStatus(checkId, 'Verified / Resolved');
      await loadDashboardData();
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to update check status.');
    }
  };

  const handleEnvelopeStatusChange = async (itemId: number, status: PackStatus): Promise<void> => {
    try {
      await spService.updateEnvelopeStatus(itemId, status);
      setEnvelopes(prev =>
        prev.map(env => (env.id === itemId ? { ...env, packStatus: status } : env))
      );
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to update pack status.');
    }
  };

  const handleExportAuditCsv = (): void => {
    const csv = buildRetentionAuditCsv(envelopes);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `FairWork-7Year-Retention-Audit-${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  };

  return (
    <section className={styles.dashboard}>
      <header className={styles.header}>
        <div>
          <h2 className={styles.headerTitle}>Australian HR Compliance &amp; Lifecycle Dashboard</h2>
          <p className={styles.headerSubtitle}>
            Fair Work statutory milestones (Probation, Casual CEIS, Fixed-Term 2-Year Cap), Licence/VEVO expiries, and 7-year record retention.
          </p>
        </div>
        <Stack horizontal tokens={{ childrenGap: 8 }}>
          <DefaultButton
            text="Refresh"
            iconProps={{ iconName: 'Refresh' }}
            onClick={() => {
              loadDashboardData().catch(() => undefined);
            }}
          />
          <PrimaryButton
            text="Add Licence / Check"
            iconProps={{ iconName: 'Add' }}
            disabled={!provisioning.isProvisioned}
            onClick={() => setIsAddCheckOpen(true)}
          />
        </Stack>
      </header>

      <div className={styles.body}>
        {provisioning.isChecked && !provisioning.isProvisioned && (
          <MessageBar
            messageBarType={MessageBarType.warning}
            styles={{ root: { marginBottom: 16 } }}
            actions={
              <PrimaryButton
                text={isProvisioningNow ? 'Provisioning...' : 'Provision SharePoint Lists'}
                disabled={isProvisioningNow}
                onClick={() => {
                  handleProvision().catch(() => undefined);
                }}
              />
            }
          >
            <strong>SharePoint setup required:</strong> Missing{' '}
            {provisioning.missingArtifacts.join(', ')}. Click to provision the compliance lists in this site.
          </MessageBar>
        )}

        {errorMessage && (
          <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 16 } }}>
            {errorMessage}
          </MessageBar>
        )}

        {/* KPI Cards */}
        <div className={styles.kpiGrid}>
          <div className={styles.kpiCard}>
            <div className={styles.kpiLabel}>Tracked Hires</div>
            <div className={styles.kpiValue}>{envelopes.length}</div>
            <div className={styles.kpiHint}>In Onboarding Envelopes</div>
          </div>
          <div className={styles.kpiCard}>
            <div className={styles.kpiLabel}>Critical / Overdue</div>
            <div className={`${styles.kpiValue} ${criticalCount > 0 ? styles.kpiValueCritical : styles.kpiValueGood}`}>
              {criticalCount}
            </div>
            <div className={styles.kpiHint}>Immediate HR action needed</div>
          </div>
          <div className={styles.kpiCard}>
            <div className={styles.kpiLabel}>Upcoming Milestones</div>
            <div className={`${styles.kpiValue} ${warningCount > 0 ? styles.kpiValueWarning : ''}`}>
              {warningCount}
            </div>
            <div className={styles.kpiHint}>Due within 30-45 days</div>
          </div>
          <div className={styles.kpiCard}>
            <div className={styles.kpiLabel}>Completed Packs</div>
            <div className={`${styles.kpiValue} ${styles.kpiValueGood}`}>{completedPacksCount}</div>
            <div className={styles.kpiHint}>7-year Fair Work archive</div>
          </div>
        </div>

        {/* Fair Work Employer Size Toggle */}
        <div className={styles.toolbar}>
          <Toggle
            label="Small Business Employer (< 15 employees)"
            inlineLabel
            onText="Yes (12-month Casual CEIS rule)"
            offText="No (6-month Casual CEIS rule)"
            checked={isSmallBusiness}
            onChange={(_, checked) => setIsSmallBusiness(!!checked)}
          />
          <SearchBox
            placeholder="Search employee, alert, or licence..."
            value={searchQuery}
            onChange={(_, val) => setSearchQuery(val || '')}
            styles={{ root: { width: 260 } }}
          />
        </div>

        <Pivot
          selectedKey={activeTab}
          onLinkClick={item => {
            if (item?.props.itemKey) {
              setActiveTab(
                item.props.itemKey as 'alerts' | 'checks' | 'retention' | 'wage' | 'templates'
              );
            }
          }}
          styles={{ root: { marginBottom: 16 } }}
        >
          <PivotItem
            headerText={`Action & Milestone Alerts (${allAlerts.length})`}
            itemKey="alerts"
            itemIcon="Warning"
          />
          <PivotItem
            headerText={`Licences, Checks & VEVO (${checks.length})`}
            itemKey="checks"
            itemIcon="Certificate"
          />
          <PivotItem
            headerText={`7-Year Retention Register (${envelopes.length})`}
            itemKey="retention"
            itemIcon="Archive"
          />
          <PivotItem
            headerText="July 1 Wage Review"
            itemKey="wage"
            itemIcon="Money"
          />
          <PivotItem
            headerText={`Legal Templates (${templateFiles.length})`}
            itemKey="templates"
            itemIcon="DocumentSet"
          />
        </Pivot>

        {isLoading ? (
          <Spinner size={SpinnerSize.large} label="Evaluating Australian Fair Work compliance..." />
        ) : (
          <>
            {/* TAB 1: ALERTS */}
            {activeTab === 'alerts' && (
              <div className={styles.card}>
                <div className={styles.toolbar}>
                  <strong>Statutory Milestones &amp; Expiry Alerts</strong>
                  <Dropdown
                    selectedKey={severityFilter}
                    options={SEVERITY_OPTIONS}
                    onChange={(_, opt) =>
                      setSeverityFilter((opt?.key as ComplianceAlertSeverity | 'All') || 'All')
                    }
                    styles={{ dropdown: { width: 190 } }}
                  />
                </div>

                {filteredAlerts.length === 0 ? (
                  <MessageBar messageBarType={MessageBarType.success}>
                    No active compliance alerts matching your filters.
                  </MessageBar>
                ) : (
                  filteredAlerts.map(alert => {
                    const rowClass =
                      alert.severity === 'Critical'
                        ? styles.alertCritical
                        : alert.severity === 'Warning'
                        ? styles.alertWarning
                        : styles.alertInfo;
                    const badgeClass =
                      alert.severity === 'Critical'
                        ? styles.badgeCritical
                        : alert.severity === 'Warning'
                        ? styles.badgeWarning
                        : styles.badgeInfo;

                    return (
                      <div key={alert.id} className={`${styles.alertRow} ${rowClass}`}>
                        <div style={{ flex: 1, minWidth: 240 }}>
                          <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 8 }}>
                            <span className={badgeClass}>{alert.severity}</span>
                            <span className={styles.badgeInfo}>{alert.category}</span>
                            <strong>{alert.employeeName}</strong>
                            <span style={{ fontSize: 12, color: '#605e5c' }}>
                              Due: {formatAustralianDate(alert.dueDateIso)}
                            </span>
                          </Stack>
                          <div style={{ fontWeight: 600, fontSize: 13.5, marginTop: 6 }}>
                            {alert.title}
                          </div>
                          <div style={{ fontSize: 12.5, color: '#323130', marginTop: 2 }}>
                            {alert.detail}
                          </div>
                          <div style={{ fontSize: 11.5, color: '#605e5c', marginTop: 4 }}>
                            <strong>Reference:</strong> {alert.statutoryRef}
                          </div>
                        </div>

                        <Stack horizontal tokens={{ childrenGap: 8 }}>
                          {alert.folderAbsoluteUrl && (
                            <DefaultButton
                              text="Open Pack Folder"
                              iconProps={{ iconName: 'OpenFolderHorizontal' }}
                              href={alert.folderAbsoluteUrl}
                              target="_blank"
                            />
                          )}
                          {alert.checkId && (
                            <PrimaryButton
                              text="Mark Renewed"
                              iconProps={{ iconName: 'CheckMark' }}
                              onClick={() => {
                                handleResolveCheck(alert.checkId as number).catch(() => undefined);
                              }}
                            />
                          )}
                        </Stack>
                      </div>
                    );
                  })
                )}
              </div>
            )}

            {/* TAB 2: LICENCES, CHECKS & VEVO */}
            {activeTab === 'checks' && (
              <div className={styles.card}>
                <div className={styles.toolbar}>
                  <strong>Employee Licences, WWCC, Police Checks &amp; VEVO Visa Tracker</strong>
                  <PrimaryButton
                    text="Add Licence / Check"
                    iconProps={{ iconName: 'Add' }}
                    onClick={() => setIsAddCheckOpen(true)}
                  />
                </div>

                {checks.length === 0 ? (
                  <p style={{ fontSize: 13, color: '#605e5c' }}>
                    No employee licences or checks recorded yet. Click <strong>Add Licence / Check</strong> to track WWCC, Police Checks, White Cards, or Visa (VEVO) expiries.
                  </p>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th>Employee</th>
                          <th>Check / Licence Type</th>
                          <th>Reference #</th>
                          <th>Expiry Date</th>
                          <th>Status</th>
                          <th>Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {checks
                          .filter(c => {
                            const q = searchQuery.trim().toLowerCase();
                            return (
                              !q ||
                              c.employeeName.toLowerCase().includes(q) ||
                              c.checkType.toLowerCase().includes(q) ||
                              c.referenceNumber.toLowerCase().includes(q)
                            );
                          })
                          .map(chk => (
                            <tr key={chk.id || chk.referenceNumber}>
                              <td>
                                <strong>{chk.employeeName}</strong>
                                <div style={{ fontSize: 11.5, color: '#605e5c' }}>
                                  {chk.employeeEmail}
                                </div>
                              </td>
                              <td>{chk.checkType}</td>
                              <td><code>{chk.referenceNumber || '-'}</code></td>
                              <td>{formatAustralianDate(chk.expiryDate)}</td>
                              <td>
                                <span
                                  className={
                                    chk.status === 'Verified / Resolved'
                                      ? styles.badgeGood
                                      : styles.badgeInfo
                                  }
                                >
                                  {chk.status}
                                </span>
                              </td>
                              <td>
                                {chk.id && chk.status !== 'Verified / Resolved' && (
                                  <DefaultButton
                                    text="Mark Renewed"
                                    onClick={() => {
                                      handleResolveCheck(chk.id as number).catch(() => undefined);
                                    }}
                                  />
                                )}
                              </td>
                            </tr>
                          ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* TAB 3: 7-YEAR RETENTION REGISTER */}
            {activeTab === 'retention' && (
              <div className={styles.card}>
                <div className={styles.toolbar}>
                  <div>
                    <strong>Fair Work 7-Year Record Retention Register</strong>
                    <div style={{ fontSize: 12, color: '#605e5c' }}>
                      Under the Fair Work Act 2009, employee records must be retained for at least 7 years.
                    </div>
                  </div>
                  <PrimaryButton
                    text="Export Audit CSV"
                    iconProps={{ iconName: 'ExcelDocument' }}
                    disabled={envelopes.length === 0}
                    onClick={handleExportAuditCsv}
                  />
                </div>

                {envelopes.length === 0 ? (
                  <p style={{ fontSize: 13, color: '#605e5c' }}>
                    No onboarding envelopes found yet. Create a hire pack in the HR Onboarding Builder web part.
                  </p>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th>Employee</th>
                          <th>Type / State</th>
                          <th>Start Date</th>
                          <th>Retain Until (7 Yrs)</th>
                          <th>Pack Status</th>
                          <th>Folder</th>
                        </tr>
                      </thead>
                      <tbody>
                        {envelopes
                          .filter(e => {
                            const q = searchQuery.trim().toLowerCase();
                            return (
                              !q ||
                              e.employeeName.toLowerCase().includes(q) ||
                              e.envelopeId.toLowerCase().includes(q) ||
                              e.awardCode.toLowerCase().includes(q)
                            );
                          })
                          .map(env => (
                            <tr key={env.envelopeId}>
                              <td>
                                <strong>{env.employeeName}</strong>
                                <div style={{ fontSize: 11.5, color: '#605e5c' }}>
                                  <code>{env.envelopeId}</code> &nbsp;|&nbsp; {env.selectedDocCodes.length} PDFs
                                </div>
                              </td>
                              <td>
                                {env.employmentType} ({env.state})
                              </td>
                              <td>{formatAustralianDate(env.startDate)}</td>
                              <td>
                                <strong>
                                  {formatAustralianDate(
                                    calculateRetentionDateIso(env.startDate).slice(0, 10)
                                  )}
                                </strong>
                              </td>
                              <td>
                                {env.id ? (
                                  <Dropdown
                                    selectedKey={env.packStatus}
                                    options={PACK_STATUS_OPTIONS}
                                    onChange={(_, opt) => {
                                      if (opt && env.id) {
                                        handleEnvelopeStatusChange(
                                          env.id,
                                          opt.key as PackStatus
                                        ).catch(() => undefined);
                                      }
                                    }}
                                    styles={{ dropdown: { width: 170 } }}
                                  />
                                ) : (
                                  env.packStatus
                                )}
                              </td>
                              <td>
                                {env.folderAbsoluteUrl ? (
                                  <Link
                                    href={env.folderAbsoluteUrl}
                                    target="_blank"
                                    rel="noopener noreferrer"
                                  >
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
            )}
            {/* TAB 4: JULY 1 WAGE REVIEW */}
            {activeTab === 'wage' && (
              <WageReviewTab
                envelopes={envelopes}
                awards={awards}
                awardsSource={awardsSource}
                isProvisioned={provisioning.isProvisioned}
                isVpsConfigured={vpsService.isConfigured()}
                onPublishUpdatedAwards={async (updatedAwards, versionLabel) => {
                  await spService.saveAwardsJsonOverride(updatedAwards, versionLabel);
                  await loadDashboardData();
                }}
                onSyncAwardsFromVps={async () => {
                  const live = await vpsService.fetchLiveAwards(true);
                  await spService.saveAwardsJsonOverride(
                    live.awards,
                    `FWC-MAPD-${live.syncedAt.slice(0, 10)}`
                  );
                  await loadDashboardData();
                  return live.awards.length;
                }}
              />
            )}

            {/* TAB 5: LEGAL TEMPLATE MANAGER */}
            {activeTab === 'templates' && (
              <TemplateManagerTab
                templateFiles={templateFiles}
                isProvisioned={provisioning.isProvisioned}
                isVpsConfigured={vpsService.isConfigured()}
                onUploadTemplate={async (fileName, content, docCode, templateVersion) => {
                  await spService.uploadLegalTemplateFile(
                    fileName,
                    content,
                    docCode,
                    templateVersion
                  );
                  await loadDashboardData();
                }}
                onSyncOfficialFormsFromVps={async () => {
                  const codes = ['FWIS', 'CEIS', 'FTCIS', 'ATO_SUPER'];
                  const synced: string[] = [];
                  for (const code of codes) {
                    const pdf = await vpsService.fetchOfficialFormPdf(code, true);
                    await spService.uploadLegalTemplateFile(
                      pdf.fileName,
                      pdf.buffer,
                      code,
                      pdf.versionTag
                    );
                    synced.push(code);
                  }
                  await loadDashboardData();
                  return synced;
                }}
              />
            )}
          </>
        )}
      </div>

      <AddComplianceCheckPanel
        isOpen={isAddCheckOpen}
        envelopes={envelopes}
        isSaving={isSavingCheck}
        onDismiss={() => setIsAddCheckOpen(false)}
        onSave={handleAddCheck}
      />
    </section>
  );
};

export default HrComplianceDashboard;
