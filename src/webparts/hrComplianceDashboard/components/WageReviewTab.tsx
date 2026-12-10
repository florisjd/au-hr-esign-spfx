import * as React from 'react';
import {
  DefaultButton,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Stack,
  TextField
} from '@fluentui/react';
import {
  applyPercentageIncreaseToAwards,
  buildWageReviewCsv,
  evaluateWageReview
} from '../../../common/utils/complianceEngine';
import { formatAud } from '../../../common/utils/validationUtils';
import {
  IModernAward,
  IOnboardingEnvelopeRecord
} from '../../hrOnboardingBuilder/models/IOnboardingModels';
import styles from './HrComplianceDashboard.module.scss';

export interface IWageReviewTabProps {
  envelopes: IOnboardingEnvelopeRecord[];
  awards: IModernAward[];
  awardsSource: string;
  isProvisioned: boolean;
  isVpsConfigured: boolean;
  onPublishUpdatedAwards: (updatedAwards: IModernAward[], versionLabel: string) => Promise<void>;
  onSyncAwardsFromVps: () => Promise<number>;
}

export const WageReviewTab: React.FC<IWageReviewTabProps> = ({
  envelopes,
  awards,
  awardsSource,
  isProvisioned,
  isVpsConfigured,
  onPublishUpdatedAwards,
  onSyncAwardsFromVps
}) => {
  const [simulatedPercent, setSimulatedPercent] = React.useState<string>('0');
  const [effectiveDate, setEffectiveDate] = React.useState<string>(
    `${new Date().getFullYear()}-07-01`
  );
  const [isPublishing, setIsPublishing] = React.useState<boolean>(false);
  const [statusMsg, setStatusMsg] = React.useState<string | undefined>(undefined);
  const [errorMsg, setErrorMsg] = React.useState<string | undefined>(undefined);
  const fileInputRef = React.useRef<HTMLInputElement | null>(null);

  const percentNum = parseFloat(simulatedPercent) || 0;

  const activeAwardsForCheck = React.useMemo(() => {
    if (percentNum > 0) {
      return applyPercentageIncreaseToAwards(awards, percentNum, effectiveDate);
    }
    return awards;
  }, [awards, percentNum, effectiveDate]);

  const reviewResults = React.useMemo(
    () => evaluateWageReview(envelopes, activeAwardsForCheck),
    [envelopes, activeAwardsForCheck]
  );

  const belowMinCount = reviewResults.filter(r => r.status === 'Below Minimum').length;
  const compliantCount = reviewResults.filter(r => r.status === 'Compliant').length;

  const handleDownloadAwardsJson = (): void => {
    const blob = new Blob([JSON.stringify(activeAwardsForCheck, null, 2)], {
      type: 'application/json'
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'awards.json';
    link.click();
    URL.revokeObjectURL(url);
  };

  const handleExportWageCsv = (): void => {
    const csv = buildWageReviewCsv(reviewResults);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `FairWork-Wage-Review-${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  };

  const handlePublishSimulated = async (): Promise<void> => {
    setIsPublishing(true);
    setStatusMsg(undefined);
    setErrorMsg(undefined);
    try {
      const label = `AWR-${effectiveDate}${percentNum > 0 ? ` (+${percentNum}%)` : ''}`;
      await onPublishUpdatedAwards(activeAwardsForCheck, label);
      setStatusMsg(
        `Published updated awards.json (${label}) to SharePoint HR Legal Templates. Both HR web parts now use these rates.`
      );
      setSimulatedPercent('0');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to save awards.json to SharePoint.');
    } finally {
      setIsPublishing(false);
    }
  };

  const handleUploadCustomAwardsJson = async (
    event: React.ChangeEvent<HTMLInputElement>
  ): Promise<void> => {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }
    setIsPublishing(true);
    setStatusMsg(undefined);
    setErrorMsg(undefined);
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as IModernAward[];
      if (!Array.isArray(parsed) || parsed.length === 0 || !parsed[0].awardCode) {
        throw new Error('Invalid awards.json structure. Expected an array of Modern Award objects.');
      }
      await onPublishUpdatedAwards(parsed, `Custom-${new Date().toISOString().slice(0, 10)}`);
      setStatusMsg(`Uploaded ${file.name} (${parsed.length} awards) to SharePoint HR Legal Templates.`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Could not parse uploaded awards.json.');
    } finally {
      setIsPublishing(false);
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
    }
  };

  return (
    <div>
      {statusMsg && (
        <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 12 } }}>
          {statusMsg}
        </MessageBar>
      )}
      {errorMsg && (
        <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 12 } }}>
          {errorMsg}
        </MessageBar>
      )}

      {/* Annual Wage Review Simulator & Publisher */}
      <div className={styles.card} style={{ marginBottom: 14 }}>
        <div className={styles.toolbar}>
          <div>
            <strong>July 1 Fair Work Annual Wage Review Checker</strong>
            <div style={{ fontSize: 12, color: '#605e5c' }}>
              Active Dataset: <strong>{awardsSource}</strong> ({awards.length} awards, effective{' '}
              {awards[0]?.effectiveDate || '2025-07-01'}). Simulate a July 1 % increase or upload an updated <code>awards.json</code>.
            </div>
          </div>
          <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
            {isVpsConfigured && (
              <PrimaryButton
                text={isPublishing ? 'Syncing...' : 'Sync Live Fair Work Awards (VPS)'}
                iconProps={{ iconName: 'Sync' }}
                disabled={!isProvisioned || isPublishing}
                onClick={() => {
                  setIsPublishing(true);
                  setStatusMsg(undefined);
                  setErrorMsg(undefined);
                  onSyncAwardsFromVps()
                    .then(count =>
                      setStatusMsg(
                        `Synced ${count} live Fair Work Modern Awards from VPS into SharePoint HR Legal Templates.`
                      )
                    )
                    .catch(err =>
                      setErrorMsg(err instanceof Error ? err.message : 'VPS Awards sync failed.')
                    )
                    .finally(() => setIsPublishing(false));
                }}
              />
            )}
            <DefaultButton
              text="Download awards.json"
              iconProps={{ iconName: 'Download' }}
              onClick={handleDownloadAwardsJson}
            />
            <DefaultButton
              text="Upload awards.json"
              iconProps={{ iconName: 'Upload' }}
              disabled={!isProvisioned || isPublishing}
              onClick={() => fileInputRef.current?.click()}
            />
            <input
              ref={fileInputRef}
              type="file"
              accept=".json,application/json"
              style={{ display: 'none' }}
              onChange={e => {
                handleUploadCustomAwardsJson(e).catch(() => undefined);
              }}
            />
          </Stack>
        </div>

        <Stack horizontal wrap verticalAlign="end" tokens={{ childrenGap: 12 }}>
          <TextField
            label="Simulate Annual Wage Review Increase (%)"
            type="number"
            step="0.25"
            min="0"
            max="25"
            value={simulatedPercent}
            onChange={(_, val) => setSimulatedPercent(val || '0')}
            styles={{ root: { width: 220 } }}
          />
          <TextField
            label="New Effective Date"
            type="date"
            value={effectiveDate}
            onChange={(_, val) => setEffectiveDate(val || '')}
            styles={{ root: { width: 180 } }}
          />
          <PrimaryButton
            text={isPublishing ? 'Publishing...' : 'Publish Rates to SharePoint'}
            iconProps={{ iconName: 'CloudUpload' }}
            disabled={!isProvisioned || isPublishing || percentNum <= 0}
            onClick={() => {
              handlePublishSimulated().catch(() => undefined);
            }}
          />
          <DefaultButton
            text="Export Wage Audit CSV"
            iconProps={{ iconName: 'ExcelDocument' }}
            disabled={reviewResults.length === 0}
            onClick={handleExportWageCsv}
          />
        </Stack>
      </div>

      {/* Results Table */}
      <div className={styles.card}>
        <div className={styles.toolbar}>
          <div>
            <strong>Employee Award Rate Compliance Scan</strong>
            <div style={{ fontSize: 12, color: '#605e5c' }}>
              <span style={{ color: '#a4262c', fontWeight: 600 }}>{belowMinCount} Below Minimum</span> &nbsp;|&nbsp;{' '}
              <span style={{ color: '#107c10', fontWeight: 600 }}>{compliantCount} Compliant</span> &nbsp;|&nbsp;{' '}
              {reviewResults.length - belowMinCount - compliantCount} Manual Review
            </div>
          </div>
        </div>

        {reviewResults.length === 0 ? (
          <p style={{ fontSize: 13, color: '#605e5c' }}>
            No onboarded employees found yet. Create hires in the HR Onboarding Builder web part to run wage compliance checks.
          </p>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>Employee</th>
                  <th>Award &amp; Level</th>
                  <th>Recorded Pay</th>
                  <th>Award Minimum</th>
                  <th>Status</th>
                  <th>Detail</th>
                </tr>
              </thead>
              <tbody>
                {reviewResults.map(res => (
                  <tr key={res.envelopeId}>
                    <td>
                      <strong>{res.employeeName}</strong>
                      <div style={{ fontSize: 11.5, color: '#605e5c' }}>{res.employmentType}</div>
                    </td>
                    <td>
                      <code>{res.awardCode}</code>
                      <div style={{ fontSize: 11.5, color: '#605e5c' }}>{res.awardClassification}</div>
                    </td>
                    <td>{res.recordedPayText}</td>
                    <td>
                      {res.minimumRequiredAud !== undefined
                        ? `${formatAud(res.minimumRequiredAud)} (${res.rateUnit})`
                        : '-'}
                    </td>
                    <td>
                      <span
                        className={
                          res.status === 'Below Minimum'
                            ? styles.badgeCritical
                            : res.status === 'Compliant'
                            ? styles.badgeGood
                            : styles.badgeWarning
                        }
                      >
                        {res.status}
                      </span>
                    </td>
                    <td style={{ fontSize: 12 }}>{res.note}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
