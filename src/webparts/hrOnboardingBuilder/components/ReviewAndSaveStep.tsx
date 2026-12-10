import * as React from 'react';
import {
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  Stack
} from '@fluentui/react';
import { LEGAL_DOCUMENT_CATALOG, SP_LIBRARIES } from '../../../common/constants/onboardingConstants';
import { formatAud, formatAustralianDate } from '../../../common/utils/validationUtils';
import {
  ICompanySettings,
  IEmployeePrefillData,
  IGeneratedPdfFile,
  ISavePackResult
} from '../models/IOnboardingModels';
import styles from './HrOnboardingBuilder.module.scss';

export interface IReviewAndSaveStepProps {
  company: ICompanySettings;
  employee: IEmployeePrefillData;
  selectedDocCodes: string[];
  isProvisioned: boolean;
  isGenerating: boolean;
  generatedFiles: IGeneratedPdfFile[];
  saveResult?: ISavePackResult;
  errorMessage?: string;
  onGeneratePreview: () => Promise<void>;
  onGenerateAndSaveToSharePoint: () => Promise<void>;
  onStartNewHire: () => void;
}

export const ReviewAndSaveStep: React.FC<IReviewAndSaveStepProps> = ({
  company,
  employee,
  selectedDocCodes,
  isProvisioned,
  isGenerating,
  generatedFiles,
  saveResult,
  errorMessage,
  onGeneratePreview,
  onGenerateAndSaveToSharePoint,
  onStartNewHire
}) => {
  const selectedDocs = LEGAL_DOCUMENT_CATALOG.filter(d => selectedDocCodes.includes(d.code));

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

  return (
    <div>
      {errorMessage && (
        <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 14 } }}>
          {errorMessage}
        </MessageBar>
      )}

      {saveResult && (
        <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 14 } }}>
          <strong>Onboarding pack saved to SharePoint!</strong> Envelope{' '}
          <code>{saveResult.envelopeId}</code> ({saveResult.uploadedFiles.length} PDFs) has been uploaded to{' '}
          <Link href={saveResult.folderAbsoluteUrl} target="_blank" rel="noopener noreferrer">
            {SP_LIBRARIES.ONBOARDING_PACKS}
          </Link>{' '}
          with 7-year Fair Work retention metadata.
        </MessageBar>
      )}

      <div className={styles.card}>
        <h3 className={styles.cardTitle}>Onboarding Pack Summary</h3>
        <p className={styles.cardHint}>
          Review the prefilled particulars and documents below, then generate clean PDFs and save them to your SharePoint Document Library.
        </p>

        <div className={styles.grid2} style={{ marginBottom: 14, fontSize: 13 }}>
          <div>
            <strong>Employee:</strong> {employee.firstName} {employee.lastName} ({employee.email})
          </div>
          <div>
            <strong>Role:</strong> {employee.jobTitle} ({employee.employmentType} - {employee.state})
          </div>
          <div>
            <strong>Employer:</strong> {company.legalEntityName} (ABN {company.abn})
          </div>
          <div>
            <strong>Start Date &amp; Pay:</strong> {formatAustralianDate(employee.startDate)} &nbsp;|&nbsp;{' '}
            {formatAud(employee.payAmountAud)} ({employee.payFrequency})
          </div>
          <div>
            <strong>Modern Award:</strong> {employee.awardName} ({employee.awardCode})
          </div>
          <div>
            <strong>Classification:</strong> {employee.awardClassification}
          </div>
        </div>

        <h4 style={{ margin: '12px 0 8px', fontSize: 13.5 }}>
          Documents in Pack ({selectedDocs.length})
        </h4>
        {selectedDocs.map(doc => (
          <div key={doc.code} className={styles.fileRow}>
            <div>
              <div style={{ fontWeight: 600, fontSize: 13 }}>{doc.title}</div>
              <div style={{ fontSize: 11.5, color: '#605e5c' }}>{doc.statutoryAuthority}</div>
            </div>
            <span className={styles.badgeCategory}>
              {doc.requiresSignature ? 'Signature / Ack Required' : 'Information Only'}
            </span>
          </div>
        ))}

        {isGenerating ? (
          <div style={{ padding: '16px 0' }}>
            <Spinner
              size={SpinnerSize.medium}
              label="Generating prefilled Australian legal PDFs and saving to SharePoint..."
            />
          </div>
        ) : (
          <Stack horizontal wrap tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 16 } }}>
            <PrimaryButton
              text={saveResult ? 'Re-Generate & Overwrite in SharePoint' : 'Generate PDFs & Save to SharePoint'}
              iconProps={{ iconName: 'CloudUpload' }}
              disabled={!isProvisioned || selectedDocs.length === 0}
              onClick={() => {
                onGenerateAndSaveToSharePoint().catch(() => undefined);
              }}
            />
            <DefaultButton
              text="Generate Local PDF Previews Only"
              iconProps={{ iconName: 'PDF' }}
              disabled={selectedDocs.length === 0}
              onClick={() => {
                onGeneratePreview().catch(() => undefined);
              }}
            />
            {saveResult && (
              <DefaultButton
                text="Start Another New Hire"
                iconProps={{ iconName: 'AddFriend' }}
                onClick={onStartNewHire}
              />
            )}
          </Stack>
        )}
      </div>

      {/* Saved SharePoint Files */}
      {saveResult && (
        <div className={styles.card}>
          <Stack horizontal horizontalAlign="space-between" verticalAlign="center" wrap tokens={{ childrenGap: 8 }}>
            <div>
              <h3 className={styles.cardTitle}>Saved in SharePoint Document Library</h3>
              <p className={styles.cardHint}>
                Folder: <code>{saveResult.folderServerRelativeUrl}</code>
              </p>
            </div>
            <PrimaryButton
              text="Open Folder in SharePoint"
              iconProps={{ iconName: 'OpenFolderHorizontal' }}
              href={saveResult.folderAbsoluteUrl}
              target="_blank"
            />
          </Stack>

          {saveResult.uploadedFiles.map(file => (
            <div key={file.docCode} className={styles.fileRow}>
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

      {/* Local PDF Preview Downloads */}
      {generatedFiles.length > 0 && !saveResult && (
        <div className={styles.card}>
          <h3 className={styles.cardTitle}>Local PDF Previews Ready</h3>
          <p className={styles.cardHint}>
            Download any document below to inspect the prefilled layout before saving to SharePoint.
          </p>
          {generatedFiles.map(file => (
            <div key={file.docCode} className={styles.fileRow}>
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
