import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Stack,
  TextField
} from '@fluentui/react';
import {
  LEGAL_DOCUMENT_CATALOG,
  SP_LIBRARIES
} from '../../../common/constants/onboardingConstants';
import { ILegalTemplateFileItem } from '../../hrOnboardingBuilder/models/IOnboardingModels';
import styles from './HrComplianceDashboard.module.scss';

export interface ITemplateManagerTabProps {
  templateFiles: ILegalTemplateFileItem[];
  isProvisioned: boolean;
  isVpsConfigured: boolean;
  onUploadTemplate: (
    fileName: string,
    content: ArrayBuffer,
    docCode: string,
    templateVersion: string
  ) => Promise<void>;
  onSyncOfficialFormsFromVps: () => Promise<string[]>;
}

export const TemplateManagerTab: React.FC<ITemplateManagerTabProps> = ({
  templateFiles,
  isProvisioned,
  isVpsConfigured,
  onUploadTemplate,
  onSyncOfficialFormsFromVps
}) => {
  const [selectedDocCode, setSelectedDocCode] = React.useState<string>('FWIS');
  const [versionTag, setVersionTag] = React.useState<string>('2026.2');
  const [isUploading, setIsUploading] = React.useState<boolean>(false);
  const [statusMsg, setStatusMsg] = React.useState<string | undefined>(undefined);
  const [errorMsg, setErrorMsg] = React.useState<string | undefined>(undefined);
  const fileInputRef = React.useRef<HTMLInputElement | null>(null);

  const docCodeOptions: IDropdownOption[] = [
    ...LEGAL_DOCUMENT_CATALOG.map(d => ({
      key: d.code,
      text: `${d.shortTitle} (${d.code})`
    })),
    { key: 'CUSTOM_POLICY', text: 'Custom Company Policy / Template (CUSTOM_POLICY)' }
  ];

  const handleFileSelected = async (event: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }
    setIsUploading(true);
    setStatusMsg(undefined);
    setErrorMsg(undefined);
    try {
      const buffer = await file.arrayBuffer();
      await onUploadTemplate(file.name, buffer, selectedDocCode, versionTag || '2026.1');
      setStatusMsg(
        `Uploaded "${file.name}" (Code: ${selectedDocCode}, Version: ${versionTag}) to ${SP_LIBRARIES.LEGAL_TEMPLATES}.`
      );
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to upload template to SharePoint.');
    } finally {
      setIsUploading(false);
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

      {/* Upload Official / Custom Template Card */}
      <div className={styles.card} style={{ marginBottom: 14 }}>
        <div className={styles.toolbar}>
          <div>
            <strong>Upload / Replace Master Legal Template</strong>
            <div style={{ fontSize: 12, color: '#605e5c' }}>
              Store official Fair Work statements (FWIS, CEIS, FTCIS), ATO Super Choice (NAT 13080), or branded company templates in{' '}
              <code>{SP_LIBRARIES.LEGAL_TEMPLATES}</code>. Synced official PDFs are automatically merged into new hire packs.
            </div>
          </div>
          {isVpsConfigured && (
            <PrimaryButton
              text={isUploading ? 'Syncing Official PDFs...' : 'Sync Official Fair Work & ATO PDFs (VPS)'}
              iconProps={{ iconName: 'CloudDownload' }}
              disabled={!isProvisioned || isUploading}
              onClick={() => {
                setIsUploading(true);
                setStatusMsg(undefined);
                setErrorMsg(undefined);
                onSyncOfficialFormsFromVps()
                  .then(syncedCodes =>
                    setStatusMsg(
                      `Synced official PDFs from VPS into SharePoint: ${syncedCodes.join(', ')}.`
                    )
                  )
                  .catch(err =>
                    setErrorMsg(err instanceof Error ? err.message : 'Official PDF sync failed.')
                  )
                  .finally(() => setIsUploading(false));
              }}
            />
          )}
        </div>

        <Stack horizontal wrap verticalAlign="end" tokens={{ childrenGap: 12 }}>
          <Dropdown
            label="Document Code"
            selectedKey={selectedDocCode}
            options={docCodeOptions}
            onChange={(_, opt) => {
              if (opt) {
                setSelectedDocCode(String(opt.key));
              }
            }}
            styles={{ dropdown: { width: 290 } }}
          />
          <TextField
            label="Template Version Tag"
            placeholder="e.g. 2026.2 or July-2026"
            value={versionTag}
            onChange={(_, val) => setVersionTag(val || '')}
            styles={{ root: { width: 170 } }}
          />
          <PrimaryButton
            text={isUploading ? 'Uploading...' : 'Select & Upload File'}
            iconProps={{ iconName: 'Upload' }}
            disabled={!isProvisioned || isUploading}
            onClick={() => fileInputRef.current?.click()}
          />
          <input
            ref={fileInputRef}
            type="file"
            accept=".pdf,.docx,.json"
            style={{ display: 'none' }}
            onChange={e => {
              handleFileSelected(e).catch(() => undefined);
            }}
          />
        </Stack>
      </div>

      {/* SharePoint Library Files Table */}
      <div className={styles.card} style={{ marginBottom: 14 }}>
        <strong style={{ display: 'block', marginBottom: 8 }}>
          Files in SharePoint <code>{SP_LIBRARIES.LEGAL_TEMPLATES}</code> ({templateFiles.length})
        </strong>
        {templateFiles.length === 0 ? (
          <p style={{ fontSize: 13, color: '#605e5c' }}>
            No custom files uploaded yet. The HR Onboarding Builder is currently using the built-in Australian legal PDF generator and bundled Modern Awards snapshot.
          </p>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>File Name</th>
                  <th>Doc Code</th>
                  <th>Version</th>
                  <th>Size</th>
                  <th>Last Modified</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {templateFiles.map(file => (
                  <tr key={file.id}>
                    <td><strong>{file.fileName}</strong></td>
                    <td><code>{file.docCode || '-'}</code></td>
                    <td><span className={styles.badgeInfo}>{file.templateVersion || '1.0'}</span></td>
                    <td>{(file.sizeBytes / 1024).toFixed(1)} KB</td>
                    <td>{file.modifiedDate ? new Date(file.modifiedDate).toLocaleDateString('en-AU') : '-'}</td>
                    <td>
                      <Link href={file.absoluteUrl} target="_blank" rel="noopener noreferrer">
                        Open File
                      </Link>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Built-in Legal Catalog Version Register */}
      <div className={styles.card}>
        <strong style={{ display: 'block', marginBottom: 8 }}>
          Built-in Australian Legal Catalog ({LEGAL_DOCUMENT_CATALOG.length} Statutory Templates)
        </strong>
        <div style={{ overflowX: 'auto' }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>Code</th>
                <th>Document Title</th>
                <th>Built-in Version</th>
                <th>SharePoint Override</th>
              </tr>
            </thead>
            <tbody>
              {LEGAL_DOCUMENT_CATALOG.map(doc => {
                const override = templateFiles.find(f => f.docCode === doc.code);
                return (
                  <tr key={doc.code}>
                    <td><code>{doc.code}</code></td>
                    <td>
                      <strong>{doc.shortTitle}</strong>
                      <div style={{ fontSize: 11.5, color: '#605e5c' }}>{doc.statutoryAuthority}</div>
                    </td>
                    <td>{doc.templateVersion}</td>
                    <td>
                      {override ? (
                        <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 8 }}>
                          <span className={styles.badgeGood}>
                            Uploaded ({override.templateVersion || 'Custom'})
                          </span>
                          <DefaultButton
                            text="View"
                            href={override.absoluteUrl}
                            target="_blank"
                            styles={{ root: { height: 24, padding: '0 8px' } }}
                          />
                        </Stack>
                      ) : (
                        <span className={styles.badgeInfo}>Built-in pdf-lib Generator</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
