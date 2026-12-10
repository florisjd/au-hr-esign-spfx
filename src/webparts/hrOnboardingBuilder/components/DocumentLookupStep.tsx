import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  SearchBox,
  Stack
} from '@fluentui/react';
import {
  getRecommendedDocumentCodes,
  LEGAL_DOCUMENT_CATALOG
} from '../../../common/constants/onboardingConstants';
import {
  AustralianState,
  DocumentCategory,
  EmploymentType
} from '../models/IOnboardingModels';
import styles from './HrOnboardingBuilder.module.scss';

export interface IDocumentLookupStepProps {
  employmentType: EmploymentType;
  state: AustralianState;
  selectedDocCodes: string[];
  onToggleDoc: (docCode: string, checked: boolean) => void;
  onResetToRecommended: () => void;
}

const CATEGORIES: Array<DocumentCategory | 'All'> = [
  'All',
  'Employment Contract',
  'Fair Work Mandatory',
  'ATO Mandatory',
  'Deed',
  'Company Policy'
];

export const DocumentLookupStep: React.FC<IDocumentLookupStepProps> = ({
  employmentType,
  state,
  selectedDocCodes,
  onToggleDoc,
  onResetToRecommended
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [categoryFilter, setCategoryFilter] = React.useState<DocumentCategory | 'All'>('All');

  const recommendedSet = React.useMemo(
    () => new Set(getRecommendedDocumentCodes(employmentType, state)),
    [employmentType, state]
  );

  const visibleDocs = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return LEGAL_DOCUMENT_CATALOG.filter(doc => {
      if (categoryFilter !== 'All' && doc.category !== categoryFilter) {
        return false;
      }
      if (!q) {
        return true;
      }
      return (
        doc.title.toLowerCase().includes(q) ||
        doc.description.toLowerCase().includes(q) ||
        doc.statutoryAuthority.toLowerCase().includes(q) ||
        doc.code.toLowerCase().includes(q)
      );
    });
  }, [searchQuery, categoryFilter]);

  return (
    <div className={styles.card}>
      <Stack horizontal horizontalAlign="space-between" verticalAlign="center" wrap tokens={{ childrenGap: 8 }}>
        <div>
          <h3 className={styles.cardTitle}>Australian Legal Document Lookup</h3>
          <p className={styles.cardHint}>
            Showing compliance pack for <strong>{employmentType}</strong> hire in <strong>{state}</strong>.{' '}
            <strong>{selectedDocCodes.length}</strong> document(s) selected.
          </p>
        </div>
        <DefaultButton
          text="Reset to Mandatory Pack"
          iconProps={{ iconName: 'Refresh' }}
          onClick={onResetToRecommended}
        />
      </Stack>

      <SearchBox
        placeholder="Search legal documents by name, Fair Work section, ATO form, or keyword..."
        value={searchQuery}
        onChange={(_, val) => setSearchQuery(val || '')}
        styles={{ root: { marginBottom: 12 } }}
      />

      <Stack horizontal wrap tokens={{ childrenGap: 6 }} styles={{ root: { marginBottom: 14 } }}>
        {CATEGORIES.map(cat => (
          <DefaultButton
            key={cat}
            text={cat}
            checked={categoryFilter === cat}
            onClick={() => setCategoryFilter(cat)}
            styles={{
              root: {
                height: 28,
                padding: '0 10px',
                borderRadius: 999,
                fontSize: 12
              }
            }}
          />
        ))}
      </Stack>

      <div className={styles.docList}>
        {visibleDocs.map(doc => {
          const isSelected = selectedDocCodes.includes(doc.code);
          const isRecommended = recommendedSet.has(doc.code);
          return (
            <div
              key={doc.code}
              className={`${styles.docCard} ${isSelected ? styles.docCardSelected : ''}`}
            >
              <Checkbox
                checked={isSelected}
                onChange={(_, checked) => onToggleDoc(doc.code, !!checked)}
                styles={{ root: { marginTop: 2 } }}
              />
              <div className={styles.docMeta}>
                <div className={styles.docHeaderRow}>
                  <span className={styles.docTitle}>{doc.title}</span>
                  <span className={styles.badgeCategory}>{doc.category}</span>
                  {isRecommended ? (
                    <span className={styles.badgeMandatory}>Mandatory for {employmentType}</span>
                  ) : (
                    <span className={styles.badgeOptional}>Optional</span>
                  )}
                </div>
                <p className={styles.docDescription}>{doc.description}</p>
                <p className={styles.docAuthority}>
                  <strong>Authority:</strong> {doc.statutoryAuthority} &nbsp;|&nbsp; <strong>Version:</strong> {doc.templateVersion}
                </p>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
};
