import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  SearchBox,
  TextField
} from '@fluentui/react';
import {
  AUSTRALIAN_STATES,
  EMPLOYMENT_TYPES
} from '../../../common/constants/onboardingConstants';
import { formatAud } from '../../../common/utils/validationUtils';
import {
  AustralianState,
  EmploymentType,
  IAwardClassification,
  IEmployeePrefillData,
  IModernAward
} from '../models/IOnboardingModels';
import styles from './HrOnboardingBuilder.module.scss';

export interface IHireProfileStepProps {
  employee: IEmployeePrefillData;
  awards: IModernAward[];
  awardsSource: string;
  onChange: (patch: Partial<IEmployeePrefillData>) => void;
  onEmploymentContextChange: (type: EmploymentType, state: AustralianState) => void;
}

export const HireProfileStep: React.FC<IHireProfileStepProps> = ({
  employee,
  awards,
  awardsSource,
  onChange,
  onEmploymentContextChange
}) => {
  const [awardQuery, setAwardQuery] = React.useState<string>('');

  const filteredAwards = React.useMemo(() => {
    const q = awardQuery.trim().toLowerCase();
    if (!q) {
      return awards;
    }
    const tokens = q.split(/\s+/).filter(Boolean);
    return awards.filter(a => {
      const haystack = `${a.awardCode} ${a.awardName} ${a.industry}`.toLowerCase();
      return tokens.every(token => haystack.includes(token));
    });
  }, [awards, awardQuery]);

  const selectedAward = React.useMemo(
    () => awards.find(a => a.awardCode === employee.awardCode) || awards[0],
    [awards, employee.awardCode]
  );

  const selectedClassification: IAwardClassification | undefined = React.useMemo(() => {
    if (!selectedAward) {
      return undefined;
    }
    return (
      selectedAward.classifications.find(c => c.levelName === employee.awardClassification) ||
      selectedAward.classifications[0]
    );
  }, [selectedAward, employee.awardClassification]);

  const employmentTypeOptions: IDropdownOption[] = EMPLOYMENT_TYPES.map(t => ({
    key: t,
    text: t
  }));

  const stateOptions: IDropdownOption[] = AUSTRALIAN_STATES.map(s => ({
    key: s.key,
    text: s.text
  }));

  const awardOptions: IDropdownOption[] = filteredAwards.map(a => ({
    key: a.awardCode,
    text: `${a.awardName} (${a.awardCode}) - ${a.industry}`
  }));

  const classificationOptions: IDropdownOption[] = (selectedAward?.classifications || []).map(c => ({
    key: c.levelName,
    text: `${c.levelName} (${c.code})`
  }));

  const handleApplyMinimumRate = (): void => {
    if (!selectedClassification) {
      return;
    }
    if (employee.employmentType === 'Casual') {
      onChange({
        payFrequency: 'Hourly Rate',
        payAmountAud: selectedClassification.casualHourlyRateAud.toFixed(2)
      });
    } else if (employee.employmentType === 'Part-Time') {
      onChange({
        payFrequency: 'Hourly Rate',
        payAmountAud: selectedClassification.hourlyRateAud.toFixed(2)
      });
    } else {
      const annual = selectedClassification.weeklyRateAud * 52;
      onChange({
        payFrequency: 'Annual Salary',
        payAmountAud: annual.toFixed(2)
      });
    }
  };

  return (
    <div>
      <div className={styles.card}>
        <h3 className={styles.cardTitle}>1. Employment Classification &amp; Jurisdiction</h3>
        <p className={styles.cardHint}>
          Select the hire type and Australian state. Mandatory Fair Work and ATO documents are automatically matched in the next step.
        </p>

        <div className={styles.grid3}>
          <Dropdown
            label="Employment Type"
            required
            selectedKey={employee.employmentType}
            options={employmentTypeOptions}
            onChange={(_, opt) => {
              if (opt) {
                const nextType = opt.key as EmploymentType;
                onEmploymentContextChange(nextType, employee.state);
              }
            }}
          />

          <Dropdown
            label="State / Territory (WHS & Governing Law)"
            required
            selectedKey={employee.state}
            options={stateOptions}
            onChange={(_, opt) => {
              if (opt) {
                const nextState = opt.key as AustralianState;
                onEmploymentContextChange(employee.employmentType, nextState);
              }
            }}
          />

          <TextField
            label="Commencement Date"
            type="date"
            required
            value={employee.startDate}
            onChange={(_, val) => onChange({ startDate: val || '' })}
          />
        </div>

        {(employee.employmentType === 'Fixed-Term' || employee.employmentType === 'Contractor') && (
          <div className={styles.grid3} style={{ marginTop: 12 }}>
            <TextField
              label="Contract End Date"
              type="date"
              value={employee.endDate || ''}
              onChange={(_, val) => onChange({ endDate: val || '' })}
              description="Fair Work limits most fixed-term contracts to 2 years."
            />
          </div>
        )}
      </div>

      <div className={styles.card}>
        <h3 className={styles.cardTitle}>2. Australian Modern Award &amp; Minimum Rate Lookup</h3>
        <p className={styles.cardHint}>
          Data source: <strong>{awardsSource}</strong> (Fair Work MAPD structure). Upload <code>awards.json</code> to the <code>HR Legal Templates</code> library anytime to refresh annual rates.
        </p>

        <SearchBox
          placeholder="Filter Modern Awards by name, code (e.g. MA000002), or industry..."
          value={awardQuery}
          onChange={(_, val) => setAwardQuery(val || '')}
          styles={{ root: { marginBottom: 12 } }}
        />

        <div className={styles.grid2}>
          <Dropdown
            label="Modern Award / Industrial Instrument"
            selectedKey={selectedAward?.awardCode}
            options={awardOptions}
            onChange={(_, opt) => {
              if (opt) {
                const chosen = awards.find(a => a.awardCode === opt.key);
                if (chosen) {
                  onChange({
                    awardCode: chosen.awardCode,
                    awardName: chosen.awardName,
                    awardClassification: chosen.classifications[0]?.levelName || ''
                  });
                }
              }
            }}
          />

          <Dropdown
            label="Award Classification Level"
            selectedKey={selectedClassification?.levelName}
            options={classificationOptions}
            onChange={(_, opt) => {
              if (opt) {
                onChange({ awardClassification: String(opt.key) });
              }
            }}
          />
        </div>

        {selectedClassification && selectedClassification.weeklyRateAud > 0 && (
          <div className={styles.awardRateBanner}>
            <div>
              <strong>Indicative Minimum Rate ({selectedAward.awardCode}):</strong>{' '}
              {formatAud(selectedClassification.weeklyRateAud)}/wk &nbsp;|&nbsp;{' '}
              {formatAud(selectedClassification.hourlyRateAud)}/hr (Perm) &nbsp;|&nbsp;{' '}
              {formatAud(selectedClassification.casualHourlyRateAud)}/hr (Casual incl. 25% loading)
            </div>
            <DefaultButton
              text="Apply Minimum Rate to Contract"
              iconProps={{ iconName: 'Money' }}
              onClick={handleApplyMinimumRate}
            />
          </div>
        )}
      </div>
    </div>
  );
};
