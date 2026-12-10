import { IModernAward } from '../../webparts/hrOnboardingBuilder/models/IOnboardingModels';

/**
 * Local offline snapshot of common Australian Modern Awards (Fair Work Commission MAPD structure).
 * Businesses can override or update this list by uploading an `awards.json` file to the
 * SharePoint `HR Legal Templates` document library after each July 1 Annual Wage Review.
 */
export const DEFAULT_AUSTRALIAN_AWARDS: IModernAward[] = [
  {
    awardCode: 'MA000002',
    awardName: 'Clerks - Private Sector Award 2020',
    industry: 'Administration & Office',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'L1-Y1', levelName: 'Level 1 - Year 1', weeklyRateAud: 948.40, hourlyRateAud: 24.96, casualHourlyRateAud: 31.20 },
      { code: 'L2-Y1', levelName: 'Level 2 - Year 1', weeklyRateAud: 1020.10, hourlyRateAud: 26.84, casualHourlyRateAud: 33.55 },
      { code: 'L3', levelName: 'Level 3', weeklyRateAud: 1094.60, hourlyRateAud: 28.81, casualHourlyRateAud: 36.01 },
      { code: 'L4', levelName: 'Level 4', weeklyRateAud: 1149.80, hourlyRateAud: 30.26, casualHourlyRateAud: 37.82 },
      { code: 'L5', levelName: 'Level 5', weeklyRateAud: 1207.10, hourlyRateAud: 31.77, casualHourlyRateAud: 39.71 }
    ]
  },
  {
    awardCode: 'MA000065',
    awardName: 'Professional Employees Award 2020',
    industry: 'IT, Engineering & Professional Services',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'L1-1', levelName: 'Level 1.1 - Graduate (3-year degree)', weeklyRateAud: 1152.30, hourlyRateAud: 30.32, casualHourlyRateAud: 37.90 },
      { code: 'L1-2', levelName: 'Level 1.2 - Graduate (4/5-year degree)', weeklyRateAud: 1196.40, hourlyRateAud: 31.48, casualHourlyRateAud: 39.35 },
      { code: 'L2', levelName: 'Level 2 - Experienced Professional', weeklyRateAud: 1368.90, hourlyRateAud: 36.02, casualHourlyRateAud: 45.03 },
      { code: 'L3', levelName: 'Level 3 - Senior Professional', weeklyRateAud: 1582.50, hourlyRateAud: 41.64, casualHourlyRateAud: 52.06 },
      { code: 'L4', levelName: 'Level 4 - Principal / Manager', weeklyRateAud: 1796.10, hourlyRateAud: 47.27, casualHourlyRateAud: 59.08 }
    ]
  },
  {
    awardCode: 'MA000004',
    awardName: 'General Retail Industry Award 2020',
    industry: 'Retail & Sales',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'R1', levelName: 'Retail Employee Level 1', weeklyRateAud: 974.60, hourlyRateAud: 25.65, casualHourlyRateAud: 32.06 },
      { code: 'R2', levelName: 'Retail Employee Level 2', weeklyRateAud: 997.80, hourlyRateAud: 26.26, casualHourlyRateAud: 32.82 },
      { code: 'R3', levelName: 'Retail Employee Level 3', weeklyRateAud: 1013.40, hourlyRateAud: 26.67, casualHourlyRateAud: 33.34 },
      { code: 'R4', levelName: 'Retail Employee Level 4', weeklyRateAud: 1033.20, hourlyRateAud: 27.19, casualHourlyRateAud: 33.99 },
      { code: 'R6', levelName: 'Retail Employee Level 6 (Store Manager)', weeklyRateAud: 1091.90, hourlyRateAud: 28.73, casualHourlyRateAud: 35.92 }
    ]
  },
  {
    awardCode: 'MA000009',
    awardName: 'Hospitality Industry (General) Award 2020',
    industry: 'Hospitality & Tourism',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'INTRO', levelName: 'Introductory Level', weeklyRateAud: 915.90, hourlyRateAud: 24.10, casualHourlyRateAud: 30.13 },
      { code: 'L1', levelName: 'Level 1 (Food & Beverage / Kitchen)', weeklyRateAud: 941.40, hourlyRateAud: 24.77, casualHourlyRateAud: 30.97 },
      { code: 'L2', levelName: 'Level 2 (Attendant / Reception)', weeklyRateAud: 977.60, hourlyRateAud: 25.73, casualHourlyRateAud: 32.16 },
      { code: 'L3', levelName: 'Level 3 (Cook / Senior Attendant)', weeklyRateAud: 1010.80, hourlyRateAud: 26.60, casualHourlyRateAud: 33.25 },
      { code: 'L4', levelName: 'Level 4 (Trade Qualified Chef / Supervisor)', weeklyRateAud: 1064.70, hourlyRateAud: 28.02, casualHourlyRateAud: 35.02 }
    ]
  },
  {
    awardCode: 'MA000020',
    awardName: 'Building and Construction General On-site Award 2020',
    industry: 'Construction & Trades',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'CW1A', levelName: 'CW/ECW 1(a) - Labourer', weeklyRateAud: 965.20, hourlyRateAud: 25.40, casualHourlyRateAud: 31.75 },
      { code: 'CW2', levelName: 'CW/ECW 2 - Experienced Worker', weeklyRateAud: 1014.30, hourlyRateAud: 26.69, casualHourlyRateAud: 33.36 },
      { code: 'CW3', levelName: 'CW/ECW 3 - Tradesperson', weeklyRateAud: 1064.70, hourlyRateAud: 28.02, casualHourlyRateAud: 35.02 },
      { code: 'CW4', levelName: 'CW/ECW 4 - Special Class Tradesperson', weeklyRateAud: 1106.50, hourlyRateAud: 29.12, casualHourlyRateAud: 36.40 }
    ]
  },
  {
    awardCode: 'MA000027',
    awardName: 'Health Professionals and Support Services Award 2020',
    industry: 'Healthcare & Medical',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'SS1', levelName: 'Support Services Employee Level 1', weeklyRateAud: 949.50, hourlyRateAud: 24.99, casualHourlyRateAud: 31.23 },
      { code: 'SS3', levelName: 'Support Services Employee Level 3', weeklyRateAud: 1014.20, hourlyRateAud: 26.69, casualHourlyRateAud: 33.36 },
      { code: 'HP1', levelName: 'Health Professional Level 1', weeklyRateAud: 1147.80, hourlyRateAud: 30.21, casualHourlyRateAud: 37.76 },
      { code: 'HP2', levelName: 'Health Professional Level 2', weeklyRateAud: 1326.40, hourlyRateAud: 34.91, casualHourlyRateAud: 43.63 }
    ]
  },
  {
    awardCode: 'MA000100',
    awardName: 'Social, Community, Home Care and Disability Services Industry Award 2010',
    industry: 'Community & Disability Services',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'HC1', levelName: 'Home Care Employee Level 1', weeklyRateAud: 969.40, hourlyRateAud: 25.51, casualHourlyRateAud: 31.89 },
      { code: 'HC2', levelName: 'Home Care Employee Level 2', weeklyRateAud: 1029.80, hourlyRateAud: 27.10, casualHourlyRateAud: 33.88 },
      { code: 'SCS2', levelName: 'Social & Community Services Level 2', weeklyRateAud: 1219.60, hourlyRateAud: 32.09, casualHourlyRateAud: 40.12 },
      { code: 'SCS3', levelName: 'Social & Community Services Level 3', weeklyRateAud: 1344.20, hourlyRateAud: 35.37, casualHourlyRateAud: 44.22 }
    ]
  },
  {
    awardCode: 'AWARD_FREE',
    awardName: 'Award-Free / Common Law Contract',
    industry: 'Executive / Management / Independent Contractor',
    effectiveDate: '2025-07-01',
    classifications: [
      { code: 'EXEC', levelName: 'Award-Free Salaried Employee (National Minimum Wage floor applies)', weeklyRateAud: 948.00, hourlyRateAud: 24.95, casualHourlyRateAud: 31.19 },
      { code: 'CONT', levelName: 'Independent Contractor (Commercial Services Rate)', weeklyRateAud: 0, hourlyRateAud: 0, casualHourlyRateAud: 0 }
    ]
  }
];
