import fs from 'fs';
import path from 'path';

export interface IAwardClassification {
  code: string;
  levelName: string;
  weeklyRateAud: number;
  hourlyRateAud: number;
  casualHourlyRateAud: number;
}

export interface IModernAward {
  awardCode: string;
  awardName: string;
  industry: string;
  effectiveDate: string;
  classifications: IAwardClassification[];
}

const AWARDS_CACHE_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 7 days
const SYNC_CONCURRENCY = 8;

interface IFwcAwardSummary {
  award_fixed_id?: number;
  code?: string;
  name?: string;
  award_operative_to?: string | null;
}

export class FwcAwardsService {
  private _cacheFile: string;
  private _apiKey: string;

  constructor(cacheDir: string, apiKey: string) {
    fs.mkdirSync(cacheDir, { recursive: true });
    this._cacheFile = path.join(cacheDir, 'awards-mapd.json');
    this._apiKey = apiKey;
  }

  private async _fetchAllActiveAwards(effectiveKey: string): Promise<Array<{ code: string; name: string }>> {
    const activeByCode = new Map<string, string>();
    for (let page = 1; page <= 5; page++) {
      const res = await fetch(`https://api.fwc.gov.au/api/v1/awards?limit=100&page=${page}`, {
        headers: {
          'Ocp-Apim-Subscription-Key': effectiveKey,
          Accept: 'application/json'
        }
      });
      if (!res.ok) {
        break;
      }
      const json = (await res.json()) as {
        _meta?: { has_more_results?: boolean };
        results?: IFwcAwardSummary[];
      };
      for (const a of json.results || []) {
        const code = (a.code || '').trim();
        if (code && !a.award_operative_to && !activeByCode.has(code)) {
          activeByCode.set(code, (a.name || code).trim());
        }
      }
      if (!json._meta?.has_more_results) {
        break;
      }
    }
    return Array.from(activeByCode.entries())
      .map(([code, name]) => ({ code, name }))
      .sort((a, b) => a.code.localeCompare(b.code));
  }

  private async _fetchAwardWithRates(
    award: { code: string; name: string },
    effectiveKey: string,
    todayIso: string
  ): Promise<IModernAward | null> {
    try {
      const ratesRes = await fetch(
        `https://api.fwc.gov.au/api/v1/awards/${award.code}/pay-rates?employee_rate_type_code=AD&limit=50`,
        {
          headers: {
            'Ocp-Apim-Subscription-Key': effectiveKey,
            Accept: 'application/json'
          }
        }
      );
      if (!ratesRes.ok) {
        return null;
      }
      const ratesJson = (await ratesRes.json()) as {
        results?: Array<{
          classification_fixed_id?: number;
          classification?: string;
          base_rate?: number | null;
          base_rate_type?: string | null;
          calculated_rate?: number | null;
          calculated_rate_type?: string | null;
          operative_from?: string | null;
          operative_to?: string | null;
        }>;
      };

      const seenLevels = new Set<string>();
      const classifications: IAwardClassification[] = [];

      for (const r of ratesJson.results || []) {
        if (r.operative_to) {
          continue; // skip expired historical pay rates
        }
        const levelName = (r.classification || '').trim();
        if (!levelName || seenLevels.has(levelName)) {
          continue;
        }
        const baseVal = Number(r.base_rate || 0);
        const calcVal = Number(r.calculated_rate || 0);
        if (!baseVal && !calcVal) {
          continue;
        }
        seenLevels.add(levelName);

        let weekly: number;
        let hourly: number;
        if (
          baseVal > 0 &&
          /week/i.test(r.base_rate_type || '') &&
          calcVal > 0 &&
          /hour/i.test(r.calculated_rate_type || '')
        ) {
          weekly = Number(baseVal.toFixed(2));
          hourly = Number(calcVal.toFixed(2));
        } else {
          const rateVal = calcVal > 0 ? calcVal : baseVal;
          const rateType = calcVal > 0 ? r.calculated_rate_type || '' : r.base_rate_type || '';
          const isWeekly = /week/i.test(rateType);
          weekly = isWeekly ? Number(rateVal.toFixed(2)) : Number((rateVal * 38).toFixed(2));
          hourly = isWeekly ? Number((rateVal / 38).toFixed(2)) : Number(rateVal.toFixed(2));
        }
        const casualHourly = Number((hourly * 1.25).toFixed(2));

        classifications.push({
          code: String(r.classification_fixed_id || classifications.length + 1),
          levelName,
          weeklyRateAud: weekly,
          hourlyRateAud: hourly,
          casualHourlyRateAud: casualHourly
        });

        if (classifications.length >= 15) {
          break;
        }
      }

      if (classifications.length === 0) {
        return null;
      }

      return {
        awardCode: award.code,
        awardName: award.name,
        industry: 'Fair Work Modern Award',
        effectiveDate: ratesJson.results?.[0]?.operative_from?.slice(0, 10) || todayIso,
        classifications
      };
    } catch {
      return null;
    }
  }

  public async getAwards(
    forceRefresh: boolean = false,
    apiKeyOverride?: string
  ): Promise<{
    awards: IModernAward[];
    source: 'FWC MAPD Live API' | 'Cached FWC MAPD';
    syncedAt: string;
  }> {
    if (!forceRefresh && fs.existsSync(this._cacheFile)) {
      const stat = fs.statSync(this._cacheFile);
      if (Date.now() - stat.mtimeMs < AWARDS_CACHE_TTL_MS) {
        const cached = JSON.parse(fs.readFileSync(this._cacheFile, 'utf-8')) as IModernAward[];
        return {
          awards: cached,
          source: 'Cached FWC MAPD',
          syncedAt: stat.mtime.toISOString()
        };
      }
    }

    const effectiveKey = (apiKeyOverride || this._apiKey || '').trim();
    if (!effectiveKey) {
      throw new Error(
        'FWC_MAPD_API_KEY is not configured on the VPS or tenant record. Register for a free API key at https://developer.fwc.gov.au/'
      );
    }

    const activeAwards = await this._fetchAllActiveAwards(effectiveKey);
    const syncedAwards: IModernAward[] = [];
    const todayIso = new Date().toISOString().slice(0, 10);

    for (let i = 0; i < activeAwards.length; i += SYNC_CONCURRENCY) {
      const batch = activeAwards.slice(i, i + SYNC_CONCURRENCY);
      const results = await Promise.all(
        batch.map(a => this._fetchAwardWithRates(a, effectiveKey, todayIso))
      );
      for (const item of results) {
        if (item) {
          syncedAwards.push(item);
        }
      }
    }

    if (syncedAwards.length === 0) {
      throw new Error('Connected to FWC MAPD API but no award pay rates were returned. Verify your FWC_MAPD_API_KEY subscription.');
    }

    // Always append Award-Free entry
    syncedAwards.push({
      awardCode: 'AWARD_FREE',
      awardName: 'Award-Free / Common Law Contract',
      industry: 'Executive / Management / Independent Contractor',
      effectiveDate: todayIso,
      classifications: [
        {
          code: 'EXEC',
          levelName: 'Award-Free Salaried Employee (National Minimum Wage floor applies)',
          weeklyRateAud: 948.0,
          hourlyRateAud: 24.95,
          casualHourlyRateAud: 31.19
        },
        {
          code: 'CONT',
          levelName: 'Independent Contractor (Commercial Services Rate)',
          weeklyRateAud: 0,
          hourlyRateAud: 0,
          casualHourlyRateAud: 0
        }
      ]
    });

    fs.writeFileSync(this._cacheFile, JSON.stringify(syncedAwards, null, 2));
    return {
      awards: syncedAwards,
      source: 'FWC MAPD Live API',
      syncedAt: new Date().toISOString()
    };
  }
}
