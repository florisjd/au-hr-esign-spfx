import { IModernAward } from '../models/IOnboardingModels';

export interface IVpsAbnResult {
  abn: string;
  abnStatus: string;
  entityName: string;
  tradingName: string;
  entityTypeName: string;
  gstRegistered: boolean;
  state: string;
  postcode: string;
}

export interface IVpsOfficialFormSyncResult {
  docCode: string;
  fileName: string;
  versionTag: string;
  sourceUrl: string;
  success: boolean;
  error?: string;
}

export class VpsSyncService {
  private _baseUrl: string;
  private _apiKey: string;

  constructor(baseUrl?: string, apiKey?: string) {
    this._baseUrl = (baseUrl || '').trim().replace(/\/$/, '');
    this._apiKey = (apiKey || '').trim();
  }

  public isConfigured(): boolean {
    return !!this._baseUrl;
  }

  private _headers(): Record<string, string> {
    const h: Record<string, string> = { Accept: 'application/json' };
    if (this._apiKey) {
      h['x-api-key'] = this._apiKey;
    }
    return h;
  }

  public async lookupAbn(abn: string): Promise<IVpsAbnResult> {
    if (!this._baseUrl) {
      throw new Error('Configure the VPS Legal Sync API URL in the Web Part Property Pane first.');
    }
    const digits = abn.replace(/\D/g, '');
    const res = await fetch(`${this._baseUrl}/api/v1/abn/${digits}`, {
      headers: this._headers()
    });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error || `ABN lookup failed (HTTP ${res.status})`);
    }
    return data as IVpsAbnResult;
  }

  public async fetchLiveAwards(forceRefresh: boolean = true): Promise<{
    awards: IModernAward[];
    source: string;
    syncedAt: string;
  }> {
    if (!this._baseUrl) {
      throw new Error('Configure the VPS Legal Sync API URL in the Web Part Property Pane first.');
    }
    const res = await fetch(
      `${this._baseUrl}/api/v1/awards${forceRefresh ? '?refresh=true' : ''}`,
      { headers: this._headers() }
    );
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error || `Fair Work Awards sync failed (HTTP ${res.status})`);
    }
    return data as { awards: IModernAward[]; source: string; syncedAt: string };
  }

  public async fetchOfficialFormPdf(
    docCode: string,
    forceRefresh: boolean = true
  ): Promise<{ buffer: ArrayBuffer; fileName: string; versionTag: string; sourceUrl: string }> {
    if (!this._baseUrl) {
      throw new Error('Configure the VPS Legal Sync API URL in the Web Part Property Pane first.');
    }
    const res = await fetch(
      `${this._baseUrl}/api/v1/official-forms/${encodeURIComponent(docCode)}/pdf${
        forceRefresh ? '?refresh=true' : ''
      }`,
      {
        headers: this._apiKey ? { 'x-api-key': this._apiKey } : {}
      }
    );

    if (!res.ok) {
      let msg = `Official PDF sync failed for ${docCode} (HTTP ${res.status})`;
      try {
        const errJson = await res.json();
        if (errJson.error) {
          msg = errJson.error;
        }
      } catch {
        // ignore JSON parse failure
      }
      throw new Error(msg);
    }

    const buffer = await res.arrayBuffer();
    const versionTag = res.headers.get('X-Template-Version') || `Official-${new Date().toISOString().slice(0, 10)}`;
    const sourceUrl = res.headers.get('X-Source-Url') || '';
    const disposition = res.headers.get('Content-Disposition') || '';
    const nameMatch = disposition.match(/filename="([^"]+)"/i);
    const fileName = nameMatch?.[1] || `${docCode}-Official.pdf`;

    return { buffer, fileName, versionTag, sourceUrl };
  }
}
