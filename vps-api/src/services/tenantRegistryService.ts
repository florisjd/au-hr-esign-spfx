import crypto from 'crypto';
import fs from 'fs';
import path from 'path';

export interface ITenantConfig {
  tenantId: string;
  companyName: string;
  licenseKey: string;
  allowedOrigins: string[]; // e.g. ["https://acme.sharepoint.com"] or ["*"]
  active: boolean;
  expiresAt?: string; // Optional YYYY-MM-DD subscription expiry
  // Optional Bring-Your-Own-Key (BYOK) overrides (falls back to provider .env keys if blank)
  abrGuid?: string;
  fwcMapdApiKey?: string;
  createdAt: string;
  lastSeenAt?: string;
  requestCount: number;
}

export interface ICreateTenantInput {
  tenantId: string;
  companyName: string;
  allowedOrigins: string[];
  licenseKey?: string;
  active?: boolean;
  expiresAt?: string;
  abrGuid?: string;
  fwcMapdApiKey?: string;
}

export class TenantRegistryService {
  private _filePath: string;
  private _tenants: ITenantConfig[] = [];

  constructor(cacheDir: string) {
    fs.mkdirSync(cacheDir, { recursive: true });
    this._filePath = path.join(cacheDir, 'tenants.json');
    this._load();
  }

  private _load(): void {
    if (!fs.existsSync(this._filePath)) {
      this._tenants = [];
      this._save();
      return;
    }
    try {
      const raw = fs.readFileSync(this._filePath, 'utf-8');
      const parsed = JSON.parse(raw) as ITenantConfig[];
      this._tenants = Array.isArray(parsed) ? parsed : [];
    } catch {
      this._tenants = [];
    }
  }

  private _save(): void {
    fs.writeFileSync(this._filePath, JSON.stringify(this._tenants, null, 2));
  }

  public hasTenants(): boolean {
    return this._tenants.length > 0;
  }

  public findByLicenseKey(licenseKey: string): ITenantConfig | undefined {
    if (!licenseKey) {
      return undefined;
    }
    return this._tenants.find(t => t.licenseKey === licenseKey);
  }

  public isOriginAllowedForAnyTenant(origin: string): boolean {
    if (!origin) {
      return true;
    }
    // Always allow SharePoint Online origins at CORS layer; per-tenant lock enforces exact match in auth middleware
    if (/^https:\/\/[a-z0-9-]+\.sharepoint\.com$/i.test(origin)) {
      return true;
    }
    return this._tenants.some(
      t => t.active && (t.allowedOrigins.includes('*') || t.allowedOrigins.includes(origin))
    );
  }

  public isOriginAllowedForTenant(tenant: ITenantConfig, origin?: string): boolean {
    if (!origin || tenant.allowedOrigins.includes('*')) {
      return true;
    }
    return tenant.allowedOrigins.some(
      allowed => allowed.toLowerCase() === origin.toLowerCase()
    );
  }

  public isTenantExpired(tenant: ITenantConfig): boolean {
    if (!tenant.expiresAt) {
      return false;
    }
    const exp = new Date(`${tenant.expiresAt.slice(0, 10)}T23:59:59Z`);
    return !isNaN(exp.getTime()) && Date.now() > exp.getTime();
  }

  public recordUsage(tenantId: string): void {
    const tenant = this._tenants.find(t => t.tenantId === tenantId);
    if (!tenant) {
      return;
    }
    tenant.requestCount = (tenant.requestCount || 0) + 1;
    tenant.lastSeenAt = new Date().toISOString();
    this._save();
  }

  public listSanitized(): Array<Omit<ITenantConfig, 'abrGuid' | 'fwcMapdApiKey'> & {
    hasCustomAbrGuid: boolean;
    hasCustomFwcKey: boolean;
  }> {
    return this._tenants.map(t => {
      const { abrGuid, fwcMapdApiKey, ...rest } = t;
      return {
        ...rest,
        hasCustomAbrGuid: !!abrGuid,
        hasCustomFwcKey: !!fwcMapdApiKey
      };
    });
  }

  public createTenant(input: ICreateTenantInput): ITenantConfig {
    const cleanId = input.tenantId
      .toLowerCase()
      .replace(/[^a-z0-9-]/g, '-')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '');

    if (!cleanId) {
      throw new Error('tenantId is required (e.g. "acme-pty-ltd").');
    }
    if (this._tenants.some(t => t.tenantId === cleanId)) {
      throw new Error(`Tenant "${cleanId}" already exists.`);
    }

    const generatedKey = `cli_${cleanId.slice(0, 10)}_${crypto.randomBytes(12).toString('hex')}`;
    const tenant: ITenantConfig = {
      tenantId: cleanId,
      companyName: input.companyName.trim(),
      licenseKey: (input.licenseKey || generatedKey).trim(),
      allowedOrigins:
        input.allowedOrigins && input.allowedOrigins.length > 0
          ? input.allowedOrigins.map(o => o.trim().replace(/\/$/, ''))
          : ['*'],
      active: input.active !== undefined ? input.active : true,
      expiresAt: input.expiresAt || undefined,
      abrGuid: input.abrGuid?.trim() || undefined,
      fwcMapdApiKey: input.fwcMapdApiKey?.trim() || undefined,
      createdAt: new Date().toISOString(),
      requestCount: 0
    };

    this._tenants.push(tenant);
    this._save();
    return tenant;
  }

  public updateTenant(
    tenantId: string,
    patch: Partial<Omit<ITenantConfig, 'tenantId' | 'createdAt'>>
  ): ITenantConfig {
    const idx = this._tenants.findIndex(t => t.tenantId === tenantId);
    if (idx === -1) {
      throw new Error(`Tenant "${tenantId}" not found.`);
    }
    const existing = this._tenants[idx];
    const updated: ITenantConfig = {
      ...existing,
      ...patch,
      allowedOrigins: patch.allowedOrigins
        ? patch.allowedOrigins.map(o => o.trim().replace(/\/$/, ''))
        : existing.allowedOrigins
    };
    this._tenants[idx] = updated;
    this._save();
    return updated;
  }

  public deleteTenant(tenantId: string): void {
    const before = this._tenants.length;
    this._tenants = this._tenants.filter(t => t.tenantId !== tenantId);
    if (this._tenants.length === before) {
      throw new Error(`Tenant "${tenantId}" not found.`);
    }
    this._save();
  }
}
