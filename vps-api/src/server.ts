import cors from 'cors';
import dotenv from 'dotenv';
import express, { NextFunction, Request, Response } from 'express';
import helmet from 'helmet';
import path from 'path';
import { lookupAbnFromAbr } from './services/abrService';
import { FwcAwardsService } from './services/fwcAwardsService';
import { OfficialFormsService } from './services/officialFormsService';
import {
  ICreateTenantInput,
  ITenantConfig,
  TenantRegistryService
} from './services/tenantRegistryService';

dotenv.config();

const PORT = Number(process.env.PORT || 8080);
const CACHE_DIR = path.resolve(process.env.CACHE_DIR || './cache');
const ADMIN_API_KEY = (process.env.ADMIN_API_KEY || '').trim();
const LEGACY_VPS_API_KEY = (process.env.VPS_API_KEY || '').trim();
const DEFAULT_ABR_GUID = (process.env.ABR_GUID || '').trim();
const DEFAULT_FWC_MAPD_API_KEY = (process.env.FWC_MAPD_API_KEY || '').trim();
const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || '')
  .split(',')
  .map(o => o.trim())
  .filter(Boolean);

interface ITenantRequest extends Request {
  tenant?: ITenantConfig;
  effectiveAbrGuid?: string;
  effectiveFwcApiKey?: string;
}

const app = express();
app.use(helmet());
app.use(express.json());

const formsService = new OfficialFormsService(CACHE_DIR);
const awardsService = new FwcAwardsService(CACHE_DIR, DEFAULT_FWC_MAPD_API_KEY);
const tenantRegistry = new TenantRegistryService(CACHE_DIR);

app.use(
  cors({
    origin: (origin, callback) => {
      if (
        !origin ||
        ALLOWED_ORIGINS.includes('*') ||
        ALLOWED_ORIGINS.includes(origin) ||
        tenantRegistry.isOriginAllowedForAnyTenant(origin)
      ) {
        callback(null, true);
      } else {
        callback(new Error(`Origin ${origin} not allowed by CORS`));
      }
    },
    allowedHeaders: ['Content-Type', 'x-api-key', 'x-admin-key']
  })
);

/**
 * Multi-tenant license validation + SharePoint origin lock + BYOK key resolution.
 * Falls back to single-tenant VPS_API_KEY only when no tenants are registered yet.
 */
function requireTenantLicense(req: ITenantRequest, res: Response, next: NextFunction): void {
  const providedKey = String(req.headers['x-api-key'] || '').trim();
  const origin = req.headers.origin ? String(req.headers.origin).trim() : undefined;

  // Multi-tenant mode (active whenever at least 1 tenant exists in tenants.json)
  if (tenantRegistry.hasTenants()) {
    const tenant = tenantRegistry.findByLicenseKey(providedKey);
    if (!tenant) {
      res.status(401).json({ error: 'Invalid or missing client license key (x-api-key).' });
      return;
    }
    if (!tenant.active) {
      res.status(403).json({ error: `Subscription for "${tenant.companyName}" is currently inactive.` });
      return;
    }
    if (tenantRegistry.isTenantExpired(tenant)) {
      res.status(403).json({
        error: `Subscription for "${tenant.companyName}" expired on ${tenant.expiresAt}.`
      });
      return;
    }
    if (!tenantRegistry.isOriginAllowedForTenant(tenant, origin)) {
      res.status(403).json({
        error: `Origin "${origin}" is not authorised for license "${tenant.tenantId}".`
      });
      return;
    }

    tenantRegistry.recordUsage(tenant.tenantId);
    req.tenant = tenant;
    req.effectiveAbrGuid = tenant.abrGuid || DEFAULT_ABR_GUID;
    req.effectiveFwcApiKey = tenant.fwcMapdApiKey || DEFAULT_FWC_MAPD_API_KEY;
    next();
    return;
  }

  // Legacy single-tenant mode (before first client is onboarded)
  if (LEGACY_VPS_API_KEY && providedKey !== LEGACY_VPS_API_KEY) {
    res.status(401).json({ error: 'Unauthorized: invalid or missing x-api-key header.' });
    return;
  }

  req.effectiveAbrGuid = DEFAULT_ABR_GUID;
  req.effectiveFwcApiKey = DEFAULT_FWC_MAPD_API_KEY;
  next();
}

function requireAdminKey(req: Request, res: Response, next: NextFunction): void {
  if (!ADMIN_API_KEY) {
    res.status(503).json({ error: 'ADMIN_API_KEY is not configured in .env on the VPS.' });
    return;
  }
  const provided = String(req.headers['x-admin-key'] || '').trim();
  if (provided !== ADMIN_API_KEY) {
    res.status(401).json({ error: 'Unauthorized: invalid or missing x-admin-key header.' });
    return;
  }
  next();
}

// ---------- PUBLIC HEALTH ----------
app.get('/api/v1/health', (_req: Request, res: Response) => {
  res.json({
    status: 'ok',
    service: 'au-hr-legal-sync-api',
    mode: tenantRegistry.hasTenants() ? 'multi-tenant' : 'single-tenant',
    registeredTenants: tenantRegistry.listSanitized().length,
    providerDefaults: {
      abrLookupConfigured: !!DEFAULT_ABR_GUID,
      fwcMapdConfigured: !!DEFAULT_FWC_MAPD_API_KEY
    },
    officialForms: formsService.getManifest()
  });
});

// ---------- CLIENT (SPFx) ENDPOINTS ----------
app.get('/api/v1/tenant/status', requireTenantLicense, (req: ITenantRequest, res: Response) => {
  res.json({
    authenticated: true,
    tenantId: req.tenant?.tenantId || 'default',
    companyName: req.tenant?.companyName || 'Default Single Tenant',
    active: req.tenant ? req.tenant.active : true,
    expiresAt: req.tenant?.expiresAt || null,
    keyMode: {
      abr: req.tenant?.abrGuid ? 'Client BYOK' : DEFAULT_ABR_GUID ? 'Provider Shared' : 'Not Configured',
      fwcMapd: req.tenant?.fwcMapdApiKey
        ? 'Client BYOK'
        : DEFAULT_FWC_MAPD_API_KEY
        ? 'Provider Shared'
        : 'Not Configured'
    }
  });
});

app.get('/api/v1/abn/:abn', requireTenantLicense, async (req: ITenantRequest, res: Response) => {
  try {
    const result = await lookupAbnFromAbr(
      String(req.params.abn || ''),
      req.effectiveAbrGuid || ''
    );
    res.json(result);
  } catch (err) {
    res.status(400).json({
      error: err instanceof Error ? err.message : 'ABN lookup failed.'
    });
  }
});

app.get('/api/v1/awards', requireTenantLicense, async (req: ITenantRequest, res: Response) => {
  try {
    const refresh = req.query.refresh === 'true';
    const data = await awardsService.getAwards(refresh, req.effectiveFwcApiKey);
    res.json(data);
  } catch (err) {
    res.status(502).json({
      error: err instanceof Error ? err.message : 'Failed to fetch Fair Work awards.'
    });
  }
});

app.get('/api/v1/official-forms/manifest', requireTenantLicense, (_req: ITenantRequest, res: Response) => {
  res.json({
    forms: formsService.getManifest(),
    tfnDeclarationNote:
      'The ATO no longer publishes a downloadable PDF for TFN Declaration (NAT 3092). Employees submit via myGov / ATO Online or employer STP Phase 2 onboarding forms.'
  });
});

app.get(
  '/api/v1/official-forms/:docCode/pdf',
  requireTenantLicense,
  async (req: ITenantRequest, res: Response) => {
    try {
      const refresh = req.query.refresh === 'true';
      const docCode = String(req.params.docCode || '');
      const result = await formsService.getOfficialPdf(docCode, refresh);
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', `inline; filename="${result.fileName}"`);
      res.setHeader('X-Template-Version', result.versionTag);
      res.setHeader('X-Source-Url', result.sourceUrl);
      res.setHeader(
        'Access-Control-Expose-Headers',
        'X-Template-Version, X-Source-Url, Content-Disposition'
      );
      res.send(result.buffer);
    } catch (err) {
      res.status(502).json({
        error: err instanceof Error ? err.message : 'Failed to fetch official PDF.'
      });
    }
  }
);

// ---------- ADMIN ONBOARDING ENDPOINTS (YOUR INTERNAL USE) ----------
app.get('/api/v1/admin/tenants', requireAdminKey, (_req: Request, res: Response) => {
  res.json({ tenants: tenantRegistry.listSanitized() });
});

app.post('/api/v1/admin/tenants', requireAdminKey, (req: Request, res: Response) => {
  try {
    const body = req.body as ICreateTenantInput;
    if (!body.tenantId || !body.companyName) {
      res.status(400).json({ error: 'tenantId and companyName are required.' });
      return;
    }
    const created = tenantRegistry.createTenant(body);
    res.status(201).json({
      message: 'Client tenant onboarded. Paste the licenseKey into their SharePoint Web Part Property Pane.',
      tenant: {
        tenantId: created.tenantId,
        companyName: created.companyName,
        licenseKey: created.licenseKey,
        allowedOrigins: created.allowedOrigins,
        active: created.active,
        expiresAt: created.expiresAt,
        hasCustomAbrGuid: !!created.abrGuid,
        hasCustomFwcKey: !!created.fwcMapdApiKey
      }
    });
  } catch (err) {
    res.status(400).json({ error: err instanceof Error ? err.message : 'Failed to create tenant.' });
  }
});

app.patch('/api/v1/admin/tenants/:tenantId', requireAdminKey, (req: Request, res: Response) => {
  try {
    const updated = tenantRegistry.updateTenant(String(req.params.tenantId), req.body);
    res.json({
      message: 'Tenant updated.',
      tenantId: updated.tenantId,
      active: updated.active,
      allowedOrigins: updated.allowedOrigins,
      expiresAt: updated.expiresAt,
      hasCustomAbrGuid: !!updated.abrGuid,
      hasCustomFwcKey: !!updated.fwcMapdApiKey
    });
  } catch (err) {
    res.status(404).json({ error: err instanceof Error ? err.message : 'Failed to update tenant.' });
  }
});

app.delete('/api/v1/admin/tenants/:tenantId', requireAdminKey, (req: Request, res: Response) => {
  try {
    tenantRegistry.deleteTenant(String(req.params.tenantId));
    res.json({ message: `Tenant "${req.params.tenantId}" removed.` });
  } catch (err) {
    res.status(404).json({ error: err instanceof Error ? err.message : 'Failed to delete tenant.' });
  }
});

app.listen(PORT, () => {
  console.log(`AU HR Legal Sync API running on http://0.0.0.0:${PORT}`);
});
