import fs from 'fs';
import path from 'path';

export interface IOfficialFormDefinition {
  docCode: string;
  title: string;
  fileName: string;
  landingPageUrl: string;
  fallbackPdfUrl?: string;
  pdfLinkPattern: RegExp;
  authority: string;
  note: string;
}

export const OFFICIAL_FORMS: IOfficialFormDefinition[] = [
  {
    docCode: 'FWIS',
    title: 'Fair Work Information Statement (FWIS)',
    fileName: 'Fair-Work-Information-Statement-Official.pdf',
    landingPageUrl:
      'https://www.fairwork.gov.au/employment-conditions/national-employment-standards/fair-work-information-statement',
    pdfLinkPattern: /href=["']([^"']*fair-work-information-statement[^"']*\.pdf(?:\?[^"']*)?)["']/i,
    authority: 'Fair Work Ombudsman',
    note: 'Mandatory for all new employees under Fair Work Act 2009 s 125.'
  },
  {
    docCode: 'CEIS',
    title: 'Casual Employment Information Statement (CEIS)',
    fileName: 'Casual-Employment-Information-Statement-Official.pdf',
    landingPageUrl:
      'https://www.fairwork.gov.au/employment-conditions/information-statements/casual-employment-information-statement',
    pdfLinkPattern: /href=["']([^"']*casual-employment-information-statement[^"']*\.pdf(?:\?[^"']*)?)["']/i,
    authority: 'Fair Work Ombudsman',
    note: 'Mandatory for casual employees under Fair Work Act 2009 s 125B.'
  },
  {
    docCode: 'FTCIS',
    title: 'Fixed Term Contract Information Statement (FTCIS)',
    fileName: 'Fixed-Term-Contract-Information-Statement-Official.pdf',
    landingPageUrl:
      'https://www.fairwork.gov.au/employment-conditions/information-statements/fixed-term-contract-information-statement',
    pdfLinkPattern: /href=["']([^"']*fixed-term-contract-information-statement[^"']*\.pdf(?:\?[^"']*)?)["']/i,
    authority: 'Fair Work Ombudsman',
    note: 'Mandatory for fixed-term employees under Fair Work Act 2009 s 333K.'
  },
  {
    docCode: 'ATO_SUPER',
    title: 'ATO Superannuation Standard Choice Form (NAT 13080)',
    fileName: 'ATO-Super-Standard-Choice-NAT13080-Official.pdf',
    landingPageUrl:
      'https://www.ato.gov.au/forms-and-instructions/superannuation-standard-choice-form',
    fallbackPdfUrl:
      'https://www.ato.gov.au/api/public/content/4facd14b-cba7-484a-b1ae-5389e099ce06_4bc28d38_2cdf_4030_afd4_53efa74e51e4_pdf',
    pdfLinkPattern: /(https:\/\/www\.ato\.gov\.au\/api\/public\/content\/[a-z0-9_-]+_pdf)/i,
    authority: 'Australian Taxation Office (ATO)',
    note: 'Official ATO NAT 13080 fillable PDF for nominating a super fund.'
  }
];

const CACHE_TTL_MS = 24 * 60 * 60 * 1000; // 24 hours
const USER_AGENT = 'AU-HR-Legal-Sync-Service/1.0 (+SharePoint SPFx Compliance)';

function resolveUrl(baseUrl: string, href: string): string {
  try {
    return new URL(href, baseUrl).toString();
  } catch {
    return href;
  }
}

export class OfficialFormsService {
  private _cacheDir: string;

  constructor(cacheDir: string) {
    this._cacheDir = path.join(cacheDir, 'forms');
    fs.mkdirSync(this._cacheDir, { recursive: true });
  }

  public getManifest(): Array<{
    docCode: string;
    title: string;
    fileName: string;
    authority: string;
    landingPageUrl: string;
    note: string;
    isCached: boolean;
    cachedAt?: string;
    sizeBytes?: number;
  }> {
    return OFFICIAL_FORMS.map(form => {
      const filePath = path.join(this._cacheDir, form.fileName);
      const exists = fs.existsSync(filePath);
      const stat = exists ? fs.statSync(filePath) : undefined;
      return {
        docCode: form.docCode,
        title: form.title,
        fileName: form.fileName,
        authority: form.authority,
        landingPageUrl: form.landingPageUrl,
        note: form.note,
        isCached: exists,
        cachedAt: stat?.mtime.toISOString(),
        sizeBytes: stat?.size
      };
    });
  }

  /**
   * Downloads (or serves from 24h cache) the official PDF for a given docCode.
   * Automatically discovers the latest PDF URL from the official government landing page
   * so July 1 filename updates do not break syncing.
   */
  public async getOfficialPdf(
    docCode: string,
    forceRefresh: boolean = false
  ): Promise<{ buffer: Buffer; fileName: string; sourceUrl: string; versionTag: string }> {
    const def = OFFICIAL_FORMS.find(f => f.docCode.toUpperCase() === docCode.toUpperCase());
    if (!def) {
      throw new Error(
        `Unsupported official form code "${docCode}". Supported: ${OFFICIAL_FORMS.map(f => f.docCode).join(', ')}. (Note: ATO TFN Declaration NAT 3092 is no longer published as a downloadable PDF by the ATO.)`
      );
    }

    const cachePath = path.join(this._cacheDir, def.fileName);
    const metaPath = `${cachePath}.meta.json`;

    if (!forceRefresh && fs.existsSync(cachePath)) {
      const stat = fs.statSync(cachePath);
      if (Date.now() - stat.mtimeMs < CACHE_TTL_MS) {
        const buffer = fs.readFileSync(cachePath);
        let meta = { sourceUrl: def.landingPageUrl, versionTag: stat.mtime.toISOString().slice(0, 10) };
        if (fs.existsSync(metaPath)) {
          try {
            meta = JSON.parse(fs.readFileSync(metaPath, 'utf-8'));
          } catch {
            // ignore corrupt meta
          }
        }
        return { buffer, fileName: def.fileName, ...meta };
      }
    }

    // 1. Fetch official landing page HTML and locate latest PDF link
    const pageRes = await fetch(def.landingPageUrl, {
      headers: { 'User-Agent': USER_AGENT, Accept: 'text/html' }
    });
    if (!pageRes.ok) {
      throw new Error(`Failed to reach ${def.landingPageUrl} (HTTP ${pageRes.status})`);
    }
    const html = await pageRes.text();

    let pdfUrl: string | undefined;
    const exactMatch = html.match(def.pdfLinkPattern);
    if (exactMatch?.[1]) {
      pdfUrl = resolveUrl(def.landingPageUrl, exactMatch[1]);
    } else {
      // Fallback: find any .pdf link on the official page
      const anyPdfMatch = html.match(/href=["']([^"']+\.pdf(?:\?[^"']*)?)["']/i);
      if (anyPdfMatch?.[1]) {
        pdfUrl = resolveUrl(def.landingPageUrl, anyPdfMatch[1]);
      } else if (def.fallbackPdfUrl) {
        pdfUrl = def.fallbackPdfUrl;
      }
    }

    if (!pdfUrl) {
      throw new Error(
        `Could not auto-discover a PDF download link on ${def.landingPageUrl}. Please check the official page manually.`
      );
    }

    // 2. Download the PDF bytes
    const pdfRes = await fetch(pdfUrl, {
      headers: { 'User-Agent': USER_AGENT, Accept: 'application/pdf,*/*' }
    });
    if (!pdfRes.ok) {
      throw new Error(`Failed to download official PDF from ${pdfUrl} (HTTP ${pdfRes.status})`);
    }
    const arrayBuf = await pdfRes.arrayBuffer();
    const buffer = Buffer.from(arrayBuf);

    // Sanity check PDF magic header (%PDF-)
    if (buffer.length < 100 || buffer.subarray(0, 5).toString('ascii') !== '%PDF-') {
      throw new Error(`Downloaded response from ${pdfUrl} was not a valid PDF document.`);
    }

    const versionTag = `Official-${new Date().toISOString().slice(0, 10)}`;
    fs.writeFileSync(cachePath, buffer);
    fs.writeFileSync(metaPath, JSON.stringify({ sourceUrl: pdfUrl, versionTag }, null, 2));

    return { buffer, fileName: def.fileName, sourceUrl: pdfUrl, versionTag };
  }
}
