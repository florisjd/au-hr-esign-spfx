# Australian HR Legal Onboarding, Compliance & Lifecycle SPFx Suite

**Project Path:** `c:\Antigravity\au-hr-esign-spfx`  
**Toolchain:** SPFx `1.24.2` (Heft `1.3.2`, TypeScript `5.8`, React `18.3`, Fluent UI v8, PnPjs v4, `pdf-lib`) + Node.js `v24.20.0` (via `nvm-windows`)  
**Packaged Solution:** `sharepoint/solution/au-hr-esign-spfx.sppkg`  
**Multi-Tenant Backend (Optional VPS):** `vps-api/` (Node.js `22`, Express, TypeScript, Docker)

---

## 1. Architecture Overview

This solution is a multi-webpart SharePoint Framework (`.sppkg`) product for Australian businesses, paired with an optional central multi-tenant VPS API (`vps-api/`) for live government data and official PDF syncing.

- **100% Native SharePoint Storage:** All customer employee data, generated PDFs, compliance checks, and settings live inside the customer's own SharePoint site.
- **Zero-Backend Offline Support:** Works out-of-the-box without the VPS using a bundled Australian Modern Awards snapshot and client-side `pdf-lib` PDF generation.
- **Multi-Tenant VPS Automation:** When connected via the Web Part Property Pane (`VPS Legal Sync API URL` + per-client `licenseKey`), unlocks live ABR ABN Lookup, live Fair Work MAPD Award syncing, and automated official Fair Work / ATO PDF syncing + `pdf-lib` auto-merging.

---

## 2. What Has Been Built

### A. Web Part 1 — `HrOnboardingBuilder` (`src/webparts/hrOnboardingBuilder/`)
1. **New Hire Pack Builder (4-Step Fluent UI Wizard):**
   - **Step 1 (`HireProfileStep.tsx`):** Employment Type (`Full-Time`, `Part-Time`, `Casual`, `Fixed-Term`, `Contractor`), Australian State (`NSW`–`NT`), Start/End Dates, searchable Modern Award & Classification lookup (Fair Work MAPD structure) with 1-click minimum rate apply.
   - **Step 2 (`DocumentLookupStep.tsx`):** Searchable Australian Legal Document Catalog with automatic mandatory document recommendations by employment type & state (`Employment Agreement`, `FWIS`, `CEIS`, `FTCIS`, `ATO TFN Declaration Pack`, `ATO Super Choice Form`, `WHS Induction`, `NDA / IP Deed`, `VEVO Consent`).
   - **Step 3 (`PrefillFormStep.tsx`):** Unified Employer + Employee prefill form with official 11-digit ATO ABN checksum validation, **Save Company Defaults** to SharePoint, and 1-click **Lookup ABN (ABR)** when VPS is configured.
   - **Step 4 (`ReviewAndSaveStep.tsx`):** Generates clean A4 PDFs client-side via `pdf-lib`, automatically merges synced official government PDFs (`FWIS`, `CEIS`, `FTCIS`, `ATO_SUPER`) from `HR Legal Templates` behind prefilled cover/acknowledgement pages, downloads local previews, or uploads directly to `Employee Onboarding Packs/{Year}/{EmployeeName} - {EnvelopeId}/` with 7-year Fair Work retention metadata.
2. **Lifecycle Events & Letters Tab (`LifecyclePacksTab.tsx`):**
   - Links to any existing onboarded employee (saving straight into their SharePoint folder) or runs standalone.
   - Generates 5 additional Australian HR legal PDFs:
     - **Pay Rise & Contract Variation Letter**
     - **Casual-to-Permanent Conversion Offer** (*Fair Work Act 2009* s 66AAB / s 66B)
     - **Formal Warning Letter** (First / Final Written Warning with procedural fairness fields)
     - **Notice of Termination & Offboarding Summary** (includes live **Fair Work Act s 117 Minimum Notice Calculator** with years of service + 45+ age bonus week)
     - **Deed of Release & Separation** (*Corporations Act 2001* s 127 & state ETA electronic execution)
3. **Saved SharePoint Packs Tab:** Lists recent `Onboarding Envelopes` with direct SharePoint folder links.

### B. Web Part 2 — `HrComplianceDashboard` (`src/webparts/hrComplianceDashboard/`)
1. **KPI Cards & Small Business Toggle:** Tracks Active Hires, Critical/Overdue alerts, Upcoming milestones, and Completed Packs; includes a **Small Business Employer (< 15 staff)** toggle switching Casual Conversion / CEIS milestones between 6 months and 12 months.
2. **Tab 1 — Action & Milestone Alerts:** Real-time Fair Work engine (`src/common/utils/complianceEngine.ts`) flagging Probation Reviews (s 383), Casual Conversion & CEIS Re-Issue (s 125B / s 66AAB), Fixed-Term 2-Year Cap & Expiry (s 333E), Missing Signatures, and Licence/Visa Expiries.
3. **Tab 2 — Licences, Checks & VEVO Tracker (`AddComplianceCheckPanel.tsx`):** Slide-out panel & register for WWCC, National Police Checks, Visa/VEVO Right-to-Work, White Cards, Driver Licences, First Aid, and Professional Registrations with 60/30/0-day expiry alerts and 1-click "Mark Renewed".
4. **Tab 3 — 7-Year Fair Work Retention Register:** Inline Pack Status selector (`Draft`, `Saved to SharePoint`, `Sent for Signature`, `Completed`), 7-year retention dates, SharePoint folder links, and 1-click **Export Audit CSV**.
5. **Tab 4 — July 1 Annual Wage Review Checker (`WageReviewTab.tsx`):** Scans all employees against active Modern Award minimums, flags underpayment shortfalls, simulates July 1 % increases, publishes updated `awards.json` to SharePoint, supports **Sync Live Fair Work Awards (VPS)**, and exports Wage Audit CSV.
6. **Tab 5 — Legal Template Manager (`TemplateManagerTab.tsx`):** Uploads/versions custom or official PDFs into `HR Legal Templates`, displays built-in vs. SharePoint override status, and supports 1-click **Sync Official Fair Work & ATO PDFs (VPS)**.

### C. SharePoint Auto-Provisioned Schema (`SharePointOnboardingService.ts`)
One-click **Provision SharePoint Libraries** banner creates 5 artifacts in the target SharePoint site:
1. Document Library: `Employee Onboarding Packs` (`EnvelopeId`, `EmployeeName`, `EmployeeEmail`, `DocCode`, `DocumentStatus`, `RetentionUntil`)
2. Document Library: `HR Legal Templates` (`DocCode`, `TemplateVersion`)
3. List: `Onboarding Envelopes` (`EnvelopeId`, `EmployeeName`, `EmployeeEmail`, `EmploymentType`, `AuState`, `StartDateText`, `AwardCode`, `AwardClassification`, `PaySummary`, `ProbationMonths`, `EndDateText`, `SelectedDocsJson`, `FolderServerRelativeUrl`, `PackStatus`)
4. List: `Company Settings` (`TradingName`, `EmployerAbn`, `RegisteredAddress`, `DefaultSuperFundName`, `DefaultSuperFundUsi`, `HrContactName`, `HrContactTitle`, `HrContactEmail`)
5. List: `Employee Compliance Checks` (`EnvelopeId`, `EmployeeName`, `EmployeeEmail`, `CheckType`, `ReferenceNumber`, `IssueDateText`, `ExpiryDateText`, `CheckStatus`, `CheckNotes`)

### D. Multi-Tenant VPS Legal Sync API (`vps-api/`)
- **Endpoints (`vps-api/src/server.ts`):**
  - `GET /api/v1/health` — Public health & mode status.
  - `GET /api/v1/tenant/status` — Client license & BYOK key mode check.
  - `GET /api/v1/abn/:abn` — Live ABR ABN Lookup (`abrService.ts`).
  - `GET /api/v1/awards` — Live Fair Work MAPD API sync with 7-day disk cache (`fwcAwardsService.ts`).
  - `GET /api/v1/official-forms/manifest` & `GET /api/v1/official-forms/:docCode/pdf` — Auto-discovers & caches (24h) official `FWIS`, `CEIS`, `FTCIS`, and `ATO_SUPER` PDFs (`officialFormsService.ts`).
  - `GET|POST|PATCH|DELETE /api/v1/admin/tenants` — Admin onboarding API (`x-admin-key`) managing `cache/tenants.json` with SharePoint `Origin` locking, `active` / `expiresAt` subscription gating, usage counts, and optional per-client BYOK (`abrGuid`, `fwcMapdApiKey`).
- **Docker Ready:** `vps-api/Dockerfile`, `vps-api/docker-compose.yml`, `vps-api/.env.example`, `vps-api/README.md`.

---

## 3. Build & Run Commands (CLI Quick Reference)

### SPFx Solution (`c:\Antigravity\au-hr-esign-spfx`)
> Use Node `24.20.0` (via `nvm`) for SPFx 1.24.2 / Heft builds.

```powershell
# PowerShell: put Node 24.20.0 on PATH
$env:PATH = "$env:NVM_HOME\v24.20.0;$env:PATH"

# Production build, lint, test, and package .sppkg
npm run build

# Output package
# sharepoint\solution\au-hr-esign-spfx.sppkg
```

### VPS API (`c:\Antigravity\au-hr-esign-spfx\vps-api`)
```powershell
cd vps-api
npm install
npm run build
# Deploy on VPS:
# cp .env.example .env && docker compose up -d --build
```

---

## 4. What Is Outstanding / Next Steps

1. **Link to Existing SharePoint E-Signature App (Phase 2 Handoff):**
   - Wire a **"Send to E-Sign"** button in `ReviewAndSaveStep.tsx`, `LifecyclePacksTab.tsx`, and the Saved Packs table to pass `EnvelopeId`, `FolderServerRelativeUrl`, and `EmployeeEmail` to your existing SharePoint e-signature app (via configurable Property Pane URL + query params or shared SharePoint List trigger), and sync `PackStatus` back to `Sent for Signature` / `Completed`.
2. **Deploy & Verify in SharePoint Online:**
   - Upload `sharepoint/solution/au-hr-esign-spfx.sppkg` to your SharePoint App Catalog, add both web parts to test pages, run one-click provisioning, and test PDF generation & folder permissions end-to-end.
3. **Deploy `vps-api` to Your VPS:**
   - Register free keys for **ABR Web Services** (`https://abr.business.gov.au/Webservices.aspx`) and **Fair Work MAPD API** (`https://developer.fwc.gov.au/`).
   - Deploy `vps-api` behind HTTPS (Caddy/Nginx), onboard your first test tenant via `POST /api/v1/admin/tenants`, and verify live ABN lookup, FWC awards sync, and official PDF auto-merge (`FWIS`, `CEIS`, `FTCIS`, `ATO_SUPER`).
4. **Automated Unit Tests (Jest):**
   - Currently 0 Jest test suites are written (`heft test` passes with 0 tests). Add unit tests for `validationUtils.ts` (ABN checksum), `complianceEngine.ts` (Fair Work milestones & wage review math), and `PdfPrefillService.ts`.
5. **Security & Compliance Hardening (Pre-Commercial Release):**
   - Apply restricted SharePoint permissions (HR-only security group) on the `Employee Onboarding Packs` library to align with the **Privacy (Tax File Number) Rule 2015**.
   - Optionally add a scheduled cron/background job in `vps-api` to pre-warm official PDFs and FWC awards automatically, and consider migrating `cache/tenants.json` to SQLite if onboarding 100+ clients.
   - Optional: Add Microsoft Graph / Power Automate notifications for overdue compliance alerts (e.g., weekly HR digest email or Teams adaptive card).
