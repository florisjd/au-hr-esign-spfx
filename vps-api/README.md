# AU HR Legal Sync API (Multi-Tenant VPS Service)

Central Docker-ready Node.js/TypeScript API for serving all your SharePoint `.sppkg` clients from one VPS.

## Features
- **Multi-Tenant License Keys (`x-api-key`)** stored in `cache/tenants.json` with SharePoint `Origin` locking and instant `active: true/false` subscription control.
- **Optional Client BYOK (Bring Your Own Key):** Store each client's own `abrGuid` and/or `fwcMapdApiKey` securely on your VPS (falling back to your provider keys if blank). Keys are never exposed in SharePoint.
- **Official Fair Work & ATO PDF Sync:** Auto-discovers and caches (24h) official `FWIS`, `CEIS`, `FTCIS`, and `ATO_SUPER` (NAT 13080) PDFs.
- **Fair Work MAPD Awards Sync:** Caches Modern Awards for 7 days and serves all clients cleanly.

## 1. Deploy on Your VPS
```bash
cp .env.example .env
# Edit .env and set ADMIN_API_KEY (and optional default ABR_GUID / FWC_MAPD_API_KEY)
docker compose up -d --build
```
Put Nginx or Caddy in front of port `8080` with HTTPS (e.g., `https://hr-api.yourdomain.com`).

## 2. Onboard a New Client (Creates License Key)
```bash
curl -X POST https://hr-api.yourdomain.com/api/v1/admin/tenants \
  -H "Content-Type: application/json" \
  -H "x-admin-key: YOUR_ADMIN_API_KEY" \
  -d '{
    "tenantId": "acme-pty-ltd",
    "companyName": "Acme Pty Ltd",
    "allowedOrigins": ["https://acme.sharepoint.com"],
    "expiresAt": "2027-12-31",
    "abrGuid": "OPTIONAL-CLIENT-ABR-GUID",
    "fwcMapdApiKey": "OPTIONAL-CLIENT-FWC-KEY"
  }'
```
The response returns a generated `licenseKey` (e.g. `cli_acme-pty-l_...`). Paste your VPS URL and that `licenseKey` into the client's SharePoint Web Part Property Pane.

## 3. Add/Update a Client's BYOK API Keys or Pause Subscription
```bash
curl -X PATCH https://hr-api.yourdomain.com/api/v1/admin/tenants/acme-pty-ltd \
  -H "Content-Type: application/json" \
  -H "x-admin-key: YOUR_ADMIN_API_KEY" \
  -d '{
    "abrGuid": "NEW-CLIENT-ABR-GUID",
    "fwcMapdApiKey": "NEW-CLIENT-FWC-KEY",
    "active": true
  }'
```

## 4. List All Clients & Usage Stats
```bash
curl https://hr-api.yourdomain.com/api/v1/admin/tenants \
  -H "x-admin-key: YOUR_ADMIN_API_KEY"
```
