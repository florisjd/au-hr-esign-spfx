export interface IAbnLookupResult {
  abn: string;
  abnStatus: string;
  entityName: string;
  tradingName: string;
  entityTypeName: string;
  gstRegistered: boolean;
  state: string;
  postcode: string;
  message?: string;
}

/**
 * Calls the official free Australian Business Register (ABR) JSON Web Service.
 * Requires a free GUID from https://abr.business.gov.au/Webservices.aspx
 */
export async function lookupAbnFromAbr(rawAbn: string, guid: string): Promise<IAbnLookupResult> {
  const digits = rawAbn.replace(/\D/g, '');
  if (digits.length !== 11) {
    throw new Error('ABN must contain exactly 11 digits.');
  }
  if (!guid) {
    throw new Error(
      'ABR_GUID is not configured on the VPS. Register for a free GUID at https://abr.business.gov.au/Webservices.aspx'
    );
  }

  const url = `https://abr.business.gov.au/json/AbnDetails.aspx?abn=${digits}&callback=cb&guid=${encodeURIComponent(guid)}`;
  const res = await fetch(url, {
    headers: { 'User-Agent': 'AU-HR-Legal-Sync-Service/1.0' }
  });

  if (!res.ok) {
    throw new Error(`ABR Web Service returned HTTP ${res.status}`);
  }

  const jsonp = await res.text();
  const trimmed = jsonp.trim();
  const jsonText = trimmed.startsWith('cb(') && trimmed.endsWith(')')
    ? trimmed.slice(3, -1)
    : trimmed;

  const data = JSON.parse(jsonText) as {
    Abn?: string;
    AbnStatus?: string;
    EntityName?: string;
    BusinessName?: string[];
    EntityTypeName?: string;
    Gst?: string;
    AddressState?: string;
    AddressPostcode?: string;
    Message?: string;
  };

  if (data.Message && !data.EntityName) {
    throw new Error(data.Message);
  }

  return {
    abn: data.Abn || digits,
    abnStatus: data.AbnStatus || 'Unknown',
    entityName: data.EntityName || '',
    tradingName: Array.isArray(data.BusinessName) && data.BusinessName.length > 0
      ? data.BusinessName[0]
      : data.EntityName || '',
    entityTypeName: data.EntityTypeName || '',
    gstRegistered: !!data.Gst,
    state: data.AddressState || '',
    postcode: data.AddressPostcode || '',
    message: data.Message || undefined
  };
}
