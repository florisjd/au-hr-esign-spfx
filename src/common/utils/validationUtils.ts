/**
 * Official ATO 11-digit Australian Business Number (ABN) checksum validation.
 */
export function validateAbn(rawAbn: string): boolean {
  const digits = rawAbn.replace(/\D/g, '');
  if (digits.length !== 11) {
    return false;
  }

  const weights = [10, 1, 3, 5, 7, 9, 11, 13, 15, 17, 19];
  let sum = 0;

  for (let i = 0; i < 11; i++) {
    let digit = parseInt(digits[i], 10);
    if (i === 0) {
      digit -= 1;
    }
    sum += digit * weights[i];
  }

  return sum % 89 === 0;
}

export function formatAbn(rawAbn: string): string {
  const digits = rawAbn.replace(/\D/g, '').slice(0, 11);
  if (digits.length !== 11) {
    return rawAbn.trim();
  }
  return `${digits.slice(0, 2)} ${digits.slice(2, 5)} ${digits.slice(5, 8)} ${digits.slice(8, 11)}`;
}

/**
 * Formats YYYY-MM-DD as DD/MM/YYYY (Australian standard).
 */
export function formatAustralianDate(isoDate: string): string {
  if (!isoDate) {
    return '';
  }
  const parts = isoDate.split('-');
  if (parts.length !== 3) {
    return isoDate;
  }
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

/**
 * Fair Work Act 2009 requires employee records to be retained for 7 years.
 */
export function calculateRetentionDateIso(startDateIso: string): string {
  const base = startDateIso ? new Date(startDateIso) : new Date();
  if (isNaN(base.getTime())) {
    const fallback = new Date();
    fallback.setFullYear(fallback.getFullYear() + 7);
    return fallback.toISOString();
  }
  base.setFullYear(base.getFullYear() + 7);
  return base.toISOString();
}

/**
 * Sanitizes a string for safe SharePoint folder and file names.
 */
export function sanitizeSharePointName(input: string): string {
  return input
    .replace(/[~"#%&*:<>?/\\{|}]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 80);
}

export function generateEnvelopeId(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  const rand = Math.random().toString(36).substring(2, 6).toUpperCase();
  return `ONB-${y}${m}${d}-${rand}`;
}

export function formatAud(amount: string | number): string {
  const num = typeof amount === 'number' ? amount : parseFloat(String(amount).replace(/[^0-9.]/g, ''));
  if (isNaN(num)) {
    return String(amount || '');
  }
  return new Intl.NumberFormat('en-AU', {
    style: 'currency',
    currency: 'AUD',
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(num);
}
