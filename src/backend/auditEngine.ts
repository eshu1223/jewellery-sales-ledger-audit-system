import {
  TransactionRow,
  AuditResultRow,
  AuditError,
  AuditSummary,
  ErrorType
} from './types';
import { getActiveGoldSilverRates, ACCOUNT_PRODUCT_MAPPING_RULES } from './masterData';
import { findRateMaster, getRateMaster, ParsedRateMasterEntry } from './rateMaster';

export function normalizeAccountName(name: string): string {
  const trimmed = String(name || '').trim();
  if (!trimmed) return '';
  if (/gold.*14k|g14/i.test(trimmed)) return 'Gold Account – G14';
  if (/gold.*18k|g18/i.test(trimmed)) return 'Gold Account – G18';
  if (/gold.*22k|g22/i.test(trimmed)) return 'Gold Account – G22';
  if (/gold.*jadau|gold.*gj/i.test(trimmed)) return 'Gold Account – GJ';
  if (/gold.*24k|std gold|g24/i.test(trimmed)) return 'Gold Account – G24';
  if (/silver|s1/i.test(trimmed)) return 'Silver Account – S1';
  if (/jewel.*diamond|jewel.*d1/i.test(trimmed)) return 'Jewel Account – D1';
  if (/jewel.*stone|jewel.*cs/i.test(trimmed)) return 'Jewel Account – CS';
  if (/jewel.*emerald|jewel.*em/i.test(trimmed)) return 'Jewel Account – EM';
  if (/jewel.*pearl|jewel.*p1/i.test(trimmed)) return 'Jewel Account – P1';
  if (/jewel.*ruby|jewel.*ru/i.test(trimmed)) return 'Jewel Account – RU';
  return trimmed;
}

export function validateAccountProduct(salesAccount: string, product: string): { isValid: boolean; message?: string } {
  if (!salesAccount?.trim() || !product?.trim()) {
    return { isValid: false, message: 'Missing sales account or product' };
  }

  const normalizedAccount = normalizeAccountName(salesAccount).toLowerCase();
  const normalizedProduct = product.trim().toLowerCase();
  const rule = ACCOUNT_PRODUCT_MAPPING_RULES.find(r => {
    const account = r.accountName.toLowerCase();
    return normalizedAccount === account || normalizedAccount.includes(account.replace('account – ', ''));
  });

  if (!rule) {
    return { isValid: false, message: 'Sales account mapping not found' };
  }

  const exact = rule.allowedProducts.some(p => p.toLowerCase() === normalizedProduct);
  const pattern = rule.allowedPatterns.some(pattern => {
    try { return new RegExp(pattern, 'i').test(product.trim()); } catch { return false; }
  });

  return exact || pattern
    ? { isValid: true }
    : { isValid: false, message: 'Sales ledger mismatch' };
}

export function validateUOM(product: string, actualUom: string): {
  isValid: boolean;
  expectedUom: 'GRAMS' | 'CARATS';
  message?: string;
} {
  const prod = String(product || '').trim();
  const uom = String(actualUom || '').trim().toUpperCase();
  const expectedUom = expectedUomForProduct(prod);
  const normalizedActual = normalizeUom(uom);

  if (!normalizedActual) return { isValid: false, expectedUom, message: `Invalid UOM (expected ${expectedUom})` };
  if (normalizedActual === expectedUom) return { isValid: true, expectedUom };
  return { isValid: false, expectedUom, message: `Invalid UOM (expected ${expectedUom})` };
}

function normalizeUom(uom: string): 'GRAMS' | 'CARATS' | '' {
  if (['G', 'GM', 'GMS', 'GRAM', 'GRAMS'].includes(uom)) return 'GRAMS';
  if (['C', 'CT', 'CTS', 'CARAT', 'CARATS'].includes(uom)) return 'CARATS';
  return '';
}

function expectedUomForProduct(product: string): 'GRAMS' | 'CARATS' {
  const p = product.trim();
  if (
    /^Ornament G/i.test(p) || /^Cust Ornament G/i.test(p) ||
    /^Std Gold G24/i.test(p) || /^Articles S1/i.test(p) ||
    /(?:Beads B1|Black Beads B1|Kundan K1|Nail N1|Dori D1|Lac L1|Wax W1)/i.test(p) ||
    /^Wax[ ,].*Dori/i.test(p) || /^Pearls P\d+/i.test(p) || /^Cust Pearl/i.test(p)
  ) return 'GRAMS';
  return 'CARATS';
}

function rateBounds(entry: ParsedRateMasterEntry, category: 'GOLD' | 'SILVER' | 'DIAMOND' | 'GEMSTONE' | 'OTHER', goldSilverOverride?: { min: number; max: number }) {
  if (!entry || !entry.sourceRate || entry.baseMinRate === 0 && entry.baseMaxRate === 0) return undefined;

  const baseMin = goldSilverOverride?.min ?? entry.baseMinRate;
  const baseMax = goldSilverOverride?.max ?? entry.baseMaxRate;

  if (entry.fixedAllowedRange) {
    return { min: baseMin, max: baseMax };
  }

  if (category === 'DIAMOND') {
    return {
      min: baseMin * 1.25 * 0.85,
      max: Number.isFinite(baseMax) ? baseMax * 1.25 * 1.15 : Number.POSITIVE_INFINITY,
    };
  }

  if (category === 'GOLD' || category === 'SILVER' || category === 'GEMSTONE') {
    return {
      min: baseMin * 0.85,
      max: Number.isFinite(baseMax) ? baseMax * 1.15 : Number.POSITIVE_INFINITY,
    };
  }

  return { min: baseMin, max: baseMax };
}

function findConfiguredGoldSilver(product: string) {
  const rates = getActiveGoldSilverRates();
  const normalized = product.trim().toLowerCase();
  return rates.find(r => normalized === r.productKey.toLowerCase() || normalized.startsWith(`${r.productKey.toLowerCase()} `));
}

export function validateRate(product: string, unitRate: number, salesAccount = ''): {
  isValid: boolean;
  message?: string;
  minAllowed?: number;
  maxAllowed?: number;
  masterProduct?: string;
  category?: string;
} {
  const rate = Number(unitRate);
  if (!Number.isFinite(rate) || rate <= 0) {
    return { isValid: false, message: 'Invalid or missing unit rate' };
  }

  const master = findRateMaster(product);
  if (!master) {
    return { isValid: false, message: 'Rate master entry not found', category: 'UNKNOWN' };
  }

  if (!master.sourceRate || master.sourceRate === '—' || master.sourceRate === '-') {
    return { isValid: false, message: 'Rate master data unavailable for product', masterProduct: master.product, category: master.category };
  }

  const configured = (master.category === 'GOLD' || master.category === 'SILVER') ? findConfiguredGoldSilver(product) : undefined;
  const bounds = rateBounds(
    master,
    master.category,
    configured ? { min: configured.minRate, max: configured.maxRate } : undefined
  );

  if (!bounds) {
    return { isValid: false, message: 'Rate master data unavailable for product', masterProduct: master.product, category: master.category };
  }

  if (rate < bounds.min) {
    return { isValid: false, minAllowed: bounds.min, maxAllowed: bounds.max, message: 'Rate below allowed range', masterProduct: master.product, category: master.category };
  }
  if (rate > bounds.max) {
    return { isValid: false, minAllowed: bounds.min, maxAllowed: bounds.max, message: 'Rate above allowed range', masterProduct: master.product, category: master.category };
  }

  return { isValid: true, minAllowed: bounds.min, maxAllowed: bounds.max, masterProduct: master.product, category: master.category };
}

function validateTransactionShape(row: TransactionRow): AuditError[] {
  const errors: AuditError[] = [];
  if (!row.salesAccount?.trim()) errors.push({ type: 'INVALID_TRANSACTION_DATA', message: 'Sales account is missing' });
  if (!row.product?.trim()) errors.push({ type: 'INVALID_TRANSACTION_DATA', message: 'Product is missing' });
  if (!row.uom?.trim()) errors.push({ type: 'INVALID_TRANSACTION_DATA', message: 'UOM is missing' });
  if (!Number.isFinite(Number(row.quantity)) || Number(row.quantity) < 0) errors.push({ type: 'INVALID_TRANSACTION_DATA', message: 'Quantity is invalid' });
  if (!Number.isFinite(Number(row.unitRate)) || Number(row.unitRate) <= 0) errors.push({ type: 'INVALID_TRANSACTION_DATA', message: 'Unit rate is missing or invalid' });
  return errors;
}

export function auditRow(row: TransactionRow, id: string): AuditResultRow {
  const errors: AuditError[] = validateTransactionShape(row);

  if (!errors.length) {
    const accountCheck = validateAccountProduct(row.salesAccount, row.product);
    if (!accountCheck.isValid && accountCheck.message) errors.push({ type: 'INVALID_ACCOUNT_PRODUCT', message: accountCheck.message });

    const uomCheck = validateUOM(row.product, row.uom);
    if (!uomCheck.isValid && uomCheck.message) errors.push({ type: 'INVALID_UOM', message: uomCheck.message });

    const rateCheck = validateRate(row.product, row.unitRate, row.salesAccount);
    if (!rateCheck.isValid && rateCheck.message) errors.push({ type: rateCheck.message === 'Rate master entry not found' || rateCheck.message.includes('unavailable') ? 'MISSING_RATE_MASTER_DATA' : 'RATE_DEVIATION', message: rateCheck.message });
  }

  const isError = errors.length > 0;
  const primaryMessage = isError ? errors.map(e => e.message).join('; ') : 'Valid';
  const categoryErrorType: ErrorType | undefined = errors.find(e => e.type === 'INVALID_ACCOUNT_PRODUCT')?.type
    ?? errors.find(e => e.type === 'RATE_DEVIATION')?.type
    ?? errors.find(e => e.type === 'INVALID_UOM')?.type
    ?? errors[0]?.type;

  return { id, transaction: row, status: isError ? 'ERROR' : 'VALID', errors, primaryMessage, categoryErrorType };
}

export function runBatchAudit(rows: TransactionRow[]): { results: AuditResultRow[]; summary: AuditSummary } {
  let validRowsCount = 0;
  let errorRowsCount = 0;
  let salesLedgerMismatchCount = 0;
  let rangeDeviationsCount = 0;
  let invalidUomCount = 0;
  let missingRateMasterCount = 0;
  let invalidTransactionDataCount = 0;

  const averageRatesByProduct: Record<string, { totalGross: number; totalQty: number; avgRate: number; count: number }> = {};

  const results = rows.map((row, index) => {
    const result = auditRow(row, String(index + 1));
    if (result.status === 'VALID') validRowsCount++;
    else {
      errorRowsCount++;
      if (result.errors.some(e => e.type === 'INVALID_ACCOUNT_PRODUCT')) salesLedgerMismatchCount++;
      if (result.errors.some(e => e.type === 'RATE_DEVIATION')) rangeDeviationsCount++;
      if (result.errors.some(e => e.type === 'INVALID_UOM')) invalidUomCount++;
      if (result.errors.some(e => e.type === 'MISSING_RATE_MASTER_DATA')) missingRateMasterCount++;
      if (result.errors.some(e => e.type === 'INVALID_TRANSACTION_DATA')) invalidTransactionDataCount++;
    }

    const product = row.product?.trim();
    if (product) {
      const key = product;
      if (!averageRatesByProduct[key]) averageRatesByProduct[key] = { totalGross: 0, totalQty: 0, avgRate: 0, count: 0 };
      const gross = Number(row.grossAmount) || Number(row.quantity) * Number(row.unitRate) || 0;
      const qty = Number(row.quantity) || 0;
      averageRatesByProduct[key].totalGross += gross;
      averageRatesByProduct[key].totalQty += qty;
      averageRatesByProduct[key].count++;
      averageRatesByProduct[key].avgRate = averageRatesByProduct[key].totalGross / (averageRatesByProduct[key].totalQty || 1);
    }

    return result;
  });

  const totalRows = rows.length;
  const compliancePercentage = totalRows ? Number(((validRowsCount / totalRows) * 100).toFixed(1)) : 100;

  return {
    results,
    summary: {
      totalRows,
      validRows: validRowsCount,
      errorRows: errorRowsCount,
      salesLedgerMismatchCount,
      rangeDeviationsCount,
      invalidUomCount,
      missingRateMasterCount,
      invalidTransactionDataCount,
      compliancePercentage,
      productAverageRatesCount: Object.keys(averageRatesByProduct).length,
      averageRatesByProduct,
      rateMasterProductCount: getRateMaster().length,
    }
  };
}
