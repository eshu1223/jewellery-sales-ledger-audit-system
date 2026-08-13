import fs from 'node:fs';
import path from 'node:path';
import XLSX from 'xlsx';
import { RateMasterEntry } from './types';

export type RateCategory = 'GOLD' | 'SILVER' | 'DIAMOND' | 'GEMSTONE' | 'OTHER';

export interface ParsedRateMasterEntry extends RateMasterEntry {
  sourceRate: string;
  fixedAllowedRange: boolean;
  unboundedUpper: boolean;
}

const NORMALIZE = (value: unknown) => String(value ?? '')
  .trim()
  .toLowerCase()
  .replace(/[–—−]/g, '-')
  .replace(/\s+/g, ' ');

function parseRateRange(value: unknown): {
  min: number;
  max: number;
  fixedAllowedRange: boolean;
  unboundedUpper: boolean;
  hasRate: boolean;
} {
  const raw = String(value ?? '').trim();
  if (!raw || /^[-—–]+$/.test(raw)) {
    return { min: 0, max: 0, fixedAllowedRange: false, unboundedUpper: false, hasRate: false };
  }

  const fixedAllowedRange = /fixed\s+allowed\s+range/i.test(raw);
  const cleaned = raw.replace(/fixed\s+allowed\s+range/gi, '').trim();
  const numbers = cleaned.match(/\d+(?:\.\d+)?/g)?.map(Number) ?? [];

  if (!numbers.length) {
    return { min: 0, max: 0, fixedAllowedRange, unboundedUpper: false, hasRate: false };
  }

  const unboundedUpper = /\+\s*$/.test(cleaned);
  const min = numbers[0];
  const max = unboundedUpper ? Number.POSITIVE_INFINITY : (numbers[1] ?? min);

  return { min, max, fixedAllowedRange, unboundedUpper, hasRate: true };
}

function classifyProduct(product: string): RateCategory {
  const p = NORMALIZE(product);
  if (/^ornament g(?:14|18|22|j)\b|^cust ornament g(?:18|22)\b|^std gold g24\b/.test(p)) return 'GOLD';
  if (/^articles s1\b/.test(p)) return 'SILVER';
  if (/^(dx\.|loose dx\.|sdx\.|loose sdx\.|chakri\b|polki\b|cust polki\b|cust diamond\b|diamond\b|dl\s)/.test(p)) return 'DIAMOND';
  if (/^(stone\b|loose ps\d|semi sp\d|synth\b|emerald\b|emeralds\b|loose em\d|pearls\b|cust pearl\b|ruby\b|loose ru\d|cust ruby\b)/.test(p)) return 'GEMSTONE';
  return 'OTHER';
}

function buildEntry(product: string, sourceRate: unknown): ParsedRateMasterEntry {
  const parsed = parseRateRange(sourceRate);
  return {
    product: product.trim(),
    category: classifyProduct(product),
    baseMinRate: parsed.min,
    baseMaxRate: parsed.max,
    uom: getExpectedUom(product),

    // Required by RateMasterEntry in types.ts
    rule: parsed.fixedAllowedRange
        ? 'FIXED_RANGE'
        : parsed.hasRate
            ? 'PERCENTAGE'
            : 'UNPRICED',

    sourceRate: String(sourceRate ?? '').trim(),
    fixedAllowedRange: parsed.fixedAllowedRange,
    unboundedUpper: parsed.unboundedUpper,
  };
}

export function getExpectedUom(product: string): 'GRAMS' | 'CARATS' {
  const p = NORMALIZE(product);
  if (
    /^ornament g/i.test(p) ||
    /^cust ornament g/i.test(p) ||
    /^std gold g24\b/i.test(p) ||
    /^articles s1\b/i.test(p) ||
    /(?:^|\b)(?:beads b1|black beads b1|kundan k1|nail n1|dori d1|lac l1|wax w1)\b/i.test(p) ||
    /^wax[ ,].*dori/i.test(p) ||
    /^pearls p\d+/i.test(p) ||
    /^cust pearl/i.test(p)
  ) {
    return 'GRAMS';
  }
  return 'CARATS';
}

function locateWorkbook(): string | undefined {
  const candidates = [
    path.resolve(process.cwd(), 'data/sales_rate_base_rates_all_products.xlsx'),
    path.resolve(process.cwd(), '../data/sales_rate_base_rates_all_products.xlsx'),
  ];
  return candidates.find(fs.existsSync);
}

export function loadRateMaster(): ParsedRateMasterEntry[] {
  const workbookPath = locateWorkbook();
  if (!workbookPath) {
    throw new Error('Rate master workbook not found. Expected data/sales_rate_base_rates_all_products.xlsx');
  }

  const workbook = XLSX.readFile(workbookPath, { cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });

  const entries = rows
    .map(row => {
      const productKey = Object.keys(row).find(k => NORMALIZE(k) === 'product');
      const rateKey = Object.keys(row).find(k => NORMALIZE(k).replace(/ /g, '') === 'baserate');
      return {
        product: productKey ? String(row[productKey]).trim() : '',
        rate: rateKey ? row[rateKey] : '',
      };
    })
    .filter(row => row.product && NORMALIZE(row.product) !== 'product base rate')
    .map(row => buildEntry(row.product, row.rate));

  const deduped = new Map<string, ParsedRateMasterEntry>();
  for (const entry of entries) deduped.set(NORMALIZE(entry.product), entry);
  return [...deduped.values()];
}

let cachedRateMaster: ParsedRateMasterEntry[] | null = null;

export function getRateMaster(): ParsedRateMasterEntry[] {
  if (!cachedRateMaster) cachedRateMaster = loadRateMaster();
  return cachedRateMaster;
}

export function findRateMaster(product: string): ParsedRateMasterEntry | undefined {
  const normalized = NORMALIZE(product);
  const master = getRateMaster();

  const aliases: Record<string, string> = {
    'beads b1': 'black beads b1',
    'wax dori etc': 'wax dori etc',
    'wax, dori etc': 'wax, dori etc',
  };
  const aliasTarget = aliases[normalized];
  const exact = master.find(entry =>
    NORMALIZE(entry.product) === normalized ||
    (!!aliasTarget && NORMALIZE(entry.product) === aliasTarget)
  );
  if (exact) return exact;

  // Safe prefix matching for variants such as "Ornament G18 Necklace".
  const candidates = master
    .filter(entry => normalized.startsWith(`${NORMALIZE(entry.product)} `))
    .sort((a, b) => b.product.length - a.product.length);

  return candidates[0];
}
