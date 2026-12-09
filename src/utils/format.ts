export function formatCurrency(value: number | null | undefined): string {
  const num = Number(value ?? 0);
  if (!Number.isFinite(num)) return '¥0';
  const sign = num < 0 ? '-' : '';
  const abs = Math.round(Math.abs(num));
  return `${sign}¥${abs.toLocaleString('ja-JP')}`;
}

export function formatNumber(value: number | null | undefined): string {
  const num = Number(value ?? 0);
  if (!Number.isFinite(num)) return '0';
  return Math.round(num).toLocaleString('ja-JP');
}

export function formatPercent(value: number): string {
  if (!Number.isFinite(value)) return '0.0%';
  return `${value.toFixed(1)}%`;
}

export function calcTaxExclThousandsFromIncl(taxInclYen: number): number {
  if (!Number.isFinite(taxInclYen) || taxInclYen <= 0) return 0;
  return Math.round(taxInclYen / 1.1 / 1000);
}

export function calcTaxInclFromExclThousands(exclThousands: number): number {
  if (!Number.isFinite(exclThousands) || exclThousands <= 0) return 0;
  return Math.round(exclThousands * 1000 * 1.1);
}

export function calcTaxExclYenFromProject(
  taxInclYen: number,
  exclThousands: number,
): number {
  if (exclThousands > 0) return Math.round(exclThousands * 1000);
  if (taxInclYen > 0) return Math.round(taxInclYen / 1.1);
  return 0;
}

export function formatTimestampForFile(date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}_${pad(date.getHours())}${pad(date.getMinutes())}`;
}

export function formatTimestampForDisplay(date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}/${pad(date.getMonth() + 1)}/${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

export function createRowKey(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `row_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
}

export function parseJapaneseOrIsoDate(input: string): string {
  const text = (input || '').normalize('NFKC').trim();
  if (!text) return '';

  const formatYmd = (y: number, m: number, d: number): string => {
    if (
      !Number.isInteger(y) ||
      !Number.isInteger(m) ||
      !Number.isInteger(d) ||
      y < 1900 ||
      y > 2200 ||
      m < 1 ||
      m > 12 ||
      d < 1 ||
      d > 31
    ) {
      return '';
    }
    return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  };

  // Western YYYY-M-D / YYYY/M/D / YYYY.M.D / YYYY年M月D日
  const westMatch = text.match(
    /^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$/,
  );
  if (westMatch) {
    return formatYmd(
      Number(westMatch[1]),
      Number(westMatch[2]),
      Number(westMatch[3]),
    );
  }

  // Japanese Era: 令和 / 平成 / 昭和 or R / H / S
  const eraMatch = text.match(
    /^(令和|平成|昭和|[RHSrhs])\s*(元|\d{1,2})\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})\s*日?$/,
  );
  if (eraMatch) {
    const eraToken = eraMatch[1].toUpperCase();
    const eraYear = eraMatch[2] === '元' ? 1 : Number(eraMatch[2]);
    let baseYear = 0;
    if (eraToken === '令和' || eraToken === 'R') baseYear = 2018;
    else if (eraToken === '平成' || eraToken === 'H') baseYear = 1988;
    else if (eraToken === '昭和' || eraToken === 'S') baseYear = 1925;
    if (baseYear > 0) {
      return formatYmd(
        baseYear + eraYear,
        Number(eraMatch[3]),
        Number(eraMatch[4]),
      );
    }
  }

  return '';
}

export function normalizeDateString(input: string): string {
  const trimmed = input.trim();
  if (!trimmed) return '';
  const parsed = parseJapaneseOrIsoDate(trimmed);
  return parsed || trimmed;
}

export function parsePeriodRangeText(raw: string): {
  start: string;
  end: string;
} {
  const text = (raw || '').normalize('NFKC').trim();
  if (!text) return {start: '', end: ''};

  const extractSingleDate = (part: string): string => {
    const cleaned = part.replace(/^[自至\s:：]+/, '').trim();
    if (!cleaned || cleaned === '未定' || cleaned === '未入力') return '';
    const direct = parseJapaneseOrIsoDate(cleaned);
    if (direct) return direct;
    const tokenMatch = cleaned.match(
      /(?:\d{4}\s*[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2}\s*日?|(?:令和|平成|昭和|[RHSrhs])\s*(?:元|\d{1,2})\s*[年./\-]\s*\d{1,2}\s*[月./\-]\s*\d{1,2}\s*日?)/,
    );
    return tokenMatch ? parseJapaneseOrIsoDate(tokenMatch[0]) : '';
  };

  // Explicit range split (e.g., "2026-04-15 〜 2026-06-25", "自 R8.4.1 至 R8.9.30")
  const parts = text
    .split(/\s*(?:〜|～|~|－|−|―|—|から|至)\s*|\s+-\s+/)
    .filter((p) => p.trim() !== '');

  if (parts.length >= 2) {
    return {
      start: extractSingleDate(parts[0] ?? ''),
      end: extractSingleDate(parts[1] ?? ''),
    };
  }

  // Fallback: scan multiple date tokens separated by whitespace
  const globalPattern =
    /(?:\d{4}\s*[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2}\s*日?|(?:令和|平成|昭和|[RHSrhs])\s*(?:元|\d{1,2})\s*[年./\-]\s*\d{1,2}\s*[月./\-]\s*\d{1,2}\s*日?)/g;
  const matches = text.match(globalPattern) ?? [];
  if (matches.length >= 2) {
    return {
      start: parseJapaneseOrIsoDate(matches[0] ?? ''),
      end: parseJapaneseOrIsoDate(matches[1] ?? ''),
    };
  }
  if (matches.length === 1) {
    return {
      start: parseJapaneseOrIsoDate(matches[0] ?? ''),
      end: '',
    };
  }

  return {start: '', end: ''};
}

export function formatPeriodRangeText(start?: string, end?: string): string {
  const s = (start || '').trim();
  const e = (end || '').trim();
  if (!s && !e) return '';
  if (s && e) return `${s} 〜 ${e}`;
  if (s) return `${s} 〜 未定`;
  return `未定 〜 ${e}`;
}

export interface CostLedgerSummary {
  material: number;
  outsource: number;
  expense: number;
  costTotal: number;
  totalContractExcl: number;
  addedValue: number;
  addedValueRate: number; // %数値 (例: 25.0)
  addedValueRatio: number; // Excel %セル用の小数比率 (例: 0.25)
  materialRatio: number;
  outsourceRatio: number;
  expenseRatio: number;
}

export function computeCostLedgerSummary(ledger: {
  initialContractExcl: number;
  changeAmountExcl: number;
  items: Array<{category?: string; amount?: number}>;
}): CostLedgerSummary {
  let material = 0;
  let outsource = 0;
  let expense = 0;

  for (const item of ledger.items) {
    const rawAmt = Number(item.amount);
    const amt = Number.isFinite(rawAmt) ? Math.round(rawAmt) : 0;
    const cat = String(item.category ?? '').trim();
    if (cat === '材料費') {
      material += amt;
    } else if (cat === '外注費') {
      outsource += amt;
    } else {
      expense += amt;
    }
  }

  const costTotal = material + outsource + expense;
  const initial = Number(ledger.initialContractExcl);
  const change = Number(ledger.changeAmountExcl);
  const totalContractExcl =
    (Number.isFinite(initial) ? Math.round(initial) : 0) +
    (Number.isFinite(change) ? Math.round(change) : 0);
  const addedValue = totalContractExcl - costTotal;
  const addedValueRatio =
    totalContractExcl > 0 ? addedValue / totalContractExcl : 0;
  const addedValueRate = addedValueRatio * 100;

  return {
    material,
    outsource,
    expense,
    costTotal,
    totalContractExcl,
    addedValue,
    addedValueRate,
    addedValueRatio,
    materialRatio: costTotal > 0 ? material / costTotal : 0,
    outsourceRatio: costTotal > 0 ? outsource / costTotal : 0,
    expenseRatio: costTotal > 0 ? expense / costTotal : 0,
  };
}
