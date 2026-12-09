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

export function normalizeDateString(input: string): string {
  const trimmed = input.trim();
  if (!trimmed) return '';
  const slash = trimmed.replace(/\//g, '-');
  const match = slash.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!match) return trimmed;
  return `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}`;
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
