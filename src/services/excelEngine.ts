import ExcelJS from 'exceljs';
import {
  makeProjectKey,
  SAMPLE_COST_LEDGERS,
  SAMPLE_COST_SHEET_NAMES,
  SAMPLE_PROJECTS_R8,
} from '../data/sampleData';
import {
  DEFAULT_PROJECT_LIST_MAPPING,
  PROJECT_FIELD_SPECS,
  type ConstructionProject,
  type CostLedgerData,
  type CostLineItem,
  type CostSheetLayoutMeta,
  type CostSummaryCells,
  type DropdownMasters,
  type HeaderColumnInfo,
  type ParsedCostSheet,
  type ProjectColumnKey,
  type ProjectListMapping,
  type SheetMatchCandidate,
} from '../types/ledger';
import {
  calcTaxExclThousandsFromIncl,
  calcTaxExclYenFromProject,
  calcTaxInclFromExclThousands,
  computeCostLedgerSummary,
  createRowKey,
  formatPeriodRangeText,
  normalizeDateString,
  parsePeriodRangeText,
} from '../utils/format';

export interface FilePickerAcceptType {
  description?: string;
  accept: Record<string, string[]>;
}

declare global {
  interface Window {
    showOpenFilePicker?: (options?: {
      multiple?: boolean;
      excludeAcceptAllOption?: boolean;
      types?: FilePickerAcceptType[];
    }) => Promise<FileSystemFileHandle[]>;
    showSaveFilePicker?: (options?: {
      suggestedName?: string;
      excludeAcceptAllOption?: boolean;
      types?: FilePickerAcceptType[];
    }) => Promise<FileSystemFileHandle>;
  }
}

export function supportsFileSystemAccess(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.showOpenFilePicker === 'function'
  );
}

export function supportsSaveFilePicker(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.showSaveFilePicker === 'function'
  );
}

export async function extractExcelHandleFromDataTransfer(
  dataTransfer: DataTransfer | null | undefined,
): Promise<FileSystemFileHandle | null> {
  if (!dataTransfer?.items?.length) return null;
  const item = dataTransfer.items[0] as DataTransferItem & {
    getAsFileSystemHandle?: () => Promise<FileSystemHandle | null>;
  };
  if (typeof item?.getAsFileSystemHandle !== 'function') return null;
  try {
    const handle = await item.getAsFileSystemHandle();
    if (handle && handle.kind === 'file') {
      return handle as FileSystemFileHandle;
    }
  } catch {
    // Ignore unsupported or cross-origin restrictions on drag handles
  }
  return null;
}

export function columnNumberToLetter(col: number): string {
  let temp = '';
  let n = col;
  while (n > 0) {
    const rem = (n - 1) % 26;
    temp = String.fromCharCode(65 + rem) + temp;
    n = Math.floor((n - 1) / 26);
  }
  return temp || 'A';
}

export function columnLetterToNumber(letter: string): number {
  const clean = letter.trim().toUpperCase();
  if (!/^[A-Z]+$/.test(clean)) return 0;
  let num = 0;
  for (let i = 0; i < clean.length; i++) {
    num = num * 26 + (clean.charCodeAt(i) - 64);
  }
  return num;
}

function unwrapCellValue(val: ExcelJS.CellValue): unknown {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return val;
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined) {
      return unwrapCellValue(val.result as ExcelJS.CellValue);
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text).join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
    if ('error' in val) return '';
  }
  return val;
}

function cellToString(val: ExcelJS.CellValue): string {
  const unwrapped = unwrapCellValue(val);
  if (unwrapped === null || unwrapped === undefined) return '';
  if (unwrapped instanceof Date) {
    const y = unwrapped.getUTCFullYear();
    const m = String(unwrapped.getUTCMonth() + 1).padStart(2, '0');
    const d = String(unwrapped.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return String(unwrapped).trim();
}

function cellToDateString(val: ExcelJS.CellValue): string {
  const unwrapped = unwrapCellValue(val);
  if (unwrapped === null || unwrapped === undefined || unwrapped === '') {
    return '';
  }
  if (unwrapped instanceof Date) {
    const y = unwrapped.getUTCFullYear();
    const m = String(unwrapped.getUTCMonth() + 1).padStart(2, '0');
    const d = String(unwrapped.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof unwrapped === 'number' && unwrapped > 20000 && unwrapped < 90000) {
    const utcDays = Math.floor(unwrapped - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const d = String(dt.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return normalizeDateString(String(unwrapped));
}

function cellToNumber(val: ExcelJS.CellValue): number {
  const unwrapped = unwrapCellValue(val);
  if (typeof unwrapped === 'number') {
    return Number.isFinite(unwrapped) ? Math.round(unwrapped) : 0;
  }
  const cleaned = String(unwrapped ?? '')
    .replace(/[¥￥,\s円千円]/g, '')
    .trim();
  if (!cleaned) return 0;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed) : 0;
}

function cellToOptionalNumber(val: ExcelJS.CellValue): number | '' {
  const unwrapped = unwrapCellValue(val);
  if (unwrapped === '' || unwrapped === null || unwrapped === undefined) {
    return '';
  }
  if (typeof unwrapped === 'number') {
    return Number.isFinite(unwrapped) ? unwrapped : '';
  }
  const cleaned = String(unwrapped).replace(/[¥￥,\s円]/g, '').trim();
  if (!cleaned) return '';
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : '';
}

function cellToBooleanCheck(val: ExcelJS.CellValue): boolean {
  const unwrapped = unwrapCellValue(val);
  if (typeof unwrapped === 'boolean') return unwrapped;
  const str = String(unwrapped ?? '').trim();
  if (!str) return false;
  return [
    '済',
    '○',
    '〇',
    'レ',
    '✓',
    '✔',
    '1',
    'true',
    'TRUE',
    '入金済',
    '確認済',
  ].includes(str);
}

/**
 * Excelの共有数式（Shared Formula）は、先頭セル（master）を上書き・行追加/削除した際に
 * ExcelJS書き出し時の整合性チェック（"Shared Formula master must exist above and or left of clone"）で
 * エラーになるため、全ワークシート・全セルの共有数式を「通常の個別数式」または「確定値」へ変換する。
 */
export function sanitizeWorkbookSharedFormulas(
  workbook: ExcelJS.Workbook,
): void {
  for (const ws of workbook.worksheets) {
    interface SharedCellSnapshot {
      cell: ExcelJS.Cell;
      formula?: string;
      result: unknown;
      hasResult: boolean;
    }
    const snapshots: SharedCellSnapshot[] = [];

    // Phase 1: 共有数式セルを書き換える前に、全セルの個別展開済み数式とキャッシュ値をスナップショットする
    ws.eachRow({includeEmpty: true}, (row) => {
      row.eachCell({includeEmpty: false}, (cell) => {
        const val = cell.value;
        const valObj =
          val && typeof val === 'object'
            ? (val as unknown as Record<string, unknown>)
            : null;
        const cellAny = cell as unknown as {
          model?: Record<string, unknown>;
          _value?: {model?: Record<string, unknown>};
          formula?: string;
          result?: unknown;
        };
        const cellModel = cellAny.model;
        const valueModel = cellAny._value?.model;

        const hasSharedMeta =
          Boolean(
            valObj &&
              (valObj.sharedFormula !== undefined ||
                valObj.shareType === 'shared'),
          ) ||
          Boolean(
            cellModel &&
              (cellModel.sharedFormula !== undefined ||
                cellModel.shareType === 'shared'),
          ) ||
          Boolean(
            valueModel &&
              (valueModel.sharedFormula !== undefined ||
                valueModel.shareType === 'shared'),
          );

        if (!hasSharedMeta) return;

        let resolvedFormula: string | undefined;
        try {
          const f = cellAny.formula;
          if (typeof f === 'string' && f.trim().length > 0) {
            resolvedFormula = f;
          }
        } catch {
          resolvedFormula = undefined;
        }

        const hasResultInVal = Boolean(valObj && 'result' in valObj);
        const rawResult =
          cellAny.result !== undefined
            ? cellAny.result
            : hasResultInVal
              ? valObj?.result
              : undefined;
        const hasResult = rawResult !== undefined;

        snapshots.push({
          cell,
          formula: resolvedFormula,
          result: rawResult,
          hasResult,
        });
      });
    });

    // Phase 2: スナップショットに基づき、共有数式メタデータを除去して通常の数式または値へ確定する
    for (const snap of snapshots) {
      const {cell, formula, result, hasResult} = snap;
      const cellAny = cell as unknown as {
        model?: Record<string, unknown>;
        _value?: {model?: Record<string, unknown>};
      };

      if (cellAny.model) {
        delete cellAny.model.sharedFormula;
        delete cellAny.model.shareType;
        delete cellAny.model.ref;
        delete cellAny.model.si;
        delete cellAny.model.range;
      }
      if (cellAny._value?.model) {
        delete cellAny._value.model.sharedFormula;
        delete cellAny._value.model.shareType;
        delete cellAny._value.model.ref;
        delete cellAny._value.model.si;
        delete cellAny._value.model.range;
      }

      if (formula) {
        const cleanFormulaVal: ExcelJS.CellFormulaValue = hasResult
          ? {
              formula,
              result: result as ExcelJS.CellFormulaValue['result'],
            }
          : {formula};
        cell.value = cleanFormulaVal;
      } else {
        // 既にmasterを失った孤立共有数式の場合は、保持している値またはnullへ安全にフォールバックする
        if (!hasResult || result === null || result === undefined) {
          cell.value = null;
        } else if (
          typeof result === 'number' ||
          typeof result === 'string' ||
          typeof result === 'boolean' ||
          result instanceof Date
        ) {
          cell.value = result;
        } else if (typeof result === 'object' && 'error' in result) {
          cell.value = result as ExcelJS.CellErrorValue;
        } else {
          const fallback = unwrapCellValue(result as ExcelJS.CellValue);
          cell.value =
            fallback === '' || fallback === undefined
              ? null
              : (fallback as ExcelJS.CellValue);
        }
      }
    }
  }
}

export async function loadWorkbookFromBuffer(
  buffer: ArrayBuffer,
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  sanitizeWorkbookSharedFormulas(wb);
  return wb;
}

export function getSheetNames(workbook: ExcelJS.Workbook): string[] {
  return workbook.worksheets.map((ws) => ws.name);
}

// ============================================================================
// 1. 工事一覧表（Project List）読み込み・書き出し
// ============================================================================

export function extractCombinedHeaders(
  workbook: ExcelJS.Workbook,
  sheetName: string,
  headerRow: number,
  subHeaderRow: number,
): HeaderColumnInfo[] {
  const ws = workbook.getWorksheet(sheetName);
  if (!ws) return [];
  const r1 = ws.getRow(Math.max(1, headerRow));
  const r2 =
    subHeaderRow >= 1 && subHeaderRow !== headerRow
      ? ws.getRow(subHeaderRow)
      : null;
  const colCount = Math.max(ws.columnCount, r1.cellCount, r2?.cellCount ?? 0, 16);
  const headers: HeaderColumnInfo[] = [];

  for (let c = 1; c <= colCount; c++) {
    const letter = columnNumberToLetter(c);
    const t1 = cellToString(r1.getCell(c).value);
    const t2 = r2 ? cellToString(r2.getCell(c).value) : '';
    const combined =
      t1 && t2 && t1 !== t2 ? `${t1} / ${t2}` : t1 || t2 || `列${letter}`;
    headers.push({
      colNumber: c,
      colLetter: letter,
      label: combined,
    });
  }
  return headers;
}

function resolveColumnMap(
  ws: ExcelJS.Worksheet,
  mapping: ProjectListMapping,
): Partial<Record<ProjectColumnKey, number>> {
  const headers = extractCombinedHeaders(
    ws.workbook,
    ws.name,
    mapping.headerRow,
    mapping.subHeaderRow,
  );
  const map: Partial<Record<ProjectColumnKey, number>> = {};

  (Object.keys(mapping.columns) as ProjectColumnKey[]).forEach((fieldKey) => {
    const target = (mapping.columns[fieldKey] || '').trim();
    if (!target) return;

    const letterMatch = target.match(/^列?([A-Za-z]{1,3})$/);
    if (letterMatch) {
      const colNum = columnLetterToNumber(letterMatch[1]);
      if (colNum > 0) {
        map[fieldKey] = colNum;
        return;
      }
    }

    const exact = headers.find((h) => h.label === target);
    if (exact) {
      map[fieldKey] = exact.colNumber;
      return;
    }
    const partial = headers.find((h) => h.label.includes(target));
    if (partial) {
      map[fieldKey] = partial.colNumber;
    }
  });

  return map;
}

export function autoDetectProjectListMapping(
  workbook: ExcelJS.Workbook,
  current: ProjectListMapping,
): ProjectListMapping {
  const sheets = getSheetNames(workbook);
  if (sheets.length === 0) return current;

  let chosenSheet = current.sheetName;
  if (!sheets.includes(chosenSheet)) {
    const matched = sheets.find(
      (s) => s.includes('工事一覧') || s.includes('一覧') || s.includes('工事'),
    );
    chosenSheet = matched || sheets[0];
  }

  const ws = workbook.getWorksheet(chosenSheet);
  if (!ws) return {...current, sheetName: chosenSheet};

  let detectedHeaderRow = current.headerRow;
  let detectedSubHeaderRow = current.subHeaderRow;
  let detectedDataStart = current.dataStartRow;

  for (let r = 1; r <= Math.min(8, ws.rowCount); r++) {
    const row = ws.getRow(r);
    const texts: string[] = [];
    for (let c = 1; c <= Math.max(ws.columnCount, 16); c++) {
      texts.push(cellToString(row.getCell(c).value));
    }
    const joined = texts.join(' ');
    if (
      joined.includes('工事名') ||
      joined.includes('発注者') ||
      joined.includes('元請')
    ) {
      detectedHeaderRow = r;
      const nextRow = ws.getRow(r + 1);
      const nextTexts: string[] = [];
      for (let c = 1; c <= Math.max(ws.columnCount, 16); c++) {
        nextTexts.push(cellToString(nextRow.getCell(c).value));
      }
      const nextJoined = nextTexts.join(' ');
      if (
        nextJoined.includes('税込') ||
        nextJoined.includes('税抜') ||
        nextJoined.includes('請求日') ||
        nextJoined.includes('入金日') ||
        nextJoined.includes('着工日')
      ) {
        detectedSubHeaderRow = r + 1;
        detectedDataStart = r + 2;
      } else {
        detectedSubHeaderRow = r;
        detectedDataStart = r + 1;
      }
      break;
    }
  }

  const headers = extractCombinedHeaders(
    workbook,
    chosenSheet,
    detectedHeaderRow,
    detectedSubHeaderRow,
  );

  const keywordMatchers: Record<ProjectColumnKey, string[]> = {
    contractRole: ['元請', '下請'],
    workType: ['工種'],
    sector: ['公共', '民間'],
    client: ['発注者', '顧客'],
    projectName: ['工事名'],
    location: ['工事場所', '現場', '場所'],
    contractAmountTaxIncl: ['税込'],
    contractAmountTaxExclThousands: ['税抜', '千円'],
    paymentChecked: ['入金確認', '確認', '済'],
    invoiceDate: ['請求日'],
    paymentDate: ['入金日'],
    startDate: ['着工日', '着工'],
    startStatus: ['着工 / 状態', '着工状態'],
    completionDate: ['完成日', '完成'],
    completionStatus: ['完成 / 状態', '完成状態'],
    notes: ['備考'],
  };

  const nextColumns = {...current.columns};
  (Object.keys(keywordMatchers) as ProjectColumnKey[]).forEach((key) => {
    const kws = keywordMatchers[key];
    const hit = headers.find((h) => kws.some((kw) => h.label.includes(kw)));
    if (hit) {
      nextColumns[key] = hit.colLetter;
    }
  });

  return {
    sheetName: chosenSheet,
    titleRow: Math.max(1, detectedHeaderRow - 1),
    headerRow: detectedHeaderRow,
    subHeaderRow: detectedSubHeaderRow,
    dataStartRow: detectedDataStart,
    columns: nextColumns,
  };
}

function parseFormulaListFromValidation(
  workbook: ExcelJS.Workbook,
  formulae: unknown[] | undefined,
): string[] {
  if (!Array.isArray(formulae) || formulae.length === 0) return [];
  const raw = String(formulae[0] ?? '').trim();
  if (!raw) return [];

  if (raw.startsWith('"') && raw.endsWith('"')) {
    return raw
      .slice(1, -1)
      .split(/[,、]/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  const refMatch = raw
    .replace(/^=/, '')
    .match(/^(?:([^!]+)!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i);
  if (refMatch) {
    const sheetRef = refMatch[1]?.replace(/^'|'$/g, '');
    const startCol = columnLetterToNumber(refMatch[2]);
    const startRow = parseInt(refMatch[3], 10);
    const endCol = columnLetterToNumber(refMatch[4]);
    const endRow = parseInt(refMatch[5], 10);
    const targetWs = sheetRef
      ? workbook.getWorksheet(sheetRef)
      : workbook.worksheets[0];
    if (targetWs) {
      const vals: string[] = [];
      for (let r = startRow; r <= Math.min(endRow, startRow + 200); r++) {
        for (let c = startCol; c <= endCol; c++) {
          const txt = cellToString(targetWs.getRow(r).getCell(c).value);
          if (txt) vals.push(txt);
        }
      }
      return vals;
    }
  }

  if (raw.includes(',') || raw.includes('、')) {
    return raw
      .split(/[,、]/)
      .map((s) => s.trim())
      .filter(Boolean);
  }
  return [];
}

export function extractDropdownOptionsFromWorkbook(
  workbook: ExcelJS.Workbook,
  mapping: ProjectListMapping,
  records: ConstructionProject[],
): Partial<DropdownMasters> {
  const ws = workbook.getWorksheet(mapping.sheetName);
  if (!ws) return {};
  const colMap = resolveColumnMap(ws, mapping);

  const collectColOptions = (
    colNum: number | undefined,
    recordValues: string[],
  ): string[] => {
    const set = new Set<string>();
    if (colNum) {
      for (
        let r = mapping.dataStartRow;
        r <= Math.min(ws.rowCount + 10, mapping.dataStartRow + 40);
        r++
      ) {
        const cell = ws.getRow(r).getCell(colNum);
        const dv = cell.dataValidation;
        if (dv && dv.type === 'list') {
          const items = parseFormulaListFromValidation(workbook, dv.formulae);
          items.forEach((it) => set.add(it));
        }
      }

      const model = (
        ws as unknown as {
          dataValidations?: {
            model?: Record<string, {type?: string; formulae?: unknown[]}>;
          };
        }
      ).dataValidations?.model;
      if (model) {
        const colLetter = columnNumberToLetter(colNum);
        Object.entries(model).forEach(([range, dv]) => {
          if (dv?.type === 'list' && range.toUpperCase().includes(colLetter)) {
            const items = parseFormulaListFromValidation(workbook, dv.formulae);
            items.forEach((it) => set.add(it));
          }
        });
      }
    }

    for (const v of recordValues) {
      const clean = v.trim();
      if (clean) set.add(clean);
    }
    return Array.from(set);
  };

  return {
    contractRoles: collectColOptions(
      colMap.contractRole,
      records.map((r) => r.contractRole),
    ),
    workTypes: collectColOptions(
      colMap.workType,
      records.map((r) => r.workType),
    ),
    sectors: collectColOptions(
      colMap.sector,
      records.map((r) => r.sector),
    ),
  };
}

export function parseProjectsFromExcel(
  workbook: ExcelJS.Workbook,
  mapping: ProjectListMapping,
): {records: ConstructionProject[]; existingRowNumbers: number[]} {
  const ws = workbook.getWorksheet(mapping.sheetName);
  if (!ws) return {records: [], existingRowNumbers: []};

  const colMap = resolveColumnMap(ws, mapping);
  const records: ConstructionProject[] = [];
  const existingRowNumbers: number[] = [];
  const seenKeys = new Map<string, number>();

  for (let r = Math.max(1, mapping.dataStartRow); r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const getVal = (k: ProjectColumnKey) => {
      const c = colMap[k];
      return c ? row.getCell(c).value : undefined;
    };

    const projectName = cellToString(getVal('projectName'));
    const client = cellToString(getVal('client'));
    const contractRole = cellToString(getVal('contractRole'));
    const workType = cellToString(getVal('workType'));

    if (!projectName && !client) continue;
    if (projectName === '合計' || client === '合計' || contractRole === '合計') {
      continue;
    }

    let taxIncl = cellToNumber(getVal('contractAmountTaxIncl'));
    let exclThousands = cellToNumber(getVal('contractAmountTaxExclThousands'));
    if (taxIncl > 0 && exclThousands === 0) {
      exclThousands = calcTaxExclThousandsFromIncl(taxIncl);
    } else if (exclThousands > 0 && taxIncl === 0) {
      taxIncl = calcTaxInclFromExclThousands(exclThousands);
    }

    let linkKey = makeProjectKey(client, projectName || `行${r}`);
    const count = (seenKeys.get(linkKey) ?? 0) + 1;
    seenKeys.set(linkKey, count);
    if (count > 1) linkKey = `${linkKey}#${count}`;

    const paymentDate = cellToDateString(getVal('paymentDate'));
    const paymentChecked = paymentDate
      ? true
      : cellToBooleanCheck(getVal('paymentChecked'));

    existingRowNumbers.push(r);
    records.push({
      _rowKey: createRowKey(),
      _excelRowNumber: r,
      id: linkKey,
      contractRole: contractRole || '元請',
      workType,
      sector: cellToString(getVal('sector')) || '民間',
      client,
      projectName,
      location: cellToString(getVal('location')),
      contractAmountTaxIncl: taxIncl,
      contractAmountTaxExclThousands: exclThousands,
      paymentChecked,
      invoiceDate: cellToDateString(getVal('invoiceDate')),
      paymentDate,
      startDate: cellToDateString(getVal('startDate')),
      startStatus: cellToString(getVal('startStatus')),
      completionDate: cellToDateString(getVal('completionDate')),
      completionStatus: cellToString(getVal('completionStatus')),
      notes: cellToString(getVal('notes')),
    });
  }

  return {records, existingRowNumbers};
}

function toExcelDateOrNull(dateStr: string): Date | null {
  const clean = (dateStr || '').trim();
  if (!clean) return null;
  const m = clean.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return null;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}

function cloneCellStyleAndValidation(
  source: ExcelJS.Cell,
  target: ExcelJS.Cell,
): void {
  if (source.style) {
    target.style = JSON.parse(
      JSON.stringify(source.style),
    ) as Partial<ExcelJS.Style>;
  }
  if (source.dataValidation) {
    target.dataValidation = JSON.parse(
      JSON.stringify(source.dataValidation),
    ) as ExcelJS.DataValidation;
  }
  // コピー先セルに万一残存している共有数式メタデータを除去する（数式自体は複製しない）
  const targetAny = target as unknown as {
    model?: Record<string, unknown>;
    _value?: {model?: Record<string, unknown>};
  };
  if (targetAny.model?.sharedFormula !== undefined || targetAny.model?.shareType === 'shared') {
    delete targetAny.model.sharedFormula;
    delete targetAny.model.shareType;
    delete targetAny.model.ref;
    delete targetAny.model.si;
    delete targetAny.model.range;
  }
  if (
    targetAny._value?.model?.sharedFormula !== undefined ||
    targetAny._value?.model?.shareType === 'shared'
  ) {
    delete targetAny._value.model.sharedFormula;
    delete targetAny._value.model.shareType;
    delete targetAny._value.model.ref;
    delete targetAny._value.model.si;
    delete targetAny._value.model.range;
  }
}

export async function exportProjectListWorkbook(
  workbook: ExcelJS.Workbook,
  mapping: ProjectListMapping,
  existingRowNumbers: number[],
  records: ConstructionProject[],
): Promise<{buffer: ArrayBuffer; nextRowNumbers: number[]}> {
  // セル更新・行追加/削除の前に共有数式を個別数式/値へ安全化しておく
  sanitizeWorkbookSharedFormulas(workbook);

  let ws = workbook.getWorksheet(mapping.sheetName);
  if (!ws) {
    ws = workbook.addWorksheet(mapping.sheetName);
  }

  const colMap = resolveColumnMap(ws, mapping);
  const templateRowNum =
    existingRowNumbers[0] ?? Math.max(mapping.dataStartRow, 4);
  const templateRow = ws.getRow(templateRowNum);
  const colValues = Object.values(colMap) as (number | undefined)[];
  const templateColCount = Math.max(
    ws.columnCount,
    ...colValues.map((n) => n ?? 0),
    16,
  );
  const templateHeight = templateRow.height;

  const sortedExisting = [...existingRowNumbers].sort((a, b) => a - b);
  const overlapCount = Math.min(records.length, sortedExisting.length);

  const writeRecordToRow = (row: ExcelJS.Row, rec: ConstructionProject) => {
    for (const spec of PROJECT_FIELD_SPECS) {
      const col = colMap[spec.key];
      if (!col) continue;
      const cell = row.getCell(col);
      if (spec.type === 'number') {
        cell.value = Number(rec[spec.key]) || 0;
        if (!cell.numFmt) cell.numFmt = '#,##0';
      } else if (spec.type === 'date') {
        const dt = toExcelDateOrNull(String(rec[spec.key] ?? ''));
        cell.value = dt;
        if (dt && !cell.numFmt) cell.numFmt = 'yyyy-mm-dd';
      } else if (spec.type === 'boolean') {
        cell.value = rec.paymentChecked ? '済' : '未';
      } else {
        cell.value = String(rec[spec.key] ?? '');
      }
    }
    row.commit();
  };

  for (let i = 0; i < overlapCount; i++) {
    const rowNum = sortedExisting[i];
    writeRecordToRow(ws.getRow(rowNum), records[i]);
  }

  const nextRowNumbers: number[] = sortedExisting.slice(0, overlapCount);

  if (records.length > sortedExisting.length) {
    const lastExistingRow =
      sortedExisting.length > 0
        ? sortedExisting[sortedExisting.length - 1]
        : mapping.dataStartRow - 1;
    const hasRowsBelow = ws.rowCount > lastExistingRow;

    for (let i = overlapCount; i < records.length; i++) {
      const targetRowNum = lastExistingRow + (i - overlapCount) + 1;
      if (hasRowsBelow) {
        ws.spliceRows(targetRowNum, 0, []);
      }
      const row = ws.getRow(targetRowNum);
      if (templateHeight) row.height = templateHeight;
      for (let c = 1; c <= templateColCount; c++) {
        cloneCellStyleAndValidation(templateRow.getCell(c), row.getCell(c));
      }
      writeRecordToRow(row, records[i]);
      nextRowNumbers.push(targetRowNum);
    }
  }

  if (records.length < sortedExisting.length) {
    const toRemove = sortedExisting
      .slice(records.length)
      .sort((a, b) => b - a);
    for (const rowNum of toRemove) {
      ws.spliceRows(rowNum, 1);
    }
  }

  const buffer = await writeWorkbookToBuffer(workbook);
  return {buffer, nextRowNumbers};
}

// ============================================================================
// 2. 工事原価台帳（複数シート入りExcel）全シート解析・曖昧候補・書式維持書き戻し
// ============================================================================

function resolveMasterCell(cell: ExcelJS.Cell): ExcelJS.Cell {
  return cell.isMerged && cell.master ? cell.master : cell;
}

function extractFormulaString(cell: ExcelJS.Cell): string | undefined {
  const val = cell.value;
  if (
    val &&
    typeof val === 'object' &&
    'formula' in val &&
    typeof val.formula === 'string' &&
    val.formula.trim()
  ) {
    return val.formula;
  }
  const cellAny = cell as unknown as {formula?: string};
  try {
    if (
      cell.type === ExcelJS.ValueType.Formula &&
      typeof cellAny.formula === 'string' &&
      cellAny.formula.trim()
    ) {
      return cellAny.formula;
    }
  } catch {
    // ignore
  }
  return undefined;
}

function stripSharedFormulaMeta(cell: ExcelJS.Cell): void {
  const cellAny = cell as unknown as {
    model?: Record<string, unknown>;
    _value?: {model?: Record<string, unknown>};
  };
  if (cellAny.model) {
    delete cellAny.model.sharedFormula;
    delete cellAny.model.shareType;
    delete cellAny.model.ref;
    delete cellAny.model.si;
    delete cellAny.model.range;
  }
  if (cellAny._value?.model) {
    delete cellAny._value.model.sharedFormula;
    delete cellAny._value.model.shareType;
    delete cellAny._value.model.ref;
    delete cellAny._value.model.si;
    delete cellAny._value.model.range;
  }
}

function writeNumericOrFormulaResult(
  ws: ExcelJS.Worksheet,
  cellAddress: string | undefined,
  computedValue: number,
  defaultNumFmt = '¥#,##0',
): void {
  if (!cellAddress) return;
  const cell = resolveMasterCell(ws.getCell(cellAddress));
  const safeVal = Number.isFinite(computedValue) ? Math.round(computedValue) : 0;
  const existingFormula = extractFormulaString(cell);

  if (existingFormula) {
    stripSharedFormulaMeta(cell);
    cell.value = {
      formula: existingFormula,
      result: safeVal,
    };
  } else {
    cell.value = safeVal;
  }

  if (!cell.numFmt) {
    cell.numFmt = defaultNumFmt;
  }
}

function writeRateOrFormulaResult(
  ws: ExcelJS.Worksheet,
  cellAddress: string | undefined,
  decimalRatio: number,
  amountVal: number,
  totalContractExcl: number,
  costTotal: number,
  totalContractCellAddress?: string,
): void {
  if (!cellAddress) return;
  const cell = resolveMasterCell(ws.getCell(cellAddress));
  const existingFormula = extractFormulaString(cell);

  let effectiveRatio = decimalRatio;
  if (
    existingFormula &&
    totalContractCellAddress &&
    existingFormula
      .toUpperCase()
      .includes(totalContractCellAddress.replace(/\$/g, '').toUpperCase())
  ) {
    effectiveRatio = totalContractExcl > 0 ? amountVal / totalContractExcl : 0;
  } else if (
    existingFormula &&
    costTotal > 0 &&
    !existingFormula.includes('/')
  ) {
    effectiveRatio = decimalRatio;
  }

  const numFmt = cell.numFmt || '';
  const usesPercentScale100 =
    (existingFormula && /\*\s*100\b/.test(existingFormula)) ||
    (!numFmt.includes('%') &&
      typeof unwrapCellValue(cell.value) === 'number' &&
      Math.abs(Number(unwrapCellValue(cell.value))) > 1.5);

  const safeValue = usesPercentScale100
    ? Number((effectiveRatio * 100).toFixed(1))
    : Number(effectiveRatio.toFixed(4));

  if (existingFormula) {
    stripSharedFormulaMeta(cell);
    cell.value = {
      formula: existingFormula,
      result: Number.isFinite(safeValue) ? safeValue : 0,
    };
  } else {
    cell.value = Number.isFinite(safeValue) ? safeValue : 0;
  }

  if (!cell.numFmt && !usesPercentScale100) {
    cell.numFmt = '0.0%';
  }
}

function normalizeLabelText(txt: string): string {
  return txt.normalize('NFKC').replace(/[\s　：:]/g, '');
}

function stripLabelParens(norm: string): string {
  return norm.replace(/[（(][^）)]*[）)]/g, '');
}

function isKnownCostSheetLabel(txt: string): boolean {
  const norm = normalizeLabelText(txt);
  if (!norm) return false;
  const base = stripLabelParens(norm);
  if (
    [
      '工事名',
      '工事場所',
      '現場',
      '発注者',
      '顧客名',
      '工期',
      '当初請負額',
      '当初請負',
      '増減額',
      '増減',
      '合計請負額',
      '請負金額合計',
      '請負金額計',
      '請負合計',
      '変更後請負額',
      '請負額合計',
      '材料費',
      '材料費計',
      '材料',
      '外注費',
      '外注費計',
      '外注',
      '経費',
      '経費計',
      '現場経費',
      '諸経費',
      '原価合計',
      '原価計',
      '合計原価',
      '総原価',
      '付加価値',
      '粗利',
      '粗利益',
      '差引利益',
      '粗利率',
      '付加価値率',
      '利益率',
      '構成比',
      '比率',
      '割合',
      '固定費メモ',
      '固定費',
    ].includes(base)
  ) {
    return true;
  }
  return (
    norm.includes('当初請負') ||
    norm.includes('合計請負') ||
    norm.includes('固定費メモ') ||
    norm.includes('粗利率') ||
    norm.includes('付加価値率')
  );
}

function isNumericOrFormulaCell(cell: ExcelJS.Cell): boolean {
  if (extractFormulaString(cell)) return true;
  if (typeof cell.value === 'number') return true;
  const unwrapped = unwrapCellValue(cell.value);
  if (typeof unwrapped === 'number') return true;
  const fmt = cell.numFmt || '';
  return /[#,0¥￥円%]/.test(fmt);
}

function findNextNonEmptyCellAddressAndValue(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  labelCol: number,
): {address: string; value: ExcelJS.CellValue} | null {
  const row = ws.getRow(rowNum);
  const labelCell = row.getCell(labelCol);
  const labelMaster = labelCell.master?.address ?? labelCell.address;
  for (
    let c = labelCol + 1;
    c <= Math.min(labelCol + 6, Math.max(ws.columnCount, 12));
    c++
  ) {
    const cell = row.getCell(c);
    const cellMaster = cell.master?.address ?? cell.address;
    if (cellMaster === labelMaster) continue; // still inside merged label cell
    const str = cellToString(cell.value);
    if (str !== '' || cell.value !== null) {
      return {address: cellMaster, value: cell.value};
    }
  }
  return null;
}

function findSummaryValueCell(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  labelCol: number,
  preferNumeric = true,
): {address: string; value: ExcelJS.CellValue} | null {
  const row = ws.getRow(rowNum);
  const labelCell = row.getCell(labelCol);
  const labelMaster = labelCell.master?.address ?? labelCell.address;
  const maxCol = Math.min(labelCol + 6, Math.max(ws.columnCount, 14));

  let firstRightCandidate: ExcelJS.Cell | null = null;
  let hitNeighborLabel = false;
  const seenMasters = new Set<string>([labelMaster]);

  for (let c = labelCol + 1; c <= maxCol; c++) {
    const raw = row.getCell(c);
    const master = resolveMasterCell(raw);
    if (seenMasters.has(master.address)) continue;
    seenMasters.add(master.address);

    const str = cellToString(master.value);
    if (str && isKnownCostSheetLabel(str)) {
      hitNeighborLabel = true;
      break;
    }

    if (!firstRightCandidate) {
      firstRightCandidate = master;
    }

    if (preferNumeric) {
      if (isNumericOrFormulaCell(master)) {
        return {address: master.address, value: master.value};
      }
    } else if (str !== '' || master.value !== null) {
      return {address: master.address, value: master.value};
    }
  }

  // 横並びヘッダー形式（真下に数値/数式セルがあるパターン）をチェック
  const belowRaw = ws.getRow(rowNum + 1).getCell(labelCol);
  const below = resolveMasterCell(belowRaw);
  const belowStr = cellToString(below.value);
  if (!isKnownCostSheetLabel(belowStr)) {
    if (isNumericOrFormulaCell(below) || (hitNeighborLabel && !preferNumeric)) {
      return {address: below.address, value: below.value};
    }
  }

  if (!hitNeighborLabel && firstRightCandidate) {
    return {
      address: firstRightCandidate.address,
      value: firstRightCandidate.value,
    };
  }
  return null;
}

function findRateCellRightOfAmount(
  ws: ExcelJS.Worksheet,
  amountAddress: string | undefined,
): string | undefined {
  if (!amountAddress) return undefined;
  const amountCell = resolveMasterCell(ws.getCell(amountAddress));
  const rowNum = Number(amountCell.row);
  const startCol = Number(amountCell.col) + 1;
  const row = ws.getRow(rowNum);
  const maxCol = Math.min(startCol + 4, Math.max(ws.columnCount, 14));
  const seen = new Set<string>([amountCell.address]);

  for (let c = startCol; c <= maxCol; c++) {
    const master = resolveMasterCell(row.getCell(c));
    if (seen.has(master.address)) continue;
    seen.add(master.address);

    const txt = cellToString(master.value);
    if (txt && isKnownCostSheetLabel(txt)) break;

    const formula = extractFormulaString(master);
    const fmt = master.numFmt || '';
    let headerLooksLikeRate = false;
    for (let hr = 1; hr < rowNum; hr++) {
      const hTxt = cellToString(ws.getRow(hr).getCell(c).value);
      if (
        hTxt.includes('構成比') ||
        hTxt.includes('比率') ||
        hTxt.includes('割合') ||
        hTxt.includes('%') ||
        hTxt.includes('％')
      ) {
        headerLooksLikeRate = true;
        break;
      }
    }

    if (
      fmt.includes('%') ||
      (formula && formula.includes('/')) ||
      headerLooksLikeRate
    ) {
      return master.address;
    }

    // 金額セルのすぐ右が空き/別値でなければ1列目で探索を止める
    if (txt !== '' || master.value !== null) break;
  }
  return undefined;
}

export function detectCostSummaryCells(
  ws: ExcelJS.Worksheet,
  upperMaxRow = 15,
): CostSummaryCells {
  const summaryCells: CostSummaryCells = {};
  const scanLimit = Math.min(
    Math.max(upperMaxRow, 1),
    Math.max(ws.rowCount, 15),
  );

  for (let r = 1; r <= scanLimit; r++) {
    const row = ws.getRow(r);
    const maxCol = Math.max(ws.columnCount, row.cellCount, 12);

    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
        continue;
      }
      const txt = cellToString(cell.value);
      if (!txt) continue;

      const norm = normalizeLabelText(txt);
      const base = stripLabelParens(norm);

      if (
        !summaryCells.totalContractCell &&
        (base === '合計請負額' ||
          base === '請負金額合計' ||
          base === '請負金額計' ||
          base === '請負合計' ||
          base === '変更後請負額' ||
          base === '請負額合計' ||
          ((norm.includes('合計請負') ||
            norm.includes('請負合計') ||
            norm.includes('変更後請負')) &&
            !norm.includes('当初')))
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) summaryCells.totalContractCell = hit.address;
      } else if (
        !summaryCells.materialCell &&
        (base === '材料費' || base === '材料費計' || base === '材料')
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) {
          summaryCells.materialCell = hit.address;
          summaryCells.materialRateCell = findRateCellRightOfAmount(
            ws,
            hit.address,
          );
        }
      } else if (
        !summaryCells.outsourceCell &&
        (base === '外注費' || base === '外注費計' || base === '外注')
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) {
          summaryCells.outsourceCell = hit.address;
          summaryCells.outsourceRateCell = findRateCellRightOfAmount(
            ws,
            hit.address,
          );
        }
      } else if (
        !summaryCells.expenseCell &&
        (base === '経費' ||
          base === '経費計' ||
          base === '現場経費' ||
          base === '諸経費')
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) {
          summaryCells.expenseCell = hit.address;
          summaryCells.expenseRateCell = findRateCellRightOfAmount(
            ws,
            hit.address,
          );
        }
      } else if (
        !summaryCells.costTotalCell &&
        (base === '原価合計' ||
          base === '原価計' ||
          base === '合計原価' ||
          base === '総原価')
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) {
          summaryCells.costTotalCell = hit.address;
          summaryCells.costTotalRateCell = findRateCellRightOfAmount(
            ws,
            hit.address,
          );
        }
      } else if (
        !summaryCells.addedValueCell &&
        !norm.includes('率') &&
        (base === '付加価値' ||
          base === '粗利' ||
          base === '粗利益' ||
          base === '差引利益' ||
          base === '利益')
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) {
          summaryCells.addedValueCell = hit.address;
          const rateRight = findRateCellRightOfAmount(ws, hit.address);
          if (rateRight && !summaryCells.addedValueRateCell) {
            summaryCells.addedValueRateCell = rateRight;
          }
        }
      } else if (
        !summaryCells.addedValueRateCell &&
        (base === '粗利率' ||
          base === '付加価値率' ||
          base === '利益率' ||
          norm.includes('粗利率') ||
          norm.includes('付加価値率'))
      ) {
        const hit = findSummaryValueCell(ws, r, c, true);
        if (hit) summaryCells.addedValueRateCell = hit.address;
      }
    }
  }

  return summaryCells;
}

export function parseCostLedgerWorkbook(
  workbook: ExcelJS.Workbook,
): Record<string, ParsedCostSheet> {
  const result: Record<string, ParsedCostSheet> = {};

  for (const ws of workbook.worksheets) {
    let projectTitleInSheet = '';
    let locationInSheet = '';
    let clientInSheet = '';
    let periodInSheet = '';
    let periodCell: string | undefined;
    let initialContractExcl = 0;
    let changeAmountExcl = 0;
    let fixedCostMemo = '';
    let initialContractCell: string | undefined;
    let changeAmountCell: string | undefined;
    let fixedMemoCell: string | undefined;

    let headerRowNumber = 9;
    let foundDetailHeader = false;
    const colMap: CostSheetLayoutMeta['colMap'] = {};

    const maxScanRow = Math.min(30, Math.max(ws.rowCount, 15));
    for (let r = 1; r <= maxScanRow; r++) {
      const row = ws.getRow(r);
      const maxCol = Math.max(ws.columnCount, row.cellCount, 10);
      const rowTexts: string[] = [];

      for (let c = 1; c <= maxCol; c++) {
        const txt = cellToString(row.getCell(c).value);
        rowTexts.push(txt);
        if (!txt) continue;

        const cleanLabel = txt.replace(/[\s：:]/g, '');
        if (cleanLabel === '工事名' && !projectTitleInSheet) {
          const hit = findNextNonEmptyCellAddressAndValue(ws, r, c);
          if (hit) projectTitleInSheet = cellToString(hit.value);
        } else if (
          (cleanLabel === '工事場所' || cleanLabel === '現場') &&
          !locationInSheet
        ) {
          const hit = findNextNonEmptyCellAddressAndValue(ws, r, c);
          if (hit) locationInSheet = cellToString(hit.value);
        } else if (
          (cleanLabel === '発注者' || cleanLabel === '顧客名') &&
          !clientInSheet
        ) {
          const hit = findNextNonEmptyCellAddressAndValue(ws, r, c);
          if (hit) clientInSheet = cellToString(hit.value);
        } else if (cleanLabel.startsWith('工期') && !periodCell) {
          if (txt.includes('工期:') || txt.includes('工期：')) {
            periodInSheet = txt.split(/[:：]/).slice(1).join(':').trim();
            periodCell =
              row.getCell(c).master?.address ?? row.getCell(c).address;
          } else {
            const hit = findSummaryValueCell(ws, r, c, false);
            if (hit) {
              periodInSheet = cellToString(hit.value);
              periodCell = hit.address;
            }
          }
        } else if (
          cleanLabel.includes('当初請負') &&
          !initialContractCell
        ) {
          const hit = findSummaryValueCell(ws, r, c, true);
          if (hit) {
            initialContractExcl = cellToNumber(hit.value);
            initialContractCell = hit.address;
          }
        } else if (cleanLabel.includes('増減') && !changeAmountCell) {
          const hit = findSummaryValueCell(ws, r, c, true);
          if (hit) {
            changeAmountExcl = cellToNumber(hit.value);
            changeAmountCell = hit.address;
          }
        } else if (cleanLabel.includes('固定費メモ') || cleanLabel === '固定費') {
          const rawStr = txt;
          if (rawStr.includes('固定費メモ:') || rawStr.includes('固定費メモ：')) {
            fixedCostMemo = rawStr.split(/[:：]/).slice(1).join(':').trim();
            fixedMemoCell =
              row.getCell(c).master?.address ?? row.getCell(c).address;
          } else {
            const hit = findSummaryValueCell(ws, r, c, false);
            if (hit) {
              fixedCostMemo = cellToString(hit.value);
              fixedMemoCell = hit.address;
            }
          }
        }
      }

      // Detect detail table header row
      const joined = rowTexts.join(' ');
      if (
        !foundDetailHeader &&
        (joined.includes('日付') || joined.includes('年月日')) &&
        (joined.includes('科目') ||
          joined.includes('取引先') ||
          joined.includes('摘要') ||
          joined.includes('金額'))
      ) {
        foundDetailHeader = true;
        headerRowNumber = r;
        rowTexts.forEach((hText, idx) => {
          const colNum = idx + 1;
          const h = hText.replace(/\s/g, '');
          if (!h) return;
          if (h.includes('日付') || h.includes('年月日')) colMap.date = colNum;
          else if (h.includes('科目') || h.includes('費目'))
            colMap.category = colNum;
          else if (h.includes('取引先') || h.includes('支払先'))
            colMap.supplier = colNum;
          else if (h.includes('摘要') || h.includes('内容') || h.includes('品名'))
            colMap.description = colNum;
          else if (h.includes('数量')) colMap.quantity = colNum;
          else if (h.includes('単価')) colMap.unitPrice = colNum;
          else if (h.includes('金額')) colMap.amount = colNum;
        });
      }
    }

    // Fallback default column layout if header wasn't matched cleanly
    if (!foundDetailHeader) {
      colMap.date = 1;
      colMap.category = 2;
      colMap.supplier = 3;
      colMap.description = 4;
      colMap.quantity = 5;
      colMap.unitPrice = 6;
      colMap.amount = 7;
    }

    const summaryCells = detectCostSummaryCells(
      ws,
      foundDetailHeader ? Math.max(headerRowNumber - 1, 1) : 12,
    );

    const dataStartRowNumber = headerRowNumber + 1;
    const items: CostLineItem[] = [];
    const existingDetailRowNumbers: number[] = [];

    if (foundDetailHeader) {
      for (let r = dataStartRowNumber; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        const dateVal = colMap.date ? row.getCell(colMap.date).value : '';
        const catVal = colMap.category ? row.getCell(colMap.category).value : '';
        const supVal = colMap.supplier ? row.getCell(colMap.supplier).value : '';
        const descVal = colMap.description
          ? row.getCell(colMap.description).value
          : '';
        const qtyVal = colMap.quantity ? row.getCell(colMap.quantity).value : '';
        const unitVal = colMap.unitPrice
          ? row.getCell(colMap.unitPrice).value
          : '';
        const amtVal = colMap.amount ? row.getCell(colMap.amount).value : '';

        const dateStr = cellToDateString(dateVal);
        const catStr = cellToString(catVal);
        const supStr = cellToString(supVal);
        const descStr = cellToString(descVal);
        const qtyNum = cellToOptionalNumber(qtyVal);
        const unitNum = cellToOptionalNumber(unitVal);
        const amtNum = cellToNumber(amtVal);

        // Skip summary/total rows or empty rows
        const rowJoin = `${dateStr}${catStr}${supStr}${descStr}`;
        if (
          rowJoin.includes('合計') ||
          rowJoin.includes('小計') ||
          rowJoin.includes('原価計')
        ) {
          continue;
        }
        const isFormulaOnlyAmt =
          colMap.amount &&
          row.getCell(colMap.amount).value &&
          typeof row.getCell(colMap.amount).value === 'object' &&
          'formula' in (row.getCell(colMap.amount).value as object) &&
          !dateStr &&
          !catStr &&
          !supStr &&
          !descStr;
        if (isFormulaOnlyAmt) continue;

        if (!dateStr && !catStr && !supStr && !descStr && amtNum === 0) {
          continue;
        }

        existingDetailRowNumbers.push(r);
        const computed =
          typeof qtyNum === 'number' && typeof unitNum === 'number'
            ? Math.round(qtyNum * unitNum)
            : null;
        items.push({
          id: createRowKey(),
          date: dateStr,
          category: catStr || '経費',
          supplier: supStr,
          description: descStr,
          quantity: qtyNum,
          unitPrice: unitNum,
          amount: amtNum,
          manualAmountOverride:
            computed !== null ? Math.abs(computed - amtNum) > 1 : true,
        });
      }
    }

    const parsedPeriod = parsePeriodRangeText(periodInSheet);

    result[ws.name] = {
      sheetName: ws.name,
      meta: {
        sheetName: ws.name,
        projectTitleInSheet,
        locationInSheet,
        clientInSheet,
        periodInSheet,
        periodCell,
        headerRowNumber,
        dataStartRowNumber,
        existingDetailRowNumbers,
        colMap,
        initialContractCell,
        changeAmountCell,
        fixedMemoCell,
        summaryCells,
      },
      periodStart: parsedPeriod.start || undefined,
      periodEnd: parsedPeriod.end || undefined,
      initialContractExcl,
      changeAmountExcl,
      fixedCostMemo,
      items,
    };
  }

  return result;
}

function normalizeForMatch(raw: string): string {
  return raw
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s　・\-_‐―()（）「」『』★☆]/g, '')
    .replace(/株式会社|有限会社|医療法人社団|医療法人/g, '')
    .replace(/令和\d+年度|r\d+/g, '')
    .replace(/工事$/g, '');
}

function bigramScore(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) {
    return a.includes(b) || b.includes(a) ? 0.6 : 0;
  }
  const bigramsA = new Set<string>();
  for (let i = 0; i < a.length - 1; i++) bigramsA.add(a.slice(i, i + 2));
  let hits = 0;
  for (let i = 0; i < b.length - 1; i++) {
    if (bigramsA.has(b.slice(i, i + 2))) hits++;
  }
  return (2 * hits) / (a.length - 1 + (b.length - 1));
}

export function suggestCostSheetMatches(
  project: ConstructionProject,
  parsedSheets: Record<string, ParsedCostSheet>,
): SheetMatchCandidate[] {
  const normProj = normalizeForMatch(project.projectName);
  const normClient = normalizeForMatch(project.client);
  const candidates: SheetMatchCandidate[] = [];

  for (const sheet of Object.values(parsedSheets)) {
    const normSheet = normalizeForMatch(sheet.sheetName);
    const normInnerTitle = normalizeForMatch(sheet.meta.projectTitleInSheet);
    if (!normSheet && !normInnerTitle) continue;

    // Ignore obvious cover/summary sheets unless nothing else matches
    if (
      sheet.sheetName.includes('表紙') ||
      sheet.sheetName.includes('集計') ||
      sheet.sheetName.includes('マスタ')
    ) {
      continue;
    }

    let score = 0;
    let reason = '';

    if (normProj && (normProj === normSheet || normProj === normInnerTitle)) {
      score = 100;
      reason = '工事名が完全一致';
    } else if (
      normProj &&
      normSheet &&
      (normProj.includes(normSheet) || normSheet.includes(normProj))
    ) {
      score = 88;
      reason = 'シート名が工事名と部分一致';
    } else if (
      normProj &&
      normInnerTitle &&
      (normProj.includes(normInnerTitle) || normInnerTitle.includes(normProj))
    ) {
      score = 85;
      reason = 'シート内の工事名と一致';
    } else {
      const s1 = bigramScore(normProj, normSheet);
      const s2 = bigramScore(normProj, normInnerTitle);
      const s3 = normClient ? bigramScore(normClient, normalizeForMatch(sheet.meta.clientInSheet)) : 0;
      const best = Math.max(s1, s2, s3 * 0.7);
      if (best >= 0.25) {
        score = Math.round(best * 80);
        reason = s2 >= s1 ? 'シート内の記載内容から類似' : 'シート名との文字類似';
      }
    }

    if (score >= 20) {
      candidates.push({sheetName: sheet.sheetName, score, reason});
    }
  }

  return candidates.sort((a, b) => b.score - a.score).slice(0, 5);
}

function populateCostSheetTemplate(
  ws: ExcelJS.Worksheet,
  proj: ConstructionProject,
  ledger: CostLedgerData,
): CostSheetLayoutMeta {
  ws.pageSetup = {
    paperSize: 9,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
  };
  ws.columns = [
    {width: 13},
    {width: 12},
    {width: 24},
    {width: 30},
    {width: 9},
    {width: 13},
    {width: 15},
  ];

  ws.mergeCells('A1:G1');
  ws.getCell('A1').value = '工 事 原 価 台 帳';
  ws.getCell('A1').font = {
    name: 'Yu Gothic',
    size: 15,
    bold: true,
    color: {argb: 'FF0F2942'},
  };
  ws.getCell('A1').alignment = {vertical: 'middle', horizontal: 'center'};
  ws.getRow(1).height = 28;

  const setMeta = (
    labelCell: string,
    valCell: string,
    label: string,
    val: ExcelJS.CellValue,
    isMoney = false,
  ) => {
    ws.getCell(labelCell).value = label;
    ws.getCell(labelCell).font = {name: 'Yu Gothic', size: 9, bold: true};
    ws.getCell(labelCell).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {argb: 'FFF1F5F9'},
    };
    applyThinBorder(ws.getCell(labelCell));

    ws.getCell(valCell).value = val;
    ws.getCell(valCell).font = {name: 'Yu Gothic', size: 10};
    if (isMoney) {
      ws.getCell(valCell).numFmt = '¥#,##0';
      ws.getCell(valCell).alignment = {vertical: 'middle', horizontal: 'right'};
    }
    applyThinBorder(ws.getCell(valCell));
  };

  const summary = computeCostLedgerSummary(ledger);
  const maxFormulaRow = Math.max(500, 10 + ledger.items.length + 50);

  ws.mergeCells('B2:D2');
  setMeta('A2', 'B2', '工事名', proj.projectName);
  ws.mergeCells('B3:D3');
  setMeta('A3', 'B3', '工事場所', proj.location);
  ws.mergeCells('B4:D4');
  setMeta('A4', 'B4', '発注者', proj.client);
  const pStart = ledger.periodStart ?? proj.startDate ?? '';
  const pEnd = ledger.periodEnd ?? proj.completionDate ?? '';
  const formattedPeriod = formatPeriodRangeText(pStart, pEnd);

  ws.mergeCells('B5:D5');
  setMeta(
    'A5',
    'B5',
    '工期',
    formattedPeriod || '未定 〜 未定',
  );
  setMeta(
    'A6',
    'B6',
    '当初請負額(税抜)',
    Math.round(Number(ledger.initialContractExcl) || 0),
    true,
  );
  setMeta(
    'C6',
    'D6',
    '増減額(税抜)',
    Math.round(Number(ledger.changeAmountExcl) || 0),
    true,
  );
  ws.mergeCells('B7:D7');
  setMeta(
    'A7',
    'B7',
    '合計請負額(税抜)',
    {formula: 'B6+D6', result: summary.totalContractExcl},
    true,
  );

  ws.mergeCells('E2:F2');
  setMeta(
    'E2',
    'G2',
    '材料費',
    {
      formula: `SUMIF(B10:B${maxFormulaRow},"材料費",G10:G${maxFormulaRow})`,
      result: summary.material,
    },
    true,
  );
  ws.mergeCells('E3:F3');
  setMeta(
    'E3',
    'G3',
    '外注費',
    {
      formula: `SUMIF(B10:B${maxFormulaRow},"外注費",G10:G${maxFormulaRow})`,
      result: summary.outsource,
    },
    true,
  );
  ws.mergeCells('E4:F4');
  setMeta(
    'E4',
    'G4',
    '経費',
    {
      formula: `SUMIF(B10:B${maxFormulaRow},"経費",G10:G${maxFormulaRow})`,
      result: summary.expense,
    },
    true,
  );
  ws.mergeCells('E5:F5');
  setMeta(
    'E5',
    'G5',
    '原価合計',
    {
      formula: `SUM(G10:G${maxFormulaRow})`,
      result: summary.costTotal,
    },
    true,
  );
  ws.mergeCells('E6:F6');
  setMeta(
    'E6',
    'G6',
    '付加価値',
    {
      formula: 'B7-G5',
      result: summary.addedValue,
    },
    true,
  );
  ws.mergeCells('E7:G7');
  ws.getCell('E7').value = `固定費メモ: ${ledger.fixedCostMemo || ''}`;
  ws.getCell('E7').font = {name: 'Yu Gothic', size: 9};
  applyThinBorder(ws.getCell('E7'));

  const headers = ['日付', '科目', '取引先', '摘要', '数量', '単価', '金額'];
  const hRow = ws.getRow(9);
  hRow.height = 22;
  headers.forEach((h, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = h;
    cell.font = {
      name: 'Yu Gothic',
      size: 10,
      bold: true,
      color: {argb: 'FFFFFFFF'},
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {argb: 'FF0F2942'},
    };
    cell.alignment = {vertical: 'middle', horizontal: 'center'};
    applyThinBorder(cell);
  });

  const existingDetailRowNumbers: number[] = [];
  ledger.items.forEach((item, i) => {
    const rowNum = 10 + i;
    const row = ws.getRow(rowNum);
    row.height = 20;
    row.getCell(1).value = toExcelDateOrNull(item.date);
    row.getCell(1).numFmt = 'yyyy-mm-dd';
    row.getCell(1).alignment = {vertical: 'middle', horizontal: 'center'};

    row.getCell(2).value = String(item.category ?? '').trim() || '経費';
    row.getCell(2).alignment = {vertical: 'middle', horizontal: 'center'};

    row.getCell(3).value = String(item.supplier ?? '').trim();
    row.getCell(4).value = String(item.description ?? '').trim();

    const qtyNum = item.quantity === '' ? null : Number(item.quantity);
    row.getCell(5).value =
      qtyNum !== null && Number.isFinite(qtyNum) ? qtyNum : null;
    row.getCell(5).alignment = {vertical: 'middle', horizontal: 'right'};
    row.getCell(5).numFmt = '#,##0.##';

    const unitNum = item.unitPrice === '' ? null : Number(item.unitPrice);
    row.getCell(6).value =
      unitNum !== null && Number.isFinite(unitNum) ? unitNum : null;
    row.getCell(6).alignment = {vertical: 'middle', horizontal: 'right'};
    row.getCell(6).numFmt = '¥#,##0';

    const amtNum = Number(item.amount);
    row.getCell(7).value = Number.isFinite(amtNum) ? Math.round(amtNum) : 0;
    row.getCell(7).alignment = {vertical: 'middle', horizontal: 'right'};
    row.getCell(7).numFmt = '¥#,##0';

    for (let c = 1; c <= 7; c++) {
      row.getCell(c).font = {name: 'Yu Gothic', size: 10};
      applyThinBorder(row.getCell(c));
    }
    existingDetailRowNumbers.push(rowNum);
  });

  return {
    sheetName: ws.name,
    projectTitleInSheet: proj.projectName,
    locationInSheet: proj.location,
    clientInSheet: proj.client,
    periodInSheet: formattedPeriod || '未定 〜 未定',
    periodCell: 'B5',
    headerRowNumber: 9,
    dataStartRowNumber: 10,
    existingDetailRowNumbers,
    colMap: {
      date: 1,
      category: 2,
      supplier: 3,
      description: 4,
      quantity: 5,
      unitPrice: 6,
      amount: 7,
    },
    initialContractCell: 'B6',
    changeAmountCell: 'D6',
    fixedMemoCell: 'E7',
    summaryCells: {
      totalContractCell: 'B7',
      materialCell: 'G2',
      outsourceCell: 'G3',
      expenseCell: 'G4',
      costTotalCell: 'G5',
      addedValueCell: 'G6',
    },
  };
}

export function syncCostLedgerSheetInWorkbook(
  workbook: ExcelJS.Workbook,
  sheetName: string,
  proj: ConstructionProject,
  ledger: CostLedgerData,
  existingMeta?: CostSheetLayoutMeta,
): CostSheetLayoutMeta {
  // 共有数式を先に個別数式へ安全化しておき、後続のresult上書きと競合させない
  sanitizeWorkbookSharedFormulas(workbook);

  let ws = workbook.getWorksheet(sheetName);
  if (!ws) {
    ws = workbook.addWorksheet(sheetName);
    return populateCostSheetTemplate(ws, proj, ledger);
  }

  if (!existingMeta) {
    // Sheet exists without parsed layout metadata; check if completely empty
    if (ws.rowCount <= 1 && !cellToString(ws.getCell('A1').value)) {
      return populateCostSheetTemplate(ws, proj, ledger);
    }
    const reparsed = parseCostLedgerWorkbook(workbook)[sheetName];
    existingMeta = reparsed?.meta;
  }

  if (!existingMeta) {
    return populateCostSheetTemplate(ws, proj, ledger);
  }

  const summary = computeCostLedgerSummary(ledger);

  // 1. ヘッダー金額・工期・固定費メモを書き戻す（数式がある場合は数式を保持しresultを更新）
  writeNumericOrFormulaResult(
    ws,
    existingMeta.initialContractCell,
    Number(ledger.initialContractExcl) || 0,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    existingMeta.changeAmountCell,
    Number(ledger.changeAmountExcl) || 0,
    '¥#,##0',
  );

  let targetPeriodCell = existingMeta.periodCell;
  if (!targetPeriodCell) {
    for (let r = 1; r <= Math.min(18, Math.max(ws.rowCount, 10)); r++) {
      const row = ws.getRow(r);
      const maxCol = Math.max(ws.columnCount, row.cellCount, 8);
      for (let c = 1; c <= maxCol; c++) {
        const txt = cellToString(row.getCell(c).value);
        const cleanLabel = txt.replace(/[\s：:]/g, '');
        if (cleanLabel.startsWith('工期')) {
          if (txt.includes('工期:') || txt.includes('工期：')) {
            targetPeriodCell =
              row.getCell(c).master?.address ?? row.getCell(c).address;
          } else {
            const hit = findSummaryValueCell(ws, r, c, false);
            if (hit) targetPeriodCell = hit.address;
          }
          break;
        }
      }
      if (targetPeriodCell) break;
    }
  }
  const effectiveStart = ledger.periodStart ?? proj.startDate ?? '';
  const effectiveEnd = ledger.periodEnd ?? proj.completionDate ?? '';
  const nextPeriodText = formatPeriodRangeText(effectiveStart, effectiveEnd);
  if (targetPeriodCell) {
    const pCell = resolveMasterCell(ws.getCell(targetPeriodCell));
    const curPeriod = cellToString(pCell.value);
    if (curPeriod.startsWith('工期:') || curPeriod.startsWith('工期：')) {
      pCell.value = `工期: ${nextPeriodText || '未定 〜 未定'}`;
    } else {
      pCell.value = nextPeriodText;
    }
  }

  if (existingMeta.fixedMemoCell) {
    const c = resolveMasterCell(ws.getCell(existingMeta.fixedMemoCell));
    const cur = cellToString(c.value);
    if (cur.startsWith('固定費メモ')) {
      c.value = `固定費メモ: ${ledger.fixedCostMemo || ''}`;
    } else {
      c.value = ledger.fixedCostMemo || '';
    }
  }

  // 2. 明細行を書き出す（数量・単価・金額は必ず数値型、科目はトリミング）
  const colMap = existingMeta.colMap;
  const sortedExisting = [...existingMeta.existingDetailRowNumbers].sort(
    (a, b) => a - b,
  );
  const templateRowNum =
    sortedExisting[0] ?? existingMeta.dataStartRowNumber;
  const templateRow = ws.getRow(templateRowNum);
  const templateColCount = Math.max(ws.columnCount, 7);
  const templateHeight = templateRow.height;

  const writeDetailRow = (row: ExcelJS.Row, item: CostLineItem) => {
    if (colMap.date) {
      const c = resolveMasterCell(row.getCell(colMap.date));
      c.value = toExcelDateOrNull(item.date);
      if (c.value && !c.numFmt) c.numFmt = 'yyyy-mm-dd';
    }
    if (colMap.category) {
      const c = resolveMasterCell(row.getCell(colMap.category));
      c.value = String(item.category ?? '').trim() || '経費';
    }
    if (colMap.supplier) {
      const c = resolveMasterCell(row.getCell(colMap.supplier));
      c.value = String(item.supplier ?? '').trim();
    }
    if (colMap.description) {
      const c = resolveMasterCell(row.getCell(colMap.description));
      c.value = String(item.description ?? '').trim();
    }
    if (colMap.quantity) {
      const c = resolveMasterCell(row.getCell(colMap.quantity));
      const q = item.quantity === '' ? null : Number(item.quantity);
      c.value = q !== null && Number.isFinite(q) ? q : null;
    }
    if (colMap.unitPrice) {
      const c = resolveMasterCell(row.getCell(colMap.unitPrice));
      const u = item.unitPrice === '' ? null : Number(item.unitPrice);
      c.value = u !== null && Number.isFinite(u) ? u : null;
    }
    if (colMap.amount) {
      const c = resolveMasterCell(row.getCell(colMap.amount));
      const amt = Number(item.amount);
      c.value = Number.isFinite(amt) ? Math.round(amt) : 0;
      if (!c.numFmt) c.numFmt = '¥#,##0';
    }
    row.commit();
  };

  const overlapCount = Math.min(ledger.items.length, sortedExisting.length);
  for (let i = 0; i < overlapCount; i++) {
    writeDetailRow(ws.getRow(sortedExisting[i]), ledger.items[i]);
  }

  const nextRowNumbers: number[] = sortedExisting.slice(0, overlapCount);

  if (ledger.items.length > sortedExisting.length) {
    const lastExisting =
      sortedExisting.length > 0
        ? sortedExisting[sortedExisting.length - 1]
        : existingMeta.dataStartRowNumber - 1;
    const hasRowsBelow = ws.rowCount > lastExisting;

    for (let i = overlapCount; i < ledger.items.length; i++) {
      const targetRowNum = lastExisting + (i - overlapCount) + 1;
      if (hasRowsBelow) {
        ws.spliceRows(targetRowNum, 0, []);
      }
      const row = ws.getRow(targetRowNum);
      if (templateHeight) row.height = templateHeight;
      for (let c = 1; c <= templateColCount; c++) {
        cloneCellStyleAndValidation(templateRow.getCell(c), row.getCell(c));
      }
      writeDetailRow(row, ledger.items[i]);
      nextRowNumbers.push(targetRowNum);
    }
  }

  if (ledger.items.length < sortedExisting.length) {
    const toRemove = sortedExisting
      .slice(ledger.items.length)
      .sort((a, b) => b - a);
    for (const rowNum of toRemove) {
      ws.spliceRows(rowNum, 1);
    }
  }

  // 3. 原価集計サマリー欄（合計請負額・材料費・外注費・経費・原価合計・付加価値・率）へ計算済み数値を反映
  const detectedSummary = detectCostSummaryCells(
    ws,
    Math.max(existingMeta.headerRowNumber - 1, 12),
  );
  const summaryCells: CostSummaryCells = {
    ...detectedSummary,
    ...(existingMeta.summaryCells ?? {}),
  };

  writeNumericOrFormulaResult(
    ws,
    summaryCells.totalContractCell,
    summary.totalContractExcl,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    summaryCells.materialCell,
    summary.material,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    summaryCells.outsourceCell,
    summary.outsource,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    summaryCells.expenseCell,
    summary.expense,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    summaryCells.costTotalCell,
    summary.costTotal,
    '¥#,##0',
  );
  writeNumericOrFormulaResult(
    ws,
    summaryCells.addedValueCell,
    summary.addedValue,
    '¥#,##0',
  );

  writeRateOrFormulaResult(
    ws,
    summaryCells.materialRateCell,
    summary.materialRatio,
    summary.material,
    summary.totalContractExcl,
    summary.costTotal,
    summaryCells.totalContractCell,
  );
  writeRateOrFormulaResult(
    ws,
    summaryCells.outsourceRateCell,
    summary.outsourceRatio,
    summary.outsource,
    summary.totalContractExcl,
    summary.costTotal,
    summaryCells.totalContractCell,
  );
  writeRateOrFormulaResult(
    ws,
    summaryCells.expenseRateCell,
    summary.expenseRatio,
    summary.expense,
    summary.totalContractExcl,
    summary.costTotal,
    summaryCells.totalContractCell,
  );
  writeRateOrFormulaResult(
    ws,
    summaryCells.costTotalRateCell,
    summary.totalContractExcl > 0
      ? summary.costTotal / summary.totalContractExcl
      : 0,
    summary.costTotal,
    summary.totalContractExcl,
    summary.costTotal,
    summaryCells.totalContractCell,
  );
  writeRateOrFormulaResult(
    ws,
    summaryCells.addedValueRateCell,
    summary.addedValueRatio,
    summary.addedValue,
    summary.totalContractExcl,
    summary.costTotal,
    summaryCells.totalContractCell,
  );

  // 4. 明細表の直下に「合計 / 原価計」行がある場合も金額列の数式result/数値を更新する
  if (colMap.amount) {
    const lastDetailRow =
      nextRowNumbers.length > 0
        ? Math.max(...nextRowNumbers)
        : existingMeta.dataStartRowNumber - 1;
    for (
      let r = lastDetailRow + 1;
      r <= Math.min(ws.rowCount, lastDetailRow + 6);
      r++
    ) {
      const row = ws.getRow(r);
      let hasTotalLabel = false;
      for (let c = 1; c < colMap.amount; c++) {
        const txt = cellToString(row.getCell(c).value);
        if (
          txt &&
          (txt.includes('合計') ||
            txt.includes('原価計') ||
            txt.includes('総合計')) &&
          !txt.includes('請負')
        ) {
          hasTotalLabel = true;
          break;
        }
      }
      if (hasTotalLabel) {
        const totalCell = resolveMasterCell(row.getCell(colMap.amount));
        writeNumericOrFormulaResult(
          ws,
          totalCell.address,
          summary.costTotal,
          '¥#,##0',
        );
      }
    }
  }

  return {
    ...existingMeta,
    periodInSheet: nextPeriodText,
    periodCell: targetPeriodCell,
    existingDetailRowNumbers: nextRowNumbers,
    summaryCells,
  };
}

export async function writeWorkbookToBuffer(
  workbook: ExcelJS.Workbook,
): Promise<ArrayBuffer> {
  // ExcelJS書き出し直前にも全ワークシートの共有数式を安全化する
  sanitizeWorkbookSharedFormulas(workbook);
  const rawBuf = await workbook.xlsx.writeBuffer();
  return rawBuf instanceof ArrayBuffer ? rawBuf : new Uint8Array(rawBuf).buffer;
}

function applyThinBorder(cell: ExcelJS.Cell): void {
  cell.border = {
    top: {style: 'thin', color: {argb: 'FFCBD5E1'}},
    bottom: {style: 'thin', color: {argb: 'FFCBD5E1'}},
    left: {style: 'thin', color: {argb: 'FFCBD5E1'}},
    right: {style: 'thin', color: {argb: 'FFCBD5E1'}},
  };
}

export async function createSampleProjectListWorkbook(): Promise<{
  workbook: ExcelJS.Workbook;
  records: ConstructionProject[];
  existingRowNumbers: number[];
}> {
  const wb = new ExcelJS.Workbook();
  wb.creator = '工事管理＋';

  const masterWs = wb.addWorksheet('マスタ');
  masterWs.columns = [{width: 14}, {width: 18}, {width: 14}];
  masterWs.getCell('A1').value = '元請or下請';
  masterWs.getCell('B1').value = '工種';
  masterWs.getCell('C1').value = '公共or民間';
  ['元請', '下請'].forEach((v, i) => {
    masterWs.getCell(`A${i + 2}`).value = v;
  });
  [
    '土木工事',
    '建築工事',
    '舗装工事',
    '管工事',
    '電気工事',
    '塗装工事',
    '防水工事',
    '解体工事',
    '外構工事',
  ].forEach((v, i) => {
    masterWs.getCell(`B${i + 2}`).value = v;
  });
  ['公共', '民間'].forEach((v, i) => {
    masterWs.getCell(`C${i + 2}`).value = v;
  });

  const ws = wb.addWorksheet(DEFAULT_PROJECT_LIST_MAPPING.sheetName, {
    pageSetup: {
      paperSize: 9,
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
    views: [{state: 'frozen', ySplit: 3}],
  });

  const widths = [12, 13, 12, 22, 30, 22, 15, 14, 9, 13, 13, 13, 10, 13, 10, 24];
  ws.columns = widths.map((w) => ({width: w}));

  ws.mergeCells('A1:P1');
  const titleCell = ws.getCell('A1');
  titleCell.value = '令和8年度★工事一覧表';
  titleCell.font = {
    name: 'Yu Gothic',
    size: 14,
    bold: true,
    color: {argb: 'FF0F2942'},
  };
  titleCell.alignment = {vertical: 'middle', horizontal: 'left'};
  ws.getRow(1).height = 28;

  const singleHeaders: [string, string][] = [
    ['A', '元請or下請'],
    ['B', '工種'],
    ['C', '公共or民間'],
    ['D', '発注者'],
    ['E', '工事名'],
    ['F', '工事場所'],
    ['P', '備考'],
  ];
  for (const [col, label] of singleHeaders) {
    ws.mergeCells(`${col}2:${col}3`);
    ws.getCell(`${col}2`).value = label;
  }

  ws.mergeCells('G2:H2');
  ws.getCell('G2').value = '請負金額';
  ws.getCell('G3').value = '税込（円）';
  ws.getCell('H3').value = '税抜（千円）';

  ws.mergeCells('I2:K2');
  ws.getCell('I2').value = '入金確認';
  ws.getCell('I3').value = '確認';
  ws.getCell('J3').value = '請求日';
  ws.getCell('K3').value = '入金日';

  ws.mergeCells('L2:M2');
  ws.getCell('L2').value = '着工';
  ws.getCell('L3').value = '着工日';
  ws.getCell('M3').value = '状態';

  ws.mergeCells('N2:O2');
  ws.getCell('N2').value = '完成';
  ws.getCell('N3').value = '完成日';
  ws.getCell('O3').value = '状態';

  [2, 3].forEach((rNum) => {
    const row = ws.getRow(rNum);
    row.height = 22;
    for (let c = 1; c <= 16; c++) {
      const cell = row.getCell(c);
      cell.font = {
        name: 'Yu Gothic',
        size: 10,
        bold: true,
        color: {argb: 'FFFFFFFF'},
      };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: {argb: 'FF0F2942'},
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: 'center',
        wrapText: true,
      };
      cell.border = {
        top: {style: 'thin', color: {argb: 'FF334155'}},
        bottom: {style: 'thin', color: {argb: 'FF334155'}},
        left: {style: 'thin', color: {argb: 'FF334155'}},
        right: {style: 'thin', color: {argb: 'FF334155'}},
      };
    }
  });

  const existingRowNumbers: number[] = [];
  const records: ConstructionProject[] = SAMPLE_PROJECTS_R8.map((item, idx) => {
    const r = idx + 4;
    const row = ws.getRow(r);
    row.height = 22;
    row.getCell(1).value = item.contractRole;
    row.getCell(2).value = item.workType;
    row.getCell(3).value = item.sector;
    row.getCell(4).value = item.client;
    row.getCell(5).value = item.projectName;
    row.getCell(6).value = item.location;
    row.getCell(7).value = item.contractAmountTaxIncl;
    row.getCell(8).value = item.contractAmountTaxExclThousands;
    const resolvedPaid = item.paymentDate ? true : item.paymentChecked;
    row.getCell(9).value = resolvedPaid ? '済' : '未';
    row.getCell(10).value = toExcelDateOrNull(item.invoiceDate);
    row.getCell(11).value = toExcelDateOrNull(item.paymentDate);
    row.getCell(12).value = toExcelDateOrNull(item.startDate);
    row.getCell(13).value = item.startStatus;
    row.getCell(14).value = toExcelDateOrNull(item.completionDate);
    row.getCell(15).value = item.completionStatus;
    row.getCell(16).value = item.notes;

    row.getCell(1).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['マスタ!$A$2:$A$3'],
    };
    row.getCell(2).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['マスタ!$B$2:$B$10'],
    };
    row.getCell(3).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['マスタ!$C$2:$C$3'],
    };

    for (let c = 1; c <= 16; c++) {
      const cell = row.getCell(c);
      cell.font = {name: 'Yu Gothic', size: 10, color: {argb: 'FF0F172A'}};
      applyThinBorder(cell);
      if (c === 7) {
        cell.alignment = {vertical: 'middle', horizontal: 'right'};
        cell.numFmt = '¥#,##0';
      } else if (c === 8) {
        cell.alignment = {vertical: 'middle', horizontal: 'right'};
        cell.numFmt = '#,##0';
      } else if ([10, 11, 12, 14].includes(c)) {
        cell.alignment = {vertical: 'middle', horizontal: 'center'};
        cell.numFmt = 'yyyy-mm-dd';
      } else if ([1, 2, 3, 9, 13, 15].includes(c)) {
        cell.alignment = {vertical: 'middle', horizontal: 'center'};
      } else {
        cell.alignment = {vertical: 'middle', horizontal: 'left'};
      }
    }

    existingRowNumbers.push(r);
    return {
      ...item,
      paymentChecked: resolvedPaid,
      _rowKey: createRowKey(),
      _excelRowNumber: r,
    };
  });

  const sumWs = wb.addWorksheet('年度集計');
  sumWs.columns = [{width: 24}, {width: 20}];
  sumWs.getCell('A1').value = '令和8年度 工事集計（数式維持確認用）';
  sumWs.getCell('A1').font = {bold: true, size: 12};
  sumWs.getCell('A3').value = '工事件数';
  sumWs.getCell('B3').value = {formula: 'COUNTA(工事一覧表!E4:E1000)'};
  sumWs.getCell('A4').value = '請負金額合計（税込）';
  sumWs.getCell('B4').value = {formula: 'SUM(工事一覧表!G4:G1000)'};
  sumWs.getCell('B4').numFmt = '¥#,##0';
  sumWs.getCell('A5').value = '請負金額合計（税抜・千円）';
  sumWs.getCell('B5').value = {formula: 'SUM(工事一覧表!H4:H1000)'};
  sumWs.getCell('B5').numFmt = '#,##0';

  return {workbook: wb, records, existingRowNumbers};
}

export async function createSampleCostLedgerWorkbook(
  sampleProjects: ConstructionProject[],
): Promise<{
  workbook: ExcelJS.Workbook;
  parsedSheets: Record<string, ParsedCostSheet>;
  sheetNames: string[];
  sheetLinks: Record<string, string>;
}> {
  const wb = new ExcelJS.Workbook();
  wb.creator = '工事管理＋';

  const cover = wb.addWorksheet('表紙・一覧');
  cover.columns = [{width: 28}, {width: 24}];
  cover.getCell('A1').value = '令和8年度 工事原価台帳ブック';
  cover.getCell('A1').font = {bold: true, size: 13};
  cover.getCell('A3').value = '収録シート数';
  cover.getCell('B3').value = Object.keys(SAMPLE_COST_SHEET_NAMES).length;

  const sheetLinks: Record<string, string> = {};

  for (const proj of sampleProjects) {
    const sheetName = SAMPLE_COST_SHEET_NAMES[proj.id];
    const ledger = SAMPLE_COST_LEDGERS[proj.id];
    if (!sheetName || !ledger) continue;
    const ws = wb.addWorksheet(sheetName);
    populateCostSheetTemplate(ws, proj, ledger);
    sheetLinks[proj.id] = sheetName;
  }

  const parsedSheets = parseCostLedgerWorkbook(wb);
  return {
    workbook: wb,
    parsedSheets,
    sheetNames: getSheetNames(wb),
    sheetLinks,
  };
}

export async function exportCostLedgersToExcel(
  projects: ConstructionProject[],
  ledgersMap: Record<string, CostLedgerData>,
  singleProjectId?: string,
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = '工事管理＋';

  const targets = singleProjectId
    ? projects.filter((p) => p.id === singleProjectId)
    : projects;

  const usedNames = new Set<string>();
  const makeSafeSheetName = (raw: string, idx: number) => {
    const cleaned = raw.replace(/[\\/*?:[\]]/g, '').trim() || `工事${idx + 1}`;
    let candidate = cleaned.slice(0, 28);
    let suffix = 2;
    while (usedNames.has(candidate)) {
      candidate = `${cleaned.slice(0, 24)}_${suffix++}`;
    }
    usedNames.add(candidate);
    return candidate;
  };

  targets.forEach((proj, idx) => {
    const ledger: CostLedgerData = ledgersMap[proj.id] ?? {
      projectKey: proj.id,
      periodStart: proj.startDate,
      periodEnd: proj.completionDate,
      initialContractExcl: calcTaxExclYenFromProject(
        proj.contractAmountTaxIncl,
        proj.contractAmountTaxExclThousands,
      ),
      changeAmountExcl: 0,
      fixedCostMemo: '',
      items: [],
      updatedAt: new Date().toISOString().slice(0, 10),
    };
    const ws = wb.addWorksheet(
      makeSafeSheetName(ledger.sheetName || proj.projectName, idx),
    );
    populateCostSheetTemplate(ws, proj, ledger);
  });

  return writeWorkbookToBuffer(wb);
}

export async function openExcelWithPicker(): Promise<{
  fileHandle: FileSystemFileHandle;
  fileName: string;
  buffer: ArrayBuffer;
} | null> {
  if (!window.showOpenFilePicker) return null;
  const handles = await window.showOpenFilePicker({
    multiple: false,
    types: [
      {
        description: 'Excelブック (.xlsx)',
        accept: {
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': [
            '.xlsx',
          ],
        },
      },
    ],
  });
  const handle = handles[0];
  if (!handle) return null;
  const file = await handle.getFile();
  const buffer = await file.arrayBuffer();
  return {fileHandle: handle, fileName: file.name, buffer};
}

function translateFileWriteError(err: unknown): Error {
  if (err instanceof DOMException) {
    if (
      err.name === 'NoModificationAllowedError' ||
      err.name === 'InvalidStateError'
    ) {
      return new Error(
        'ファイルがMicrosoft Excelなどで開かれているかロックされているため書き込めませんでした。Excelを閉じて再試行するか、「別名保存」またはバックアップ保存をご利用ください。',
      );
    }
    if (err.name === 'NotAllowedError') {
      return new Error(
        'ファイルへの書き込み権限が許可されませんでした。読み取り専用になっていないか確認するか、「別名保存」をお試しください。',
      );
    }
    if (err.name === 'QuotaExceededError') {
      return new Error(
        '保存先の空き容量が不足しているため、ファイルを書き込めませんでした。',
      );
    }
  }
  if (err instanceof Error) return err;
  return new Error('ファイルへの書き込み中に予期しないエラーが発生しました。');
}

export async function saveBufferToFileHandle(
  handle: FileSystemFileHandle,
  buffer: ArrayBuffer,
): Promise<void> {
  const permission = await (
    handle as FileSystemFileHandle & {
      queryPermission?: (desc: {mode: 'readwrite'}) => Promise<PermissionState>;
      requestPermission?: (desc: {mode: 'readwrite'}) => Promise<PermissionState>;
    }
  ).queryPermission?.({mode: 'readwrite'});

  if (permission && permission !== 'granted') {
    const req = await (
      handle as FileSystemFileHandle & {
        requestPermission?: (desc: {mode: 'readwrite'}) => Promise<PermissionState>;
      }
    ).requestPermission?.({mode: 'readwrite'});
    if (req !== 'granted') {
      throw new Error(
        'ファイルへの上書き権限が許可されませんでした。読み取り専用ではないか確認するか、「別名保存」をお試しください。',
      );
    }
  }

  let writable: FileSystemWritableFileStream | null = null;
  try {
    writable = await handle.createWritable();
    await writable.write(buffer);
    await writable.close();
  } catch (err) {
    if (writable && typeof writable.abort === 'function') {
      try {
        await writable.abort();
      } catch {
        // Ignore abort cleanup error
      }
    }
    throw translateFileWriteError(err);
  }
}

export type SavePickerOutcome =
  | {
      kind: 'saved';
      fileHandle: FileSystemFileHandle;
      fileName: string;
    }
  | {kind: 'cancelled'}
  | {kind: 'fallback'; reason: string};

export async function saveExcelWithPicker(
  buffer: ArrayBuffer,
  suggestedName: string,
): Promise<SavePickerOutcome> {
  const cleanSuggested = suggestedName.trim() || '工事管理出力.xlsx';
  const normalizedSuggested = cleanSuggested.toLowerCase().endsWith('.xlsx')
    ? cleanSuggested
    : `${cleanSuggested}.xlsx`;

  if (!supportsSaveFilePicker()) {
    return {
      kind: 'fallback',
      reason: 'お使いのブラウザは保存先指定の上書きダイアログに非対応です。',
    };
  }

  let handle: FileSystemFileHandle;
  try {
    handle = await window.showSaveFilePicker!({
      suggestedName: normalizedSuggested,
      excludeAcceptAllOption: false,
      types: [
        {
          description: 'Excelブック (.xlsx)',
          accept: {
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': [
              '.xlsx',
            ],
          },
        },
      ],
    });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return {kind: 'cancelled'};
    }
    if (
      (err instanceof DOMException &&
        (err.name === 'SecurityError' || err.name === 'NotSupportedError')) ||
      err instanceof TypeError
    ) {
      return {
        kind: 'fallback',
        reason:
          err instanceof Error
            ? err.message
            : '表示環境の制限により保存ダイアログを開けませんでした。',
      };
    }
    throw translateFileWriteError(err);
  }

  await saveBufferToFileHandle(handle, buffer);
  return {
    kind: 'saved',
    fileHandle: handle,
    fileName: handle.name || normalizedSuggested,
  };
}

export function downloadBufferAsExcel(
  buffer: ArrayBuffer,
  fileName: string,
): void {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
