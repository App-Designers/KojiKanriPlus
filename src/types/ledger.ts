import type ExcelJS from 'exceljs';

export type ContractRole = '元請' | '下請' | string;
export type SectorType = '公共' | '民間' | string;
export type PaymentCheckStatus = '未' | '済' | string;
export type WorkProgressStatus = '未着工' | '着工済' | '施工中' | '完成' | string;

export interface ConstructionProject {
  _rowKey: string;
  _excelRowNumber?: number;
  id: string;
  contractRole: ContractRole; // 元請or下請
  workType: string; // 工種
  sector: SectorType; // 公共or民間
  client: string; // 発注者
  projectName: string; // 工事名
  location: string; // 工事場所
  contractAmountTaxIncl: number; // 請負金額（税込）
  contractAmountTaxExclThousands: number; // 請負金額（税抜・千円）
  paymentChecked: boolean; // 入金確認（チェック）
  invoiceDate: string; // 請求日 (YYYY-MM-DD)
  paymentDate: string; // 入金日 (YYYY-MM-DD)
  startDate: string; // 着工日 (YYYY-MM-DD)
  startStatus: string; // 着工状態
  completionDate: string; // 完成日 (YYYY-MM-DD)
  completionStatus: string; // 完成状態
  notes: string; // 備考
}

export type CostCategory = '材料費' | '外注費' | '経費' | string;

export interface CostLineItem {
  id: string;
  date: string; // YYYY-MM-DD
  category: CostCategory; // 科目
  supplier: string; // 取引先
  description: string; // 摘要
  quantity: number | ''; // 数量
  unitPrice: number | ''; // 単価
  amount: number; // 金額
  manualAmountOverride?: boolean;
}

export interface CostLedgerData {
  projectKey: string;
  sheetName?: string;
  periodStart?: string; // 工期・開始日 (YYYY-MM-DD)
  periodEnd?: string; // 工期・終了日 (YYYY-MM-DD)
  initialContractExcl: number; // 当初請負額（税抜・円）
  changeAmountExcl: number; // 増減額（税抜・円）
  fixedCostMemo: string; // 固定費メモ欄
  items: CostLineItem[];
  updatedAt: string;
}

export interface CostSummaryCells {
  totalContractCell?: string;
  materialCell?: string;
  materialRateCell?: string;
  outsourceCell?: string;
  outsourceRateCell?: string;
  expenseCell?: string;
  expenseRateCell?: string;
  costTotalCell?: string;
  costTotalRateCell?: string;
  addedValueCell?: string;
  addedValueRateCell?: string;
}

export interface CostSheetLayoutMeta {
  sheetName: string;
  projectTitleInSheet: string;
  locationInSheet: string;
  clientInSheet: string;
  periodInSheet: string;
  periodCell?: string;
  headerRowNumber: number;
  dataStartRowNumber: number;
  existingDetailRowNumbers: number[];
  colMap: {
    date?: number;
    category?: number;
    supplier?: number;
    description?: number;
    quantity?: number;
    unitPrice?: number;
    amount?: number;
  };
  initialContractCell?: string;
  changeAmountCell?: string;
  fixedMemoCell?: string;
  summaryCells?: CostSummaryCells;
}

export interface ParsedCostSheet {
  sheetName: string;
  meta: CostSheetLayoutMeta;
  periodStart?: string;
  periodEnd?: string;
  initialContractExcl: number;
  changeAmountExcl: number;
  fixedCostMemo: string;
  items: CostLineItem[];
}

export interface SheetMatchCandidate {
  sheetName: string;
  score: number;
  reason: string;
}

export type ProjectColumnKey =
  | 'contractRole'
  | 'workType'
  | 'sector'
  | 'client'
  | 'projectName'
  | 'location'
  | 'contractAmountTaxIncl'
  | 'contractAmountTaxExclThousands'
  | 'paymentChecked'
  | 'invoiceDate'
  | 'paymentDate'
  | 'startDate'
  | 'startStatus'
  | 'completionDate'
  | 'completionStatus'
  | 'notes';

export interface ProjectFieldSpec {
  key: ProjectColumnKey;
  label: string;
  defaultColumn: string;
  type: 'text' | 'number' | 'date' | 'boolean';
  required?: boolean;
}

export const PROJECT_FIELD_SPECS: ProjectFieldSpec[] = [
  {key: 'contractRole', label: '元請or下請', defaultColumn: 'A', type: 'text'},
  {key: 'workType', label: '工種', defaultColumn: 'B', type: 'text'},
  {key: 'sector', label: '公共or民間', defaultColumn: 'C', type: 'text'},
  {key: 'client', label: '発注者', defaultColumn: 'D', type: 'text'},
  {key: 'projectName', label: '工事名', defaultColumn: 'E', type: 'text', required: true},
  {key: 'location', label: '工事場所', defaultColumn: 'F', type: 'text'},
  {key: 'contractAmountTaxIncl', label: '請負金額（税込）', defaultColumn: 'G', type: 'number'},
  {key: 'contractAmountTaxExclThousands', label: '請負金額（税抜・千円）', defaultColumn: 'H', type: 'number'},
  {key: 'paymentChecked', label: '入金確認', defaultColumn: 'I', type: 'boolean'},
  {key: 'invoiceDate', label: '請求日', defaultColumn: 'J', type: 'date'},
  {key: 'paymentDate', label: '入金日', defaultColumn: 'K', type: 'date'},
  {key: 'startDate', label: '着工日', defaultColumn: 'L', type: 'date'},
  {key: 'startStatus', label: '着工状態', defaultColumn: 'M', type: 'text'},
  {key: 'completionDate', label: '完成日', defaultColumn: 'N', type: 'date'},
  {key: 'completionStatus', label: '完成状態', defaultColumn: 'O', type: 'text'},
  {key: 'notes', label: '備考', defaultColumn: 'P', type: 'text'},
];

export interface ProjectListMapping {
  sheetName: string;
  titleRow: number;
  headerRow: number;
  subHeaderRow: number;
  dataStartRow: number;
  columns: Record<ProjectColumnKey, string>;
}

export const DEFAULT_PROJECT_LIST_MAPPING: ProjectListMapping = {
  sheetName: '工事一覧表',
  titleRow: 1,
  headerRow: 2,
  subHeaderRow: 3,
  dataStartRow: 4,
  columns: {
    contractRole: 'A',
    workType: 'B',
    sector: 'C',
    client: 'D',
    projectName: 'E',
    location: 'F',
    contractAmountTaxIncl: 'G',
    contractAmountTaxExclThousands: 'H',
    paymentChecked: 'I',
    invoiceDate: 'J',
    paymentDate: 'K',
    startDate: 'L',
    startStatus: 'M',
    completionDate: 'N',
    completionStatus: 'O',
    notes: 'P',
  },
};

export interface DropdownMasters {
  contractRoles: string[];
  workTypes: string[];
  sectors: string[];
  costCategories: string[];
}

export const DEFAULT_DROPDOWN_MASTERS: DropdownMasters = {
  contractRoles: ['元請', '下請'],
  workTypes: [
    '土木工事',
    '建築工事',
    '舗装工事',
    '管工事',
    '電気工事',
    '塗装工事',
    '防水工事',
    '解体工事',
    '外構工事',
  ],
  sectors: ['公共', '民間'],
  costCategories: ['材料費', '外注費', '経費'],
};

export interface HeaderColumnInfo {
  colNumber: number;
  colLetter: string;
  label: string;
}

export interface WorkbookState {
  workbook: ExcelJS.Workbook | null;
  fileName: string;
  fileHandle: FileSystemFileHandle | null;
  sheetNames: string[];
  isSample: boolean;
  existingRowNumbers: number[];
}

export interface CostWorkbookState {
  workbook: ExcelJS.Workbook | null;
  fileName: string;
  fileHandle: FileSystemFileHandle | null;
  sheetNames: string[];
  parsedSheets: Record<string, ParsedCostSheet>;
  isSample: boolean;
}

export type SortDirection = 'asc' | 'desc';

export interface SortCriterion {
  key: string;
  direction: SortDirection;
}

export type PrintTarget =
  | {type: 'project-list'}
  | {type: 'cost-ledger'; projectId: string};
