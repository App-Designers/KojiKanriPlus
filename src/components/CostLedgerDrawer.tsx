import {
  Download,
  Edit3,
  FilePlus2,
  FileSpreadsheet,
  Link2,
  Plus,
  Printer,
  RefreshCw,
  Save,
  Trash2,
  X,
} from 'lucide-react';
import React, {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {suggestCostSheetMatches} from '../services/excelEngine';
import type {
  ConstructionProject,
  CostLedgerData,
  CostLineItem,
  CostWorkbookState,
  DropdownMasters,
  SortDirection,
} from '../types/ledger';
import {
  calcTaxExclYenFromProject,
  createRowKey,
  formatCurrency,
  formatPercent,
} from '../utils/format';
import {
  loadCostLedgerPanelPrefs,
  saveCostLedgerPanelPrefs,
} from '../utils/storage';
import {SortHeaderLabel} from './SortHeaderLabel';
import {ToggleArrow} from './ToggleArrow';

type CostSortKey =
  | 'date'
  | 'category'
  | 'supplier'
  | 'description'
  | 'quantity'
  | 'unitPrice'
  | 'amount';

function compareCostLineItems(
  a: CostLineItem,
  b: CostLineItem,
  key: CostSortKey,
): number {
  if (key === 'quantity' || key === 'unitPrice' || key === 'amount') {
    const va = a[key];
    const vb = b[key];
    const aEmpty = va === '' || va === undefined || va === null;
    const bEmpty = vb === '' || vb === undefined || vb === null;
    if (aEmpty && !bEmpty) return 1;
    if (!aEmpty && bEmpty) return -1;
    if (aEmpty && bEmpty) return 0;
    return Number(va) - Number(vb);
  }
  const sa = String(a[key] ?? '');
  const sb = String(b[key] ?? '');
  if (!sa && sb) return 1;
  if (sa && !sb) return -1;
  return sa.localeCompare(sb, 'ja');
}

interface CostLedgerDrawerProps {
  project: ConstructionProject | null;
  ledger: CostLedgerData | undefined;
  linkedSheetName: string | undefined;
  costWbState: CostWorkbookState;
  dirtyCostWorkbook: boolean;
  masters: DropdownMasters;
  canGoBack: boolean;
  canGoForward: boolean;
  onGoBack: () => void;
  onGoForward: () => void;
  onSelectCostSheet: (project: ConstructionProject, sheetName: string) => void;
  onReloadFromLinkedSheet: (
    project: ConstructionProject,
    sheetName: string,
  ) => void;
  onCreateNewCostSheet: (
    project: ConstructionProject,
    newSheetName: string,
  ) => void;
  onUpdateLedger: (projectKey: string, next: CostLedgerData) => void;
  onSaveCostWorkbook: () => void;
  onSaveCostWorkbookAs?: () => void;
  onEditProject: (project: ConstructionProject) => void;
  onExportSingleExcel: (project: ConstructionProject) => void;
  onPrintCostLedger: (project: ConstructionProject) => void;
  onClose: () => void;
}

export const CostLedgerDrawer: React.FC<CostLedgerDrawerProps> = ({
  project,
  ledger,
  linkedSheetName,
  costWbState,
  dirtyCostWorkbook,
  masters,
  canGoBack,
  canGoForward,
  onGoBack,
  onGoForward,
  onSelectCostSheet,
  onReloadFromLinkedSheet,
  onCreateNewCostSheet,
  onUpdateLedger,
  onSaveCostWorkbook,
  onSaveCostWorkbookAs,
  onEditProject,
  onExportSingleExcel,
  onPrintCostLedger,
  onClose,
}) => {
  const defaultInitialExcl = project
    ? calcTaxExclYenFromProject(
        project.contractAmountTaxIncl,
        project.contractAmountTaxExclThousands,
      )
    : 0;

  const activeLedger: CostLedgerData = useMemo(() => {
    if (ledger) return ledger;
    return {
      projectKey: project?.id ?? '',
      sheetName: linkedSheetName,
      periodStart: project?.startDate ?? '',
      periodEnd: project?.completionDate ?? '',
      initialContractExcl: defaultInitialExcl,
      changeAmountExcl: 0,
      fixedCostMemo: '',
      items: [],
      updatedAt: new Date().toISOString().slice(0, 10),
    };
  }, [ledger, project, linkedSheetName, defaultInitialExcl]);

  // New line item form state
  const [newDate, setNewDate] = useState(() =>
    new Date().toISOString().slice(0, 10),
  );
  const [newCategory, setNewCategory] = useState(
    masters.costCategories[0] || '材料費',
  );
  const [newSupplier, setNewSupplier] = useState('');
  const [newDescription, setNewDescription] = useState('');
  const [newQuantity, setNewQuantity] = useState('1');
  const [newUnitPrice, setNewUnitPrice] = useState('');
  const [newAmount, setNewAmount] = useState('');
  const [newManualAmount, setNewManualAmount] = useState(false);

  const [editingRowId, setEditingRowId] = useState<string | null>(null);
  const [showNewSheetInput, setShowNewSheetInput] = useState(false);
  const [newSheetNameInput, setNewSheetNameInput] = useState('');
  const [panelPrefs, setPanelPrefs] = useState(() =>
    loadCostLedgerPanelPrefs(),
  );
  const infoExpanded = panelPrefs.infoExpanded;
  const summaryExpanded = panelPrefs.summaryExpanded;

  const toggleInfoExpanded = () => {
    setPanelPrefs((prev) => {
      const next = {...prev, infoExpanded: !prev.infoExpanded};
      saveCostLedgerPanelPrefs(next);
      return next;
    });
  };

  const toggleSummaryExpanded = () => {
    setPanelPrefs((prev) => {
      const next = {...prev, summaryExpanded: !prev.summaryExpanded};
      saveCostLedgerPanelPrefs(next);
      return next;
    });
  };

  const setAllPanelsExpanded = (expanded: boolean) => {
    const next = {infoExpanded: expanded, summaryExpanded: expanded};
    setPanelPrefs(next);
    saveCostLedgerPanelPrefs(next);
  };

  const [costSort, setCostSort] = useState<{
    key: CostSortKey;
    direction: SortDirection;
  } | null>(null);

  const topScrollRef = useRef<HTMLDivElement>(null);
  const tableScrollRef = useRef<HTMLDivElement>(null);
  const tableRef = useRef<HTMLTableElement>(null);
  const syncLockRef = useRef<'top' | 'body' | null>(null);

  const [scrollMetrics, setScrollMetrics] = useState<{
    tableWidth: number;
    hasHorizontalOverflow: boolean;
    verticalBarWidth: number;
  }>({
    tableWidth: 0,
    hasHorizontalOverflow: false,
    verticalBarWidth: 0,
  });

  useEffect(() => {
    setEditingRowId(null);
    setShowNewSheetInput(false);
    setCostSort(null);
    setNewSheetNameInput(
      project
        ? project.projectName.replace(/[\\/*?:[\]]/g, '').slice(0, 20)
        : '',
    );
    setNewDate(new Date().toISOString().slice(0, 10));
    setNewCategory(masters.costCategories[0] || '材料費');
    setNewSupplier('');
    setNewDescription('');
    setNewQuantity('1');
    setNewUnitPrice('');
    setNewAmount('');
    setNewManualAmount(false);
  }, [project?.id, project?.projectName, masters.costCategories]);

  // Fuzzy sheet candidates from loaded 工事原価台帳 Excel
  const candidates = useMemo(() => {
    if (!project) return [];
    return suggestCostSheetMatches(project, costWbState.parsedSheets);
  }, [project, costWbState.parsedSheets]);

  const sortedItems = useMemo(() => {
    if (!costSort) return activeLedger.items;
    return [...activeLedger.items].sort((a, b) => {
      const cmp = compareCostLineItems(a, b, costSort.key);
      if (cmp !== 0) {
        return costSort.direction === 'asc' ? cmp : -cmp;
      }
      return 0;
    });
  }, [activeLedger.items, costSort]);

  const measureScrollMetrics = useCallback(() => {
    const bodyEl = tableScrollRef.current;
    const tblEl = tableRef.current;
    if (!bodyEl || !tblEl) return;

    const tableWidth = tblEl.scrollWidth;
    const clientW = bodyEl.clientWidth;
    const verticalBarWidth = Math.max(0, bodyEl.offsetWidth - clientW);
    const hasHorizontalOverflow = tableWidth > clientW + 1;

    setScrollMetrics((prev) => {
      if (
        prev.tableWidth === tableWidth &&
        prev.hasHorizontalOverflow === hasHorizontalOverflow &&
        prev.verticalBarWidth === verticalBarWidth
      ) {
        return prev;
      }
      return {tableWidth, hasHorizontalOverflow, verticalBarWidth};
    });

    if (topScrollRef.current && syncLockRef.current !== 'top') {
      topScrollRef.current.scrollLeft = bodyEl.scrollLeft;
    }
  }, []);

  useEffect(() => {
    if (!project) return;
    measureScrollMetrics();
    const bodyEl = tableScrollRef.current;
    const tblEl = tableRef.current;
    if (!bodyEl || !tblEl) return;

    const ro = new ResizeObserver(() => {
      measureScrollMetrics();
    });
    ro.observe(bodyEl);
    ro.observe(tblEl);
    window.addEventListener('resize', measureScrollMetrics);
    return () => {
      ro.disconnect();
      window.removeEventListener('resize', measureScrollMetrics);
    };
  }, [
    project,
    measureScrollMetrics,
    sortedItems,
    infoExpanded,
    summaryExpanded,
  ]);

  const handleTopScroll = () => {
    if (syncLockRef.current === 'body') return;
    const topEl = topScrollRef.current;
    const bodyEl = tableScrollRef.current;
    if (!topEl || !bodyEl) return;
    syncLockRef.current = 'top';
    bodyEl.scrollLeft = topEl.scrollLeft;
    requestAnimationFrame(() => {
      if (syncLockRef.current === 'top') syncLockRef.current = null;
    });
  };

  const handleBodyScroll = () => {
    if (syncLockRef.current === 'top') return;
    const topEl = topScrollRef.current;
    const bodyEl = tableScrollRef.current;
    if (!topEl || !bodyEl) return;
    syncLockRef.current = 'body';
    topEl.scrollLeft = bodyEl.scrollLeft;
    requestAnimationFrame(() => {
      if (syncLockRef.current === 'body') syncLockRef.current = null;
    });
  };

  const handleToggleCostSort = (key: CostSortKey) => {
    setCostSort((prev) => {
      if (prev && prev.key === key) {
        const firstDir: SortDirection = key === 'amount' ? 'desc' : 'asc';
        if (prev.direction === firstDir) {
          return {key, direction: firstDir === 'asc' ? 'desc' : 'asc'};
        }
        return null;
      }
      return {key, direction: key === 'amount' ? 'desc' : 'asc'};
    });
  };

  const getCostSortDir = (key: CostSortKey): SortDirection | null =>
    costSort?.key === key ? costSort.direction : null;

  const getCostAriaSort = (
    key: CostSortKey,
  ): 'ascending' | 'descending' | 'none' => {
    const d = getCostSortDir(key);
    if (d === 'asc') return 'ascending';
    if (d === 'desc') return 'descending';
    return 'none';
  };

  // Summary calculations (always before early return!)
  const summary = useMemo(() => {
    let material = 0;
    let outsource = 0;
    let expense = 0;
    let other = 0;
    for (const item of activeLedger.items) {
      const amt = Number(item.amount) || 0;
      if (item.category === '材料費') material += amt;
      else if (item.category === '外注費') outsource += amt;
      else if (item.category === '経費') expense += amt;
      else other += amt;
    }
    const costTotal = material + outsource + expense + other;
    const totalContractExcl =
      (Number(activeLedger.initialContractExcl) || 0) +
      (Number(activeLedger.changeAmountExcl) || 0);
    const addedValue = totalContractExcl - costTotal;
    const addedValueRate =
      totalContractExcl > 0 ? (addedValue / totalContractExcl) * 100 : 0;

    return {
      material,
      outsource,
      expense: expense + other,
      costTotal,
      totalContractExcl,
      addedValue,
      addedValueRate,
    };
  }, [activeLedger]);

  if (!project) return null;

  const commitLedger = (partial: Partial<CostLedgerData>) => {
    const next: CostLedgerData = {
      ...activeLedger,
      ...partial,
      projectKey: project.id,
      sheetName: partial.sheetName ?? linkedSheetName,
      updatedAt: new Date().toISOString().slice(0, 10),
    };
    onUpdateLedger(project.id, next);
  };

  const recalcNewAmount = (qStr: string, uStr: string, isManual: boolean) => {
    if (isManual) return;
    const q = Number(qStr);
    const u = Number(uStr.replace(/[,\s¥￥]/g, ''));
    if (
      Number.isFinite(q) &&
      Number.isFinite(u) &&
      qStr !== '' &&
      uStr !== ''
    ) {
      setNewAmount(String(Math.round(q * u)));
    } else if (uStr === '' && qStr === '') {
      setNewAmount('');
    }
  };

  const handleAddLineItem = (e: React.FormEvent) => {
    e.preventDefault();
    const q = newQuantity.trim() === '' ? '' : Number(newQuantity);
    const u =
      newUnitPrice.trim() === ''
        ? ''
        : Number(newUnitPrice.replace(/[,\s¥￥]/g, ''));
    const parsedAmt = Number(newAmount.replace(/[,\s¥￥]/g, '') || 0);
    const finalAmt =
      !newManualAmount && typeof q === 'number' && typeof u === 'number'
        ? Math.round(q * u)
        : Math.round(Number.isFinite(parsedAmt) ? parsedAmt : 0);

    const newItem: CostLineItem = {
      id: createRowKey(),
      date: newDate,
      category: newCategory || '経費',
      supplier: newSupplier.trim(),
      description: newDescription.trim(),
      quantity: typeof q === 'number' && Number.isFinite(q) ? q : '',
      unitPrice: typeof u === 'number' && Number.isFinite(u) ? u : '',
      amount: finalAmt,
      manualAmountOverride: newManualAmount,
    };

    commitLedger({items: [...activeLedger.items, newItem]});
    setNewSupplier('');
    setNewDescription('');
    setNewQuantity('1');
    setNewUnitPrice('');
    setNewAmount('');
    setNewManualAmount(false);
  };

  const handleUpdateLineItem = (
    itemId: string,
    patch: Partial<CostLineItem>,
  ) => {
    const nextItems = activeLedger.items.map((it) => {
      if (it.id !== itemId) return it;
      const merged = {...it, ...patch};
      if (
        !merged.manualAmountOverride &&
        ('quantity' in patch || 'unitPrice' in patch)
      ) {
        const q = Number(merged.quantity);
        const u = Number(merged.unitPrice);
        if (
          merged.quantity !== '' &&
          merged.unitPrice !== '' &&
          Number.isFinite(q) &&
          Number.isFinite(u)
        ) {
          merged.amount = Math.round(q * u);
        }
      }
      return merged;
    });
    commitLedger({items: nextItems});
  };

  const handleDeleteLineItem = (itemId: string) => {
    commitLedger({
      items: activeLedger.items.filter((it) => it.id !== itemId),
    });
  };

  const isNegative = summary.addedValue < 0;
  const parsedLinkedSheet = linkedSheetName
    ? costWbState.parsedSheets[linkedSheetName]
    : undefined;
  const candidateNames = new Set(candidates.map((c) => c.sheetName));
  const otherSheetNames = costWbState.sheetNames.filter(
    (s) => !candidateNames.has(s),
  );

  return (
    <div
      className="fixed inset-0 z-40 flex justify-end bg-slate-900/40"
      role="dialog"
      aria-modal="true"
    >
      <div
        className="flex h-full w-full max-w-6xl box-border overflow-x-hidden flex-col border-l border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Top Bar */}
        <div className="shrink-0 flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50 px-6 py-3.5">
          <div className="flex flex-1 min-w-0 items-center gap-3">
            <div className="inline-flex items-center rounded-md border border-slate-300 bg-white overflow-hidden shrink-0">
              <button
                type="button"
                onClick={onGoBack}
                disabled={!canGoBack}
                aria-label="戻る"
                title="戻る（前の画面へ）"
                className="px-2.5 py-1 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer border-r border-slate-200"
              >
                ←
              </button>
              <button
                type="button"
                onClick={onGoForward}
                disabled={!canGoForward}
                aria-label="進む"
                title="進む（次の画面へ）"
                className="px-2.5 py-1 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer"
              >
                →
              </button>
            </div>
            <div className="min-w-0 flex-1">
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500">
                <span className="font-semibold text-[#0F2942]">工事管理＋</span>
                <span aria-hidden="true">·</span>
                <span>工事原価台帳</span>
                <span aria-hidden="true">·</span>
                <span>{project.contractRole}</span>
                {project.workType && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span>{project.workType}</span>
                  </>
                )}
                {project.sector && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span>{project.sector}</span>
                  </>
                )}
              </div>
              <h2 className="mt-0.5 text-base font-bold text-slate-900 break-words">
                {project.projectName}
              </h2>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {costWbState.workbook && (
              <>
                <button
                  type="button"
                  onClick={onSaveCostWorkbook}
                  title={
                    costWbState.fileHandle
                      ? `「${costWbState.fileName}」へ上書き保存 (Ctrl+S / Cmd+S)`
                      : '保存（未連携のため保存先を指定して保存） (Ctrl+S / Cmd+S)'
                  }
                  className={`inline-flex items-center gap-1.5 rounded-md px-3.5 py-1.5 text-xs font-medium text-white cursor-pointer whitespace-nowrap ${
                    dirtyCostWorkbook
                      ? 'bg-amber-700 hover:bg-amber-800'
                      : 'bg-[#0F2942] hover:bg-slate-800'
                  }`}
                >
                  <Save className="h-3.5 w-3.5" />
                  <span>
                    {costWbState.fileHandle ? '上書き保存' : '保存'}
                  </span>
                </button>
                {onSaveCostWorkbookAs && (
                  <button
                    type="button"
                    onClick={onSaveCostWorkbookAs}
                    title="名前を付けて保存：新規ファイル作成または別ファイルへ上書き (Ctrl+Shift+S / Cmd+Shift+S)"
                    className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                  >
                    <span>名前を付けて保存</span>
                  </button>
                )}
              </>
            )}
            <button
              type="button"
              onClick={() => onPrintCostLedger(project)}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-700 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-800 cursor-pointer whitespace-nowrap"
            >
              <Printer className="h-3.5 w-3.5" />
              <span>A4印刷/PDF</span>
            </button>
            <button
              type="button"
              onClick={() => onExportSingleExcel(project)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              <span>単体Excel出力</span>
            </button>
            <button
              type="button"
              onClick={() => onEditProject(project)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              <Edit3 className="h-3.5 w-3.5" />
              <span>工事編集</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-md p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
              aria-label="閉じる"
            >
              <X className="h-5 w-5" />
            </button>
          </div>
        </div>

        {/* Cost Ledger Sheet Linking Bar */}
        <div className="shrink-0 border-b border-slate-200 bg-slate-100/70 px-6 py-3 space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-3 min-w-0">
            <div className="flex flex-wrap items-center gap-2.5 min-w-0">
              <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800 shrink-0">
                <Link2 className="h-4 w-4 text-blue-700" />
                <span>原価台帳Excel シート選択:</span>
              </div>

              <select
                value={linkedSheetName || ''}
                onChange={(e) => onSelectCostSheet(project, e.target.value)}
                disabled={costWbState.sheetNames.length === 0}
                className="min-w-[220px] max-w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-900 focus:border-blue-600 focus:outline-none disabled:bg-slate-200"
              >
                <option value="">
                  {costWbState.sheetNames.length > 0
                    ? '（シート未紐づけ — 画面上で新規明細を作成）'
                    : '（原価台帳Excel未読込）'}
                </option>
                {candidates.length > 0 && (
                  <optgroup label="★ 工事名からの推定候補">
                    {candidates.map((cand) => (
                      <option key={cand.sheetName} value={cand.sheetName}>
                        ★ {cand.sheetName}（{cand.reason}）
                      </option>
                    ))}
                  </optgroup>
                )}
                {otherSheetNames.length > 0 && (
                  <optgroup label="ブック内の全シート">
                    {otherSheetNames.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </optgroup>
                )}
              </select>

              {linkedSheetName && parsedLinkedSheet && (
                <button
                  type="button"
                  onClick={() =>
                    onReloadFromLinkedSheet(project, linkedSheetName)
                  }
                  className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                  title="選択シートのExcel元データで再読込"
                >
                  <RefreshCw className="h-3 w-3" />
                  <span>シート値で再読込</span>
                </button>
              )}
            </div>

            {costWbState.workbook && (
              <button
                type="button"
                onClick={() => setShowNewSheetInput((v) => !v)}
                className="inline-flex items-center gap-1 rounded border border-blue-300 bg-white px-2.5 py-1.5 text-xs font-medium text-blue-700 hover:bg-blue-50 cursor-pointer whitespace-nowrap"
              >
                <FilePlus2 className="h-3.5 w-3.5" />
                <span>新規シートをブックに追加</span>
              </button>
            )}
          </div>

          {/* Quick Candidate Buttons when unlinked */}
          {!linkedSheetName && candidates.length > 0 && (
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span className="text-slate-600">候補が見つかりました:</span>
              {candidates.slice(0, 3).map((cand) => (
                <button
                  key={cand.sheetName}
                  type="button"
                  onClick={() => onSelectCostSheet(project, cand.sheetName)}
                  className="inline-flex items-center gap-1 rounded border border-blue-300 bg-blue-50 px-2.5 py-1 text-xs font-medium text-blue-800 hover:bg-blue-100 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3 w-3" />
                  <span>
                    「{cand.sheetName}」を紐づける（{cand.reason}）
                  </span>
                </button>
              ))}
            </div>
          )}

          {/* Create New Sheet Inline Bar */}
          {showNewSheetInput && (
            <div className="flex flex-wrap items-center gap-2 rounded-md border border-blue-200 bg-white p-2.5 text-xs">
              <span className="font-medium text-slate-700">
                作成するシート名:
              </span>
              <input
                type="text"
                value={newSheetNameInput}
                onChange={(e) => setNewSheetNameInput(e.target.value)}
                placeholder="例: 大和町倉庫外構"
                maxLength={31}
                className="w-60 rounded border border-slate-300 px-2.5 py-1 text-xs"
              />
              <button
                type="button"
                onClick={() => {
                  const clean = newSheetNameInput.trim();
                  if (!clean) return;
                  onCreateNewCostSheet(project, clean);
                  setShowNewSheetInput(false);
                }}
                className="rounded bg-blue-700 px-3 py-1 text-xs font-medium text-white hover:bg-blue-800 cursor-pointer"
              >
                作成して紐づける
              </button>
              <button
                type="button"
                onClick={() => setShowNewSheetInput(false)}
                className="rounded border border-slate-300 px-2.5 py-1 text-xs text-slate-600 hover:bg-slate-50 cursor-pointer"
              >
                キャンセル
              </button>
            </div>
          )}

          {linkedSheetName && parsedLinkedSheet?.meta.projectTitleInSheet && (
            <div className="text-[11px] text-slate-600">
              紐づけ中のシート: <strong>{linkedSheetName}</strong> · シート内工事名:{' '}
              {parsedLinkedSheet.meta.projectTitleInSheet}
              {parsedLinkedSheet.meta.clientInSheet
                ? ` · 発注者: ${parsedLinkedSheet.meta.clientInSheet}`
                : ''}
            </div>
          )}
        </div>

        {/* Drawer Body (Upper cards collapsible vertically; horizontal width stays strictly fixed) */}
        <div className="flex-1 min-h-0 min-w-0 flex flex-col overflow-y-auto overflow-x-hidden lg:overflow-hidden px-5 py-4 gap-3.5">
          {/* Header + Top-Right Summary Layout (Fixed 2 equal minmax(0, 1fr) columns) */}
          <div className="shrink-0 w-full min-w-0 grid grid-cols-1 gap-3 lg:grid-cols-2 items-start">
            {/* Left: Project & Contract Amounts (税抜) */}
            <div className="w-full min-w-0 rounded-lg border border-slate-200 bg-white overflow-hidden">
              <button
                type="button"
                onClick={toggleInfoExpanded}
                aria-expanded={infoExpanded}
                className={`w-full min-w-0 flex items-center justify-between gap-2 bg-slate-50 hover:bg-slate-100 px-3.5 py-2 text-left cursor-pointer transition-colors ${
                  infoExpanded ? 'border-b border-slate-200' : ''
                }`}
              >
                <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-800 whitespace-nowrap shrink-0">
                  <ToggleArrow expanded={infoExpanded} />
                  <span>工事基本情報・請負金額（税抜）</span>
                </span>
                {infoExpanded ? (
                  <span className="text-[11px] font-normal text-slate-500 whitespace-nowrap shrink-0">
                    クリックで格納
                  </span>
                ) : (
                  <span className="min-w-0 text-xs font-mono-tabular font-semibold text-slate-900 whitespace-nowrap truncate">
                    <span className="text-[11px] font-normal text-slate-500 mr-1.5">
                      合計請負(税抜):
                    </span>
                    {formatCurrency(summary.totalContractExcl)}
                  </span>
                )}
              </button>
              {infoExpanded && (
                <dl className="divide-y divide-slate-200 text-xs">
                  <div className="grid grid-cols-3 gap-2 px-4 py-1.5 min-w-0">
                    <dt className="font-medium text-slate-500">工事名</dt>
                    <dd className="col-span-2 min-w-0 font-semibold text-slate-900 break-words">
                      {project.projectName}
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 px-4 py-1.5 min-w-0">
                    <dt className="font-medium text-slate-500">工事場所</dt>
                    <dd className="col-span-2 min-w-0 text-slate-800 break-words">
                      {project.location || '—'}
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 px-4 py-1.5 min-w-0">
                    <dt className="font-medium text-slate-500">発注者</dt>
                    <dd className="col-span-2 min-w-0 text-slate-800 break-words">
                      {project.client || '—'}
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 items-start px-4 py-1.5 min-w-0">
                    <dt className="font-medium text-slate-500 pt-1">
                      工期（自〜至）
                    </dt>
                    <dd className="col-span-2 min-w-0 space-y-1">
                      {(() => {
                        const periodStartVal =
                          activeLedger.periodStart ?? project.startDate ?? '';
                        const periodEndVal =
                          activeLedger.periodEnd ?? project.completionDate ?? '';
                        const hasReversePeriod = Boolean(
                          periodStartVal &&
                            periodEndVal &&
                            periodEndVal < periodStartVal,
                        );
                        return (
                          <>
                            <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                              <input
                                type="date"
                                aria-label="工期 開始日（自）"
                                value={periodStartVal}
                                onChange={(e) =>
                                  commitLedger({
                                    periodStart: e.target.value,
                                    periodEnd: periodEndVal,
                                  })
                                }
                                className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-2 py-1 text-xs font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
                              />
                              <span className="text-slate-400 shrink-0">〜</span>
                              <input
                                type="date"
                                aria-label="工期 終了日（至）"
                                value={periodEndVal}
                                onChange={(e) =>
                                  commitLedger({
                                    periodStart: periodStartVal,
                                    periodEnd: e.target.value,
                                  })
                                }
                                className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-2 py-1 text-xs font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
                              />
                              {(periodStartVal || periodEndVal) && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    commitLedger({
                                      periodStart: '',
                                      periodEnd: '',
                                    })
                                  }
                                  title="工期の日付をクリア"
                                  className="rounded border border-slate-200 bg-slate-50 px-1.5 py-1 text-[11px] text-slate-500 hover:bg-slate-100 hover:text-slate-800 cursor-pointer shrink-0"
                                >
                                  クリア
                                </button>
                              )}
                            </div>
                            {hasReversePeriod && (
                              <p className="text-[11px] font-medium text-amber-700">
                                ※ 終了日が開始日より前の日付になっています（保存は可能です）
                              </p>
                            )}
                          </>
                        );
                      })()}
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 items-center px-4 py-1.5 bg-slate-50/40 min-w-0">
                    <dt className="font-medium text-slate-600">
                      当初請負額（税抜）
                    </dt>
                    <dd className="col-span-2 min-w-0 flex items-center justify-end gap-2">
                      <input
                        type="number"
                        value={activeLedger.initialContractExcl}
                        onChange={(e) =>
                          commitLedger({
                            initialContractExcl: Number(e.target.value) || 0,
                          })
                        }
                        className="w-40 max-w-full min-w-0 rounded border border-slate-300 bg-white px-2.5 py-1 text-right text-xs font-mono-tabular text-slate-900"
                      />
                      <span className="text-slate-500 shrink-0">円</span>
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 items-center px-4 py-1.5 bg-slate-50/40 min-w-0">
                    <dt className="font-medium text-slate-600">
                      増減額（税抜）
                    </dt>
                    <dd className="col-span-2 min-w-0 flex items-center justify-end gap-2">
                      <input
                        type="number"
                        value={activeLedger.changeAmountExcl}
                        onChange={(e) =>
                          commitLedger({
                            changeAmountExcl: Number(e.target.value) || 0,
                          })
                        }
                        className="w-40 max-w-full min-w-0 rounded border border-slate-300 bg-white px-2.5 py-1 text-right text-xs font-mono-tabular text-slate-900"
                      />
                      <span className="text-slate-500 shrink-0">円</span>
                    </dd>
                  </div>
                  <div className="grid grid-cols-3 gap-2 items-center px-4 py-2 bg-slate-50 min-w-0">
                    <dt className="font-semibold text-slate-800">
                      合計請負額（税抜）
                    </dt>
                    <dd className="col-span-2 min-w-0 text-right text-sm font-bold font-mono-tabular text-slate-900">
                      {formatCurrency(summary.totalContractExcl)}
                    </dd>
                  </div>
                </dl>
              )}
            </div>

            {/* Right: Cost Category Summary + Fixed Cost Memo */}
            <div className="w-full min-w-0 rounded-lg border border-slate-200 bg-white overflow-hidden">
              <button
                type="button"
                onClick={toggleSummaryExpanded}
                aria-expanded={summaryExpanded}
                className={`w-full min-w-0 flex items-center justify-between gap-2 bg-slate-50 hover:bg-slate-100 px-3.5 py-2 text-left cursor-pointer transition-colors ${
                  summaryExpanded ? 'border-b border-slate-200' : ''
                }`}
              >
                <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-800 whitespace-nowrap shrink-0">
                  <ToggleArrow expanded={summaryExpanded} />
                  <span>原価集計サマリー</span>
                </span>
                {summaryExpanded ? (
                  <span className="text-[11px] font-normal text-slate-500 whitespace-nowrap shrink-0">
                    クリックで格納
                  </span>
                ) : (
                  <span className="min-w-0 flex items-center justify-end gap-2 text-xs font-mono-tabular whitespace-nowrap truncate">
                    <span className="text-slate-700 truncate">
                      <span className="text-[11px] text-slate-500 mr-1">
                        原価合計:
                      </span>
                      <strong className="font-semibold text-slate-900">
                        {formatCurrency(summary.costTotal)}
                      </strong>
                    </span>
                    <span aria-hidden="true" className="text-slate-300 shrink-0">
                      ·
                    </span>
                    <span
                      className={`truncate ${
                        isNegative
                          ? 'font-bold text-red-600'
                          : 'font-bold text-emerald-700'
                      }`}
                    >
                      <span className="text-[11px] font-medium mr-1">
                        付加価値:
                      </span>
                      {formatCurrency(summary.addedValue)}（
                      {formatPercent(summary.addedValueRate)}）
                    </span>
                  </span>
                )}
              </button>
              {summaryExpanded && (
                <div className="min-w-0">
                  <dl className="divide-y divide-slate-200 text-xs">
                    <div className="flex items-center justify-between gap-2 px-4 py-1.5 min-w-0">
                      <dt className="text-slate-600 shrink-0">材料費</dt>
                      <dd className="min-w-0 font-mono-tabular font-medium text-slate-900 truncate">
                        {formatCurrency(summary.material)}
                      </dd>
                    </div>
                    <div className="flex items-center justify-between gap-2 px-4 py-1.5 min-w-0">
                      <dt className="text-slate-600 shrink-0">外注費</dt>
                      <dd className="min-w-0 font-mono-tabular font-medium text-slate-900 truncate">
                        {formatCurrency(summary.outsource)}
                      </dd>
                    </div>
                    <div className="flex items-center justify-between gap-2 px-4 py-1.5 min-w-0">
                      <dt className="text-slate-600 shrink-0">経費</dt>
                      <dd className="min-w-0 font-mono-tabular font-medium text-slate-900 truncate">
                        {formatCurrency(summary.expense)}
                      </dd>
                    </div>
                    <div className="flex items-center justify-between gap-2 px-4 py-1.5 bg-slate-50 min-w-0">
                      <dt className="font-semibold text-slate-800 shrink-0">
                        原価合計
                      </dt>
                      <dd className="min-w-0 font-mono-tabular font-semibold text-slate-900 truncate">
                        {formatCurrency(summary.costTotal)}
                      </dd>
                    </div>
                    <div
                      className={`flex items-center justify-between gap-2 px-4 py-2 min-w-0 ${
                        isNegative ? 'bg-red-50' : 'bg-emerald-50/50'
                      }`}
                    >
                      <dt
                        className={`font-semibold shrink-0 ${
                          isNegative ? 'text-red-700' : 'text-emerald-800'
                        }`}
                      >
                        付加価値（粗利）
                      </dt>
                      <dd
                        className={`min-w-0 text-sm font-bold font-mono-tabular truncate ${
                          isNegative ? 'text-red-600' : 'text-emerald-700'
                        }`}
                      >
                        {formatCurrency(summary.addedValue)}（
                        {formatPercent(summary.addedValueRate)}）
                      </dd>
                    </div>
                  </dl>
                  <div className="border-t border-slate-200 p-2.5 min-w-0">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      固定費メモ欄
                    </label>
                    <textarea
                      rows={2}
                      value={activeLedger.fixedCostMemo}
                      onChange={(e) =>
                        commitLedger({fixedCostMemo: e.target.value})
                      }
                      placeholder="固定費や設計変更・請求注意点などを記入..."
                      className="w-full min-w-0 rounded border border-slate-300 px-2.5 py-1 text-xs text-slate-900 focus:border-blue-600 focus:outline-none"
                    />
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* Add New Cost Row Form */}
          <form
            onSubmit={handleAddLineItem}
            className="shrink-0 rounded-lg border border-slate-200 bg-slate-50 px-4 py-3 space-y-2.5"
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-3">
                <h3 className="text-xs font-semibold text-slate-800">
                  原価明細を追加する
                </h3>
                <button
                  type="button"
                  onClick={() =>
                    setAllPanelsExpanded(!infoExpanded && !summaryExpanded)
                  }
                  className="text-[11px] font-medium text-slate-600 hover:text-slate-900 hover:underline cursor-pointer"
                >
                  {!infoExpanded && !summaryExpanded
                    ? '基本情報・集計をすべて展開'
                    : '基本情報・集計をすべて格納'}
                </button>
                {costSort && (
                  <button
                    type="button"
                    onClick={() => setCostSort(null)}
                    className="text-[11px] font-medium text-blue-700 hover:underline cursor-pointer"
                  >
                    並び替え解除（標準順へ）
                  </button>
                )}
              </div>
              <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 cursor-pointer">
                <input
                  type="checkbox"
                  checked={newManualAmount}
                  onChange={(e) => setNewManualAmount(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300"
                />
                <span>金額を手入力で上書きする</span>
              </label>
            </div>

            <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-12 items-end">
              <div className="sm:col-span-2">
                <label className="block text-[11px] text-slate-600 mb-1">
                  日付
                </label>
                <input
                  type="date"
                  value={newDate}
                  onChange={(e) => setNewDate(e.target.value)}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs font-mono-tabular"
                />
              </div>

              <div className="sm:col-span-2">
                <label className="block text-[11px] text-slate-600 mb-1">
                  科目
                </label>
                <select
                  value={newCategory}
                  onChange={(e) => setNewCategory(e.target.value)}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
                >
                  {masters.costCategories.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
              </div>

              <div className="sm:col-span-2">
                <label className="block text-[11px] text-slate-600 mb-1">
                  取引先
                </label>
                <input
                  type="text"
                  value={newSupplier}
                  onChange={(e) => setNewSupplier(e.target.value)}
                  placeholder="例: 〇〇建材"
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
                />
              </div>

              <div className="sm:col-span-2">
                <label className="block text-[11px] text-slate-600 mb-1">
                  摘要
                </label>
                <input
                  type="text"
                  value={newDescription}
                  onChange={(e) => setNewDescription(e.target.value)}
                  placeholder="例: 生コン・型枠材"
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
                />
              </div>

              <div className="sm:col-span-1">
                <label className="block text-[11px] text-slate-600 mb-1">
                  数量
                </label>
                <input
                  type="number"
                  step="any"
                  value={newQuantity}
                  onChange={(e) => {
                    setNewQuantity(e.target.value);
                    recalcNewAmount(
                      e.target.value,
                      newUnitPrice,
                      newManualAmount,
                    );
                  }}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-right text-xs font-mono-tabular"
                />
              </div>

              <div className="sm:col-span-1">
                <label className="block text-[11px] text-slate-600 mb-1">
                  単価
                </label>
                <input
                  type="number"
                  value={newUnitPrice}
                  onChange={(e) => {
                    setNewUnitPrice(e.target.value);
                    recalcNewAmount(
                      newQuantity,
                      e.target.value,
                      newManualAmount,
                    );
                  }}
                  placeholder="0"
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-right text-xs font-mono-tabular"
                />
              </div>

              <div className="sm:col-span-2 flex items-end gap-1.5">
                <div className="flex-1">
                  <label className="block text-[11px] text-slate-600 mb-1">
                    金額（円）
                  </label>
                  <input
                    type="number"
                    value={newAmount}
                    readOnly={!newManualAmount}
                    onChange={(e) => setNewAmount(e.target.value)}
                    placeholder="自動計算"
                    className={`w-full rounded border px-2 py-1.5 text-right text-xs font-mono-tabular ${
                      newManualAmount
                        ? 'border-blue-400 bg-white'
                        : 'border-slate-300 bg-slate-100 text-slate-700'
                    }`}
                  />
                </div>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1 rounded bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>追加</span>
                </button>
              </div>
            </div>
          </form>

          {/* Line Items Table (Internal Vertical & Horizontal Scroll + Sticky Header) */}
          <div className="flex flex-col flex-1 min-h-[260px] max-h-[440px] lg:max-h-none overflow-hidden rounded-lg border border-slate-300 bg-white">
            {scrollMetrics.hasHorizontalOverflow && (
              <div className="flex shrink-0 border-b border-slate-200 bg-slate-100">
                <div
                  ref={topScrollRef}
                  onScroll={handleTopScroll}
                  aria-label="原価明細表の上部横スクロールバー"
                  className="table-top-scrollbar flex-1 min-w-0"
                >
                  <div
                    style={{width: `${scrollMetrics.tableWidth}px`, height: '1px'}}
                  />
                </div>
                {scrollMetrics.verticalBarWidth > 0 && (
                  <div
                    aria-hidden="true"
                    className="shrink-0 border-l border-slate-200 bg-slate-100"
                    style={{width: `${scrollMetrics.verticalBarWidth}px`}}
                  />
                )}
              </div>
            )}

            <div
              ref={tableScrollRef}
              onScroll={handleBodyScroll}
              className="ledger-table-scroll flex-1 min-h-0"
            >
              <table
                ref={tableRef}
                className="office-table text-left text-xs"
              >
                <thead className="sticky top-0 z-20 bg-slate-50 font-semibold text-slate-700">
                  <tr>
                    <th
                      aria-sort={getCostAriaSort('date')}
                      onClick={() => handleToggleCostSort('date')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                    >
                      <SortHeaderLabel
                        label="日付"
                        direction={getCostSortDir('date')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('category')}
                      onClick={() => handleToggleCostSort('category')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                    >
                      <SortHeaderLabel
                        label="科目"
                        direction={getCostSortDir('category')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('supplier')}
                      onClick={() => handleToggleCostSort('supplier')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none min-w-[140px]"
                    >
                      <SortHeaderLabel
                        label="取引先"
                        direction={getCostSortDir('supplier')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('description')}
                      onClick={() => handleToggleCostSort('description')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none min-w-[160px]"
                    >
                      <SortHeaderLabel
                        label="摘要"
                        direction={getCostSortDir('description')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('quantity')}
                      onClick={() => handleToggleCostSort('quantity')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                    >
                      <SortHeaderLabel
                        label="数量"
                        direction={getCostSortDir('quantity')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('unitPrice')}
                      onClick={() => handleToggleCostSort('unitPrice')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                    >
                      <SortHeaderLabel
                        label="単価"
                        direction={getCostSortDir('unitPrice')}
                      />
                    </th>
                    <th
                      aria-sort={getCostAriaSort('amount')}
                      onClick={() => handleToggleCostSort('amount')}
                      title="クリックでソート"
                      className="bg-slate-50 px-3 py-2.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                    >
                      <SortHeaderLabel
                        label="金額"
                        direction={getCostSortDir('amount')}
                      />
                    </th>
                    <th className="bg-slate-50 px-3 py-2.5 text-center align-middle whitespace-nowrap select-none">
                      操作
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {sortedItems.length === 0 ? (
                    <tr>
                      <td
                        colSpan={8}
                        className="border-b border-slate-200 px-6 py-12 text-center text-sm text-slate-500"
                      >
                        この工事の原価明細はまだ登録されていません。上の入力欄から追加するか、上部プルダウンから原価台帳シートを選択してください。
                      </td>
                    </tr>
                  ) : (
                    sortedItems.map((item) => {
                      const isEditing = editingRowId === item.id;
                      return (
                        <tr key={item.id} className="hover:bg-slate-50/70">
                          <td className="border-b border-r border-slate-200 px-3 py-2 font-mono-tabular whitespace-nowrap">
                            {isEditing ? (
                              <input
                                type="date"
                                value={item.date}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    date: e.target.value,
                                  })
                                }
                                className="rounded border border-slate-300 px-1.5 py-1 text-xs"
                              />
                            ) : (
                              item.date || '—'
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2 text-center whitespace-nowrap">
                            {isEditing ? (
                              <select
                                value={item.category}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    category: e.target.value,
                                  })
                                }
                                className="rounded border border-slate-300 bg-white px-1.5 py-1 text-xs"
                              >
                                {masters.costCategories.map((c) => (
                                  <option key={c} value={c}>
                                    {c}
                                  </option>
                                ))}
                              </select>
                            ) : (
                              item.category
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2">
                            {isEditing ? (
                              <input
                                type="text"
                                value={item.supplier}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    supplier: e.target.value,
                                  })
                                }
                                className="w-full rounded border border-slate-300 px-2 py-1 text-xs"
                              />
                            ) : (
                              item.supplier || '—'
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2">
                            {isEditing ? (
                              <input
                                type="text"
                                value={item.description}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    description: e.target.value,
                                  })
                                }
                                className="w-full rounded border border-slate-300 px-2 py-1 text-xs"
                              />
                            ) : (
                              item.description || '—'
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2 text-right font-mono-tabular whitespace-nowrap">
                            {isEditing ? (
                              <input
                                type="number"
                                step="any"
                                value={item.quantity}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    quantity:
                                      e.target.value === ''
                                        ? ''
                                        : Number(e.target.value),
                                  })
                                }
                                className="w-20 rounded border border-slate-300 px-1.5 py-1 text-right text-xs"
                              />
                            ) : item.quantity !== '' ? (
                              item.quantity
                            ) : (
                              '—'
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2 text-right font-mono-tabular whitespace-nowrap">
                            {isEditing ? (
                              <input
                                type="number"
                                value={item.unitPrice}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    unitPrice:
                                      e.target.value === ''
                                        ? ''
                                        : Number(e.target.value),
                                  })
                                }
                                className="w-24 rounded border border-slate-300 px-1.5 py-1 text-right text-xs"
                              />
                            ) : item.unitPrice !== '' ? (
                              formatCurrency(Number(item.unitPrice))
                            ) : (
                              '—'
                            )}
                          </td>
                          <td className="border-b border-r border-slate-200 px-3 py-2 text-right font-mono-tabular font-medium text-slate-900 whitespace-nowrap">
                            {isEditing ? (
                              <input
                                type="number"
                                value={item.amount}
                                onChange={(e) =>
                                  handleUpdateLineItem(item.id, {
                                    amount: Number(e.target.value) || 0,
                                    manualAmountOverride: true,
                                  })
                                }
                                className="w-28 rounded border border-blue-400 px-1.5 py-1 text-right text-xs"
                              />
                            ) : (
                              formatCurrency(item.amount)
                            )}
                          </td>
                          <td className="border-b border-slate-200 px-3 py-2 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() =>
                                  setEditingRowId(isEditing ? null : item.id)
                                }
                                className={`rounded px-2 py-1 text-[11px] font-medium cursor-pointer ${
                                  isEditing
                                    ? 'bg-blue-700 text-white'
                                    : 'text-slate-600 hover:bg-slate-100'
                                }`}
                              >
                                {isEditing ? '完了' : '修正'}
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteLineItem(item.id)}
                                className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                                title="行を削除"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
                {sortedItems.length > 0 && (
                  <tfoot className="sticky bottom-0 z-10 bg-slate-50 font-semibold text-slate-900">
                    <tr>
                      <td
                        colSpan={6}
                        className="border-t-2 border-r border-slate-300 px-3 py-2.5"
                      >
                        原価明細合計（{sortedItems.length}行）
                      </td>
                      <td className="border-t-2 border-r border-slate-300 px-3 py-2.5 text-right font-mono-tabular whitespace-nowrap">
                        {formatCurrency(summary.costTotal)}
                      </td>
                      <td className="border-t-2 border-slate-300 px-3 py-2.5" />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
