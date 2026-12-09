import {
  CheckSquare,
  Copy,
  Edit3,
  FileSpreadsheet,
  ListOrdered,
  Plus,
  Printer,
  Search,
  Square,
  Trash2,
} from 'lucide-react';
import React, {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import type {
  ConstructionProject,
  CostLedgerData,
  DropdownMasters,
  SortCriterion,
  SortDirection,
} from '../types/ledger';
import {
  calcTaxExclYenFromProject,
  formatCurrency,
  formatNumber,
} from '../utils/format';
import {MultiSortModal, type SortFieldOption} from './MultiSortModal';
import {SortHeaderLabel} from './SortHeaderLabel';

interface ProjectListTableProps {
  projects: ConstructionProject[];
  costLedgers: Record<string, CostLedgerData>;
  sheetLinks?: Record<string, string>;
  masters: DropdownMasters;
  selectedProjectId: string | null;
  onSelectProject: (project: ConstructionProject) => void;
  onOpenCreateModal: () => void;
  onOpenEditModal: (project: ConstructionProject) => void;
  onOpenDuplicateModal: (project: ConstructionProject) => void;
  onDeleteProject: (project: ConstructionProject) => void;
  onTogglePaymentCheck: (project: ConstructionProject) => void;
  onPrintList: () => void;
}

const SORT_FIELDS: SortFieldOption[] = [
  {key: 'contractRole', label: '元請or下請'},
  {key: 'workType', label: '工種'},
  {key: 'sector', label: '公共or民間'},
  {key: 'client', label: '発注者'},
  {key: 'projectName', label: '工事名'},
  {key: 'location', label: '工事場所'},
  {key: 'contractAmountTaxIncl', label: '請負金額（税込）'},
  {key: 'contractAmountTaxExclThousands', label: '請負金額（税抜・千円）'},
  {key: 'paymentChecked', label: '入金確認'},
  {key: 'invoiceDate', label: '請求日'},
  {key: 'paymentDate', label: '入金日'},
  {key: 'startDate', label: '着工日'},
  {key: 'startStatus', label: '着工状態'},
  {key: 'completionDate', label: '完成日'},
  {key: 'completionStatus', label: '完成状態'},
];

const SORT_PRESETS: {label: string; value: string; criteria: SortCriterion[]}[] = [
  {label: '標準順（Excel行順）', value: 'default', criteria: []},
  {
    label: '着工日順（早い順）',
    value: 'start_asc',
    criteria: [{key: 'startDate', direction: 'asc'}],
  },
  {
    label: '完成日順（早い順）',
    value: 'comp_asc',
    criteria: [{key: 'completionDate', direction: 'asc'}],
  },
  {
    label: '請負金額（高い順）',
    value: 'amt_desc',
    criteria: [{key: 'contractAmountTaxIncl', direction: 'desc'}],
  },
  {
    label: '請負金額（安い順）',
    value: 'amt_asc',
    criteria: [{key: 'contractAmountTaxIncl', direction: 'asc'}],
  },
  {
    label: '発注者順',
    value: 'client_asc',
    criteria: [{key: 'client', direction: 'asc'}],
  },
  {
    label: '工種順 → 着工日順',
    value: 'work_start',
    criteria: [
      {key: 'workType', direction: 'asc'},
      {key: 'startDate', direction: 'asc'},
    ],
  },
];

function compareProjectField(
  a: ConstructionProject,
  b: ConstructionProject,
  key: string,
): number {
  if (key === 'paymentChecked') {
    return Number(a.paymentChecked) - Number(b.paymentChecked);
  }
  const va = a[key as keyof ConstructionProject];
  const vb = b[key as keyof ConstructionProject];
  if (typeof va === 'number' && typeof vb === 'number') {
    return va - vb;
  }
  const sa = String(va ?? '');
  const sb = String(vb ?? '');
  if (!sa && sb) return 1; // push blanks to bottom in asc
  if (sa && !sb) return -1;
  return sa.localeCompare(sb, 'ja');
}

export const ProjectListTable: React.FC<ProjectListTableProps> = ({
  projects,
  costLedgers,
  sheetLinks,
  masters,
  selectedProjectId,
  onSelectProject,
  onOpenCreateModal,
  onOpenEditModal,
  onOpenDuplicateModal,
  onDeleteProject,
  onTogglePaymentCheck,
  onPrintList,
}) => {
  const [search, setSearch] = useState('');
  const [roleFilter, setRoleFilter] = useState('ALL');
  const [workTypeFilter, setWorkTypeFilter] = useState('ALL');
  const [sectorFilter, setSectorFilter] = useState('ALL');
  const [paymentFilter, setPaymentFilter] = useState<'ALL' | 'PAID' | 'UNPAID'>(
    'ALL',
  );
  const [sortCriteria, setSortCriteria] = useState<SortCriterion[]>([]);
  const [sortPreset, setSortPreset] = useState('default');
  const [multiSortOpen, setMultiSortOpen] = useState(false);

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

  const filteredAndSorted = useMemo(() => {
    const q = search.trim().toLowerCase();
    const filtered = projects.filter((p) => {
      if (roleFilter !== 'ALL' && p.contractRole !== roleFilter) return false;
      if (workTypeFilter !== 'ALL' && p.workType !== workTypeFilter)
        return false;
      if (sectorFilter !== 'ALL' && p.sector !== sectorFilter) return false;
      if (paymentFilter === 'PAID' && !p.paymentChecked) return false;
      if (paymentFilter === 'UNPAID' && p.paymentChecked) return false;
      if (q) {
        const hay = [
          p.contractRole,
          p.workType,
          p.sector,
          p.client,
          p.projectName,
          p.location,
          p.notes,
        ]
          .join(' ')
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (sortCriteria.length === 0) return filtered;

    return [...filtered].sort((a, b) => {
      for (const crit of sortCriteria) {
        const cmp = compareProjectField(a, b, crit.key);
        if (cmp !== 0) {
          return crit.direction === 'asc' ? cmp : -cmp;
        }
      }
      return 0;
    });
  }, [
    projects,
    search,
    roleFilter,
    workTypeFilter,
    sectorFilter,
    paymentFilter,
    sortCriteria,
  ]);

  const totals = useMemo(() => {
    return filteredAndSorted.reduce(
      (acc, p) => {
        acc.taxIncl += p.contractAmountTaxIncl;
        acc.exclThousands += p.contractAmountTaxExclThousands;
        return acc;
      },
      {taxIncl: 0, exclThousands: 0},
    );
  }, [filteredAndSorted]);

  const handleHeaderSort = (key: string) => {
    setSortPreset('custom');
    setSortCriteria((prev) => {
      if (prev.length === 1 && prev[0].key === key) {
        if (prev[0].direction === 'asc') {
          return [{key, direction: 'desc'}];
        }
        setSortPreset('default');
        return [];
      }
      const descDefault =
        key === 'contractAmountTaxIncl' ||
        key === 'contractAmountTaxExclThousands';
      return [{key, direction: descDefault ? 'desc' : 'asc'}];
    });
  };

  const handlePresetChange = (val: string) => {
    setSortPreset(val);
    const found = SORT_PRESETS.find((p) => p.value === val);
    if (found) setSortCriteria(found.criteria);
  };

  const getSortMeta = (
    key: string,
  ): {direction: SortDirection | null; priority?: number} => {
    const idx = sortCriteria.findIndex((c) => c.key === key);
    if (idx === -1) {
      return {direction: null};
    }
    return {
      direction: sortCriteria[idx].direction,
      priority: sortCriteria.length > 1 ? idx + 1 : undefined,
    };
  };

  const getAriaSort = (key: string): 'ascending' | 'descending' | 'none' => {
    const meta = getSortMeta(key);
    if (meta.direction === 'asc') return 'ascending';
    if (meta.direction === 'desc') return 'descending';
    return 'none';
  };

  const getCostSummary = (p: ConstructionProject) => {
    const ledger = costLedgers[p.id];
    if (!ledger || ledger.items.length === 0) {
      return null;
    }
    const costTotal = ledger.items.reduce((s, it) => s + (Number(it.amount) || 0), 0);
    const baseContractExcl =
      ledger.initialContractExcl ??
      calcTaxExclYenFromProject(
        p.contractAmountTaxIncl,
        p.contractAmountTaxExclThousands,
      );
    const totalContractExcl = baseContractExcl + (ledger.changeAmountExcl || 0);
    const addedValue = totalContractExcl - costTotal;
    return {costTotal, addedValue, count: ledger.items.length};
  };

  const allWorkTypes = Array.from(
    new Set([...masters.workTypes, ...projects.map((p) => p.workType).filter(Boolean)]),
  );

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
  }, [measureScrollMetrics, filteredAndSorted, projects]);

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

  return (
    <div className="flex flex-col flex-1 min-h-0 gap-2.5">
      {/* Toolbar */}
      <div className="shrink-0 flex flex-col gap-2.5 rounded-lg border border-slate-200 bg-white p-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-1 min-w-[240px] flex-wrap items-center gap-2">
            <div className="relative flex-1 min-w-[220px] max-w-sm">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="発注者・工事名・工事場所・備考で検索..."
                className="w-full rounded-md border border-slate-300 bg-white py-1.5 pl-9 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
              />
            </div>

            <select
              value={sortPreset}
              onChange={(e) => handlePresetChange(e.target.value)}
              aria-label="並び替え基準"
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-blue-600 focus:outline-none"
            >
              {SORT_PRESETS.map((p) => (
                <option key={p.value} value={p.value}>
                  並び順: {p.label}
                </option>
              ))}
              {sortPreset === 'custom' && (
                <option value="custom">並び順: カスタム指定</option>
              )}
            </select>

            <button
              type="button"
              onClick={() => setMultiSortOpen(true)}
              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1.5 text-xs font-medium cursor-pointer whitespace-nowrap ${
                sortCriteria.length > 1
                  ? 'border-blue-300 bg-blue-50 text-blue-800'
                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
              }`}
            >
              <ListOrdered className="h-3.5 w-3.5" />
              <span>
                複合ソート
                {sortCriteria.length > 0 ? `（${sortCriteria.length}）` : ''}
              </span>
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onPrintList}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              <Printer className="h-3.5 w-3.5 text-slate-600" />
              <span>一覧をA4印刷/PDF</span>
            </button>
            <button
              type="button"
              onClick={onOpenCreateModal}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>新規工事追加</span>
            </button>
          </div>
        </div>

        {/* Filters Row */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-2.5 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <select
              value={roleFilter}
              onChange={(e) => setRoleFilter(e.target.value)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-800"
            >
              <option value="ALL">元請/下請：すべて</option>
              {masters.contractRoles.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>

            <select
              value={workTypeFilter}
              onChange={(e) => setWorkTypeFilter(e.target.value)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-800"
            >
              <option value="ALL">工種：すべて</option>
              {allWorkTypes.map((w) => (
                <option key={w} value={w}>
                  {w}
                </option>
              ))}
            </select>

            <select
              value={sectorFilter}
              onChange={(e) => setSectorFilter(e.target.value)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-800"
            >
              <option value="ALL">公共/民間：すべて</option>
              {masters.sectors.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>

            <div className="inline-flex rounded bg-slate-100 p-0.5">
              {(
                [
                  ['ALL', '入金：すべて'],
                  ['PAID', '入金済'],
                  ['UNPAID', '未入金'],
                ] as const
              ).map(([val, label]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => setPaymentFilter(val)}
                  className={`rounded px-2.5 py-1 text-xs font-medium cursor-pointer whitespace-nowrap ${
                    paymentFilter === val
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          <div className="flex items-center gap-3 text-slate-500">
            <span>行をクリックで「工事原価台帳」を開きます</span>
            {(search ||
              roleFilter !== 'ALL' ||
              workTypeFilter !== 'ALL' ||
              sectorFilter !== 'ALL' ||
              paymentFilter !== 'ALL' ||
              sortCriteria.length > 0) && (
              <button
                type="button"
                onClick={() => {
                  setSearch('');
                  setRoleFilter('ALL');
                  setWorkTypeFilter('ALL');
                  setSectorFilter('ALL');
                  setPaymentFilter('ALL');
                  setSortCriteria([]);
                  setSortPreset('default');
                }}
                className="font-medium text-blue-700 hover:underline cursor-pointer whitespace-nowrap"
              >
                条件リセット
              </button>
            )}
          </div>
        </div>
      </div>

      {/* Grouped Header Table matching 令和8年度★工事一覧表 (Top Horizontal Scrollbar + Internal Vertical Scroll + Sticky Header) */}
      <div className="flex flex-col flex-1 min-h-[260px] max-h-[calc(100dvh-260px)] md:max-h-none overflow-hidden rounded-lg border border-slate-200 bg-white">
        {/* Top Synchronized Horizontal Scrollbar (Above Column Headers) */}
        {scrollMetrics.hasHorizontalOverflow && (
          <div className="flex shrink-0 border-b border-slate-200 bg-slate-100">
            <div
              ref={topScrollRef}
              onScroll={handleTopScroll}
              aria-label="工事一覧表の上部横スクロールバー"
              className="table-top-scrollbar flex-1 min-w-0"
            >
              <div style={{width: `${scrollMetrics.tableWidth}px`, height: '1px'}} />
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

        {/* Internal Vertical & Horizontal Scrollable Table Body */}
        <div
          ref={tableScrollRef}
          onScroll={handleBodyScroll}
          className="project-table-scroll flex-1 min-h-0"
        >
          <table
            ref={tableRef}
            className="office-table text-left text-xs"
          >
            <thead className="sticky top-0 z-20 bg-slate-50 text-slate-700 font-semibold">
              <tr>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('contractRole')}
                  onClick={() => handleHeaderSort('contractRole')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="元請or下請" {...getSortMeta('contractRole')} />
                </th>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('workType')}
                  onClick={() => handleHeaderSort('workType')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="工種" {...getSortMeta('workType')} />
                </th>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('sector')}
                  onClick={() => handleHeaderSort('sector')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="公共or民間" {...getSortMeta('sector')} />
                </th>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('client')}
                  onClick={() => handleHeaderSort('client')}
                  title="クリックでソート"
                  className="bg-slate-50 px-3 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="発注者" {...getSortMeta('client')} />
                </th>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('projectName')}
                  onClick={() => handleHeaderSort('projectName')}
                  title="クリックでソート"
                  className="bg-slate-50 px-3 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none min-w-[200px]"
                >
                  <SortHeaderLabel label="工事名" {...getSortMeta('projectName')} />
                </th>
                <th
                  rowSpan={2}
                  aria-sort={getAriaSort('location')}
                  onClick={() => handleHeaderSort('location')}
                  title="クリックでソート"
                  className="bg-slate-50 px-3 py-2 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="工事場所" {...getSortMeta('location')} />
                </th>
                <th
                  colSpan={2}
                  className="bg-slate-100 px-2.5 py-1.5 text-center align-middle whitespace-nowrap"
                >
                  請負金額
                </th>
                <th
                  colSpan={3}
                  className="bg-slate-100 px-2.5 py-1.5 text-center align-middle whitespace-nowrap"
                >
                  入金確認
                </th>
                <th
                  colSpan={2}
                  className="bg-slate-100 px-2.5 py-1.5 text-center align-middle whitespace-nowrap"
                >
                  着工
                </th>
                <th
                  colSpan={2}
                  className="bg-slate-100 px-2.5 py-1.5 text-center align-middle whitespace-nowrap"
                >
                  完成
                </th>
                <th
                  rowSpan={2}
                  className="bg-slate-50 px-3 py-2 text-center align-middle whitespace-nowrap min-w-[140px]"
                >
                  備考
                </th>
                <th
                  rowSpan={2}
                  className="bg-slate-50 px-2.5 py-2 text-center align-middle whitespace-nowrap"
                >
                  原価台帳（付加価値）
                </th>
                <th
                  rowSpan={2}
                  className="bg-slate-50 px-2.5 py-2 text-center align-middle whitespace-nowrap"
                >
                  操作
                </th>
              </tr>
              <tr className="text-[11px] font-semibold text-slate-700">
                <th
                  aria-sort={getAriaSort('contractAmountTaxIncl')}
                  onClick={() => handleHeaderSort('contractAmountTaxIncl')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel
                    label="税込（円）"
                    {...getSortMeta('contractAmountTaxIncl')}
                  />
                </th>
                <th
                  aria-sort={getAriaSort('contractAmountTaxExclThousands')}
                  onClick={() =>
                    handleHeaderSort('contractAmountTaxExclThousands')
                  }
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel
                    label="税抜（千円）"
                    {...getSortMeta('contractAmountTaxExclThousands')}
                  />
                </th>
                <th
                  aria-sort={getAriaSort('paymentChecked')}
                  onClick={() => handleHeaderSort('paymentChecked')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="確認" {...getSortMeta('paymentChecked')} />
                </th>
                <th
                  aria-sort={getAriaSort('invoiceDate')}
                  onClick={() => handleHeaderSort('invoiceDate')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="請求日" {...getSortMeta('invoiceDate')} />
                </th>
                <th
                  aria-sort={getAriaSort('paymentDate')}
                  onClick={() => handleHeaderSort('paymentDate')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="入金日" {...getSortMeta('paymentDate')} />
                </th>
                <th
                  aria-sort={getAriaSort('startDate')}
                  onClick={() => handleHeaderSort('startDate')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="着工日" {...getSortMeta('startDate')} />
                </th>
                <th
                  aria-sort={getAriaSort('startStatus')}
                  onClick={() => handleHeaderSort('startStatus')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="状態" {...getSortMeta('startStatus')} />
                </th>
                <th
                  aria-sort={getAriaSort('completionDate')}
                  onClick={() => handleHeaderSort('completionDate')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="完成日" {...getSortMeta('completionDate')} />
                </th>
                <th
                  aria-sort={getAriaSort('completionStatus')}
                  onClick={() => handleHeaderSort('completionStatus')}
                  title="クリックでソート"
                  className="bg-slate-50 px-2.5 py-1.5 text-center align-middle cursor-pointer hover:bg-slate-100 whitespace-nowrap select-none"
                >
                  <SortHeaderLabel label="状態" {...getSortMeta('completionStatus')} />
                </th>
              </tr>
            </thead>

            <tbody>
              {filteredAndSorted.length === 0 ? (
                <tr>
                  <td
                    colSpan={18}
                    className="px-6 py-14 text-center text-sm text-slate-500"
                  >
                    表示できる工事データがありません。「新規工事追加」またはExcelファイル読込をお試しください。
                  </td>
                </tr>
              ) : (
                filteredAndSorted.map((proj) => {
                  const isSelected = selectedProjectId === proj.id;
                  const costSum = getCostSummary(proj);
                  const isDeficit = costSum ? costSum.addedValue < 0 : false;

                  return (
                    <tr
                      key={proj._rowKey}
                      onClick={() => onSelectProject(proj)}
                      className={`cursor-pointer transition-colors ${
                        isSelected
                          ? 'bg-blue-50/80'
                          : isDeficit
                            ? 'bg-red-50/35 hover:bg-red-50/70'
                            : 'hover:bg-slate-50'
                      }`}
                    >
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-center whitespace-nowrap text-slate-800">
                        {proj.contractRole || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-center whitespace-nowrap text-slate-700">
                        {proj.workType || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-center whitespace-nowrap text-slate-700">
                        {proj.sector || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-3 py-2.5 text-slate-800 max-w-[180px] truncate">
                        {proj.client || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-3 py-2.5 font-medium text-slate-900 max-w-[240px]">
                        <div className="truncate">{proj.projectName}</div>
                      </td>
                      <td className="border-b border-r border-slate-200 px-3 py-2.5 text-slate-600 max-w-[160px] truncate">
                        {proj.location || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-right font-mono-tabular font-medium text-slate-900 whitespace-nowrap">
                        {formatCurrency(proj.contractAmountTaxIncl)}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-right font-mono-tabular text-slate-700 whitespace-nowrap">
                        {formatNumber(proj.contractAmountTaxExclThousands)}
                      </td>
                      <td
                        className="border-b border-r border-slate-200 px-2 py-2.5 text-center whitespace-nowrap"
                        onClick={(e) => {
                          e.stopPropagation();
                          onTogglePaymentCheck(proj);
                        }}
                      >
                        <button
                          type="button"
                          title="クリックで入金確認を切り替え"
                          className={`inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-xs font-medium cursor-pointer ${
                            proj.paymentChecked
                              ? 'text-emerald-700 hover:bg-emerald-50'
                              : 'text-slate-500 hover:bg-slate-100'
                          }`}
                        >
                          {proj.paymentChecked ? (
                            <CheckSquare className="h-3.5 w-3.5 text-emerald-700" />
                          ) : (
                            <Square className="h-3.5 w-3.5 text-slate-400" />
                          )}
                          <span>{proj.paymentChecked ? '済' : '未'}</span>
                        </button>
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center font-mono-tabular text-slate-600 whitespace-nowrap">
                        {proj.invoiceDate || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center font-mono-tabular text-slate-600 whitespace-nowrap">
                        {proj.paymentDate || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center font-mono-tabular text-slate-600 whitespace-nowrap">
                        {proj.startDate || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center text-slate-700 whitespace-nowrap">
                        {proj.startStatus || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center font-mono-tabular text-slate-600 whitespace-nowrap">
                        {proj.completionDate || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2 py-2.5 text-center text-slate-700 whitespace-nowrap">
                        {proj.completionStatus || '—'}
                      </td>
                      <td className="border-b border-r border-slate-200 px-3 py-2.5 text-slate-600 max-w-[180px] truncate">
                        {proj.notes || ''}
                      </td>
                      <td className="border-b border-r border-slate-200 px-2.5 py-2.5 text-right whitespace-nowrap">
                        {costSum ? (
                          <div>
                            <div
                              className={`font-mono-tabular font-semibold ${
                                isDeficit ? 'text-red-600' : 'text-emerald-700'
                              }`}
                            >
                              {formatCurrency(costSum.addedValue)}
                            </div>
                            <div className="text-[10px] text-slate-400 font-mono-tabular">
                              原価 {formatCurrency(costSum.costTotal)}（{costSum.count}件）
                            </div>
                            {sheetLinks?.[proj.id] && (
                              <div className="text-[10px] text-slate-500 truncate max-w-[160px] ml-auto">
                                シート: {sheetLinks[proj.id]}
                              </div>
                            )}
                          </div>
                        ) : (
                          <div>
                            <span className="text-[11px] text-slate-400">
                              {sheetLinks?.[proj.id]
                                ? `シート: ${sheetLinks[proj.id]}`
                                : '未登録（クリックで選択）'}
                            </span>
                          </div>
                        )}
                      </td>
                      <td
                        className="border-b border-slate-200 px-2.5 py-2.5 text-right whitespace-nowrap"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <div className="inline-flex items-center gap-0.5">
                          <button
                            type="button"
                            onClick={() => onSelectProject(proj)}
                            className="rounded p-1.5 text-blue-700 hover:bg-blue-50 cursor-pointer"
                            title="工事原価台帳を開く"
                          >
                            <FileSpreadsheet className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onOpenEditModal(proj)}
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
                            title="工事情報を編集"
                          >
                            <Edit3 className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onOpenDuplicateModal(proj)}
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
                            title="複製"
                          >
                            <Copy className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteProject(proj)}
                            className="rounded p-1.5 text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                            title="削除"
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

            {filteredAndSorted.length > 0 && (
              <tfoot className="bg-slate-50 font-semibold text-slate-900">
                <tr>
                  <td className="border-t-2 border-r border-slate-300 px-3 py-2.5" colSpan={6}>
                    表示件数：{filteredAndSorted.length}件
                  </td>
                  <td className="border-t-2 border-r border-slate-300 px-2.5 py-2.5 text-right font-mono-tabular whitespace-nowrap">
                    {formatCurrency(totals.taxIncl)}
                  </td>
                  <td className="border-t-2 border-r border-slate-300 px-2.5 py-2.5 text-right font-mono-tabular whitespace-nowrap">
                    {formatNumber(totals.exclThousands)}
                  </td>
                  <td colSpan={10} className="border-t-2 border-slate-300 px-3 py-2.5 text-xs font-normal text-slate-500">
                    ※行をクリックすると該当工事の「工事原価台帳」を確認・編集できます
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      <MultiSortModal
        open={multiSortOpen}
        title="工事一覧表の複合ソート"
        fieldOptions={SORT_FIELDS}
        criteria={sortCriteria}
        onApply={(next) => {
          setSortCriteria(next);
          setSortPreset(next.length === 0 ? 'default' : 'custom');
        }}
        onClose={() => setMultiSortOpen(false)}
      />
    </div>
  );
};
