import {Maximize2, Minimize2, Printer, X} from 'lucide-react';
import React, {useEffect, useMemo, useRef, useState} from 'react';
import type {
  ConstructionProject,
  CostLedgerData,
  CostLineItem,
  PrintTarget,
} from '../types/ledger';
import {
  calcTaxExclYenFromProject,
  formatCurrency,
  formatNumber,
  formatPercent,
} from '../utils/format';

interface PrintPreviewModalProps {
  target: PrintTarget | null;
  projects: ConstructionProject[];
  costLedgers: Record<string, CostLedgerData>;
  sheetTitle: string;
  onClose: () => void;
}

const MIN_COST_LEDGER_PRINT_ROWS = 12;
const MM_TO_PX = 96 / 25.4;

/**
 * Estimate wrapped visual line count for mixed Japanese (full-width) and ASCII text
 */
function estimateWrappedLines(text: string, fullWidthCharsPerLine: number): number {
  const clean = (text || '').trim();
  if (!clean) return 1;
  const paragraphs = clean.split(/\r?\n/);
  let totalLines = 0;
  for (const para of paragraphs) {
    let units = 0;
    for (let i = 0; i < para.length; i++) {
      const code = para.charCodeAt(i);
      units += code <= 0xff ? 0.56 : 1.0;
    }
    totalLines += Math.max(
      1,
      Math.ceil(units / Math.max(1, fullWidthCharsPerLine)),
    );
  }
  return Math.max(1, totalLines);
}

function estimateProjectRowHeightMm(p: ConstructionProject): number {
  const maxLines = Math.max(
    1,
    estimateWrappedLines(p.workType, 4),
    estimateWrappedLines(p.client, 10),
    estimateWrappedLines(p.projectName, 15),
    estimateWrappedLines(p.location, 9),
    estimateWrappedLines(p.notes, 7),
  );
  return 3.2 + maxLines * 3.8;
}

function paginateProjectList(
  projects: ConstructionProject[],
): ConstructionProject[][] {
  if (projects.length === 0) return [[]];

  // A4 landscape: 210mm total - 20mm margins = 190mm printable height.
  // Title header (~13mm) + 2-row thead (~13mm) + bottom page bar (~7mm) = ~33mm -> 157mm max -> safe 146mm
  const BODY_MAX_MM = 146;
  const FOOTER_MM = 9.5;

  const pages: ConstructionProject[][] = [];
  const pageHeights: number[] = [];
  let current: ConstructionProject[] = [];
  let usedMm = 0;

  for (const proj of projects) {
    const rowMm = estimateProjectRowHeightMm(proj);
    if (current.length > 0 && usedMm + rowMm > BODY_MAX_MM) {
      pages.push(current);
      pageHeights.push(usedMm);
      current = [proj];
      usedMm = rowMm;
    } else {
      current.push(proj);
      usedMm += rowMm;
    }
  }
  if (current.length > 0) {
    pages.push(current);
    pageHeights.push(usedMm);
  }

  const lastIdx = pages.length - 1;
  if (
    lastIdx >= 0 &&
    pages[lastIdx].length > 1 &&
    pageHeights[lastIdx] + FOOTER_MM > BODY_MAX_MM
  ) {
    const moved = pages[lastIdx].pop()!;
    pages.push([moved]);
  }

  return pages;
}

function estimateCostItemRowHeightMm(item: CostLineItem): number {
  const maxLines = Math.max(
    1,
    estimateWrappedLines(item.supplier, 14),
    estimateWrappedLines(item.description, 19),
  );
  return 3.2 + maxLines * 3.8;
}

function paginateCostLedgerItems(items: CostLineItem[]): CostLineItem[][] {
  if (items.length === 0) return [[]];

  // A4 portrait: 297mm total - 20mm margins = 277mm printable height.
  // Page 1: title (13mm) + info/summary grid (54mm) + thead (8mm) + page footer (7mm) = 82mm -> 195mm max -> safe 176mm
  // Page 2+: title (13mm) + thead (8mm) + page footer (7mm) = 28mm -> 249mm max -> safe 230mm
  const PAGE1_BODY_MAX_MM = 176;
  const NEXT_BODY_MAX_MM = 230;
  const FOOTER_MM = 10;

  const pages: CostLineItem[][] = [];
  const pageHeights: number[] = [];
  let current: CostLineItem[] = [];
  let usedMm = 0;

  for (const item of items) {
    const limit = pages.length === 0 ? PAGE1_BODY_MAX_MM : NEXT_BODY_MAX_MM;
    const rowMm = estimateCostItemRowHeightMm(item);
    if (current.length > 0 && usedMm + rowMm > limit) {
      pages.push(current);
      pageHeights.push(usedMm);
      current = [item];
      usedMm = rowMm;
    } else {
      current.push(item);
      usedMm += rowMm;
    }
  }
  if (current.length > 0) {
    pages.push(current);
    pageHeights.push(usedMm);
  }

  const lastIdx = pages.length - 1;
  const lastLimit = lastIdx === 0 ? PAGE1_BODY_MAX_MM : NEXT_BODY_MAX_MM;
  if (
    lastIdx >= 0 &&
    pages[lastIdx].length > 1 &&
    pageHeights[lastIdx] + FOOTER_MM > lastLimit
  ) {
    const moved = pages[lastIdx].pop()!;
    pages.push([moved]);
  }

  return pages;
}

const ProjectListColGroup: React.FC = () => (
  <colgroup>
    <col style={{width: '3.8%'}} />
    <col style={{width: '5.2%'}} />
    <col style={{width: '3.8%'}} />
    <col style={{width: '10.0%'}} />
    <col style={{width: '14.5%'}} />
    <col style={{width: '9.0%'}} />
    <col style={{width: '7.5%'}} />
    <col style={{width: '5.2%'}} />
    <col style={{width: '2.8%'}} />
    <col style={{width: '5.8%'}} />
    <col style={{width: '5.8%'}} />
    <col style={{width: '5.8%'}} />
    <col style={{width: '4.0%'}} />
    <col style={{width: '5.8%'}} />
    <col style={{width: '4.0%'}} />
    <col style={{width: '7.0%'}} />
  </colgroup>
);

const CostDetailColGroup: React.FC = () => (
  <colgroup>
    <col style={{width: '12%'}} />
    <col style={{width: '9%'}} />
    <col style={{width: '21%'}} />
    <col style={{width: '27%'}} />
    <col style={{width: '7%'}} />
    <col style={{width: '11%'}} />
    <col style={{width: '13%'}} />
  </colgroup>
);

export const PrintPreviewModal: React.FC<PrintPreviewModalProps> = ({
  target,
  projects,
  costLedgers,
  sheetTitle,
  onClose,
}) => {
  const isLandscape = target?.type === 'project-list';
  const previewContainerRef = useRef<HTMLDivElement>(null);
  const [containerWidth, setContainerWidth] = useState(1160);
  const [zoomMode, setZoomMode] = useState<'fit' | 'actual'>('fit');

  useEffect(() => {
    if (!target) return;
    setZoomMode('fit');
    const styleId = 'dynamic-a4-page-orientation';
    let styleEl = document.getElementById(styleId) as HTMLStyleElement | null;
    if (!styleEl) {
      styleEl = document.createElement('style');
      styleEl.id = styleId;
      document.head.appendChild(styleEl);
    }
    styleEl.textContent = isLandscape
      ? '@page { size: A4 landscape; margin: 10mm; }'
      : '@page { size: A4 portrait; margin: 10mm; }';

    return () => {
      if (styleEl && styleEl.parentNode) {
        styleEl.parentNode.removeChild(styleEl);
      }
    };
  }, [target, isLandscape]);

  useEffect(() => {
    if (!target) return;
    const el = previewContainerRef.current;
    if (!el) return;

    const updateWidth = () => {
      if (el.clientWidth > 0) {
        setContainerWidth(el.clientWidth);
      }
    };
    updateWidth();

    const observer = new ResizeObserver(() => updateWidth());
    observer.observe(el);
    return () => observer.disconnect();
  }, [target]);

  const selectedProject = useMemo(() => {
    if (!target || target.type !== 'cost-ledger') return null;
    return projects.find((p) => p.id === target.projectId) ?? null;
  }, [target, projects]);

  const projectPages = useMemo(() => {
    if (!target || target.type !== 'project-list') return [];
    return paginateProjectList(projects);
  }, [target, projects]);

  const costItemPages = useMemo(() => {
    if (!target || target.type !== 'cost-ledger' || !selectedProject) return [];
    const items = costLedgers[selectedProject.id]?.items ?? [];
    return paginateCostLedgerItems(items);
  }, [target, selectedProject, costLedgers]);

  if (!target) return null;

  const pageWidthMm = isLandscape ? 297 : 210;
  const pageHeightMm = isLandscape ? 210 : 297;
  const pageWidthPx = pageWidthMm * MM_TO_PX;
  const pageHeightPx = pageHeightMm * MM_TO_PX;
  const fitScale = Math.min(
    1,
    Math.max(0.28, (containerWidth - 48) / pageWidthPx),
  );
  const activeScale = zoomMode === 'fit' ? fitScale : 1;

  const todayStr = new Date().toLocaleDateString('ja-JP', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  });

  const totalPages =
    target.type === 'project-list'
      ? Math.max(1, projectPages.length)
      : Math.max(1, costItemPages.length);

  const wrapPreviewPage = (
    pageNum: number,
    totalCount: number,
    sheetEl: React.ReactNode,
  ) => {
    const scaledW = Math.round(pageWidthPx * activeScale);
    const scaledH = Math.round(pageHeightPx * activeScale);
    return (
      <div
        key={`preview-page-frame-${pageNum}`}
        className="flex flex-col items-center gap-1.5 shrink-0"
      >
        <div className="flex items-center justify-between w-full text-[11px] font-medium text-slate-200 px-0.5">
          <span>
            A4 {pageNum}ページ目 / 全{totalCount}ページ
          </span>
          <span className="font-mono-tabular text-slate-300">
            {isLandscape
              ? 'A4横向き（297mm × 210mm）'
              : 'A4縦向き（210mm × 297mm）'}
          </span>
        </div>
        <div
          style={{width: `${scaledW}px`, height: `${scaledH}px`}}
          className="relative bg-white shadow-2xl border border-slate-400 overflow-hidden shrink-0"
        >
          <div
            style={{
              width: `${pageWidthMm}mm`,
              height: `${pageHeightMm}mm`,
              transform: `scale(${activeScale})`,
              transformOrigin: 'top left',
            }}
          >
            {sheetEl}
          </div>
        </div>
      </div>
    );
  };

  const renderProjectListPages = (isPreview: boolean) => {
    const totalIncl = projects.reduce(
      (s, p) => s + p.contractAmountTaxIncl,
      0,
    );
    const totalExcl = projects.reduce(
      (s, p) => s + p.contractAmountTaxExclThousands,
      0,
    );

    return projectPages.map((pageRows, pageIndex) => {
      const isLastPage = pageIndex === projectPages.length - 1;
      const pageNum = pageIndex + 1;

      const sheetContent = (
        <div
          key={`list-page-${pageNum}`}
          className="a4-page a4-page-landscape"
        >
          <div className="mb-2 flex items-end justify-between border-b-2 border-slate-900 pb-1">
            <div>
              <div className="text-[9px] font-semibold text-slate-600">
                工事管理＋
              </div>
              <h1 className="text-sm font-bold">
                {sheetTitle || '工事一覧表'}
                {projectPages.length > 1
                  ? `（${pageNum}/${projectPages.length}ページ）`
                  : ''}
              </h1>
            </div>
            <div className="text-[9.5px] text-slate-700 font-mono-tabular">
              出力日: {todayStr} / 全件数: {projects.length}件 · ページ {pageNum}{' '}
              / {projectPages.length}
            </div>
          </div>

          <table className="print-table w-full border-collapse">
            <ProjectListColGroup />
            <thead>
              <tr>
                <th rowSpan={2} className="text-center align-middle">
                  元請/下請
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  工種
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  公共/民間
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  発注者
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  工事名
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  工事場所
                </th>
                <th colSpan={2} className="text-center align-middle">
                  請負金額
                </th>
                <th colSpan={3} className="text-center align-middle">
                  入金確認
                </th>
                <th colSpan={2} className="text-center align-middle">
                  着工
                </th>
                <th colSpan={2} className="text-center align-middle">
                  完成
                </th>
                <th rowSpan={2} className="text-center align-middle">
                  備考
                </th>
              </tr>
              <tr>
                <th className="text-center align-middle">税込(円)</th>
                <th className="text-center align-middle">税抜(千円)</th>
                <th className="text-center align-middle">確認</th>
                <th className="text-center align-middle">請求日</th>
                <th className="text-center align-middle">入金日</th>
                <th className="text-center align-middle">着工日</th>
                <th className="text-center align-middle">状態</th>
                <th className="text-center align-middle">完成日</th>
                <th className="text-center align-middle">状態</th>
              </tr>
            </thead>
            <tbody>
              {pageRows.length === 0 ? (
                <tr>
                  {Array.from({length: 16}).map((_, i) => (
                    <td key={i} className="h-6 text-center text-slate-400">
                      {i === 4 ? '（登録データなし）' : '\u00A0'}
                    </td>
                  ))}
                </tr>
              ) : (
                pageRows.map((p) => (
                  <tr key={p._rowKey}>
                    <td className="text-center">{p.contractRole || '\u00A0'}</td>
                    <td className="text-center">{p.workType || '\u00A0'}</td>
                    <td className="text-center">{p.sector || '\u00A0'}</td>
                    <td>{p.client || '\u00A0'}</td>
                    <td className="font-medium">{p.projectName || '\u00A0'}</td>
                    <td>{p.location || '\u00A0'}</td>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(p.contractAmountTaxIncl)}
                    </td>
                    <td className="text-right font-mono-tabular">
                      {formatNumber(p.contractAmountTaxExclThousands)}
                    </td>
                    <td className="text-center">
                      {p.paymentChecked ? '済' : '未'}
                    </td>
                    <td className="text-center font-mono-tabular">
                      {p.invoiceDate || '\u00A0'}
                    </td>
                    <td className="text-center font-mono-tabular">
                      {p.paymentDate || '\u00A0'}
                    </td>
                    <td className="text-center font-mono-tabular">
                      {p.startDate || '\u00A0'}
                    </td>
                    <td className="text-center">{p.startStatus || '\u00A0'}</td>
                    <td className="text-center font-mono-tabular">
                      {p.completionDate || '\u00A0'}
                    </td>
                    <td className="text-center">
                      {p.completionStatus || '\u00A0'}
                    </td>
                    <td>{p.notes || '\u00A0'}</td>
                  </tr>
                ))
              )}
            </tbody>
            {isLastPage && (
              <tfoot>
                <tr className="font-bold">
                  <td colSpan={6} className="text-right">
                    総合計（全{projects.length}件）
                  </td>
                  <td className="text-right font-mono-tabular">
                    {formatCurrency(totalIncl)}
                  </td>
                  <td className="text-right font-mono-tabular">
                    {formatNumber(totalExcl)}
                  </td>
                  <td colSpan={8}>{'\u00A0'}</td>
                </tr>
              </tfoot>
            )}
          </table>

          <div className="mt-auto pt-1.5 flex items-center justify-between border-t border-slate-300 text-[8.5pt] text-slate-500">
            <span>工事管理＋ — 工事一覧表（A4横向き）</span>
            <span className="font-mono-tabular">
              {pageNum} / {projectPages.length}
            </span>
          </div>
        </div>
      );

      return isPreview
        ? wrapPreviewPage(pageNum, projectPages.length, sheetContent)
        : sheetContent;
    });
  };

  const renderCostLedgerPages = (isPreview: boolean) => {
    const proj = selectedProject;
    if (!proj) return null;

    const ledger = costLedgers[proj.id];
    const initialExcl =
      ledger?.initialContractExcl ??
      calcTaxExclYenFromProject(
        proj.contractAmountTaxIncl,
        proj.contractAmountTaxExclThousands,
      );
    const changeExcl = ledger?.changeAmountExcl ?? 0;
    const totalContractExcl = initialExcl + changeExcl;
    const allItems = ledger?.items ?? [];

    let mat = 0;
    let out = 0;
    let exp = 0;
    for (const it of allItems) {
      if (it.category === '材料費') mat += it.amount;
      else if (it.category === '外注費') out += it.amount;
      else exp += it.amount;
    }
    const costTotal = mat + out + exp;
    const addedValue = totalContractExcl - costTotal;
    const addedRate =
      totalContractExcl > 0 ? (addedValue / totalContractExcl) * 100 : 0;

    return costItemPages.map((pageItems, pageIndex) => {
      const isFirstPage = pageIndex === 0;
      const isLastPage = pageIndex === costItemPages.length - 1;
      const pageNum = pageIndex + 1;
      const blankRowCount =
        costItemPages.length === 1
          ? Math.max(0, MIN_COST_LEDGER_PRINT_ROWS - pageItems.length)
          : 0;

      const sheetContent = (
        <div
          key={`cost-page-${pageNum}`}
          className="a4-page a4-page-portrait"
        >
          {/* Page Header */}
          <div className="mb-2.5 flex items-end justify-between border-b-2 border-slate-900 pb-1.5">
            <div>
              <div className="text-[9px] font-semibold text-slate-600">
                工事管理＋
              </div>
              <h1 className="text-base font-bold tracking-wider">
                工 事 原 価 台 帳
                {!isFirstPage ? `（続き — ${proj.projectName}）` : ''}
              </h1>
            </div>
            <span className="text-[10px] font-mono-tabular text-slate-700">
              印刷日: {todayStr} · ページ {pageNum} / {costItemPages.length}
            </span>
          </div>

          {/* Summary Blocks on Page 1 Only */}
          {isFirstPage && (
            <div className="mb-3 grid grid-cols-12 gap-2.5">
              <table className="col-span-7 print-table border-collapse">
                <colgroup>
                  <col style={{width: '23%'}} />
                  <col style={{width: '31%'}} />
                  <col style={{width: '18%'}} />
                  <col style={{width: '28%'}} />
                </colgroup>
                <tbody>
                  <tr>
                    <th className="text-left">工事名</th>
                    <td colSpan={3} className="font-semibold">
                      {proj.projectName || '\u00A0'}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">工事場所</th>
                    <td colSpan={3}>{proj.location || '\u00A0'}</td>
                  </tr>
                  <tr>
                    <th className="text-left">発注者</th>
                    <td colSpan={3}>{proj.client || '\u00A0'}</td>
                  </tr>
                  <tr>
                    <th className="text-left">工期</th>
                    <td colSpan={3} className="font-mono-tabular">
                      {(ledger?.periodStart ?? proj.startDate) || '未定'} 〜{' '}
                      {(ledger?.periodEnd ?? proj.completionDate) || '未定'}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">当初請負額</th>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(initialExcl)}
                    </td>
                    <th className="text-left">増減額</th>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(changeExcl)}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">合計請負額</th>
                    <td
                      colSpan={3}
                      className="text-right font-bold font-mono-tabular"
                    >
                      {formatCurrency(totalContractExcl)}（税抜）
                    </td>
                  </tr>
                </tbody>
              </table>

              <table className="col-span-5 print-table border-collapse">
                <colgroup>
                  <col style={{width: '36%'}} />
                  <col style={{width: '64%'}} />
                </colgroup>
                <tbody>
                  <tr>
                    <th className="text-left">材料費</th>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(mat)}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">外注費</th>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(out)}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">経費</th>
                    <td className="text-right font-mono-tabular">
                      {formatCurrency(exp)}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">原価合計</th>
                    <td className="text-right font-bold font-mono-tabular">
                      {formatCurrency(costTotal)}
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">付加価値</th>
                    <td
                      className={`text-right font-bold font-mono-tabular ${
                        addedValue < 0 ? 'text-red-600' : ''
                      }`}
                    >
                      {formatCurrency(addedValue)}（{formatPercent(addedRate)}）
                    </td>
                  </tr>
                  <tr>
                    <th className="text-left">固定費メモ</th>
                    <td>{ledger?.fixedCostMemo || '\u00A0'}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          )}

          {/* Detail Line Items Table */}
          <table className="print-table w-full border-collapse">
            <CostDetailColGroup />
            <thead>
              <tr>
                <th className="text-center align-middle">日付</th>
                <th className="text-center align-middle">科目</th>
                <th className="text-center align-middle">取引先</th>
                <th className="text-center align-middle">摘要</th>
                <th className="text-center align-middle">数量</th>
                <th className="text-center align-middle">単価</th>
                <th className="text-center align-middle">金額</th>
              </tr>
            </thead>
            <tbody>
              {pageItems.map((it) => (
                <tr key={it.id}>
                  <td className="text-center font-mono-tabular">
                    {it.date || '\u00A0'}
                  </td>
                  <td className="text-center">{it.category || '\u00A0'}</td>
                  <td>{it.supplier || '\u00A0'}</td>
                  <td>{it.description || '\u00A0'}</td>
                  <td className="text-right font-mono-tabular">
                    {it.quantity !== '' ? it.quantity : '\u00A0'}
                  </td>
                  <td className="text-right font-mono-tabular">
                    {it.unitPrice !== ''
                      ? formatCurrency(Number(it.unitPrice))
                      : '\u00A0'}
                  </td>
                  <td className="text-right font-mono-tabular">
                    {formatCurrency(it.amount)}
                  </td>
                </tr>
              ))}

              {Array.from({length: blankRowCount}).map((_, idx) => (
                <tr key={`blank-${idx}`}>
                  <td className="h-5">{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                  <td>{'\u00A0'}</td>
                </tr>
              ))}
            </tbody>
            {isLastPage && (
              <tfoot>
                <tr className="font-bold">
                  <td colSpan={6} className="text-right">
                    原価合計（明細 {allItems.length}件）
                  </td>
                  <td className="text-right font-mono-tabular">
                    {formatCurrency(costTotal)}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>

          <div className="mt-auto pt-1.5 flex items-center justify-between border-t border-slate-300 text-[8.5pt] text-slate-500">
            <span>工事管理＋ — 工事原価台帳（A4縦向き）</span>
            <span className="font-mono-tabular">
              {pageNum} / {costItemPages.length}
            </span>
          </div>
        </div>
      );

      return isPreview
        ? wrapPreviewPage(pageNum, costItemPages.length, sheetContent)
        : sheetContent;
    });
  };

  const renderAllPages = (isPreview: boolean) =>
    target.type === 'project-list'
      ? renderProjectListPages(isPreview)
      : renderCostLedgerPages(isPreview);

  return (
    <>
      {/* Screen Preview Modal */}
      <div
        className="no-print fixed inset-0 z-50 flex flex-col bg-slate-800/85"
        role="dialog"
        aria-modal="true"
      >
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-white px-6 py-3.5">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">
              工事管理＋ — A4印刷・PDF保存プレビュー（
              {isLandscape
                ? 'A4横向き 297×210mm / 工事一覧表'
                : 'A4縦向き 210×297mm / 工事原価台帳'}
              {' · '}全{totalPages}ページ）
            </h2>
            <p className="text-xs text-slate-500">
              A4用紙の実寸比率（余白10mm）で各ページを表示しています（表示倍率:{' '}
              {Math.round(activeScale * 100)}%）。「印刷 / PDFに保存」からA4でそのまま出力できます。
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() =>
                setZoomMode((m) => (m === 'fit' ? 'actual' : 'fit'))
              }
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              {zoomMode === 'fit' ? (
                <>
                  <Maximize2 className="h-3.5 w-3.5" />
                  <span>100%実寸表示</span>
                </>
              ) : (
                <>
                  <Minimize2 className="h-3.5 w-3.5" />
                  <span>画面幅にフィット</span>
                </>
              )}
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer whitespace-nowrap"
            >
              <Printer className="h-4 w-4" />
              <span>印刷 / PDFに保存</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              <X className="h-4 w-4 inline mr-1" />
              閉じる
            </button>
          </div>
        </div>

        <div
          ref={previewContainerRef}
          className="flex-1 overflow-auto p-6 bg-slate-700/90"
        >
          <div className="w-max min-w-full flex flex-col items-center gap-6">
            {renderAllPages(true)}
          </div>
        </div>
      </div>

      {/* Dedicated Print-Only Output Container */}
      <div className="print-only-container">{renderAllPages(false)}</div>
    </>
  );
};
