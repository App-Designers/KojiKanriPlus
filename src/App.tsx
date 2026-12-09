import {
  AlertCircle,
  BookOpen,
  CheckCircle2,
  ChevronDown,
  Download,
  FileSpreadsheet,
  FolderOpen,
  HardDriveDownload,
  Printer,
  RotateCcw,
  Save,
  Settings2,
  Trash2,
  Upload,
  Wrench,
  X,
} from 'lucide-react';
import React, {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {ConfirmDialog} from './components/ConfirmDialog';
import {CostLedgerDrawer} from './components/CostLedgerDrawer';
import {HelpGuideModal} from './components/HelpGuideModal';
import {MappingAndMasterModal} from './components/MappingAndMasterModal';
import {OfflineBanner, PWAInstallButton} from './components/PWAInstallButton';
import {PrintPreviewModal} from './components/PrintPreviewModal';
import {ProjectCreateModal} from './components/ProjectCreateModal';
import {ProjectEditModal} from './components/ProjectEditModal';
import {ProjectListTable} from './components/ProjectListTable';
import {ResetWorkspaceModal} from './components/ResetWorkspaceModal';
import {SaveAsFilenameModal} from './components/SaveAsFilenameModal';
import {ToggleArrow} from './components/ToggleArrow';
import {SAMPLE_COST_LEDGERS} from './data/sampleData';
import {
  autoDetectProjectListMapping,
  createSampleCostLedgerWorkbook,
  createSampleProjectListWorkbook,
  downloadBufferAsExcel,
  exportCostLedgersToExcel,
  exportProjectListWorkbook,
  extractDropdownOptionsFromWorkbook,
  extractExcelHandleFromDataTransfer,
  getSheetNames,
  loadWorkbookFromBuffer,
  openExcelWithPicker,
  parseCostLedgerWorkbook,
  parseProjectsFromExcel,
  saveBufferToFileHandle,
  saveExcelWithPicker,
  supportsFileSystemAccess,
  supportsSaveFilePicker,
  syncCostLedgerSheetInWorkbook,
  writeWorkbookToBuffer,
} from './services/excelEngine';
import type {
  ConstructionProject,
  CostLedgerData,
  CostWorkbookState,
  DropdownMasters,
  ParsedCostSheet,
  PrintTarget,
  ProjectListMapping,
  WorkbookState,
} from './types/ledger';
import {
  calcTaxExclYenFromProject,
  formatCurrency,
  formatNumber,
  formatPercent,
  formatTimestampForDisplay,
  formatTimestampForFile,
  parsePeriodRangeText,
} from './utils/format';
import {
  loadAllCostLedgers,
  loadDropdownMasters,
  loadProjectListMapping,
  loadProjectListSummaryExpanded,
  loadSheetLinks,
  mergeMasterValues,
  saveAllCostLedgers,
  saveDropdownMasters,
  saveProjectListMapping,
  saveProjectListSummaryExpanded,
  saveSheetLinks,
} from './utils/storage';

interface ToastState {
  id: number;
  tone: 'success' | 'error' | 'info';
  text: string;
}

const EMPTY_WB: WorkbookState = {
  workbook: null,
  fileName: '',
  fileHandle: null,
  sheetNames: [],
  isSample: false,
  existingRowNumbers: [],
};

const EMPTY_COST_WB: CostWorkbookState = {
  workbook: null,
  fileName: '',
  fileHandle: null,
  sheetNames: [],
  parsedSheets: {},
  isSample: false,
};

function parsedSheetToCostLedger(
  proj: ConstructionProject,
  sheet: ParsedCostSheet,
): CostLedgerData {
  const fallbackExcl = calcTaxExclYenFromProject(
    proj.contractAmountTaxIncl,
    proj.contractAmountTaxExclThousands,
  );
  const parsedPeriod = parsePeriodRangeText(sheet.meta.periodInSheet);
  return {
    projectKey: proj.id,
    sheetName: sheet.sheetName,
    initialContractExcl:
      sheet.initialContractExcl > 0 ? sheet.initialContractExcl : fallbackExcl,
    changeAmountExcl: sheet.changeAmountExcl || 0,
    fixedCostMemo: sheet.fixedCostMemo || '',
    periodStart: sheet.periodStart ?? (parsedPeriod.start || proj.startDate || ''),
    periodEnd: sheet.periodEnd ?? (parsedPeriod.end || proj.completionDate || ''),
    items: sheet.items.map((it) => ({...it})),
    updatedAt: new Date().toISOString().slice(0, 10),
  };
}

export default function App() {
  const [projects, setProjects] = useState<ConstructionProject[]>([]);
  const [wbState, setWbState] = useState<WorkbookState>(EMPTY_WB);
  const [costWbState, setCostWbState] =
    useState<CostWorkbookState>(EMPTY_COST_WB);

  const [mapping, setMapping] = useState<ProjectListMapping>(() =>
    loadProjectListMapping(),
  );
  const [listSummaryExpanded, setListSummaryExpanded] = useState(() =>
    loadProjectListSummaryExpanded(),
  );
  const toggleListSummaryExpanded = () => {
    setListSummaryExpanded((prev) => {
      const next = !prev;
      saveProjectListSummaryExpanded(next);
      return next;
    });
  };
  const [masters, setMasters] = useState<DropdownMasters>(() =>
    loadDropdownMasters(),
  );
  const [costLedgers, setCostLedgers] = useState<
    Record<string, CostLedgerData>
  >(() => loadAllCostLedgers());
  const [sheetLinks, setSheetLinks] = useState<Record<string, string>>(() =>
    loadSheetLinks(),
  );

  const [dirtyList, setDirtyList] = useState(false);
  const [dirtyCostWorkbook, setDirtyCostWorkbook] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [dragOverTarget, setDragOverTarget] = useState<'list' | 'cost' | null>(
    null,
  );

  const [navState, setNavState] = useState<{
    history: (string | null)[];
    index: number;
  }>({history: [null], index: 0});
  const selectedProjectKey = navState.history[navState.index] ?? null;
  const canGoBack = navState.index > 0;
  const canGoForward = navState.index < navState.history.length - 1;

  const navigateTo = useCallback((nextKey: string | null) => {
    setNavState((prev) => {
      const cur = prev.history[prev.index] ?? null;
      if (cur === nextKey) return prev;
      const nextHist = [...prev.history.slice(0, prev.index + 1), nextKey];
      return {history: nextHist, index: nextHist.length - 1};
    });
  }, []);

  const handleGoBack = useCallback(() => {
    setNavState((prev) =>
      prev.index > 0 ? {...prev, index: prev.index - 1} : prev,
    );
  }, []);

  const handleGoForward = useCallback(() => {
    setNavState((prev) =>
      prev.index < prev.history.length - 1
        ? {...prev, index: prev.index + 1}
        : prev,
    );
  }, []);

  const resetNavigation = useCallback(() => {
    setNavState({history: [null], index: 0});
  }, []);

  const [createModalOpen, setCreateModalOpen] = useState(false);
  const [editModal, setEditModal] = useState<{
    open: boolean;
    mode: 'edit' | 'duplicate';
    project: ConstructionProject | null;
  }>({open: false, mode: 'edit', project: null});

  const [mappingModal, setMappingModal] = useState<{
    open: boolean;
    tab: 'mapping' | 'masters';
  }>({open: false, tab: 'mapping'});
  const [helpOpen, setHelpOpen] = useState(false);
  const [resetModalOpen, setResetModalOpen] = useState(false);
  const [printTarget, setPrintTarget] = useState<PrintTarget | null>(null);
  const [toast, setToast] = useState<ToastState | null>(null);
  const [saveError, setSaveError] = useState<{
    target: string;
    detail: string;
  } | null>(null);
  const [lastSavedInfo, setLastSavedInfo] = useState<{
    list?: {fileName: string; savedAt: string};
    cost?: {fileName: string; savedAt: string};
  }>({});
  const [saveAsPrompt, setSaveAsPrompt] = useState<{
    open: boolean;
    target: 'list' | 'cost' | 'export';
    title: string;
    initialFileName: string;
    notice: string;
    buffer: ArrayBuffer;
    nextRowNumbers?: number[];
    nextParsed?: Record<string, ParsedCostSheet>;
  } | null>(null);
  const [openHeaderMenu, setOpenHeaderMenu] = useState<
    'excel' | 'tools' | 'save' | null
  >(null);

  const [confirmState, setConfirmState] = useState<{
    open: boolean;
    title: string;
    description: string;
    confirmLabel: string;
    tone: 'danger' | 'primary';
    onConfirm: () => void;
  }>({
    open: false,
    title: '',
    description: '',
    confirmLabel: '実行する',
    tone: 'danger',
    onConfirm: () => {},
  });

  const listFileInputRef = useRef<HTMLInputElement>(null);
  const costFileInputRef = useRef<HTMLInputElement>(null);
  const jsonRestoreInputRef = useRef<HTMLInputElement>(null);
  const excelMenuRef = useRef<HTMLDivElement>(null);
  const toolsMenuRef = useRef<HTMLDivElement>(null);
  const saveMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!openHeaderMenu) return;
    const handlePointerDown = (e: MouseEvent) => {
      const target = e.target as Node | null;
      if (!target) return;
      if (excelMenuRef.current?.contains(target)) return;
      if (toolsMenuRef.current?.contains(target)) return;
      if (saveMenuRef.current?.contains(target)) return;
      setOpenHeaderMenu(null);
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setOpenHeaderMenu(null);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [openHeaderMenu]);

  const showToast = useCallback((tone: ToastState['tone'], text: string) => {
    const id = Date.now();
    setToast({id, tone, text});
    setTimeout(() => {
      setToast((prev) => (prev?.id === id ? null : prev));
    }, 4500);
  }, []);

  const loadSampleWorkspace = useCallback(
    async (overwrite = false) => {
      const sampleList = await createSampleProjectListWorkbook();
      const sampleCost = await createSampleCostLedgerWorkbook(
        sampleList.records,
      );

      setProjects(sampleList.records);
      setWbState({
        workbook: sampleList.workbook,
        fileName: '令和8年度★工事一覧表_サンプル.xlsx',
        fileHandle: null,
        sheetNames: getSheetNames(sampleList.workbook),
        isSample: true,
        existingRowNumbers: sampleList.existingRowNumbers,
      });

      setCostWbState({
        workbook: sampleCost.workbook,
        fileName: '工事原価台帳_サンプル.xlsx',
        fileHandle: null,
        sheetNames: sampleCost.sheetNames,
        parsedSheets: sampleCost.parsedSheets,
        isSample: true,
      });

      setDirtyList(false);
      setDirtyCostWorkbook(false);
      resetNavigation();

      setSheetLinks((prev) => {
        const next = overwrite
          ? {...sampleCost.sheetLinks}
          : {...sampleCost.sheetLinks, ...prev};
        saveSheetLinks(next);
        return next;
      });

      setCostLedgers((prev) => {
        const next = overwrite
          ? {...SAMPLE_COST_LEDGERS}
          : {...SAMPLE_COST_LEDGERS, ...prev};
        saveAllCostLedgers(next);
        return next;
      });
    },
    [resetNavigation],
  );

  useEffect(() => {
    void loadSampleWorkspace(false);
  }, [loadSampleWorkspace]);

  // Warn before unload if either Excel workbook has unsaved changes
  useEffect(() => {
    if (!dirtyList && !dirtyCostWorkbook) return;
    const handler = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', handler);
    return () => window.removeEventListener('beforeunload', handler);
  }, [dirtyList, dirtyCostWorkbook]);

  // Merge local edited costLedgers with any linked parsedSheets not yet locally materialized
  const effectiveCostLedgers = useMemo(() => {
    const merged: Record<string, CostLedgerData> = {...costLedgers};
    for (const p of projects) {
      const linkedSheet = sheetLinks[p.id];
      if (!merged[p.id] && linkedSheet && costWbState.parsedSheets[linkedSheet]) {
        merged[p.id] = parsedSheetToCostLedger(
          p,
          costWbState.parsedSheets[linkedSheet],
        );
      } else if (merged[p.id] && linkedSheet && !merged[p.id].sheetName) {
        merged[p.id] = {...merged[p.id], sheetName: linkedSheet};
      }
    }
    return merged;
  }, [projects, costLedgers, sheetLinks, costWbState.parsedSheets]);

  const kpi = useMemo(() => {
    const totalTaxIncl = projects.reduce(
      (s, p) => s + p.contractAmountTaxIncl,
      0,
    );
    const totalExclThousands = projects.reduce(
      (s, p) => s + p.contractAmountTaxExclThousands,
      0,
    );
    const unpaidCount = projects.filter((p) => !p.paymentChecked).length;

    let costRegisteredCount = 0;
    let totalCost = 0;
    let totalContractExclForCost = 0;
    let deficitCount = 0;

    for (const p of projects) {
      const ledger = effectiveCostLedgers[p.id];
      if (!ledger || ledger.items.length === 0) continue;
      costRegisteredCount += 1;
      const cSum = ledger.items.reduce(
        (s, it) => s + (Number(it.amount) || 0),
        0,
      );
      const baseExcl =
        ledger.initialContractExcl ??
        calcTaxExclYenFromProject(
          p.contractAmountTaxIncl,
          p.contractAmountTaxExclThousands,
        );
      const contractExcl = baseExcl + (ledger.changeAmountExcl || 0);
      totalCost += cSum;
      totalContractExclForCost += contractExcl;
      if (contractExcl - cSum < 0) deficitCount += 1;
    }

    const totalAddedValue = totalContractExclForCost - totalCost;
    const avgAddedRate =
      totalContractExclForCost > 0
        ? (totalAddedValue / totalContractExclForCost) * 100
        : 0;

    return {
      count: projects.length,
      unpaidCount,
      totalTaxIncl,
      totalExclThousands,
      costRegisteredCount,
      totalCost,
      totalAddedValue,
      avgAddedRate,
      deficitCount,
    };
  }, [projects, effectiveCostLedgers]);

  const selectedProject = useMemo(
    () => projects.find((p) => p.id === selectedProjectKey) ?? null,
    [projects, selectedProjectKey],
  );

  // --------------------------------------------------------------------------
  // 1. 工事一覧表 Excel 読込・保存
  // --------------------------------------------------------------------------
  const ingestListExcelBuffer = useCallback(
    async (
      buffer: ArrayBuffer,
      fileName: string,
      fileHandle: FileSystemFileHandle | null,
    ) => {
      try {
        const wb = await loadWorkbookFromBuffer(buffer);
        const sheets = getSheetNames(wb);
        const detectedMapping = autoDetectProjectListMapping(wb, mapping);
        setMapping(detectedMapping);
        saveProjectListMapping(detectedMapping);

        const parsed = parseProjectsFromExcel(wb, detectedMapping);
        const extractedDropdowns = extractDropdownOptionsFromWorkbook(
          wb,
          detectedMapping,
          parsed.records,
        );
        const mergedMasters = mergeMasterValues(masters, extractedDropdowns);
        setMasters(mergedMasters);
        saveDropdownMasters(mergedMasters);

        setProjects(parsed.records);
        setWbState({
          workbook: wb,
          fileName,
          fileHandle,
          sheetNames: sheets,
          isSample: false,
          existingRowNumbers: parsed.existingRowNumbers,
        });
        setDirtyList(false);
        resetNavigation();
        showToast(
          'success',
          `工事一覧表「${fileName}」（シート: ${detectedMapping.sheetName}）から ${parsed.records.length} 件を読み込みました。`,
        );
      } catch (err) {
        const msg =
          err instanceof Error
            ? err.message
            : '工事一覧表Excelの読み込みに失敗しました。';
        showToast('error', `読込エラー: ${msg}`);
      }
    },
    [mapping, masters, resetNavigation, showToast],
  );

  const handleSelectListExcelClick = async () => {
    if (supportsFileSystemAccess()) {
      try {
        const picked = await openExcelWithPicker();
        if (!picked) return;
        await ingestListExcelBuffer(
          picked.buffer,
          picked.fileName,
          picked.fileHandle,
        );
        return;
      } catch (err) {
        if (err instanceof DOMException && err.name === 'AbortError') return;
      }
    }
    listFileInputRef.current?.click();
  };

  const handleListFileInput = async (
    e: React.ChangeEvent<HTMLInputElement>,
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const buffer = await file.arrayBuffer();
    await ingestListExcelBuffer(buffer, file.name, null);
  };

  const handleDropListExcel = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragOverTarget(null);
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      showToast('error', '.xlsx 形式のExcelファイルを選択してください。');
      return;
    }
    const handlePromise = extractExcelHandleFromDataTransfer(e.dataTransfer);
    const [buffer, fileHandle] = await Promise.all([
      file.arrayBuffer(),
      handlePromise,
    ]);
    await ingestListExcelBuffer(buffer, file.name, fileHandle);
  };

  const handleSaveListToExcel = async (options?: {
    mode?: 'smart' | 'overwrite' | 'saveAs';
  }) => {
    if (!wbState.workbook) {
      showToast(
        'info',
        '工事一覧表のExcelブックがまだ読み込まれていません。',
      );
      return;
    }
    const mode = options?.mode ?? 'smart';
    setIsSaving(true);
    setSaveError(null);
    try {
      const {buffer, nextRowNumbers} = await exportProjectListWorkbook(
        wbState.workbook,
        mapping,
        wbState.existingRowNumbers,
        projects,
      );
      const suggestedName = wbState.fileName || '令和8年度★工事一覧表.xlsx';

      if (mode !== 'saveAs' && wbState.fileHandle) {
        await saveBufferToFileHandle(wbState.fileHandle, buffer);
        const savedAt = formatTimestampForDisplay();
        setWbState((prev) => ({...prev, existingRowNumbers: nextRowNumbers}));
        setDirtyList(false);
        setLastSavedInfo((prev) => ({
          ...prev,
          list: {fileName: wbState.fileName, savedAt},
        }));
        showToast(
          'success',
          `${wbState.fileName} に上書き保存しました（${savedAt}）`,
        );
        return;
      }

      const redirectedFromOverwrite =
        mode === 'overwrite' && !wbState.fileHandle;
      if (redirectedFromOverwrite) {
        showToast(
          'info',
          '保存先ファイルが未連携のため、「名前を付けて保存」で保存先を指定してください。',
        );
      }

      if (supportsSaveFilePicker()) {
        const outcome = await saveExcelWithPicker(buffer, suggestedName);
        if (outcome.kind === 'cancelled') {
          return;
        }
        if (outcome.kind === 'saved') {
          const savedAt = formatTimestampForDisplay();
          setWbState((prev) => ({
            ...prev,
            fileHandle: outcome.fileHandle,
            fileName: outcome.fileName,
            isSample: false,
            existingRowNumbers: nextRowNumbers,
          }));
          setDirtyList(false);
          setLastSavedInfo((prev) => ({
            ...prev,
            list: {fileName: outcome.fileName, savedAt},
          }));
          showToast(
            'success',
            `${outcome.fileName} に保存しました（${savedAt}／次回から上書き保存可能）`,
          );
          return;
        }
      }

      setSaveAsPrompt({
        open: true,
        target: 'list',
        title: '名前を付けて保存（工事一覧表）',
        initialFileName: suggestedName,
        notice: redirectedFromOverwrite
          ? '保存先ハンドルが未連携かつフォルダ選択ダイアログが利用できない環境のため、ファイル名を指定してダウンロード保存します。'
          : 'お使いのブラウザ／表示環境では保存先フォルダの直接指定が利用できないため、ファイル名を指定してダウンロード保存します。',
        buffer,
        nextRowNumbers,
      });
    } catch (err) {
      const detail =
        err instanceof Error ? err.message : 'Excelの保存に失敗しました。';
      setSaveError({target: '工事一覧表Excelの保存', detail});
      showToast(
        'error',
        `保存エラー（元ファイル・アプリ内データは保持されています）: ${detail}`,
      );
    } finally {
      setIsSaving(false);
    }
  };

  const handleBackupListExcel = async () => {
    if (!wbState.workbook) return;
    setIsSaving(true);
    setSaveError(null);
    try {
      const {buffer} = await exportProjectListWorkbook(
        wbState.workbook,
        mapping,
        wbState.existingRowNumbers,
        projects,
      );
      const stamp = formatTimestampForFile();
      const base = (wbState.fileName || '令和8年度★工事一覧表.xlsx').replace(
        /\.xlsx$/i,
        '',
      );
      downloadBufferAsExcel(buffer, `${base}_backup_${stamp}.xlsx`);
      showToast(
        'success',
        `日付入りバックアップ（${base}_backup_${stamp}.xlsx）を保存しました。`,
      );
    } catch (err) {
      const detail =
        err instanceof Error ? err.message : 'バックアップ保存に失敗しました。';
      setSaveError({target: '工事一覧表Excelのバックアップ保存', detail});
      showToast(
        'error',
        `バックアップ保存エラー（元ファイル・アプリ内データは保持されています）: ${detail}`,
      );
    } finally {
      setIsSaving(false);
    }
  };

  // --------------------------------------------------------------------------
  // 2. 工事原価台帳 Excel（複数シート）読込・紐づけ・シート更新・保存
  // --------------------------------------------------------------------------
  const ingestCostExcelBuffer = useCallback(
    async (
      buffer: ArrayBuffer,
      fileName: string,
      fileHandle: FileSystemFileHandle | null,
    ) => {
      try {
        const wb = await loadWorkbookFromBuffer(buffer);
        const sheetNames = getSheetNames(wb);
        const parsedSheets = parseCostLedgerWorkbook(wb);

        setCostWbState({
          workbook: wb,
          fileName,
          fileHandle,
          sheetNames,
          parsedSheets,
          isSample: false,
        });
        setDirtyCostWorkbook(false);

        // Rehydrate any projects already linked to a sheet name present in the new workbook
        setCostLedgers((prev) => {
          const next = {...prev};
          for (const p of projects) {
            const linked = sheetLinks[p.id];
            if (linked && parsedSheets[linked]) {
              next[p.id] = parsedSheetToCostLedger(p, parsedSheets[linked]);
            }
          }
          saveAllCostLedgers(next);
          return next;
        });

        showToast(
          'success',
          `工事原価台帳「${fileName}」（全${sheetNames.length}シート）を読み込みました。各工事行をクリックして対象シートを選択できます。`,
        );
      } catch (err) {
        const msg =
          err instanceof Error
            ? err.message
            : '工事原価台帳Excelの読み込みに失敗しました。';
        showToast('error', `読込エラー: ${msg}`);
      }
    },
    [projects, sheetLinks, showToast],
  );

  const handleSelectCostExcelClick = async () => {
    if (supportsFileSystemAccess()) {
      try {
        const picked = await openExcelWithPicker();
        if (!picked) return;
        await ingestCostExcelBuffer(
          picked.buffer,
          picked.fileName,
          picked.fileHandle,
        );
        return;
      } catch (err) {
        if (err instanceof DOMException && err.name === 'AbortError') return;
      }
    }
    costFileInputRef.current?.click();
  };

  const handleCostFileInput = async (
    e: React.ChangeEvent<HTMLInputElement>,
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const buffer = await file.arrayBuffer();
    await ingestCostExcelBuffer(buffer, file.name, null);
  };

  const handleDropCostExcel = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragOverTarget(null);
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      showToast('error', '.xlsx 形式のExcelファイルを選択してください。');
      return;
    }
    const handlePromise = extractExcelHandleFromDataTransfer(e.dataTransfer);
    const [buffer, fileHandle] = await Promise.all([
      file.arrayBuffer(),
      handlePromise,
    ]);
    await ingestCostExcelBuffer(buffer, file.name, fileHandle);
  };

  const handleSelectCostSheet = (
    project: ConstructionProject,
    sheetName: string,
  ) => {
    setSheetLinks((prev) => {
      const next = {...prev};
      if (!sheetName) {
        delete next[project.id];
      } else {
        next[project.id] = sheetName;
      }
      saveSheetLinks(next);
      return next;
    });

    if (sheetName && costWbState.parsedSheets[sheetName]) {
      const parsed = costWbState.parsedSheets[sheetName];
      const nextLedger = parsedSheetToCostLedger(project, parsed);
      setCostLedgers((prev) => {
        const next = {...prev, [project.id]: nextLedger};
        saveAllCostLedgers(next);
        return next;
      });
      showToast(
        'info',
        `「${project.projectName}」にシート「${sheetName}」を紐づけました（明細 ${parsed.items.length}行）。`,
      );
    } else if (!sheetName) {
      setCostLedgers((prev) => {
        if (!prev[project.id]) return prev;
        const next = {
          ...prev,
          [project.id]: {...prev[project.id], sheetName: undefined},
        };
        saveAllCostLedgers(next);
        return next;
      });
      showToast('info', `「${project.projectName}」のシート紐づけを解除しました。`);
    }
  };

  const handleReloadFromLinkedSheet = (
    project: ConstructionProject,
    sheetName: string,
  ) => {
    const parsed = costWbState.parsedSheets[sheetName];
    if (!parsed) return;
    const nextLedger = parsedSheetToCostLedger(project, parsed);
    setCostLedgers((prev) => {
      const next = {...prev, [project.id]: nextLedger};
      saveAllCostLedgers(next);
      return next;
    });
    showToast(
      'info',
      `シート「${sheetName}」の元データ（${parsed.items.length}行）で再読込しました。`,
    );
  };

  const handleCreateNewCostSheet = (
    project: ConstructionProject,
    newSheetName: string,
  ) => {
    if (!costWbState.workbook) return;
    const clean = newSheetName.replace(/[\\/*?:[\]]/g, '').trim();
    if (!clean) return;
    if (costWbState.sheetNames.includes(clean)) {
      showToast(
        'error',
        `シート名「${clean}」は既に存在します。別の名前を入力してください。`,
      );
      return;
    }

    const currentLedger: CostLedgerData = effectiveCostLedgers[project.id] ?? {
      projectKey: project.id,
      sheetName: clean,
      initialContractExcl: calcTaxExclYenFromProject(
        project.contractAmountTaxIncl,
        project.contractAmountTaxExclThousands,
      ),
      changeAmountExcl: 0,
      fixedCostMemo: '',
      periodStart: project.startDate,
      periodEnd: project.completionDate,
      items: [],
      updatedAt: new Date().toISOString().slice(0, 10),
    };

    const ledgerWithSheet: CostLedgerData = {
      ...currentLedger,
      sheetName: clean,
    };

    const meta = syncCostLedgerSheetInWorkbook(
      costWbState.workbook,
      clean,
      project,
      ledgerWithSheet,
    );

    const newParsed: ParsedCostSheet = {
      sheetName: clean,
      meta,
      periodStart: ledgerWithSheet.periodStart,
      periodEnd: ledgerWithSheet.periodEnd,
      initialContractExcl: ledgerWithSheet.initialContractExcl,
      changeAmountExcl: ledgerWithSheet.changeAmountExcl,
      fixedCostMemo: ledgerWithSheet.fixedCostMemo,
      items: ledgerWithSheet.items.map((it) => ({...it})),
    };

    setCostWbState((prev) => ({
      ...prev,
      sheetNames: [...prev.sheetNames, clean],
      parsedSheets: {...prev.parsedSheets, [clean]: newParsed},
    }));

    setSheetLinks((prev) => {
      const next = {...prev, [project.id]: clean};
      saveSheetLinks(next);
      return next;
    });

    setCostLedgers((prev) => {
      const next = {...prev, [project.id]: ledgerWithSheet};
      saveAllCostLedgers(next);
      return next;
    });

    setDirtyCostWorkbook(true);
    showToast(
      'success',
      `原価台帳ブックに新シート「${clean}」を作成し、紐づけました。`,
    );
  };

  const syncAllLinkedSheetsIntoCostWorkbook = () => {
    if (!costWbState.workbook) return null;
    const nextParsedSheets = {...costWbState.parsedSheets};

    for (const proj of projects) {
      const linkedSheet = sheetLinks[proj.id];
      const ledger = effectiveCostLedgers[proj.id];
      if (!linkedSheet || !ledger) continue;
      if (!costWbState.sheetNames.includes(linkedSheet)) continue;

      const updatedMeta = syncCostLedgerSheetInWorkbook(
        costWbState.workbook,
        linkedSheet,
        proj,
        ledger,
        nextParsedSheets[linkedSheet]?.meta,
      );

      nextParsedSheets[linkedSheet] = {
        sheetName: linkedSheet,
        meta: updatedMeta,
        periodStart: ledger.periodStart,
        periodEnd: ledger.periodEnd,
        initialContractExcl: ledger.initialContractExcl,
        changeAmountExcl: ledger.changeAmountExcl,
        fixedCostMemo: ledger.fixedCostMemo,
        items: ledger.items.map((it) => ({...it})),
      };
    }
    return nextParsedSheets;
  };

  const handleSaveCostWorkbook = async (options?: {
    mode?: 'smart' | 'overwrite' | 'saveAs';
  }) => {
    if (!costWbState.workbook) {
      showToast(
        'info',
        '工事原価台帳のExcelブックがまだ読み込まれていません。',
      );
      return;
    }
    const mode = options?.mode ?? 'smart';
    setIsSaving(true);
    setSaveError(null);
    try {
      const nextParsed = syncAllLinkedSheetsIntoCostWorkbook();
      const buffer = await writeWorkbookToBuffer(costWbState.workbook);
      const suggestedName = costWbState.fileName || '工事原価台帳.xlsx';

      if (mode !== 'saveAs' && costWbState.fileHandle) {
        await saveBufferToFileHandle(costWbState.fileHandle, buffer);
        const savedAt = formatTimestampForDisplay();
        if (nextParsed) {
          setCostWbState((prev) => ({...prev, parsedSheets: nextParsed}));
        }
        setDirtyCostWorkbook(false);
        setLastSavedInfo((prev) => ({
          ...prev,
          cost: {fileName: costWbState.fileName, savedAt},
        }));
        showToast(
          'success',
          `${costWbState.fileName} に上書き保存しました（${savedAt}）`,
        );
        return;
      }

      const redirectedFromOverwrite =
        mode === 'overwrite' && !costWbState.fileHandle;
      if (redirectedFromOverwrite) {
        showToast(
          'info',
          '保存先ファイルが未連携のため、「名前を付けて保存」で保存先を指定してください。',
        );
      }

      if (supportsSaveFilePicker()) {
        const outcome = await saveExcelWithPicker(buffer, suggestedName);
        if (outcome.kind === 'cancelled') {
          return;
        }
        if (outcome.kind === 'saved') {
          const savedAt = formatTimestampForDisplay();
          setCostWbState((prev) => ({
            ...prev,
            fileHandle: outcome.fileHandle,
            fileName: outcome.fileName,
            isSample: false,
            ...(nextParsed ? {parsedSheets: nextParsed} : {}),
          }));
          setDirtyCostWorkbook(false);
          setLastSavedInfo((prev) => ({
            ...prev,
            cost: {fileName: outcome.fileName, savedAt},
          }));
          showToast(
            'success',
            `${outcome.fileName} に保存しました（${savedAt}／次回から上書き保存可能）`,
          );
          return;
        }
      }

      setSaveAsPrompt({
        open: true,
        target: 'cost',
        title: '名前を付けて保存（工事原価台帳）',
        initialFileName: suggestedName,
        notice: redirectedFromOverwrite
          ? '保存先ハンドルが未連携かつフォルダ選択ダイアログが利用できない環境のため、ファイル名を指定してダウンロード保存します。'
          : 'お使いのブラウザ／表示環境では保存先フォルダの直接指定が利用できないため、ファイル名を指定してダウンロード保存します。',
        buffer,
        nextParsed: nextParsed ?? undefined,
      });
    } catch (err) {
      const detail =
        err instanceof Error
          ? err.message
          : '工事原価台帳Excelの保存に失敗しました。';
      setSaveError({target: '工事原価台帳Excelの保存', detail});
      showToast(
        'error',
        `保存エラー（元ファイル・アプリ内データは保持されています）: ${detail}`,
      );
    } finally {
      setIsSaving(false);
    }
  };

  const handleBackupCostWorkbook = async () => {
    if (!costWbState.workbook) return;
    setIsSaving(true);
    setSaveError(null);
    try {
      syncAllLinkedSheetsIntoCostWorkbook();
      const buffer = await writeWorkbookToBuffer(costWbState.workbook);
      const stamp = formatTimestampForFile();
      const base = (costWbState.fileName || '工事原価台帳.xlsx').replace(
        /\.xlsx$/i,
        '',
      );
      downloadBufferAsExcel(buffer, `${base}_backup_${stamp}.xlsx`);
      showToast(
        'success',
        `日付入りバックアップ（${base}_backup_${stamp}.xlsx）を保存しました。`,
      );
    } catch (err) {
      const detail =
        err instanceof Error ? err.message : 'バックアップ保存に失敗しました。';
      setSaveError({target: '工事原価台帳Excelのバックアップ保存', detail});
      showToast(
        'error',
        `バックアップ保存エラー（元ファイル・アプリ内データは保持されています）: ${detail}`,
      );
    } finally {
      setIsSaving(false);
    }
  };

  const handleDownloadSampleExcels = async () => {
    const sampleList = await createSampleProjectListWorkbook();
    const bufList = await writeWorkbookToBuffer(sampleList.workbook);
    downloadBufferAsExcel(bufList, '令和8年度★工事一覧表_サンプル.xlsx');

    const sampleCost = await createSampleCostLedgerWorkbook(sampleList.records);
    const bufCost = await writeWorkbookToBuffer(sampleCost.workbook);
    setTimeout(() => {
      downloadBufferAsExcel(bufCost, '工事原価台帳_サンプル.xlsx');
    }, 300);

    showToast(
      'success',
      'テスト用「令和8年度★工事一覧表_サンプル.xlsx」と「工事原価台帳_サンプル.xlsx」の2ファイルをダウンロードしました。',
    );
  };

  // Mapping & Masters updates
  const handleSaveMapping = (next: ProjectListMapping) => {
    setMapping(next);
    saveProjectListMapping(next);
    if (wbState.workbook) {
      const parsed = parseProjectsFromExcel(wbState.workbook, next);
      setProjects(parsed.records);
      setWbState((prev) => ({
        ...prev,
        existingRowNumbers: parsed.existingRowNumbers,
      }));
      showToast(
        'info',
        `シート・列マッピングを反映し、${parsed.records.length} 件を再読込しました。`,
      );
    }
  };

  const handleSaveMasters = (next: DropdownMasters) => {
    setMasters(next);
    saveDropdownMasters(next);
  };

  const handleAddMasterWorkType = (newType: string) => {
    const clean = newType.trim();
    if (!clean) return;
    if (!masters.workTypes.includes(clean)) {
      const next = {...masters, workTypes: [...masters.workTypes, clean]};
      setMasters(next);
      saveDropdownMasters(next);
    }
  };

  // Project CRUD
  const handleCreateProjectAppend = (newProject: ConstructionProject) => {
    const normalizedProject: ConstructionProject = {
      ...newProject,
      paymentChecked: newProject.paymentDate.trim()
        ? true
        : newProject.paymentChecked,
    };
    setProjects((prev) => {
      let uniqueId = normalizedProject.id;
      let suffix = 2;
      while (prev.some((p) => p.id === uniqueId)) {
        uniqueId = `${normalizedProject.id}#${suffix++}`;
      }
      return [...prev, {...normalizedProject, id: uniqueId}];
    });
    setDirtyList(true);
    showToast(
      'success',
      `「${normalizedProject.projectName}」を工事一覧表の末尾に追加しました。`,
    );
  };

  const handleEditOrDuplicateProject = (
    updated: ConstructionProject,
    mode: 'edit' | 'duplicate',
    previousId?: string,
  ) => {
    if (mode === 'edit') {
      const prevProj = projects.find((p) => p._rowKey === updated._rowKey);
      const periodChanged =
        prevProj !== undefined &&
        (prevProj.startDate !== updated.startDate ||
          prevProj.completionDate !== updated.completionDate);

      setProjects((prev) =>
        prev.map((p) => (p._rowKey === updated._rowKey ? updated : p)),
      );
      setDirtyList(true);

      const idChanged = Boolean(previousId && previousId !== updated.id);
      const sourceKey = idChanged && previousId ? previousId : updated.id;
      const baseLedger =
        costLedgers[sourceKey] ??
        (periodChanged ? effectiveCostLedgers[sourceKey] : undefined);

      if (baseLedger && (idChanged || periodChanged)) {
        setCostLedgers((prev) => {
          const next = {...prev};
          if (idChanged && previousId) {
            delete next[previousId];
          }
          next[updated.id] = {
            ...baseLedger,
            projectKey: updated.id,
            ...(periodChanged
              ? {
                  periodStart: updated.startDate,
                  periodEnd: updated.completionDate,
                }
              : {}),
          };
          saveAllCostLedgers(next);
          return next;
        });
      }

      if (idChanged && previousId) {
        if (sheetLinks[previousId]) {
          setSheetLinks((prev) => {
            const next = {...prev};
            next[updated.id] = next[previousId];
            delete next[previousId];
            saveSheetLinks(next);
            return next;
          });
        }
        setNavState((prev) => ({
          ...prev,
          history: prev.history.map((k) => (k === previousId ? updated.id : k)),
        }));
      }

      const linkedSheetName =
        (previousId && sheetLinks[previousId]) || sheetLinks[updated.id];
      if (
        periodChanged &&
        costWbState.workbook &&
        linkedSheetName &&
        costWbState.sheetNames.includes(linkedSheetName)
      ) {
        setDirtyCostWorkbook(true);
      }

      showToast('success', `「${updated.projectName}」を更新しました。`);
    } else {
      setProjects((prev) => [...prev, updated]);
      setDirtyList(true);
      showToast(
        'success',
        `「${updated.projectName}」を複製して末尾に追加しました。`,
      );
    }
  };

  const handleDeleteProject = (proj: ConstructionProject) => {
    setConfirmState({
      open: true,
      title: '工事管理＋ — 工事データの削除',
      description: `「${proj.projectName}」を工事一覧表から削除しますか？（Excelへ保存するまでは元ファイルは変更されません）`,
      confirmLabel: '削除する',
      tone: 'danger',
      onConfirm: () => {
        setProjects((prev) => prev.filter((p) => p._rowKey !== proj._rowKey));
        setDirtyList(true);
        setNavState((prev) => {
          const filtered = prev.history.filter((k) => k !== proj.id);
          const deduped: (string | null)[] = [];
          for (const item of filtered) {
            if (
              deduped.length === 0 ||
              deduped[deduped.length - 1] !== item
            ) {
              deduped.push(item);
            }
          }
          if (deduped.length === 0) return {history: [null], index: 0};
          return {
            history: deduped,
            index: Math.min(prev.index, deduped.length - 1),
          };
        });
        setConfirmState((s) => ({...s, open: false}));
        showToast('info', `「${proj.projectName}」を削除しました。`);
      },
    });
  };

  const handleTogglePaymentCheck = (proj: ConstructionProject) => {
    setProjects((prev) =>
      prev.map((p) =>
        p._rowKey === proj._rowKey
          ? {...p, paymentChecked: !p.paymentChecked}
          : p,
      ),
    );
    setDirtyList(true);
  };

  // Cost Ledger Updates & Backup/Restore
  const handleUpdateCostLedger = (
    projectKey: string,
    nextLedger: CostLedgerData,
  ) => {
    setCostLedgers((prev) => {
      const next = {...prev, [projectKey]: nextLedger};
      saveAllCostLedgers(next);
      return next;
    });

    const linkedSheet = sheetLinks[projectKey];
    if (
      costWbState.workbook &&
      linkedSheet &&
      costWbState.sheetNames.includes(linkedSheet)
    ) {
      setDirtyCostWorkbook(true);
    }
  };

  const handleExportCostLedgerExcel = async (singleProjectId?: string) => {
    try {
      const buf = await exportCostLedgersToExcel(
        projects,
        effectiveCostLedgers,
        singleProjectId,
      );
      const stamp = formatTimestampForFile();
      const targetProj = singleProjectId
        ? projects.find((p) => p.id === singleProjectId)
        : null;
      const fname = targetProj
        ? `工事原価台帳_${targetProj.projectName}_${stamp}.xlsx`
        : `全工事原価台帳まとめ_${stamp}.xlsx`;

      if (supportsSaveFilePicker()) {
        const outcome = await saveExcelWithPicker(buf, fname);
        if (outcome.kind === 'cancelled') return;
        if (outcome.kind === 'saved') {
          const savedAt = formatTimestampForDisplay();
          showToast('success', `${outcome.fileName} に保存しました（${savedAt}）`);
          return;
        }
      }

      setSaveAsPrompt({
        open: true,
        target: 'export',
        title: '名前を付けて保存（単体・まとめ原価台帳）',
        initialFileName: fname,
        notice:
          'お使いのブラウザ／表示環境では保存先フォルダの直接指定が利用できないため、ファイル名を指定してダウンロード保存します。',
        buffer: buf,
      });
    } catch (err) {
      showToast(
        'error',
        err instanceof Error
          ? err.message
          : '原価台帳のExcel出力に失敗しました。',
      );
    }
  };

  const handleBackupCostLedgersJson = () => {
    const payload = {
      exportedAt: new Date().toISOString(),
      masters,
      sheetLinks,
      costLedgers: effectiveCostLedgers,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: 'application/json',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `工事原価台帳バックアップ_${formatTimestampForFile()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(
      'success',
      '全工事分の工事原価台帳・シート紐づけデータをJSON保存しました。',
    );
  };

  const handleRestoreCostLedgersJson = async (
    e: React.ChangeEvent<HTMLInputElement>,
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as {
        masters?: Partial<DropdownMasters>;
        sheetLinks?: Record<string, string>;
        costLedgers?: Record<string, CostLedgerData>;
      };
      if (!parsed.costLedgers || typeof parsed.costLedgers !== 'object') {
        throw new Error('有効な工事原価台帳バックアップファイルではありません。');
      }
      const nextLedgers = {...costLedgers, ...parsed.costLedgers};
      setCostLedgers(nextLedgers);
      saveAllCostLedgers(nextLedgers);
      if (parsed.sheetLinks && typeof parsed.sheetLinks === 'object') {
        const nextLinks = {...sheetLinks, ...parsed.sheetLinks};
        setSheetLinks(nextLinks);
        saveSheetLinks(nextLinks);
      }
      if (parsed.masters) {
        const merged = mergeMasterValues(masters, parsed.masters);
        setMasters(merged);
        saveDropdownMasters(merged);
      }
      showToast(
        'success',
        `${Object.keys(parsed.costLedgers).length} 工事分の原価台帳データを復元・統合しました。`,
      );
    } catch (err) {
      showToast(
        'error',
        err instanceof Error ? err.message : 'JSON復元に失敗しました。',
      );
    }
  };

  const handleSaveAsPromptConfirm = (chosenFileName: string) => {
    if (!saveAsPrompt) return;
    downloadBufferAsExcel(saveAsPrompt.buffer, chosenFileName);
    const savedAt = formatTimestampForDisplay();
    if (saveAsPrompt.target === 'list') {
      setWbState((prev) => ({
        ...prev,
        fileName: chosenFileName,
        isSample: false,
        existingRowNumbers:
          saveAsPrompt.nextRowNumbers ?? prev.existingRowNumbers,
      }));
      setDirtyList(false);
      setLastSavedInfo((prev) => ({
        ...prev,
        list: {fileName: chosenFileName, savedAt},
      }));
    } else if (saveAsPrompt.target === 'cost') {
      setCostWbState((prev) => ({
        ...prev,
        fileName: chosenFileName,
        isSample: false,
        ...(saveAsPrompt.nextParsed
          ? {parsedSheets: saveAsPrompt.nextParsed}
          : {}),
      }));
      setDirtyCostWorkbook(false);
      setLastSavedInfo((prev) => ({
        ...prev,
        cost: {fileName: chosenFileName, savedAt},
      }));
    }
    showToast(
      'success',
      `${chosenFileName} に保存しました（${savedAt}／ダウンロード保存）`,
    );
    setSaveAsPrompt(null);
  };

  const handleSaveBothOrPrimary = async () => {
    if (!wbState.workbook && !costWbState.workbook) {
      showToast(
        'info',
        '保存対象のExcelデータがありません。Excelファイルまたはサンプルを読み込んでください。',
      );
      return;
    }
    if (dirtyCostWorkbook && !dirtyList && costWbState.workbook) {
      await handleSaveCostWorkbook({mode: 'smart'});
      return;
    }
    if (wbState.workbook) {
      await handleSaveListToExcel({mode: 'smart'});
    }
    if (dirtyCostWorkbook && costWbState.workbook) {
      await handleSaveCostWorkbook({mode: 'smart'});
    }
  };

  // Global Save Shortcuts: Ctrl+S / Cmd+S (Save/Overwrite), Ctrl+Shift+S / Cmd+Shift+S (Save As)
  const shortcutActionsRef = useRef<{
    save: () => void;
    saveAs: () => void;
  }>({save: () => {}, saveAs: () => {}});

  shortcutActionsRef.current = {
    save: () => {
      if (isSaving || saveAsPrompt?.open) return;
      if (selectedProjectKey !== null) {
        if (costWbState.workbook) {
          void handleSaveCostWorkbook({mode: 'smart'});
          return;
        }
        if (wbState.workbook) {
          void handleSaveListToExcel({mode: 'smart'});
          return;
        }
        showToast(
          'info',
          '保存対象のExcelデータがありません。Excelファイルまたはサンプルを読み込んでください。',
        );
        return;
      }
      void handleSaveBothOrPrimary();
    },
    saveAs: () => {
      if (isSaving || saveAsPrompt?.open) return;
      if (selectedProjectKey !== null) {
        if (costWbState.workbook) {
          void handleSaveCostWorkbook({mode: 'saveAs'});
          return;
        }
        if (wbState.workbook) {
          void handleSaveListToExcel({mode: 'saveAs'});
          return;
        }
        showToast(
          'info',
          '保存対象のExcelデータがありません。Excelファイルまたはサンプルを読み込んでください。',
        );
        return;
      }
      if (dirtyCostWorkbook && !dirtyList && costWbState.workbook) {
        void handleSaveCostWorkbook({mode: 'saveAs'});
        return;
      }
      if (wbState.workbook) {
        void handleSaveListToExcel({mode: 'saveAs'});
        return;
      }
      if (costWbState.workbook) {
        void handleSaveCostWorkbook({mode: 'saveAs'});
        return;
      }
      showToast(
        'info',
        '保存対象のExcelデータがありません。Excelファイルまたはサンプルを読み込んでください。',
      );
    },
  };

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.isComposing) return;
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      if (e.key.toLowerCase() !== 's') return;

      e.preventDefault();
      e.stopPropagation();

      if (e.repeat) return;
      if (e.shiftKey) {
        shortcutActionsRef.current.saveAs();
      } else {
        shortcutActionsRef.current.save();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, []);

  const handleExecuteFullReset = () => {
    setProjects([]);
    setWbState(EMPTY_WB);
    setCostWbState(EMPTY_COST_WB);
    setCostLedgers({});
    saveAllCostLedgers({});
    setSheetLinks({});
    saveSheetLinks({});
    setDirtyList(false);
    setDirtyCostWorkbook(false);
    setLastSavedInfo({});
    resetNavigation();
    showToast(
      'info',
      '工事一覧表および各工事別原価台帳のすべてのデータを削除（リセット）しました。',
    );
  };

  const anyDirty = dirtyList || dirtyCostWorkbook;

  return (
    <>
      <div className="no-print min-h-screen md:h-dvh md:overflow-hidden bg-slate-50 text-slate-900 flex flex-col">
        {/* Hidden file inputs */}
        <input
          ref={listFileInputRef}
          type="file"
          accept=".xlsx"
          className="hidden"
          onChange={(e) => void handleListFileInput(e)}
        />
        <input
          ref={costFileInputRef}
          type="file"
          accept=".xlsx"
          className="hidden"
          onChange={(e) => void handleCostFileInput(e)}
        />
        <input
          ref={jsonRestoreInputRef}
          type="file"
          accept=".json,application/json"
          className="hidden"
          onChange={(e) => void handleRestoreCostLedgersJson(e)}
        />

        {/* Top Bar (Clean 3-Zone Contract with Right-Aligned Consolidated Menus) */}
        <header className="sticky top-0 z-30 border-b border-slate-200 bg-white">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center justify-between gap-3 px-4 sm:px-6 py-2.5">
            {/* Zone 1: Back/Forward Navigation + Wordmark */}
            <div className="flex items-center gap-3 shrink-0">
              <div className="inline-flex items-center rounded-md border border-slate-300 bg-white overflow-hidden shrink-0">
                <button
                  type="button"
                  onClick={handleGoBack}
                  disabled={!canGoBack}
                  aria-label="戻る"
                  title="戻る（前の画面へ）"
                  className="px-2.5 py-1 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer border-r border-slate-200"
                >
                  ←
                </button>
                <button
                  type="button"
                  onClick={handleGoForward}
                  disabled={!canGoForward}
                  aria-label="進む"
                  title="進む（次の画面へ）"
                  className="px-2.5 py-1 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer"
                >
                  →
                </button>
              </div>
              <a
                href="/"
                onClick={(e) => {
                  e.preventDefault();
                  navigateTo(null);
                }}
                className="text-base font-bold tracking-tight text-[#0F2942] whitespace-nowrap shrink-0"
              >
                工事管理＋
              </a>
            </div>

            {/* Zone 2: Trimmed Navigation links (3 clear items) */}
            <nav className="hidden xl:flex items-center gap-6 text-xs font-medium text-slate-600">
              <button
                type="button"
                onClick={() => setMappingModal({open: true, tab: 'mapping'})}
                className="py-1 border-b-2 border-transparent hover:text-slate-900 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                Excel列設定
              </button>
              <button
                type="button"
                onClick={() => setMappingModal({open: true, tab: 'masters'})}
                className="py-1 border-b-2 border-transparent hover:text-slate-900 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                プルダウン選択肢
              </button>
              <button
                type="button"
                onClick={() => setHelpOpen(true)}
                className="py-1 border-b-2 border-transparent hover:text-slate-900 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                運用ガイド
              </button>
            </nav>

            {/* Zone 3: Consolidated Right Controls (Excel Loader + Tools + PWA + Save) */}
            <div className="flex flex-wrap items-center justify-end gap-2 shrink-0">
              {/* Excelファイルを読み込む Popover */}
              <div ref={excelMenuRef} className="relative">
                <button
                  type="button"
                  aria-expanded={openHeaderMenu === 'excel'}
                  aria-haspopup="true"
                  onClick={() =>
                    setOpenHeaderMenu((prev) =>
                      prev === 'excel' ? null : 'excel',
                    )
                  }
                  className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    openHeaderMenu === 'excel'
                      ? 'border-blue-600 bg-blue-50 text-blue-900'
                      : 'border-slate-300 bg-white text-slate-800 hover:bg-slate-50'
                  }`}
                >
                  <FolderOpen className="h-3.5 w-3.5 text-[#0F2942]" />
                  <span>Excelファイルを読み込む</span>
                  <ChevronDown
                    className={`h-3.5 w-3.5 text-slate-500 transition-transform ${
                      openHeaderMenu === 'excel' ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {openHeaderMenu === 'excel' && (
                  <div
                    role="dialog"
                    aria-label="Excelファイルを読み込む"
                    className="absolute right-0 top-full z-50 mt-2 w-[380px] sm:w-[440px] max-w-[calc(100vw-2rem)] rounded-lg border border-slate-200 bg-white p-4 shadow-xl space-y-3"
                  >
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                      <span className="text-xs font-semibold text-slate-900">
                        Excelファイル読込・状態確認
                      </span>
                      <button
                        type="button"
                        onClick={() => setOpenHeaderMenu(null)}
                        aria-label="閉じる"
                        className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                      >
                        <X className="h-4 w-4" />
                      </button>
                    </div>

                    {/* ① 工事一覧表 Excel */}
                    <div
                      onDragOver={(e) => {
                        e.preventDefault();
                        setDragOverTarget('list');
                      }}
                      onDragLeave={() => setDragOverTarget(null)}
                      onDrop={(e) => {
                        void handleDropListExcel(e);
                        setOpenHeaderMenu(null);
                      }}
                      className={`rounded-md border p-3 transition-colors space-y-2.5 ${
                        dragOverTarget === 'list'
                          ? 'border-blue-600 bg-blue-50/40'
                          : 'border-slate-200 bg-slate-50/50'
                      }`}
                    >
                      <div className="flex items-start gap-2.5">
                        <FileSpreadsheet className="h-4 w-4 text-[#0F2942] mt-0.5 shrink-0" />
                        <div className="min-w-0 flex-1">
                          <div className="text-xs font-semibold text-slate-900">
                            ① 工事一覧表 Excel（ドラッグ＆ドロップ対応）
                          </div>
                          <div className="mt-0.5 text-xs font-medium text-slate-800 truncate">
                            {wbState.fileName || '未読込'}
                          </div>
                          <div className="mt-0.5 flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500">
                            <span>シート: {mapping.sheetName}</span>
                            <span aria-hidden="true">·</span>
                            <span className="font-mono-tabular">
                              {projects.length}件
                            </span>
                            <span aria-hidden="true">·</span>
                            <span>
                              {wbState.fileHandle
                                ? '元ファイルへ直接上書き可'
                                : wbState.isSample
                                  ? 'サンプルデータ稼働中'
                                  : supportsSaveFilePicker()
                                    ? '保存先指定で上書き／新規作成可'
                                    : 'ダウンロード保存モード'}
                            </span>
                          </div>
                        </div>
                      </div>
                      <div className="flex flex-wrap items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSelectListExcelClick();
                          }}
                          className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer whitespace-nowrap"
                        >
                          <FolderOpen className="h-3.5 w-3.5" />
                          <span>工事一覧表Excelを読み込む</span>
                        </button>
                        {wbState.workbook && (
                          <button
                            type="button"
                            onClick={() => {
                              setOpenHeaderMenu(null);
                              void handleSaveListToExcel({mode: 'saveAs'});
                            }}
                            disabled={isSaving}
                            title="名前を付けて保存 (Ctrl+Shift+S)"
                            className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                          >
                            <Save className="h-3.5 w-3.5" />
                            <span>名前を付けて保存</span>
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            setMappingModal({open: true, tab: 'mapping'});
                          }}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                        >
                          <Settings2 className="h-3.5 w-3.5" />
                          <span>列設定</span>
                        </button>
                      </div>
                    </div>

                    {/* ② 工事原価台帳 Excel */}
                    <div
                      onDragOver={(e) => {
                        e.preventDefault();
                        setDragOverTarget('cost');
                      }}
                      onDragLeave={() => setDragOverTarget(null)}
                      onDrop={(e) => {
                        void handleDropCostExcel(e);
                        setOpenHeaderMenu(null);
                      }}
                      className={`rounded-md border p-3 transition-colors space-y-2.5 ${
                        dragOverTarget === 'cost'
                          ? 'border-blue-600 bg-blue-50/40'
                          : 'border-slate-200 bg-slate-50/50'
                      }`}
                    >
                      <div className="flex items-start gap-2.5">
                        <BookOpen className="h-4 w-4 text-blue-700 mt-0.5 shrink-0" />
                        <div className="min-w-0 flex-1">
                          <div className="text-xs font-semibold text-slate-900">
                            ② 工事原価台帳 Excel（複数シート／D&amp;D対応）
                          </div>
                          <div className="mt-0.5 text-xs font-medium text-slate-800 truncate">
                            {costWbState.fileName || '未読込'}
                          </div>
                          <div className="mt-0.5 flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500">
                            <span className="font-mono-tabular">
                              全{costWbState.sheetNames.length}シート
                            </span>
                            <span aria-hidden="true">·</span>
                            <span className="font-mono-tabular">
                              紐づけ済 {Object.keys(sheetLinks).length}件
                            </span>
                            <span aria-hidden="true">·</span>
                            <span>
                              {costWbState.fileHandle
                                ? '元ファイルへ直接上書き可'
                                : costWbState.isSample
                                  ? 'サンプルデータ稼働中'
                                  : costWbState.workbook
                                    ? supportsSaveFilePicker()
                                      ? '保存先指定で上書き／新規作成可'
                                      : 'ダウンロード保存モード'
                                    : '未読込'}
                            </span>
                          </div>
                        </div>
                      </div>
                      <div className="flex flex-wrap items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSelectCostExcelClick();
                          }}
                          className="inline-flex items-center gap-1.5 rounded-md border border-blue-700 bg-blue-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-blue-800 cursor-pointer whitespace-nowrap"
                        >
                          <FolderOpen className="h-3.5 w-3.5" />
                          <span>工事原価台帳Excelを読み込む</span>
                        </button>
                        {costWbState.workbook && (
                          <>
                            <button
                              type="button"
                              onClick={() => {
                                setOpenHeaderMenu(null);
                                void handleSaveCostWorkbook({mode: 'smart'});
                              }}
                              disabled={isSaving}
                              title="保存 / 上書き保存 (Ctrl+S)"
                              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1.5 text-xs font-medium cursor-pointer whitespace-nowrap ${
                                dirtyCostWorkbook
                                  ? 'border-amber-400 bg-amber-50 text-amber-900 hover:bg-amber-100'
                                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                              }`}
                            >
                              <Save className="h-3.5 w-3.5" />
                              <span>
                                {costWbState.fileHandle
                                  ? '上書き保存'
                                  : '保存'}
                              </span>
                            </button>
                            <button
                              type="button"
                              onClick={() => {
                                setOpenHeaderMenu(null);
                                void handleSaveCostWorkbook({mode: 'saveAs'});
                              }}
                              disabled={isSaving}
                              title="名前を付けて保存 (Ctrl+Shift+S)"
                              className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                            >
                              <span>名前を付けて保存</span>
                            </button>
                          </>
                        )}
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* テスト・データ移行ツール Popover */}
              <div ref={toolsMenuRef} className="relative">
                <button
                  type="button"
                  aria-expanded={openHeaderMenu === 'tools'}
                  aria-haspopup="true"
                  onClick={() =>
                    setOpenHeaderMenu((prev) =>
                      prev === 'tools' ? null : 'tools',
                    )
                  }
                  className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    openHeaderMenu === 'tools'
                      ? 'border-blue-600 bg-blue-50 text-blue-900'
                      : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <Wrench className="h-3.5 w-3.5 text-slate-600" />
                  <span>テスト・データ移行ツール</span>
                  <ChevronDown
                    className={`h-3.5 w-3.5 text-slate-500 transition-transform ${
                      openHeaderMenu === 'tools' ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {openHeaderMenu === 'tools' && (
                  <div
                    role="dialog"
                    aria-label="テスト・データ移行ツール"
                    className="absolute right-0 top-full z-50 mt-2 w-[330px] sm:w-[370px] max-w-[calc(100vw-2rem)] rounded-lg border border-slate-200 bg-white p-4 shadow-xl space-y-3"
                  >
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                      <div>
                        <div className="text-xs font-semibold text-slate-900">
                          テスト・データ移行ツール
                        </div>
                        <div className="text-[11px] text-slate-500 font-mono-tabular">
                          台帳入力済: {kpi.costRegisteredCount}件 · シート紐づけ:{' '}
                          {Object.keys(sheetLinks).length}件
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => setOpenHeaderMenu(null)}
                        aria-label="閉じる"
                        className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                      >
                        <X className="h-4 w-4" />
                      </button>
                    </div>

                    <p className="text-[11px] leading-relaxed text-slate-600">
                      シート名が略称でも工事行クリック後のプルダウンから選択できます。
                    </p>

                    <div className="space-y-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          setOpenHeaderMenu(null);
                          if (anyDirty) {
                            setConfirmState({
                              open: true,
                              title: 'サンプルデータの読込',
                              description:
                                '未保存のExcel変更はリセットされます。サンプル2ファイル（工事一覧表＋略称シート入り原価台帳）を読み込みますか？',
                              confirmLabel: '読み込む',
                              tone: 'primary',
                              onConfirm: () => {
                                setConfirmState((s) => ({...s, open: false}));
                                void loadSampleWorkspace(true).then(() =>
                                  showToast(
                                    'info',
                                    'サンプル「令和8年度★工事一覧表」＋「工事原価台帳（複数シート）」を読み込みました。',
                                  ),
                                );
                              },
                            });
                          } else {
                            void loadSampleWorkspace(true).then(() =>
                              showToast(
                                'info',
                                'サンプル「令和8年度★工事一覧表」＋「工事原価台帳（複数シート）」を読み込みました。',
                              ),
                            );
                          }
                        }}
                        className="flex w-full items-center gap-2 rounded-md border border-slate-200 bg-white px-3 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        <RotateCcw className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                        <span>サンプル2ファイル読込</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          setOpenHeaderMenu(null);
                          void handleDownloadSampleExcels();
                        }}
                        className="flex w-full items-center gap-2 rounded-md border border-slate-200 bg-white px-3 py-2 text-left text-xs font-medium text-blue-700 hover:bg-blue-50 cursor-pointer"
                      >
                        <Download className="h-3.5 w-3.5 text-blue-600 shrink-0" />
                        <span>サンプルExcel DL（2ファイル）</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          setOpenHeaderMenu(null);
                          handleBackupCostLedgersJson();
                        }}
                        className="flex w-full items-center gap-2 rounded-md border border-slate-200 bg-white px-3 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        <HardDriveDownload className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                        <span>原価台帳JSON保存（バックアップ）</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          setOpenHeaderMenu(null);
                          jsonRestoreInputRef.current?.click();
                        }}
                        className="flex w-full items-center gap-2 rounded-md border border-slate-200 bg-white px-3 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        <Upload className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                        <span>JSON復元（データ移行）</span>
                      </button>

                      {/* Responsive fallback links when center nav is collapsed */}
                      <div className="xl:hidden border-t border-slate-100 pt-2 mt-2 space-y-1">
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            setMappingModal({open: true, tab: 'mapping'});
                          }}
                          className="flex w-full items-center gap-2 rounded-md px-3 py-1.5 text-left text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                        >
                          <Settings2 className="h-3.5 w-3.5" />
                          <span>Excel列設定</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            setMappingModal({open: true, tab: 'masters'});
                          }}
                          className="flex w-full items-center gap-2 rounded-md px-3 py-1.5 text-left text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                        >
                          <Settings2 className="h-3.5 w-3.5" />
                          <span>プルダウン選択肢</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            setHelpOpen(true);
                          }}
                          className="flex w-full items-center gap-2 rounded-md px-3 py-1.5 text-left text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                        >
                          <BookOpen className="h-3.5 w-3.5" />
                          <span>運用ガイド</span>
                        </button>
                      </div>

                      <div className="border-t border-slate-100 pt-2 mt-2">
                        <button
                          type="button"
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            setResetModalOpen(true);
                          }}
                          className="flex w-full items-center gap-2 rounded-md border border-red-200 bg-white px-3 py-2 text-left text-xs font-medium text-red-700 hover:bg-red-50 cursor-pointer"
                        >
                          <Trash2 className="h-3.5 w-3.5 text-red-600 shrink-0" />
                          <span>データ一括リセット</span>
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              <PWAInstallButton />

              {/* Save Split Button + Save / Overwrite / Save-As Menu */}
              <div ref={saveMenuRef} className="relative">
                <div className="inline-flex items-stretch rounded-md overflow-hidden shadow-xs">
                  <button
                    type="button"
                    onClick={() => void handleSaveBothOrPrimary()}
                    disabled={isSaving}
                    title="保存 / 上書き保存 (Ctrl+S / Cmd+S) — 保存先未連携時は名前を付けて保存へ進みます"
                    className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60 ${
                      anyDirty
                        ? 'bg-blue-700 hover:bg-blue-800'
                        : 'bg-[#0F2942] hover:bg-slate-800'
                    }`}
                  >
                    <Save className="h-3.5 w-3.5" />
                    <span>
                      {isSaving
                        ? '保存中...'
                        : dirtyList && dirtyCostWorkbook
                          ? '2つを保存'
                          : dirtyCostWorkbook
                            ? costWbState.fileHandle
                              ? '台帳を上書き保存'
                              : '台帳を保存'
                            : wbState.fileHandle
                              ? '一覧を上書き保存'
                              : '保存'}
                    </span>
                  </button>
                  <button
                    type="button"
                    aria-expanded={openHeaderMenu === 'save'}
                    aria-haspopup="true"
                    aria-label="保存メニューを開く"
                    title="保存・上書き保存・名前を付けて保存メニュー (Ctrl+Shift+S)"
                    onClick={() =>
                      setOpenHeaderMenu((prev) =>
                        prev === 'save' ? null : 'save',
                      )
                    }
                    className={`inline-flex items-center px-2 py-2 text-white border-l transition-colors cursor-pointer ${
                      anyDirty
                        ? 'border-blue-500 bg-blue-700 hover:bg-blue-800'
                        : 'border-slate-700 bg-[#0F2942] hover:bg-slate-800'
                    }`}
                  >
                    <ChevronDown
                      className={`h-3.5 w-3.5 transition-transform ${
                        openHeaderMenu === 'save' ? 'rotate-180' : ''
                      }`}
                    />
                  </button>
                </div>

                {openHeaderMenu === 'save' && (
                  <div
                    role="dialog"
                    aria-label="保存メニュー"
                    className="absolute right-0 top-full z-50 mt-2 w-[360px] sm:w-[400px] max-w-[calc(100vw-2rem)] rounded-lg border border-slate-200 bg-white p-4 shadow-xl space-y-3"
                  >
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                      <span className="text-xs font-semibold text-slate-900">
                        保存・上書き保存・名前を付けて保存
                      </span>
                      <button
                        type="button"
                        onClick={() => setOpenHeaderMenu(null)}
                        aria-label="閉じる"
                        className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                      >
                        <X className="h-4 w-4" />
                      </button>
                    </div>

                    {/* ① 工事一覧表 */}
                    <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-2">
                      <div className="min-w-0">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-xs font-semibold text-slate-900">
                            ① 工事一覧表 Excel
                          </span>
                          {dirtyList && (
                            <span className="text-[11px] font-semibold text-amber-700">
                              未保存の変更あり
                            </span>
                          )}
                        </div>
                        <div className="mt-0.5 text-[11px] text-slate-600 truncate">
                          保存先:{' '}
                          <strong className="font-medium text-slate-900">
                            {wbState.fileName || '未読込'}
                          </strong>
                        </div>
                        <div className="mt-0.5 flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500">
                          <span>
                            {wbState.fileHandle
                              ? '元ファイルへ直接上書き可'
                              : wbState.workbook
                                ? '保存先未連携（名前を付けて保存へ誘導）'
                                : '未読込'}
                          </span>
                          {lastSavedInfo.list && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono-tabular">
                                最終保存: {lastSavedInfo.list.savedAt}
                              </span>
                            </>
                          )}
                        </div>
                      </div>
                      <div className="space-y-1">
                        <button
                          type="button"
                          disabled={!wbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveListToExcel({mode: 'smart'});
                          }}
                          title="保存先があれば上書き保存、未連携なら名前を付けて保存を実行します (Ctrl+S)"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>保存（状況に応じて自動実行）</span>
                          <span className="font-mono text-[10px] text-slate-500">
                            Ctrl+S
                          </span>
                        </button>
                        <button
                          type="button"
                          disabled={!wbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveListToExcel({mode: 'overwrite'});
                          }}
                          title="現在の保存先ファイルを直接上書きします（未連携時は名前を付けて保存へ案内）"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>上書き保存</span>
                          <span className="text-[10px] text-slate-500">
                            {wbState.fileHandle ? '直接書込' : '要保存先指定'}
                          </span>
                        </button>
                        <button
                          type="button"
                          disabled={!wbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveListToExcel({mode: 'saveAs'});
                          }}
                          title="ファイル名・保存先を指定して新規保存または既存ファイルへ上書きします (Ctrl+Shift+S)"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>名前を付けて保存…</span>
                          <span className="font-mono text-[10px] text-slate-500">
                            Ctrl+Shift+S
                          </span>
                        </button>
                      </div>
                    </div>

                    {/* ② 工事原価台帳 */}
                    <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-2">
                      <div className="min-w-0">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-xs font-semibold text-slate-900">
                            ② 工事原価台帳 Excel
                          </span>
                          {dirtyCostWorkbook && (
                            <span className="text-[11px] font-semibold text-amber-700">
                              未保存の変更あり
                            </span>
                          )}
                        </div>
                        <div className="mt-0.5 text-[11px] text-slate-600 truncate">
                          保存先:{' '}
                          <strong className="font-medium text-slate-900">
                            {costWbState.fileName || '未読込'}
                          </strong>
                        </div>
                        <div className="mt-0.5 flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500">
                          <span>
                            {costWbState.fileHandle
                              ? '元ファイルへ直接上書き可'
                              : costWbState.workbook
                                ? '保存先未連携（名前を付けて保存へ誘導）'
                                : '未読込'}
                          </span>
                          {lastSavedInfo.cost && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono-tabular">
                                最終保存: {lastSavedInfo.cost.savedAt}
                              </span>
                            </>
                          )}
                        </div>
                      </div>
                      <div className="space-y-1">
                        <button
                          type="button"
                          disabled={!costWbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveCostWorkbook({mode: 'smart'});
                          }}
                          title="保存先があれば上書き保存、未連携なら名前を付けて保存を実行します"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>保存（状況に応じて自動実行）</span>
                          <span className="font-mono text-[10px] text-slate-500">
                            台帳画面 Ctrl+S
                          </span>
                        </button>
                        <button
                          type="button"
                          disabled={!costWbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveCostWorkbook({mode: 'overwrite'});
                          }}
                          title="現在の保存先ファイルを直接上書きします（未連携時は名前を付けて保存へ案内）"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>上書き保存</span>
                          <span className="text-[10px] text-slate-500">
                            {costWbState.fileHandle ? '直接書込' : '要保存先指定'}
                          </span>
                        </button>
                        <button
                          type="button"
                          disabled={!costWbState.workbook || isSaving}
                          onClick={() => {
                            setOpenHeaderMenu(null);
                            void handleSaveCostWorkbook({mode: 'saveAs'});
                          }}
                          title="ファイル名・保存先を指定して新規保存または既存ファイルへ上書きします"
                          className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 disabled:opacity-45 cursor-pointer"
                        >
                          <span>名前を付けて保存…</span>
                          <span className="font-mono text-[10px] text-slate-500">
                            台帳画面 Ctrl+Shift+S
                          </span>
                        </button>
                      </div>
                    </div>

                    <div className="border-t border-slate-100 pt-2 text-[11px] leading-relaxed text-slate-500">
                      ショートカット：<strong>Ctrl+S</strong>（Mac: Cmd+S）で保存／上書き保存、<strong>Ctrl+Shift+S</strong>（Mac: Cmd+Shift+S）で名前を付けて保存（入力欄内でも有効・ページ保存を抑止）。
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        </header>

        {/* Main Content */}
        <main className="mx-auto w-full max-w-[1440px] flex-1 min-h-0 flex flex-col px-4 py-3 sm:px-6 gap-3 overflow-y-auto md:overflow-hidden">
          {/* Save Error Alert Banner (Preserves original file & in-app edits) */}
          {saveError && (
            <div
              role="alert"
              className="flex flex-wrap items-start justify-between gap-3 rounded-lg border border-rose-300 bg-rose-50 px-4 py-3 text-xs text-rose-950"
            >
              <div className="flex items-start gap-2.5 min-w-0 flex-1">
                <AlertCircle className="h-4 w-4 text-rose-700 shrink-0 mt-0.5" />
                <div className="space-y-1 min-w-0">
                  <div className="font-semibold text-rose-900">
                    {saveError.target}でエラーが発生しました（元ファイル・アプリ内の編集データは消えていません）
                  </div>
                  <div className="text-rose-800 break-words">
                    詳細: {saveError.detail}
                  </div>
                  <div className="text-[11px] text-rose-700">
                    PC上の元のExcelファイルと、この画面で入力・変更したデータは安全に保持されています。再度保存をお試しいただくか、念のため「JSONバックアップ」で退避してください。
                  </div>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleBackupCostLedgersJson}
                  className="inline-flex items-center gap-1 rounded-md border border-rose-300 bg-white px-3 py-1.5 text-xs font-medium text-rose-900 hover:bg-rose-100/70 cursor-pointer whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>JSONバックアップ保存</span>
                </button>
                <button
                  type="button"
                  onClick={() => setSaveError(null)}
                  aria-label="エラー通知を閉じる"
                  className="inline-flex h-7 w-7 items-center justify-center rounded-md text-rose-700 hover:bg-rose-100 cursor-pointer"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </div>
          )}

          {/* Unsaved Changes Banner */}
          {anyDirty && (
            <div
              role="alert"
              className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-300 bg-amber-50 px-4 py-3"
            >
              <div className="flex items-center gap-2 text-xs">
                <AlertCircle className="h-4 w-4 text-amber-700 shrink-0" />
                <span className="font-semibold text-amber-900">
                  {dirtyList && dirtyCostWorkbook
                    ? '「工事一覧表」と「工事原価台帳」に未保存の変更があります'
                    : dirtyList
                      ? '「工事一覧表」に未保存の変更があります'
                      : '「工事原価台帳」に未保存の変更があります'}
                </span>
                <span className="text-amber-700" aria-hidden="true">
                  ·
                </span>
                <span className="text-amber-800">
                  保存すると元のExcel書式・数式・他シートを維持したまま書き戻します。
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {dirtyList && (
                  <>
                    <button
                      type="button"
                      onClick={() => void handleSaveListToExcel({mode: 'smart'})}
                      disabled={isSaving}
                      title="保存 / 上書き保存 (Ctrl+S / Cmd+S)"
                      className="inline-flex items-center gap-1.5 rounded-md bg-amber-700 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-amber-800 cursor-pointer whitespace-nowrap"
                    >
                      <Save className="h-3.5 w-3.5" />
                      <span>
                        {wbState.fileHandle ? '一覧表を上書き保存' : '一覧表を保存'}
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleSaveListToExcel({mode: 'saveAs'})}
                      disabled={isSaving}
                      title="名前を付けて保存 (Ctrl+Shift+S / Cmd+Shift+S)"
                      className="inline-flex items-center gap-1 rounded-md border border-amber-400 bg-white px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100/60 cursor-pointer whitespace-nowrap"
                    >
                      <span>名前を付けて保存</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleBackupListExcel()}
                      disabled={isSaving}
                      className="inline-flex items-center gap-1 rounded-md border border-amber-400 bg-white px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100/60 cursor-pointer whitespace-nowrap"
                    >
                      <HardDriveDownload className="h-3.5 w-3.5" />
                      <span>一覧バックアップ</span>
                    </button>
                  </>
                )}

                {dirtyCostWorkbook && costWbState.workbook && (
                  <>
                    <button
                      type="button"
                      onClick={() => void handleSaveCostWorkbook({mode: 'smart'})}
                      disabled={isSaving}
                      title="保存 / 上書き保存 (Ctrl+S / Cmd+S)"
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer whitespace-nowrap"
                    >
                      <Save className="h-3.5 w-3.5" />
                      <span>
                        {costWbState.fileHandle
                          ? '原価台帳を上書き保存'
                          : '原価台帳を保存'}
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleSaveCostWorkbook({mode: 'saveAs'})}
                      disabled={isSaving}
                      title="名前を付けて保存 (Ctrl+Shift+S / Cmd+Shift+S)"
                      className="inline-flex items-center gap-1 rounded-md border border-amber-400 bg-white px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100/60 cursor-pointer whitespace-nowrap"
                    >
                      <span>名前を付けて保存</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleBackupCostWorkbook()}
                      disabled={isSaving}
                      className="inline-flex items-center gap-1 rounded-md border border-amber-400 bg-white px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100/60 cursor-pointer whitespace-nowrap"
                    >
                      <HardDriveDownload className="h-3.5 w-3.5" />
                      <span>台帳バックアップ</span>
                    </button>
                  </>
                )}
              </div>
            </div>
          )}

          {/* KPI Summary Strip (Collapsible with rotated '>' toggle; persisted in localStorage) */}
          <section className="shrink-0 w-full min-w-0 box-border rounded-lg border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              onClick={toggleListSummaryExpanded}
              aria-expanded={listSummaryExpanded}
              className={`w-full min-w-0 flex flex-wrap items-center justify-between gap-2 bg-slate-50 hover:bg-slate-100 px-4 py-1.5 text-left cursor-pointer transition-colors ${
                listSummaryExpanded ? 'border-b border-slate-200' : ''
              }`}
            >
              <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-800 whitespace-nowrap shrink-0">
                <ToggleArrow expanded={listSummaryExpanded} />
                <span>工事一覧サマリー</span>
              </span>
              {listSummaryExpanded ? (
                <span className="text-[11px] font-normal text-slate-500 whitespace-nowrap">
                  クリックで格納
                </span>
              ) : (
                <span className="flex flex-wrap items-center justify-end gap-x-2.5 gap-y-0.5 text-xs font-mono-tabular text-slate-700 min-w-0">
                  <span>
                    <span className="text-[11px] font-sans text-slate-500 mr-1">
                      件数:
                    </span>
                    <strong className="font-semibold text-slate-900">
                      {kpi.count}件
                    </strong>
                    {kpi.unpaidCount > 0 && (
                      <span className="text-[11px] font-sans text-slate-500 ml-1">
                        (未入金 {kpi.unpaidCount})
                      </span>
                    )}
                  </span>
                  <span aria-hidden="true" className="text-slate-300">
                    ·
                  </span>
                  <span>
                    <span className="text-[11px] font-sans text-slate-500 mr-1">
                      請負(税込):
                    </span>
                    <strong className="font-semibold text-slate-900">
                      {formatCurrency(kpi.totalTaxIncl)}
                    </strong>
                  </span>
                  <span
                    aria-hidden="true"
                    className="text-slate-300 hidden sm:inline"
                  >
                    ·
                  </span>
                  <span className="hidden sm:inline">
                    <span className="text-[11px] font-sans text-slate-500 mr-1">
                      原価:
                    </span>
                    <strong className="font-semibold text-slate-900">
                      {formatCurrency(kpi.totalCost)}
                    </strong>
                  </span>
                  <span
                    aria-hidden="true"
                    className="text-slate-300 hidden md:inline"
                  >
                    ·
                  </span>
                  <span
                    className={`hidden md:inline font-bold ${
                      kpi.totalAddedValue < 0
                        ? 'text-red-600'
                        : 'text-emerald-700'
                    }`}
                  >
                    <span className="text-[11px] font-sans font-medium mr-1">
                      付加価値:
                    </span>
                    {formatCurrency(kpi.totalAddedValue)} (
                    {formatPercent(kpi.avgAddedRate)})
                  </span>
                </span>
              )}
            </button>

            {listSummaryExpanded && (
              <>
                <div className="grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
                  <div className="px-4 py-2.5">
                    <div className="text-xs text-slate-500">登録工事件数</div>
                    <div className="mt-0.5 flex items-baseline gap-2">
                      <span className="text-lg sm:text-xl font-semibold text-slate-900 font-mono-tabular">
                        {kpi.count}件
                      </span>
                      <span className="text-xs text-slate-500">
                        未入金 {kpi.unpaidCount}件
                        {kpi.deficitCount > 0 && (
                          <span className="text-red-600 font-medium">
                            {' '}
                            · 赤字 {kpi.deficitCount}件
                          </span>
                        )}
                      </span>
                    </div>
                  </div>

                  <div className="px-4 py-2.5">
                    <div className="text-xs text-slate-500">
                      請負金額合計（税込）
                    </div>
                    <div className="mt-0.5 flex items-baseline gap-2">
                      <span className="text-lg sm:text-xl font-semibold text-slate-900 font-mono-tabular">
                        {formatCurrency(kpi.totalTaxIncl)}
                      </span>
                      <span className="text-xs text-slate-500 font-mono-tabular">
                        税抜 {formatNumber(kpi.totalExclThousands)}千円
                      </span>
                    </div>
                  </div>

                  <div className="px-4 py-2.5">
                    <div className="text-xs text-slate-500">
                      原価合計（台帳入力済 {kpi.costRegisteredCount}件）
                    </div>
                    <div className="mt-0.5 text-lg sm:text-xl font-semibold text-slate-900 font-mono-tabular">
                      {formatCurrency(kpi.totalCost)}
                    </div>
                  </div>

                  <div className="px-4 py-2.5">
                    <div className="text-xs text-slate-500">
                      付加価値合計（台帳入力済案件）
                    </div>
                    <div className="mt-0.5 flex items-baseline gap-2">
                      <span
                        className={`text-lg sm:text-xl font-semibold font-mono-tabular ${
                          kpi.totalAddedValue < 0
                            ? 'text-red-600'
                            : 'text-emerald-700'
                        }`}
                      >
                        {formatCurrency(kpi.totalAddedValue)}
                      </span>
                      <span
                        className={`text-xs font-medium font-mono-tabular ${
                          kpi.totalAddedValue < 0
                            ? 'text-red-600'
                            : 'text-slate-600'
                        }`}
                      >
                        ({formatPercent(kpi.avgAddedRate)})
                      </span>
                    </div>
                  </div>
                </div>

                {/* Quiet single-line active workbook bar */}
                <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 bg-slate-50/70 px-4 py-1 text-[11px] text-slate-500">
                  <div className="flex flex-wrap items-center gap-x-4 gap-y-1 min-w-0">
                    <span className="truncate">
                      一覧表:{' '}
                      <strong className="font-medium text-slate-700">
                        {wbState.fileName || '未読込'}
                      </strong>
                      （{mapping.sheetName}）
                    </span>
                    <span className="truncate">
                      原価台帳:{' '}
                      <strong className="font-medium text-slate-700">
                        {costWbState.fileName || '未読込'}
                      </strong>
                      {costWbState.sheetNames.length > 0 &&
                        `（全${costWbState.sheetNames.length}シート / 紐づけ${Object.keys(sheetLinks).length}件）`}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setOpenHeaderMenu('excel')}
                    className="text-[11px] font-medium text-blue-700 hover:underline cursor-pointer shrink-0"
                  >
                    Excelファイルを切替・再読込
                  </button>
                </div>
              </>
            )}
          </section>

          {/* Main Project List Table */}
          <ProjectListTable
            projects={projects}
            costLedgers={effectiveCostLedgers}
            sheetLinks={sheetLinks}
            masters={masters}
            selectedProjectId={selectedProjectKey}
            onSelectProject={(proj) => navigateTo(proj.id)}
            onOpenCreateModal={() => setCreateModalOpen(true)}
            onOpenEditModal={(proj) =>
              setEditModal({open: true, mode: 'edit', project: proj})
            }
            onOpenDuplicateModal={(proj) =>
              setEditModal({open: true, mode: 'duplicate', project: proj})
            }
            onDeleteProject={handleDeleteProject}
            onTogglePaymentCheck={handleTogglePaymentCheck}
            onPrintList={() => setPrintTarget({type: 'project-list'})}
          />
        </main>

        {/* Footer */}
        <footer className="border-t border-slate-200 bg-white px-6 py-3 text-xs text-slate-500">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center justify-between gap-2">
            <span>
              工事管理＋ — Excel書式維持・A4印刷/PDF・PWAオフライン対応
            </span>
            <div className="flex items-center gap-3">
              <button
                type="button"
                onClick={() => setPrintTarget({type: 'project-list'})}
                className="inline-flex items-center gap-1 text-slate-600 hover:text-slate-900 cursor-pointer"
              >
                <Printer className="h-3.5 w-3.5" />
                <span>一覧をA4印刷</span>
              </button>
              <span aria-hidden="true">|</span>
              <span>ローカル処理専用（外部送信なし）</span>
            </div>
          </div>
        </footer>

        {/* Modals & Drawers */}
        <CostLedgerDrawer
          project={selectedProject}
          ledger={
            selectedProject
              ? effectiveCostLedgers[selectedProject.id]
              : undefined
          }
          linkedSheetName={
            selectedProject ? sheetLinks[selectedProject.id] : undefined
          }
          costWbState={costWbState}
          dirtyCostWorkbook={dirtyCostWorkbook}
          masters={masters}
          canGoBack={canGoBack}
          canGoForward={canGoForward}
          onGoBack={handleGoBack}
          onGoForward={handleGoForward}
          onSelectCostSheet={handleSelectCostSheet}
          onReloadFromLinkedSheet={handleReloadFromLinkedSheet}
          onCreateNewCostSheet={handleCreateNewCostSheet}
          onUpdateLedger={handleUpdateCostLedger}
          onSaveCostWorkbook={() => void handleSaveCostWorkbook({mode: 'smart'})}
          onSaveCostWorkbookAs={() => void handleSaveCostWorkbook({mode: 'saveAs'})}
          onEditProject={(proj) =>
            setEditModal({open: true, mode: 'edit', project: proj})
          }
          onExportSingleExcel={(proj) =>
            void handleExportCostLedgerExcel(proj.id)
          }
          onPrintCostLedger={(proj) =>
            setPrintTarget({type: 'cost-ledger', projectId: proj.id})
          }
          onClose={() => navigateTo(null)}
        />

        <ProjectCreateModal
          open={createModalOpen}
          masters={masters}
          onAddMasterWorkType={handleAddMasterWorkType}
          onCreate={handleCreateProjectAppend}
          onClose={() => setCreateModalOpen(false)}
        />

        <ProjectEditModal
          open={editModal.open}
          mode={editModal.mode}
          project={editModal.project}
          masters={masters}
          onAddMasterWorkType={handleAddMasterWorkType}
          onSave={handleEditOrDuplicateProject}
          onClose={() => setEditModal((p) => ({...p, open: false}))}
        />

        <MappingAndMasterModal
          open={mappingModal.open}
          initialTab={mappingModal.tab}
          workbook={wbState.workbook}
          sheetNames={wbState.sheetNames}
          mapping={mapping}
          masters={masters}
          onSaveMapping={handleSaveMapping}
          onSaveMasters={handleSaveMasters}
          onClose={() => setMappingModal((p) => ({...p, open: false}))}
        />

        <HelpGuideModal open={helpOpen} onClose={() => setHelpOpen(false)} />

        <ResetWorkspaceModal
          open={resetModalOpen}
          projectCount={projects.length}
          costLedgerCount={Object.keys(effectiveCostLedgers).length}
          sheetLinkCount={Object.keys(sheetLinks).length}
          dirtyList={dirtyList}
          dirtyCostWorkbook={dirtyCostWorkbook}
          hasListWorkbook={Boolean(wbState.workbook)}
          hasCostWorkbook={Boolean(costWbState.workbook)}
          hasListFileHandle={Boolean(wbState.fileHandle)}
          hasCostFileHandle={Boolean(costWbState.fileHandle)}
          isSaving={isSaving}
          onSaveListExcel={() => handleSaveListToExcel({mode: 'smart'})}
          onSaveCostExcel={() => handleSaveCostWorkbook({mode: 'smart'})}
          onExportCostExcel={() => handleExportCostLedgerExcel()}
          onBackupJson={handleBackupCostLedgersJson}
          onExecuteReset={handleExecuteFullReset}
          onClose={() => setResetModalOpen(false)}
        />

        <SaveAsFilenameModal
          open={Boolean(saveAsPrompt?.open)}
          title={saveAsPrompt?.title ?? '名前を付けて保存'}
          initialFileName={saveAsPrompt?.initialFileName ?? '工事一覧表.xlsx'}
          notice={saveAsPrompt?.notice}
          onConfirm={handleSaveAsPromptConfirm}
          onCancel={() => setSaveAsPrompt(null)}
        />

        <ConfirmDialog
          open={confirmState.open}
          title={confirmState.title}
          description={confirmState.description}
          confirmLabel={confirmState.confirmLabel}
          tone={confirmState.tone}
          onConfirm={confirmState.onConfirm}
          onCancel={() => setConfirmState((s) => ({...s, open: false}))}
        />

        {/* Toast */}
        {toast && (
          <div
            role="status"
            className={`fixed bottom-4 right-4 z-50 flex max-w-md items-center gap-2.5 rounded-lg border px-4 py-3 text-xs font-medium shadow-lg ${
              toast.tone === 'error'
                ? 'border-red-300 bg-red-50 text-red-900'
                : toast.tone === 'success'
                  ? 'border-emerald-300 bg-emerald-50 text-emerald-900'
                  : 'border-slate-300 bg-white text-slate-900'
            }`}
          >
            {toast.tone === 'error' ? (
              <AlertCircle className="h-4 w-4 text-red-600 shrink-0" />
            ) : (
              <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
            )}
            <span>{toast.text}</span>
          </div>
        )}

        <OfflineBanner />
      </div>

      {/* Print Preview + Print-Only A4 DOM */}
      <PrintPreviewModal
        target={printTarget}
        projects={projects}
        costLedgers={effectiveCostLedgers}
        sheetTitle={mapping.sheetName}
        onClose={() => setPrintTarget(null)}
      />
    </>
  );
}
