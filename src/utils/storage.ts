import {
  DEFAULT_DROPDOWN_MASTERS,
  DEFAULT_PROJECT_LIST_MAPPING,
  type CostLedgerData,
  type DropdownMasters,
  type ProjectListMapping,
} from '../types/ledger';

const MAPPING_KEY = 'r8_kouji_list_mapping_v1';
const MASTERS_KEY = 'r8_kouji_dropdown_masters_v1';
const COST_LEDGERS_KEY = 'r8_kouji_cost_ledgers_v1';
const SHEET_LINKS_KEY = 'r8_kouji_sheet_links_v1';
const COST_PANEL_PREFS_KEY = 'r8_kouji_cost_panel_prefs_v1';
const LIST_SUMMARY_EXPANDED_KEY = 'r8_kouji_list_summary_expanded_v1';

export interface CostLedgerPanelPrefs {
  infoExpanded: boolean;
  summaryExpanded: boolean;
}

export function loadCostLedgerPanelPrefs(): CostLedgerPanelPrefs {
  try {
    const raw = localStorage.getItem(COST_PANEL_PREFS_KEY);
    if (!raw) return {infoExpanded: true, summaryExpanded: true};
    const parsed = JSON.parse(raw) as Partial<CostLedgerPanelPrefs>;
    return {
      infoExpanded: parsed.infoExpanded !== false,
      summaryExpanded: parsed.summaryExpanded !== false,
    };
  } catch {
    return {infoExpanded: true, summaryExpanded: true};
  }
}

export function saveCostLedgerPanelPrefs(prefs: CostLedgerPanelPrefs): void {
  try {
    localStorage.setItem(COST_PANEL_PREFS_KEY, JSON.stringify(prefs));
  } catch {
    // ignore storage errors
  }
}

export function loadProjectListSummaryExpanded(): boolean {
  try {
    const raw = localStorage.getItem(LIST_SUMMARY_EXPANDED_KEY);
    if (raw === null) return true;
    return JSON.parse(raw) !== false;
  } catch {
    return true;
  }
}

export function saveProjectListSummaryExpanded(expanded: boolean): void {
  try {
    localStorage.setItem(LIST_SUMMARY_EXPANDED_KEY, JSON.stringify(expanded));
  } catch {
    // ignore storage errors
  }
}

export function loadProjectListMapping(): ProjectListMapping {
  try {
    const raw = localStorage.getItem(MAPPING_KEY);
    if (!raw) return structuredClone(DEFAULT_PROJECT_LIST_MAPPING);
    const parsed = JSON.parse(raw) as Partial<ProjectListMapping>;
    return {
      sheetName: parsed.sheetName || DEFAULT_PROJECT_LIST_MAPPING.sheetName,
      titleRow: Number(parsed.titleRow) || 1,
      headerRow: Number(parsed.headerRow) || 2,
      subHeaderRow: Number(parsed.subHeaderRow) || 3,
      dataStartRow: Number(parsed.dataStartRow) || 4,
      columns: {
        ...DEFAULT_PROJECT_LIST_MAPPING.columns,
        ...(parsed.columns || {}),
      },
    };
  } catch {
    return structuredClone(DEFAULT_PROJECT_LIST_MAPPING);
  }
}

export function saveProjectListMapping(mapping: ProjectListMapping): void {
  try {
    localStorage.setItem(MAPPING_KEY, JSON.stringify(mapping));
  } catch {
    // ignore storage errors
  }
}

export function loadDropdownMasters(): DropdownMasters {
  try {
    const raw = localStorage.getItem(MASTERS_KEY);
    if (!raw) return structuredClone(DEFAULT_DROPDOWN_MASTERS);
    const parsed = JSON.parse(raw) as Partial<DropdownMasters>;
    return {
      contractRoles:
        Array.isArray(parsed.contractRoles) && parsed.contractRoles.length > 0
          ? parsed.contractRoles
          : [...DEFAULT_DROPDOWN_MASTERS.contractRoles],
      workTypes:
        Array.isArray(parsed.workTypes) && parsed.workTypes.length > 0
          ? parsed.workTypes
          : [...DEFAULT_DROPDOWN_MASTERS.workTypes],
      sectors:
        Array.isArray(parsed.sectors) && parsed.sectors.length > 0
          ? parsed.sectors
          : [...DEFAULT_DROPDOWN_MASTERS.sectors],
      costCategories:
        Array.isArray(parsed.costCategories) && parsed.costCategories.length > 0
          ? parsed.costCategories
          : [...DEFAULT_DROPDOWN_MASTERS.costCategories],
    };
  } catch {
    return structuredClone(DEFAULT_DROPDOWN_MASTERS);
  }
}

export function saveDropdownMasters(masters: DropdownMasters): void {
  try {
    localStorage.setItem(MASTERS_KEY, JSON.stringify(masters));
  } catch {
    // ignore
  }
}

export function loadAllCostLedgers(): Record<string, CostLedgerData> {
  try {
    const raw = localStorage.getItem(COST_LEDGERS_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as Record<string, CostLedgerData>;
  } catch {
    return {};
  }
}

export function saveAllCostLedgers(ledgers: Record<string, CostLedgerData>): void {
  try {
    localStorage.setItem(COST_LEDGERS_KEY, JSON.stringify(ledgers));
  } catch {
    // ignore
  }
}

export function loadSheetLinks(): Record<string, string> {
  try {
    const raw = localStorage.getItem(SHEET_LINKS_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as Record<string, string>;
  } catch {
    return {};
  }
}

export function saveSheetLinks(links: Record<string, string>): void {
  try {
    localStorage.setItem(SHEET_LINKS_KEY, JSON.stringify(links));
  } catch {
    // ignore
  }
}

export function mergeMasterValues(
  current: DropdownMasters,
  extracted: Partial<DropdownMasters>,
): DropdownMasters {
  const mergeUnique = (base: string[], add?: string[]) => {
    const set = new Set(base.map((s) => s.trim()).filter(Boolean));
    for (const item of add ?? []) {
      const clean = item.trim();
      if (clean) set.add(clean);
    }
    return Array.from(set);
  };

  return {
    contractRoles: mergeUnique(current.contractRoles, extracted.contractRoles),
    workTypes: mergeUnique(current.workTypes, extracted.workTypes),
    sectors: mergeUnique(current.sectors, extracted.sectors),
    costCategories: mergeUnique(current.costCategories, extracted.costCategories),
  };
}
