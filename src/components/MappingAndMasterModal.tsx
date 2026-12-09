import type ExcelJS from 'exceljs';
import {Plus, RotateCcw, Settings2, Trash2, X} from 'lucide-react';
import React, {useEffect, useMemo, useState} from 'react';
import {extractCombinedHeaders} from '../services/excelEngine';
import {
  DEFAULT_DROPDOWN_MASTERS,
  DEFAULT_PROJECT_LIST_MAPPING,
  PROJECT_FIELD_SPECS,
  type DropdownMasters,
  type ProjectColumnKey,
  type ProjectListMapping,
} from '../types/ledger';

interface MappingAndMasterModalProps {
  open: boolean;
  initialTab?: 'mapping' | 'masters';
  workbook: ExcelJS.Workbook | null;
  sheetNames: string[];
  mapping: ProjectListMapping;
  masters: DropdownMasters;
  onSaveMapping: (next: ProjectListMapping) => void;
  onSaveMasters: (next: DropdownMasters) => void;
  onClose: () => void;
}

export const MappingAndMasterModal: React.FC<MappingAndMasterModalProps> = ({
  open,
  initialTab = 'mapping',
  workbook,
  sheetNames,
  mapping,
  masters,
  onSaveMapping,
  onSaveMasters,
  onClose,
}) => {
  const [tab, setTab] = useState<'mapping' | 'masters'>(initialTab);
  const [draftMapping, setDraftMapping] = useState<ProjectListMapping>(mapping);
  const [draftMasters, setDraftMasters] = useState<DropdownMasters>(masters);
  const [newInputs, setNewInputs] = useState<Record<keyof DropdownMasters, string>>({
    contractRoles: '',
    workTypes: '',
    sectors: '',
    costCategories: '',
  });

  useEffect(() => {
    if (open) {
      setTab(initialTab);
      setDraftMapping(structuredClone(mapping));
      setDraftMasters(structuredClone(masters));
    }
  }, [open, initialTab, mapping, masters]);

  const detectedHeaders = useMemo(() => {
    if (!workbook || !draftMapping.sheetName) return [];
    return extractCombinedHeaders(
      workbook,
      draftMapping.sheetName,
      draftMapping.headerRow,
      draftMapping.subHeaderRow,
    );
  }, [
    workbook,
    draftMapping.sheetName,
    draftMapping.headerRow,
    draftMapping.subHeaderRow,
  ]);

  if (!open) return null;

  const handleAddMaster = (key: keyof DropdownMasters) => {
    const val = newInputs[key].trim();
    if (!val) return;
    setDraftMasters((prev) => ({
      ...prev,
      [key]: prev[key].includes(val) ? prev[key] : [...prev[key], val],
    }));
    setNewInputs((prev) => ({...prev, [key]: ''}));
  };

  const handleRemoveMaster = (key: keyof DropdownMasters, val: string) => {
    setDraftMasters((prev) => ({
      ...prev,
      [key]: prev[key].filter((item) => item !== val),
    }));
  };

  const handleSaveAll = (e: React.FormEvent) => {
    e.preventDefault();
    onSaveMapping(draftMapping);
    onSaveMasters(draftMasters);
    onClose();
  };

  const masterSections: {key: keyof DropdownMasters; title: string}[] = [
    {key: 'contractRoles', title: '1. 元請or下請 選択肢'},
    {key: 'workTypes', title: '2. 工種 選択肢'},
    {key: 'sectors', title: '3. 公共or民間 選択肢'},
    {key: 'costCategories', title: '4. 工事原価台帳・科目 選択肢'},
  ];

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="flex max-h-[92vh] w-full max-w-3xl flex-col rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div className="flex items-center gap-2">
            <Settings2 className="h-5 w-5 text-slate-700" />
            <div>
              <h2 className="text-base font-semibold text-slate-900">
                Excel構造マッピング・選択肢マスタ設定
              </h2>
              <p className="text-xs text-slate-500">
                実務Excelのシート・見出し行（結合対応）・列記号とプルダウン選択肢を設定します
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="閉じる"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-6 py-2.5">
          <div className="inline-flex rounded-md border border-slate-200 bg-white p-0.5">
            <button
              type="button"
              onClick={() => setTab('mapping')}
              className={`rounded px-3 py-1.5 text-xs font-medium cursor-pointer whitespace-nowrap ${
                tab === 'mapping'
                  ? 'bg-[#0F2942] text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Excelシート・列対応設定
            </button>
            <button
              type="button"
              onClick={() => setTab('masters')}
              className={`rounded px-3 py-1.5 text-xs font-medium cursor-pointer whitespace-nowrap ${
                tab === 'masters'
                  ? 'bg-[#0F2942] text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              プルダウン選択肢マスタ
            </button>
          </div>

          <button
            type="button"
            onClick={() => {
              if (tab === 'mapping') {
                setDraftMapping(structuredClone(DEFAULT_PROJECT_LIST_MAPPING));
              } else {
                setDraftMasters(structuredClone(DEFAULT_DROPDOWN_MASTERS));
              }
            }}
            className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer whitespace-nowrap"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            <span>標準設定に戻す</span>
          </button>
        </div>

        <form onSubmit={handleSaveAll} className="flex-1 overflow-y-auto px-6 py-5 space-y-5">
          {tab === 'mapping' ? (
            <>
              <div className="grid grid-cols-2 gap-4 sm:grid-cols-4">
                <div className="col-span-2 sm:col-span-1">
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    対象シート
                  </label>
                  {sheetNames.length > 0 ? (
                    <select
                      value={draftMapping.sheetName}
                      onChange={(e) =>
                        setDraftMapping((p) => ({
                          ...p,
                          sheetName: e.target.value,
                        }))
                      }
                      className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
                    >
                      {sheetNames.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>
                  ) : (
                    <input
                      type="text"
                      value={draftMapping.sheetName}
                      onChange={(e) =>
                        setDraftMapping((p) => ({
                          ...p,
                          sheetName: e.target.value,
                        }))
                      }
                      className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
                    />
                  )}
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    親見出し行
                  </label>
                  <input
                    type="number"
                    min={1}
                    value={draftMapping.headerRow}
                    onChange={(e) =>
                      setDraftMapping((p) => ({
                        ...p,
                        headerRow: Math.max(1, Number(e.target.value) || 1),
                      }))
                    }
                    className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-tabular"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    子見出し行（結合時）
                  </label>
                  <input
                    type="number"
                    min={1}
                    value={draftMapping.subHeaderRow}
                    onChange={(e) =>
                      setDraftMapping((p) => ({
                        ...p,
                        subHeaderRow: Math.max(1, Number(e.target.value) || 1),
                      }))
                    }
                    className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-tabular"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    データ開始行
                  </label>
                  <input
                    type="number"
                    min={1}
                    value={draftMapping.dataStartRow}
                    onChange={(e) =>
                      setDraftMapping((p) => ({
                        ...p,
                        dataStartRow: Math.max(1, Number(e.target.value) || 4),
                      }))
                    }
                    className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-tabular"
                  />
                </div>
              </div>

              {detectedHeaders.length > 0 && (
                <div className="rounded-md border border-slate-200 bg-slate-50 px-4 py-2.5 text-xs text-slate-600">
                  <div className="font-medium text-slate-800 mb-1">
                    検出されたExcel列（{draftMapping.headerRow}〜{draftMapping.subHeaderRow}行目）
                  </div>
                  <div className="leading-relaxed">
                    {detectedHeaders
                      .slice(0, 20)
                      .map((h) => `${h.colLetter}: ${h.label}`)
                      .join(' / ')}
                  </div>
                </div>
              )}

              <div className="overflow-hidden rounded-md border border-slate-200">
                <table className="w-full text-left text-xs">
                  <thead className="border-b border-slate-200 bg-slate-50 text-slate-600 font-medium">
                    <tr>
                      <th className="px-4 py-2.5 w-48">項目名</th>
                      <th className="px-4 py-2.5">Excel列記号（A, B...）または見出し名</th>
                      <th className="px-4 py-2.5 w-52">検出列から選択</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {PROJECT_FIELD_SPECS.map((spec) => {
                      const val = draftMapping.columns[spec.key] || '';
                      return (
                        <tr key={spec.key} className="hover:bg-slate-50">
                          <td className="px-4 py-2 font-medium text-slate-800">
                            {spec.label}
                          </td>
                          <td className="px-4 py-2">
                            <input
                              type="text"
                              value={val}
                              onChange={(e) =>
                                setDraftMapping((prev) => ({
                                  ...prev,
                                  columns: {
                                    ...prev.columns,
                                    [spec.key]: e.target.value,
                                  },
                                }))
                              }
                              className="w-full rounded border border-slate-300 px-2.5 py-1 font-mono-tabular text-xs"
                            />
                          </td>
                          <td className="px-4 py-2">
                            <select
                              value={
                                detectedHeaders.some((h) => h.colLetter === val)
                                  ? val
                                  : ''
                              }
                              onChange={(e) => {
                                if (!e.target.value) return;
                                setDraftMapping((prev) => ({
                                  ...prev,
                                  columns: {
                                    ...prev.columns,
                                    [spec.key as ProjectColumnKey]: e.target.value,
                                  },
                                }));
                              }}
                              disabled={detectedHeaders.length === 0}
                              className="w-full rounded border border-slate-300 bg-white px-2 py-1 text-xs disabled:bg-slate-100"
                            >
                              <option value="">列を選択...</option>
                              {detectedHeaders.map((h) => (
                                <option key={h.colNumber} value={h.colLetter}>
                                  {h.colLetter}: {h.label}
                                </option>
                              ))}
                            </select>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </>
          ) : (
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              {masterSections.map(({key, title}) => (
                <div
                  key={key}
                  className="rounded-md border border-slate-200 bg-white p-4 space-y-3"
                >
                  <h3 className="text-xs font-semibold text-slate-900">
                    {title}
                  </h3>
                  <div className="flex gap-2">
                    <input
                      type="text"
                      value={newInputs[key]}
                      onChange={(e) =>
                        setNewInputs((prev) => ({...prev, [key]: e.target.value}))
                      }
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleAddMaster(key);
                        }
                      }}
                      placeholder="新しい選択肢を追加..."
                      className="flex-1 rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                    />
                    <button
                      type="button"
                      onClick={() => handleAddMaster(key)}
                      className="inline-flex items-center gap-1 rounded bg-slate-900 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      <span>追加</span>
                    </button>
                  </div>
                  <ul className="divide-y divide-slate-100 max-h-44 overflow-y-auto border-t border-slate-100">
                    {draftMasters[key].map((item) => (
                      <li
                        key={item}
                        className="flex items-center justify-between py-1.5 text-xs text-slate-700"
                      >
                        <span>{item}</span>
                        <button
                          type="button"
                          onClick={() => handleRemoveMaster(key, item)}
                          className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          title="削除"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </li>
                    ))}
                  </ul>
                </div>
              ))}
            </div>
          )}

          <div className="flex items-center justify-end gap-3 border-t border-slate-200 pt-4">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              キャンセル
            </button>
            <button
              type="submit"
              className="rounded-md bg-[#0F2942] px-5 py-2 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer"
            >
              設定を保存して反映
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
