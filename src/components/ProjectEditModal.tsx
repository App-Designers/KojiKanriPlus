import {X} from 'lucide-react';
import React, {useEffect, useState} from 'react';
import {makeProjectKey} from '../data/sampleData';
import type {ConstructionProject, DropdownMasters} from '../types/ledger';
import {
  calcTaxExclThousandsFromIncl,
  calcTaxInclFromExclThousands,
  createRowKey,
} from '../utils/format';

interface ProjectEditModalProps {
  open: boolean;
  mode: 'edit' | 'duplicate';
  project: ConstructionProject | null;
  masters: DropdownMasters;
  onAddMasterWorkType: (newType: string) => void;
  onSave: (
    updated: ConstructionProject,
    mode: 'edit' | 'duplicate',
    previousId?: string,
  ) => void;
  onClose: () => void;
}

export const ProjectEditModal: React.FC<ProjectEditModalProps> = ({
  open,
  mode,
  project,
  masters,
  onAddMasterWorkType,
  onSave,
  onClose,
}) => {
  const [form, setForm] = useState<ConstructionProject | null>(null);
  const [customWorkType, setCustomWorkType] = useState('');
  const [taxInclText, setTaxInclText] = useState('0');
  const [exclThousandsText, setExclThousandsText] = useState('0');
  const [error, setError] = useState('');

  useEffect(() => {
    if (!open || !project) return;
    setError('');
    setCustomWorkType('');
    if (mode === 'duplicate') {
      const dupName = `${project.projectName}（複製）`;
      setForm({
        ...project,
        _rowKey: createRowKey(),
        _excelRowNumber: undefined,
        id: makeProjectKey(project.client, dupName),
        projectName: dupName,
      });
    } else {
      setForm({...project});
    }
    setTaxInclText(String(project.contractAmountTaxIncl ?? 0));
    setExclThousandsText(String(project.contractAmountTaxExclThousands ?? 0));
  }, [open, mode, project]);

  if (!open || !form) return null;

  const handleTaxInclChange = (val: string) => {
    setTaxInclText(val);
    const num = Number(val.replace(/[,\s¥￥円]/g, ''));
    if (Number.isFinite(num) && num >= 0) {
      setExclThousandsText(String(calcTaxExclThousandsFromIncl(num)));
    }
  };

  const handleExclThousandsChange = (val: string) => {
    setExclThousandsText(val);
    const num = Number(val.replace(/[,\s千円]/g, ''));
    if (Number.isFinite(num) && num >= 0) {
      setTaxInclText(String(calcTaxInclFromExclThousands(num)));
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = form.projectName.trim();
    if (!cleanName) {
      setError('工事名は必須です。');
      return;
    }

    const resolvedWorkType =
      form.workType === '__CUSTOM__'
        ? customWorkType.trim()
        : form.workType.trim();

    const taxIncl = Number(taxInclText.replace(/[,\s¥￥円]/g, '') || 0);
    const exclThousands = Number(
      exclThousandsText.replace(/[,\s千円]/g, '') || 0,
    );
    if (!Number.isFinite(taxIncl) || taxIncl < 0) {
      setError('請負金額（税込）は0以上の数値で入力してください。');
      return;
    }
    if (!Number.isFinite(exclThousands) || exclThousands < 0) {
      setError('請負金額（税抜・千円）は0以上の数値で入力してください。');
      return;
    }

    if (form.workType === '__CUSTOM__' && resolvedWorkType) {
      onAddMasterWorkType(resolvedWorkType);
    }

    const previousId = mode === 'edit' ? project?.id : undefined;
    const nextId = makeProjectKey(form.client, cleanName);

    onSave(
      {
        ...form,
        id: mode === 'edit' ? form.id : nextId,
        workType: resolvedWorkType,
        client: form.client.trim(),
        projectName: cleanName,
        location: form.location.trim(),
        contractAmountTaxIncl: Math.round(taxIncl),
        contractAmountTaxExclThousands: Math.round(exclThousands),
        notes: form.notes.trim(),
      },
      mode,
      previousId,
    );
    onClose();
  };

  const workTypeOptions = Array.from(
    new Set([
      ...masters.workTypes,
      ...(form.workType && form.workType !== '__CUSTOM__' ? [form.workType] : []),
    ]),
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="flex max-h-[92vh] w-full max-w-3xl flex-col rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <h2 className="text-base font-semibold text-slate-900">
            {mode === 'duplicate' ? '工事データの複製追加' : '工事データの詳細編集'}
          </h2>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="閉じる"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="flex-1 overflow-y-auto px-6 py-5 space-y-5">
          {error && (
            <div className="rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-700">
              {error}
            </div>
          )}

          {/* Basic Info */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                元請or下請
              </label>
              <select
                value={form.contractRole}
                onChange={(e) => setForm({...form, contractRole: e.target.value})}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
              >
                {!masters.contractRoles.includes(form.contractRole) &&
                  form.contractRole && (
                    <option value={form.contractRole}>{form.contractRole}</option>
                  )}
                {masters.contractRoles.map((r) => (
                  <option key={r} value={r}>
                    {r}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                工種
              </label>
              <select
                value={form.workType}
                onChange={(e) => setForm({...form, workType: e.target.value})}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
              >
                <option value="">（未選択）</option>
                {workTypeOptions.map((w) => (
                  <option key={w} value={w}>
                    {w}
                  </option>
                ))}
                <option value="__CUSTOM__">＋ 新しい工種を自由入力...</option>
              </select>
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                公共or民間
              </label>
              <select
                value={form.sector}
                onChange={(e) => setForm({...form, sector: e.target.value})}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
              >
                {!masters.sectors.includes(form.sector) && form.sector && (
                  <option value={form.sector}>{form.sector}</option>
                )}
                {masters.sectors.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {form.workType === '__CUSTOM__' && (
            <div>
              <label className="block text-xs font-medium text-blue-700 mb-1">
                新しい工種名
              </label>
              <input
                type="text"
                value={customWorkType}
                onChange={(e) => setCustomWorkType(e.target.value)}
                className="w-full rounded-md border border-blue-300 px-3 py-2 text-sm"
              />
            </div>
          )}

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                発注者
              </label>
              <input
                type="text"
                value={form.client}
                onChange={(e) => setForm({...form, client: e.target.value})}
                className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                工事場所
              </label>
              <input
                type="text"
                value={form.location}
                onChange={(e) => setForm({...form, location: e.target.value})}
                className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm"
              />
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              工事名 <span className="text-red-600">*</span>
            </label>
            <input
              type="text"
              value={form.projectName}
              onChange={(e) => setForm({...form, projectName: e.target.value})}
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm"
            />
          </div>

          {/* Contract Amounts */}
          <div className="grid grid-cols-1 gap-4 rounded-md border border-slate-200 bg-slate-50 p-4 sm:grid-cols-2">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                請負金額（税込・円）
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={taxInclText}
                onChange={(e) => handleTaxInclChange(e.target.value)}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-right text-sm font-mono-tabular"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                請負金額（税抜・千円）
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={exclThousandsText}
                onChange={(e) => handleExclThousandsChange(e.target.value)}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-right text-sm font-mono-tabular"
              />
            </div>
          </div>

          {/* Payment Confirmation */}
          <div className="rounded-md border border-slate-200 p-4 space-y-2">
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
              <div className="flex items-center">
                <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-800 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={form.paymentChecked}
                    onChange={(e) =>
                      setForm({...form, paymentChecked: e.target.checked})
                    }
                    className="h-4 w-4 rounded border-slate-300 text-blue-700"
                  />
                  <span>入金確認済み（済）</span>
                </label>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  請求日
                </label>
                <input
                  type="date"
                  value={form.invoiceDate}
                  onChange={(e) =>
                    setForm({...form, invoiceDate: e.target.value})
                  }
                  className="w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-tabular"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  入金日
                </label>
                <input
                  type="date"
                  value={form.paymentDate}
                  onChange={(e) => {
                    const nextPaymentDate = e.target.value;
                    setForm({
                      ...form,
                      paymentDate: nextPaymentDate,
                      paymentChecked: nextPaymentDate.trim() !== '',
                    });
                  }}
                  className="w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-tabular"
                />
              </div>
            </div>
            <p className="text-[11px] text-slate-500">
              ※ 入金日を入力すると「入金確認済み（済）」が自動でONになり、空欄にするとOFFになります（手動でのチェック切替も可能です）。
            </p>
          </div>

          {/* Schedule Start / Completion (工期) */}
          <div className="space-y-2">
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  着工日（工期・自）
                </label>
                <input
                  type="date"
                  value={form.startDate}
                  onChange={(e) => setForm({...form, startDate: e.target.value})}
                  className="w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-tabular"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  着工状態
                </label>
                <select
                  value={form.startStatus}
                  onChange={(e) =>
                    setForm({...form, startStatus: e.target.value})
                  }
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm"
                >
                  <option value="">（未入力）</option>
                  <option value="未着工">未着工</option>
                  <option value="着工済">着工済</option>
                  <option value="施工中">施工中</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  完成日（工期・至）
                </label>
                <input
                  type="date"
                  value={form.completionDate}
                  onChange={(e) =>
                    setForm({...form, completionDate: e.target.value})
                  }
                  className="w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-tabular"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  完成状態
                </label>
                <select
                  value={form.completionStatus}
                  onChange={(e) =>
                    setForm({...form, completionStatus: e.target.value})
                  }
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm"
                >
                  <option value="">（未入力）</option>
                  <option value="未完成">未完成</option>
                  <option value="完成">完成</option>
                </select>
              </div>
            </div>
            {form.startDate &&
              form.completionDate &&
              form.completionDate < form.startDate && (
                <p className="text-[11px] font-medium text-amber-700">
                  ※ 完成日（至）が着工日（自）より前の日付になっています（このまま保存可能です）。
                </p>
              )}
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              備考
            </label>
            <textarea
              rows={2}
              value={form.notes}
              onChange={(e) => setForm({...form, notes: e.target.value})}
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm"
            />
          </div>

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
              {mode === 'duplicate' ? '複製して末尾に追加' : '変更を保存'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
