import {ArrowUpDown, Plus, Trash2, X} from 'lucide-react';
import React, {useEffect, useState} from 'react';
import type {SortCriterion} from '../types/ledger';

export interface SortFieldOption {
  key: string;
  label: string;
}

interface MultiSortModalProps {
  open: boolean;
  title: string;
  fieldOptions: SortFieldOption[];
  criteria: SortCriterion[];
  onApply: (next: SortCriterion[]) => void;
  onClose: () => void;
}

export const MultiSortModal: React.FC<MultiSortModalProps> = ({
  open,
  title,
  fieldOptions,
  criteria,
  onApply,
  onClose,
}) => {
  const [draft, setDraft] = useState<SortCriterion[]>([]);

  useEffect(() => {
    if (open) {
      setDraft(
        criteria.length > 0
          ? criteria.map((c) => ({...c}))
          : [{key: fieldOptions[0]?.key || '', direction: 'asc'}],
      );
    }
  }, [open, criteria, fieldOptions]);

  if (!open) return null;

  const handleAddRule = () => {
    const unused =
      fieldOptions.find((f) => !draft.some((d) => d.key === f.key)) ||
      fieldOptions[0];
    if (!unused) return;
    setDraft((prev) => [...prev, {key: unused.key, direction: 'asc'}]);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    onApply(draft.filter((d) => d.key));
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full max-w-lg rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div className="flex items-center gap-2">
            <ArrowUpDown className="h-4 w-4 text-slate-700" />
            <h3 className="text-sm font-semibold text-slate-900">{title}</h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="閉じる"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="px-5 py-4 space-y-3">
          <p className="text-xs text-slate-500">
            第1優先から順に並び替え条件を設定します（例：ステータス順 → 工期開始順）。
          </p>

          <div className="space-y-2.5">
            {draft.map((rule, idx) => (
              <div
                key={`${idx}-${rule.key}`}
                className="flex items-center gap-2 rounded-md border border-slate-200 bg-slate-50 p-2.5"
              >
                <span className="w-16 text-xs font-medium text-slate-600 shrink-0">
                  {idx === 0 ? '最優先' : `第${idx + 1}条件`}
                </span>
                <select
                  value={rule.key}
                  onChange={(e) =>
                    setDraft((prev) =>
                      prev.map((r, i) =>
                        i === idx ? {...r, key: e.target.value} : r,
                      ),
                    )
                  }
                  className="flex-1 rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none"
                >
                  {fieldOptions.map((opt) => (
                    <option key={opt.key} value={opt.key}>
                      {opt.label}
                    </option>
                  ))}
                </select>
                <select
                  value={rule.direction}
                  onChange={(e) =>
                    setDraft((prev) =>
                      prev.map((r, i) =>
                        i === idx
                          ? {
                              ...r,
                              direction: e.target.value as 'asc' | 'desc',
                            }
                          : r,
                      ),
                    )
                  }
                  className="w-28 rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none"
                >
                  <option value="asc">昇順（小→大）</option>
                  <option value="desc">降順（大→小）</option>
                </select>
                <button
                  type="button"
                  onClick={() =>
                    setDraft((prev) => prev.filter((_, i) => i !== idx))
                  }
                  className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                  aria-label="条件を削除"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </div>
            ))}
          </div>

          {draft.length < 4 && (
            <button
              type="button"
              onClick={handleAddRule}
              className="inline-flex items-center gap-1 text-xs font-medium text-blue-700 hover:text-blue-800 cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>並び替え条件を追加</span>
            </button>
          )}

          <div className="flex items-center justify-between border-t border-slate-200 pt-3.5">
            <button
              type="button"
              onClick={() => {
                onApply([]);
                onClose();
              }}
              className="text-xs font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
            >
              ソート解除（元順に戻す）
            </button>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="rounded-md border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                キャンセル
              </button>
              <button
                type="submit"
                className="rounded-md bg-slate-900 px-4 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer"
              >
                適用する
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
