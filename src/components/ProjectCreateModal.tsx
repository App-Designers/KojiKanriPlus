import {Plus, X} from 'lucide-react';
import React, {useEffect, useState} from 'react';
import {makeProjectKey} from '../data/sampleData';
import type {ConstructionProject, DropdownMasters} from '../types/ledger';
import {
  calcTaxExclThousandsFromIncl,
  calcTaxInclFromExclThousands,
  createRowKey,
} from '../utils/format';

interface ProjectCreateModalProps {
  open: boolean;
  masters: DropdownMasters;
  onAddMasterWorkType: (newType: string) => void;
  onCreate: (project: ConstructionProject) => void;
  onClose: () => void;
}

export const ProjectCreateModal: React.FC<ProjectCreateModalProps> = ({
  open,
  masters,
  onAddMasterWorkType,
  onCreate,
  onClose,
}) => {
  const [contractRole, setContractRole] = useState('元請');
  const [workType, setWorkType] = useState('');
  const [customWorkType, setCustomWorkType] = useState('');
  const [sector, setSector] = useState('民間');
  const [client, setClient] = useState('');
  const [projectName, setProjectName] = useState('');
  const [location, setLocation] = useState('');
  const [taxInclText, setTaxInclText] = useState('');
  const [exclThousandsText, setExclThousandsText] = useState('');
  const [startDate, setStartDate] = useState('');
  const [completionDate, setCompletionDate] = useState('');
  const [error, setError] = useState('');

  useEffect(() => {
    if (!open) return;
    setContractRole(masters.contractRoles[0] || '元請');
    setWorkType(masters.workTypes[0] || '');
    setCustomWorkType('');
    setSector(masters.sectors[0] || '民間');
    setClient('');
    setProjectName('');
    setLocation('');
    setTaxInclText('');
    setExclThousandsText('');
    setStartDate('');
    setCompletionDate('');
    setError('');
  }, [open, masters]);

  if (!open) return null;

  const handleTaxInclChange = (val: string) => {
    setTaxInclText(val);
    const num = Number(val.replace(/[,\s¥￥円]/g, ''));
    if (val.trim() === '') {
      setExclThousandsText('');
      return;
    }
    if (Number.isFinite(num) && num >= 0) {
      setExclThousandsText(String(calcTaxExclThousandsFromIncl(num)));
    }
  };

  const handleExclThousandsChange = (val: string) => {
    setExclThousandsText(val);
    const num = Number(val.replace(/[,\s千円]/g, ''));
    if (val.trim() === '') {
      setTaxInclText('');
      return;
    }
    if (Number.isFinite(num) && num >= 0) {
      setTaxInclText(String(calcTaxInclFromExclThousands(num)));
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const resolvedWorkType =
      workType === '__CUSTOM__' ? customWorkType.trim() : workType.trim();
    const cleanName = projectName.trim();
    if (!cleanName) {
      setError('工事名は必須です。');
      return;
    }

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

    if (workType === '__CUSTOM__' && resolvedWorkType) {
      onAddMasterWorkType(resolvedWorkType);
    }

    const newProject: ConstructionProject = {
      _rowKey: createRowKey(),
      id: makeProjectKey(client, cleanName),
      contractRole: contractRole.trim() || '元請',
      workType: resolvedWorkType,
      sector: sector.trim() || '民間',
      client: client.trim(),
      projectName: cleanName,
      location: location.trim(),
      contractAmountTaxIncl: Math.round(taxIncl),
      contractAmountTaxExclThousands: Math.round(exclThousands),
      paymentChecked: false,
      invoiceDate: '',
      paymentDate: '',
      startDate: startDate.trim(),
      startStatus: '',
      completionDate: completionDate.trim(),
      completionStatus: '',
      notes: '',
    };

    onCreate(newProject);
    onClose();
  };

  const hasReversePeriod = Boolean(
    startDate && completionDate && completionDate < startDate,
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="flex max-h-[92vh] w-full max-w-2xl flex-col rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              新規工事の追加（一覧表の末尾に追加）
            </h2>
            <p className="text-xs text-slate-500">
              左列の「元請or下請」〜「請負金額」と「工期」を入力して保存します。入金確認や着工・完成状態等は後から編集できます。
            </p>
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

        <form onSubmit={handleSubmit} className="flex-1 overflow-y-auto px-6 py-5 space-y-4">
          {error && (
            <div className="rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-700">
              {error}
            </div>
          )}

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                1. 元請or下請
              </label>
              <select
                value={contractRole}
                onChange={(e) => setContractRole(e.target.value)}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
              >
                {masters.contractRoles.map((r) => (
                  <option key={r} value={r}>
                    {r}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                2. 工種
              </label>
              <select
                value={workType}
                onChange={(e) => setWorkType(e.target.value)}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
              >
                <option value="">（未選択）</option>
                {masters.workTypes.map((w) => (
                  <option key={w} value={w}>
                    {w}
                  </option>
                ))}
                <option value="__CUSTOM__">＋ 新しい工種を自由入力...</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                3. 公共or民間
              </label>
              <select
                value={sector}
                onChange={(e) => setSector(e.target.value)}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
              >
                {masters.sectors.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {workType === '__CUSTOM__' && (
            <div>
              <label className="block text-xs font-medium text-blue-700 mb-1">
                新しい工種名（入力すると選択肢マスタにも登録されます）
              </label>
              <input
                type="text"
                value={customWorkType}
                onChange={(e) => setCustomWorkType(e.target.value)}
                placeholder="例: 造園工事"
                className="w-full rounded-md border border-blue-300 px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
              />
            </div>
          )}

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              4. 発注者
            </label>
            <input
              type="text"
              value={client}
              onChange={(e) => setClient(e.target.value)}
              placeholder="例: 〇〇市 建設課 / 株式会社〇〇"
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              5. 工事名 <span className="text-red-600">*</span>
            </label>
            <input
              type="text"
              value={projectName}
              onChange={(e) => setProjectName(e.target.value)}
              placeholder="例: 市道5号線 道路改修工事"
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              6. 工事場所
            </label>
            <input
              type="text"
              value={location}
              onChange={(e) => setLocation(e.target.value)}
              placeholder="例: 〇〇市本町1丁目地内"
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div className="grid grid-cols-1 gap-4 rounded-md border border-slate-200 bg-slate-50 p-4 sm:grid-cols-2">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                7a. 請負金額（税込・円）
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={taxInclText}
                onChange={(e) => handleTaxInclChange(e.target.value)}
                placeholder="例: 5500000"
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-right text-sm font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                税込入力で「税抜（千円）」を自動換算します（10%計算）
              </p>
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                7b. 請負金額（税抜・千円）
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={exclThousandsText}
                onChange={(e) => handleExclThousandsChange(e.target.value)}
                placeholder="例: 5000"
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-right text-sm font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                千円単位で入力すると「税込（円）」を自動換算します
              </p>
            </div>
          </div>

          <div className="rounded-md border border-slate-200 bg-slate-50/70 p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-medium text-slate-700">
                8. 工期（開始日・終了日／自・至）
              </span>
              <span className="text-[11px] text-slate-500">
                片方のみ・空欄でも登録可（原価台帳の工期欄にも連動）
              </span>
            </div>
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  開始日（自／着工日）
                </label>
                <input
                  type="date"
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  終了日（至／完成予定日）
                </label>
                <input
                  type="date"
                  value={completionDate}
                  onChange={(e) => setCompletionDate(e.target.value)}
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm font-mono-tabular text-slate-900 focus:border-blue-600 focus:outline-none"
                />
              </div>
            </div>
            {hasReversePeriod && (
              <p className="text-[11px] font-medium text-amber-700">
                ※ 終了日が開始日より前の日付になっています（このまま保存可能です）。
              </p>
            )}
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
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-5 py-2 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>一覧表の末尾に追加</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
