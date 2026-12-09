import {
  AlertTriangle,
  ArrowLeft,
  CheckCircle2,
  FileSpreadsheet,
  HardDriveDownload,
  Save,
  Trash2,
  X,
} from 'lucide-react';
import React, {useEffect, useState} from 'react';

interface ResetWorkspaceModalProps {
  open: boolean;
  projectCount: number;
  costLedgerCount: number;
  sheetLinkCount: number;
  dirtyList: boolean;
  dirtyCostWorkbook: boolean;
  hasListWorkbook: boolean;
  hasCostWorkbook: boolean;
  hasListFileHandle: boolean;
  hasCostFileHandle: boolean;
  isSaving: boolean;
  onSaveListExcel: () => Promise<void>;
  onSaveCostExcel: () => Promise<void>;
  onExportCostExcel: () => Promise<void>;
  onBackupJson: () => void;
  onExecuteReset: () => void;
  onClose: () => void;
}

export const ResetWorkspaceModal: React.FC<ResetWorkspaceModalProps> = ({
  open,
  projectCount,
  costLedgerCount,
  sheetLinkCount,
  dirtyList,
  dirtyCostWorkbook,
  hasListWorkbook,
  hasCostWorkbook,
  hasListFileHandle,
  hasCostFileHandle,
  isSaving,
  onSaveListExcel,
  onSaveCostExcel,
  onExportCostExcel,
  onBackupJson,
  onExecuteReset,
  onClose,
}) => {
  const [step, setStep] = useState<1 | 2>(1);
  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setStep(1);
      setSavedNotice(null);
    }
  }, [open]);

  if (!open) return null;

  const handleSaveList = async () => {
    await onSaveListExcel();
    setSavedNotice('工事一覧表Excelの保存処理を実行しました。');
  };

  const handleSaveCost = async () => {
    if (hasCostWorkbook) {
      await onSaveCostExcel();
      setSavedNotice('工事原価台帳Excelの保存処理を実行しました。');
    } else {
      await onExportCostExcel();
      setSavedNotice('工事原価台帳Excelの書き出しを実行しました。');
    }
  };

  const handleJsonBackup = () => {
    onBackupJson();
    setSavedNotice('原価台帳JSONバックアップを保存しました。');
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full max-w-lg rounded-lg border border-slate-200 bg-white shadow-2xl overflow-hidden">
        {/* Header */}
        <div
          className={`flex items-center justify-between border-b px-5 py-3.5 ${
            step === 2
              ? 'border-red-200 bg-red-50'
              : 'border-amber-200 bg-amber-50'
          }`}
        >
          <div className="flex items-center gap-2">
            <AlertTriangle
              className={`h-4 w-4 ${
                step === 2 ? 'text-red-600' : 'text-amber-700'
              }`}
            />
            <h2 className="text-sm font-bold text-slate-900">
              {step === 1
                ? '工事管理＋ — データ一括リセット（確認 1/2）'
                : '工事管理＋ — 最終削除確認（確認 2/2）'}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-slate-500 hover:bg-white/70 hover:text-slate-800 cursor-pointer"
            aria-label="閉じる"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        {step === 1 ? (
          <div className="px-5 py-4 space-y-4 text-xs text-slate-700">
            <div className="rounded-md border border-amber-300 bg-amber-50/70 p-3.5 space-y-1.5">
              <p className="text-sm font-bold text-slate-900">
                工事一覧表と各工事別原価台帳のすべてのデータが削除されます。
              </p>
              <p className="text-xs font-semibold text-amber-900">
                Excelやバックアップファイルの保存は済んでいますか？
              </p>
              <p className="text-[11px] text-slate-600 leading-relaxed">
                リセットを実行すると、現在読み込まれている一覧表データ（{projectCount}件）、各工事別原価台帳（{costLedgerCount}件）、およびシート紐づけ情報（{sheetLinkCount}件）がすべて初期化されます。
              </p>
            </div>

            {(dirtyList || dirtyCostWorkbook) && (
              <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-[11px] font-medium text-red-800">
                未保存の変更が残っています：
                {dirtyList && '「工事一覧表」'}
                {dirtyList && dirtyCostWorkbook && '・'}
                {dirtyCostWorkbook && '「工事原価台帳」'}
                （下のボタンから先に保存することをおすすめします）
              </div>
            )}

            {/* Inline Save / Backup Actions */}
            <div className="space-y-2 rounded-md border border-slate-200 bg-slate-50 p-3.5">
              <div className="text-xs font-semibold text-slate-800">
                まだ保存していない場合は、ここからすぐ保存できます：
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {hasListWorkbook && (
                  <button
                    type="button"
                    onClick={() => void handleSaveList()}
                    disabled={isSaving}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 cursor-pointer disabled:opacity-50"
                  >
                    <Save className="h-3.5 w-3.5 text-[#0F2942]" />
                    <span>
                      {hasListFileHandle
                        ? '工事一覧表を上書き保存'
                        : '工事一覧表Excelを保存'}
                    </span>
                  </button>
                )}

                <button
                  type="button"
                  onClick={() => void handleSaveCost()}
                  disabled={isSaving || (projectCount === 0 && !hasCostWorkbook)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 cursor-pointer disabled:opacity-50"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-blue-700" />
                  <span>
                    {hasCostWorkbook
                      ? hasCostFileHandle
                        ? '工事原価台帳を上書き保存'
                        : '工事原価台帳Excelを保存'
                      : '全原価台帳をExcel出力'}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={handleJsonBackup}
                  disabled={isSaving || costLedgerCount === 0}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100 cursor-pointer disabled:opacity-50"
                >
                  <HardDriveDownload className="h-3.5 w-3.5 text-slate-600" />
                  <span>JSONバックアップ保存</span>
                </button>
              </div>

              {savedNotice && (
                <div className="flex items-center gap-1.5 pt-1 text-[11px] font-medium text-emerald-700">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                  <span>{savedNotice}</span>
                </div>
              )}
            </div>
          </div>
        ) : (
          <div className="px-5 py-4 space-y-4 text-xs text-slate-700">
            <div className="rounded-md border border-red-300 bg-red-50 p-3.5 space-y-2">
              <p className="text-sm font-bold text-red-900">
                本当によろしいですか？この操作は取り消せません。
              </p>
              <ul className="list-disc pl-4 space-y-1 text-red-800">
                <li>工事一覧表の表示・編集データ（{projectCount}件）</li>
                <li>各工事別原価台帳の明細・増減額・メモ（{costLedgerCount}件）</li>
                <li>原価台帳シートの紐づけ設定（{sheetLinkCount}件）</li>
              </ul>
              <p className="text-[11px] text-red-700">
                ※PCフォルダ上の元Excelファイル自体は削除されませんが、アプリ内およびブラウザ保存領域のデータはすべて空になります。
              </p>
            </div>
          </div>
        )}

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3">
          {step === 2 ? (
            <button
              type="button"
              onClick={() => setStep(1)}
              className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              <ArrowLeft className="h-3.5 w-3.5" />
              <span>保存確認へ戻る</span>
            </button>
          ) : (
            <div />
          )}

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-4 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              キャンセル
            </button>
            {step === 1 ? (
              <button
                type="button"
                onClick={() => setStep(2)}
                className="rounded-md bg-amber-700 px-4 py-1.5 text-xs font-medium text-white hover:bg-amber-800 cursor-pointer"
              >
                保存済みなので最終確認へ進む
              </button>
            ) : (
              <button
                type="button"
                onClick={() => {
                  onExecuteReset();
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 rounded-md bg-red-600 px-4 py-1.5 text-xs font-bold text-white hover:bg-red-700 cursor-pointer"
              >
                <Trash2 className="h-3.5 w-3.5" />
                <span>削除を実行する</span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
