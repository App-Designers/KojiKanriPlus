import {Save, X} from 'lucide-react';
import React, {useEffect, useRef, useState} from 'react';

interface SaveAsFilenameModalProps {
  open: boolean;
  title: string;
  initialFileName: string;
  notice?: string;
  onConfirm: (fileName: string) => void;
  onCancel: () => void;
}

export const SaveAsFilenameModal: React.FC<SaveAsFilenameModalProps> = ({
  open,
  title,
  initialFileName,
  notice,
  onConfirm,
  onCancel,
}) => {
  const [nameInput, setNameInput] = useState(initialFileName);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    setNameInput(initialFileName);
    const id = setTimeout(() => {
      inputRef.current?.focus();
      inputRef.current?.select();
    }, 30);
    return () => clearTimeout(id);
  }, [open, initialFileName]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onCancel();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onCancel]);

  if (!open) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = nameInput.trim();
    if (!trimmed) return;
    const normalized = trimmed.toLowerCase().endsWith('.xlsx')
      ? trimmed
      : `${trimmed}.xlsx`;
    onConfirm(normalized);
  };

  return (
    <div
      className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="save-as-modal-title"
    >
      <div className="w-full max-w-md rounded-lg border border-slate-200 bg-white shadow-xl overflow-hidden">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div className="flex items-center gap-2">
            <Save className="h-4 w-4 text-[#0F2942]" />
            <h2
              id="save-as-modal-title"
              className="text-sm font-semibold text-slate-900"
            >
              {title}
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            aria-label="閉じる"
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 space-y-4">
          {notice && (
            <p className="rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs leading-relaxed text-amber-900">
              {notice}
            </p>
          )}

          <div className="space-y-1.5">
            <label
              htmlFor="save-as-filename-input"
              className="block text-xs font-medium text-slate-700"
            >
              保存するファイル名（.xlsx）
            </label>
            <input
              ref={inputRef}
              id="save-as-filename-input"
              type="text"
              value={nameInput}
              onChange={(e) => setNameInput(e.target.value)}
              placeholder="例: 令和8年度★工事一覧表.xlsx"
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none"
              required
            />
            <p className="text-[11px] text-slate-500">
              拡張子「.xlsx」が省略された場合は自動で付与して保存します。
            </p>
          </div>

          <div className="flex items-center justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={onCancel}
              className="rounded-md border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              キャンセル
            </button>
            <button
              type="submit"
              disabled={!nameInput.trim()}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-4 py-1.5 text-xs font-medium text-white hover:bg-slate-800 disabled:opacity-50 cursor-pointer"
            >
              <Save className="h-3.5 w-3.5" />
              <span>ファイル名を指定して保存</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
