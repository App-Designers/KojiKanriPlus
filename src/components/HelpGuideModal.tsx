import {BookOpen, X} from 'lucide-react';
import React from 'react';

interface HelpGuideModalProps {
  open: boolean;
  onClose: () => void;
}

export const HelpGuideModal: React.FC<HelpGuideModalProps> = ({
  open,
  onClose,
}) => {
  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="flex max-h-[88vh] w-full max-w-2xl flex-col rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
            <div className="flex items-center gap-2">
              <BookOpen className="h-5 w-5 text-slate-700" />
              <h2 className="text-base font-semibold text-slate-900">
                工事管理＋ — 運用・Excel連携・A4印刷ガイド
              </h2>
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

          <div className="flex-1 overflow-y-auto px-6 py-5 space-y-4 text-xs leading-relaxed text-slate-700">
            <section className="space-y-1">
              <h3 className="text-sm font-semibold text-slate-900">
                1. 2つのExcelファイルの読み込みと上書き保存
              </h3>
              <p>
                トップページから<strong>①「工事一覧表」Excel</strong>と<strong>②「工事原価台帳」Excel（複数シート）</strong>を読み込めます。Chrome / Edge のファイル選択から開いた場合は、編集後に<strong>「元Excelに上書き保存」</strong>で元ブックの罫線・結合・数式・他シートを壊さずに書き戻せます。
              </p>
            </section>

            <section className="space-y-1">
              <h3 className="text-sm font-semibold text-slate-900">
                2. シート名の略称に対応した「工事原価台帳」の選択・編集
              </h3>
              <p>
                一覧表の行をクリックすると「工事原価台帳」が開きます。原価台帳ブックのシート名が工事名の略称になっている場合でも、上部の<strong>「原価台帳Excel シート選択」</strong>プルダウンから対象シート（推定候補 ★ 付き／全シート一覧）を選んで紐づけられます。上部の<strong>「←」「→」</strong>ボタンで一覧と詳細画面の履歴を行き来できます。
              </p>
            </section>

            <section className="space-y-1">
              <h3 className="text-sm font-semibold text-slate-900">
                3. 新規工事追加・バックアップ・データ一括リセット
              </h3>
              <p>
                「新規工事追加」から左側の基本項目〜請負金額を入力すると一覧表の末尾に追加されます。別PCへ共有する場合はExcel保存またはJSONバックアップをご利用ください。データを一括削除する場合は「データ一括リセット」から二段階確認（保存確認→削除を実行する）を行います。
              </p>
            </section>

            <section className="space-y-1">
              <h3 className="text-sm font-semibold text-slate-900">
                4. A4サイズでの印刷・PDF保存
              </h3>
              <p>
                一覧表の「一覧をA4印刷/PDF」は<strong>A4横向き</strong>、工事原価台帳の「A4印刷/PDF」は<strong>A4縦向き</strong>で全列・全行に実線罫線を引いたプレビューを表示します。印刷ダイアログで送信先を「PDFに保存」に切り替えると、そのまま提出・保管用PDFとして保存できます。
              </p>
            </section>

            <section className="space-y-2">
              <h3 className="text-sm font-semibold text-slate-900">
                5. 保存・上書き保存・名前を付けて保存とキーボードショートカット
              </h3>
              <p>
                ヘッダー右側の「保存／保存メニュー」から、<strong>「保存」「上書き保存」「名前を付けて保存」</strong>を使い分けられます。新規データや保存先未連携の状態で「保存／上書き保存」を実行した場合は、保存先を指定する「名前を付けて保存」へ自動的に案内し、保存後はそのファイルへ次回から直接上書きできます。
              </p>
              <div className="rounded-md border border-slate-200 bg-slate-50 p-3 space-y-1.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-medium text-slate-800">
                    保存 ／ 上書き保存
                  </span>
                  <span className="font-mono text-[11px] font-semibold text-slate-900 bg-white border border-slate-300 rounded px-2 py-0.5">
                    Ctrl + S（Mac: Cmd + S）
                  </span>
                </div>
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-medium text-slate-800">
                    名前を付けて保存（新規作成・別名保存）
                  </span>
                  <span className="font-mono text-[11px] font-semibold text-slate-900 bg-white border border-slate-300 rounded px-2 py-0.5">
                    Ctrl + Shift + S（Mac: Cmd + Shift + S）
                  </span>
                </div>
                <p className="text-[11px] text-slate-500 pt-1">
                  ※入力欄への入力中や詳細パネル表示中でもブラウザのページ保存（.html）を抑止してExcel保存を実行します。原価台帳パネル表示中は「工事原価台帳」、一覧画面では「工事一覧表（または変更中の台帳）」が対象になります。
                </p>
              </div>
            </section>
          </div>

          <div className="flex justify-end border-t border-slate-200 bg-slate-50 px-6 py-3 rounded-b-lg">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md bg-[#0F2942] px-4 py-1.5 text-xs font-medium text-white hover:bg-slate-800 cursor-pointer"
            >
              閉じる
            </button>
          </div>
      </div>
    </div>
  );
};
