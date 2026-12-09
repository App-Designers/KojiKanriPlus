import React from 'react';
import type {SortDirection} from '../types/ledger';

interface SortHeaderLabelProps {
  label: string;
  direction?: SortDirection | null;
  priority?: number;
}

export const SortHeaderLabel: React.FC<SortHeaderLabelProps> = ({
  label,
  direction = null,
  priority,
}) => {
  return (
    <span className="inline-flex items-center justify-center gap-1.5 align-middle leading-tight">
      <span>{label}</span>
      <span
        aria-hidden="true"
        className="inline-flex items-center shrink-0 text-[11px] leading-none font-mono-tabular tracking-tighter"
      >
        <span
          className={
            direction === 'desc'
              ? 'text-blue-700 font-bold'
              : direction === 'asc'
                ? 'text-slate-300 font-normal'
                : 'text-slate-400 font-normal'
          }
        >
          ↓
        </span>
        <span
          className={
            direction === 'asc'
              ? 'text-blue-700 font-bold'
              : direction === 'desc'
                ? 'text-slate-300 font-normal'
                : 'text-slate-400 font-normal'
          }
        >
          ↑
        </span>
        {priority !== undefined && (
          <span className="ml-0.5 text-[10px] font-bold text-blue-700">
            {priority}
          </span>
        )}
      </span>
    </span>
  );
};
