import React from 'react';

interface ToggleArrowProps {
  expanded: boolean;
  className?: string;
}

export const ToggleArrow: React.FC<ToggleArrowProps> = ({
  expanded,
  className = '',
}) => {
  return (
    <span
      aria-hidden="true"
      className={`inline-flex h-4 w-4 shrink-0 items-center justify-center font-mono-tabular text-[13px] font-semibold leading-none transition-transform duration-150 ease-out select-none ${
        expanded ? 'rotate-90 text-slate-800' : 'rotate-0 text-slate-500'
      } ${className}`}
    >
      &gt;
    </span>
  );
};
