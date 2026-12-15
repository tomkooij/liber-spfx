import * as React from 'react';
import type { AppKind } from './fileLinks';

/*
 * Kleine inline-SVG-iconen in plaats van Font Awesome van use.fontawesome.com,
 * zodat de webonderdelen geen externe scripts of fonts nodig hebben.
 */

export const ExternalLinkIcon: React.FC = () => (
  <svg className="liber-icon" viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" focusable="false">
    <path
      fill="currentColor"
      d="M9 1h6v6h-1.5V3.56L7.53 9.53 6.47 8.47l5.97-5.97H9V1zM2 3h5v1.5H3.5v8h8V9H13v5H2V3z"
    />
  </svg>
);

const APP_ICON: Record<Exclude<AppKind, undefined>, { color: string; letter: string; label: string }> = {
  word: { color: '#185abd', letter: 'W', label: 'Word' },
  excel: { color: '#107c41', letter: 'X', label: 'Excel' },
  powerpoint: { color: '#c43e1c', letter: 'P', label: 'PowerPoint' },
  pdf: { color: '#b30b00', letter: 'PDF', label: 'PDF' }
};

export const AppIcon: React.FC<{ kind: Exclude<AppKind, undefined> }> = ({ kind }) => {
  const { color, letter, label } = APP_ICON[kind];
  const small = letter.length > 1;
  return (
    <svg className="liber-icon" viewBox="0 0 16 16" width="16" height="16" role="img" aria-label={label}>
      <rect x="0.5" y="0.5" width="15" height="15" rx="2" fill={color} />
      <text
        x="8"
        y={small ? 10.5 : 12}
        textAnchor="middle"
        fontFamily="Segoe UI, Arial, sans-serif"
        fontSize={small ? 6 : 11}
        fontWeight="700"
        fill="#fff"
      >
        {letter}
      </text>
    </svg>
  );
};

export const ChevronIcon: React.FC<{ open: boolean }> = ({ open }) => (
  <svg
    className="liber-icon liber-chevron"
    viewBox="0 0 16 16"
    width="16"
    height="16"
    aria-hidden="true"
    focusable="false"
    style={{ transform: open ? 'rotate(180deg)' : undefined }}
  >
    <path fill="currentColor" d="M2.5 5.5 8 11l5.5-5.5-1.06-1.06L8 8.88 3.56 4.44z" />
  </svg>
);
