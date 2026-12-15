import * as React from 'react';

/** Kruisje (stoppen met volgen), vervangt FontAwesome \f00d. */
export const CloseIcon: React.FC = () => (
  <svg className="liber-icon" width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
    <path d="M2 2l8 8M10 2l-8 8" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
  </svg>
);

/** Plusje (volgen), vervangt FontAwesome \f067. */
export const PlusIcon: React.FC = () => (
  <svg className="liber-icon" width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
    <path d="M6 1.5v9M1.5 6h9" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
  </svg>
);

/** Vinkje (wordt al gevolgd). */
export const CheckIcon: React.FC = () => (
  <svg className="liber-icon" width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
    <path d="M1.5 6.5l3 3 6-7" stroke="currentColor" strokeWidth="1.8" fill="none" strokeLinecap="round" strokeLinejoin="round" />
  </svg>
);
