import * as React from 'react';

/** Titelbalk zoals de oude scripts die zelf in hun HTML zetten. */
export const LiberHeader: React.FC<{ id: string; title: string }> = ({ id, title }) => (
  <div id={id} className="ms-webpart-chrome-title">
    <span className="js-webpart-titleCell">
      <h2 className="ms-webpart-titleText">{title}</h2>
    </span>
  </div>
);
