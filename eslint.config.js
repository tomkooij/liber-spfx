const spfxProfile = require('@microsoft/eslint-config-spfx/lib/flat-profiles/react');
const jsxA11y = require('eslint-plugin-jsx-a11y');

module.exports = [
  // Standaardprofiel van SPFx (Rushstack + SPFx-regels voor React)
  ...spfxProfile,
  {
    files: ['**/*.ts', '**/*.tsx'],
    languageOptions: {
      parserOptions: {
        tsconfigRootDir: __dirname,
        project: './tsconfig.json'
      }
    }
  },
  // Het SPFx-profiel laadt eslint-plugin-react-hooks wel, maar zet geen enkele regel aan.
  // Dit zijn de twee regels uit het aanbevolen profiel van React.
  {
    files: ['**/*.ts', '**/*.tsx'],
    rules: {
      'react-hooks/rules-of-hooks': 'error',
      'react-hooks/exhaustive-deps': 'warn'
    }
  },
  // Toegankelijkheid (WCAG) van de JSX: alt-teksten, labels, toetsenbordbediening, geldige ARIA.
  {
    files: ['**/*.tsx'],
    ...jsxA11y.flatConfigs.recommended
  }
];
