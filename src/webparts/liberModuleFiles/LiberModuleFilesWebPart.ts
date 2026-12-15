import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import LiberModuleFiles from './components/LiberModuleFiles';
import type { LiberCategory } from '../../common/liberApi';

export interface ILiberModuleFilesWebPartProps {
  category: LiberCategory;
  includePages: boolean;
  showSource: boolean;
}

/** Vervangt loadFilesCompendium.js, loadFilesOpdrachten.js en loadFilesToetsen.js. */
export default class LiberModuleFilesWebPart extends BaseClientSideWebPart<ILiberModuleFilesWebPartProps> {
  private _root: Root | undefined;

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(
      React.createElement(LiberModuleFiles, {
        context: this.context,
        category: this.properties.category || 'Compendium',
        includePages: this.properties.includePages !== false,
        showSource: !!this.properties.showSource
      })
    );
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Toont bestanden uit Documenten/{categorie} en Paginas/{categorie} van deze module.' },
          groups: [
            {
              groupName: 'Instellingen',
              groupFields: [
                PropertyPaneDropdown('category', {
                  label: 'Categorie',
                  options: [
                    { key: 'Compendium', text: 'Compendium' },
                    { key: 'Opdrachten', text: 'Opdrachten' },
                    { key: 'Toetsen', text: 'Toetsen' }
                  ]
                }),
                PropertyPaneToggle('includePages', {
                  label: 'Ook lespagina\'s uit Paginas tonen',
                  onText: 'Ja',
                  offText: 'Nee'
                }),
                PropertyPaneToggle('showSource', {
                  label: 'Bron tonen (Documenten/Paginas), voor testen',
                  onText: 'Ja',
                  offText: 'Nee'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
