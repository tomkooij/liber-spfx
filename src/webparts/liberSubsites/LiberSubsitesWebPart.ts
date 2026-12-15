import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import LiberSubsites, { type SubsitesMode } from './components/LiberSubsites';
import { getLiberLevel } from '../../common/liberApi';

export interface ILiberSubsitesWebPartProps {
  /** auto: vak (niveau 1) → Domeinen, anders → Modules */
  mode: 'auto' | SubsitesMode;
  showStudyGuides: boolean;
  showSiteMap: boolean;
}

/** Vervangt SiteStructure.js (CEWP "Domeinen" op de vakpagina en "Modules" op de domeinpagina). */
export default class LiberSubsitesWebPart extends BaseClientSideWebPart<ILiberSubsitesWebPartProps> {
  private _root: Root | undefined;

  private get _mode(): SubsitesMode {
    const mode = this.properties.mode || 'auto';
    if (mode !== 'auto') return mode;
    return getLiberLevel(this.context) === 1 ? 'Domeinen' : 'Modules';
  }

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(
      React.createElement(LiberSubsites, {
        context: this.context,
        mode: this._mode,
        showStudyGuides: this.properties.showStudyGuides !== false,
        showSiteMap: this.properties.showSiteMap !== false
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
          header: { description: `Huidige modus: ${this._mode}` },
          groups: [
            {
              groupName: 'Instellingen',
              groupFields: [
                PropertyPaneDropdown('mode', {
                  label: 'Soort pagina',
                  options: [
                    { key: 'auto', text: 'Automatisch (vak → Domeinen, domein → Modules)' },
                    { key: 'Domeinen', text: 'Vakpagina (Domeinen)' },
                    { key: 'Modules', text: 'Domeinpagina (Modules)' }
                  ]
                }),
                PropertyPaneToggle('showStudyGuides', {
                  label: 'Studiewijzers tonen (alleen vakpagina)',
                  onText: 'Ja',
                  offText: 'Nee'
                }),
                PropertyPaneToggle('showSiteMap', {
                  label: 'Sitemap tonen (alleen vakpagina)',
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
