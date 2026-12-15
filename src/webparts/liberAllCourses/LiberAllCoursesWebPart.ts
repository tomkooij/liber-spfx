import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import LiberAllCourses from './components/LiberAllCourses';

export interface ILiberAllCoursesWebPartProps {
  title: string;
  /** Kommagescheiden titels die niet getoond worden */
  exclude: string;
}

/** Vervangt SiteStructureAlleVakken.js (rootpagina). */
export default class LiberAllCoursesWebPart extends BaseClientSideWebPart<ILiberAllCoursesWebPartProps> {
  private _root: Root | undefined;

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(
      React.createElement(LiberAllCourses, {
        context: this.context,
        title: this.properties.title ?? 'Alle vakken',
        exclude: (this.properties.exclude ?? 'Zoeken').split(',')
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
          header: { description: 'Alle vakken (subsites van de Liber-root)' },
          groups: [
            {
              groupName: 'Instellingen',
              groupFields: [
                PropertyPaneTextField('title', { label: 'Titel (leeg = geen titelbalk)' }),
                PropertyPaneTextField('exclude', { label: 'Niet tonen (kommagescheiden titels)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
