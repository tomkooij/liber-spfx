import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneDropdown, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import LiberFollowed, { type FollowedKind } from './components/LiberFollowed';

export interface ILiberFollowedWebPartProps {
  kind: FollowedKind;
  title: string;
}

/** Vervangt FollowedCourses.js en FollowedModules.js (rootpagina). */
export default class LiberFollowedWebPart extends BaseClientSideWebPart<ILiberFollowedWebPartProps> {
  private _root: Root | undefined;

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    const kind: FollowedKind = this.properties.kind === 'Vakken' ? 'Vakken' : 'Modules';
    this._root.render(
      React.createElement(LiberFollowed, {
        context: this.context,
        kind,
        title: this.properties.title ?? (kind === 'Vakken' ? 'Mijn vakken' : 'Mijn modules')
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
          header: { description: 'Sites die je volgt met de knop "Volgen" in SharePoint' },
          groups: [
            {
              groupName: 'Instellingen',
              groupFields: [
                PropertyPaneDropdown('kind', {
                  label: 'Toon gevolgde',
                  options: [
                    { key: 'Vakken', text: 'Vakken' },
                    { key: 'Modules', text: 'Modules' }
                  ]
                }),
                PropertyPaneTextField('title', { label: 'Titel (leeg = geen titelbalk)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
