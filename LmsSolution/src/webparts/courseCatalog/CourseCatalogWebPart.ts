import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'CourseCatalogWebPartStrings';
import CourseCatalog from './components/CourseCatalog';
import { ICourseCatalogProps } from './components/ICourseCatalogProps';

export interface ICourseCatalogWebPartProps {
  title: string;
  showFilters: boolean;
}

export default class CourseCatalogWebPart extends BaseClientSideWebPart<ICourseCatalogWebPartProps> {
  public render(): void {
    const element: React.ReactElement<ICourseCatalogProps> = React.createElement(
      CourseCatalog,
      {
        title: this.properties.title,
        showFilters: this.properties.showFilters,
        context: this.context,
        displayMode: this.displayMode,
        updateTitle: (value: string) => {
          this.properties.title = value;
        }
      }
    );

  ReactDOM.render(element, this.domElement);
  }

  protected onDispose(): void {
  ReactDOM.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('title', {
                  label: strings.TitleFieldLabel
                }),
                PropertyPaneToggle('showFilters', {
                  label: strings.ShowFiltersFieldLabel,
                  onText: 'Yes',
                  offText: 'No'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}