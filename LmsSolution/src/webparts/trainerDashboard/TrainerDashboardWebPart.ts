import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { TrainerDashboard } from './components/TrainerDashboard';

export interface ITrainerDashboardWebPartProps {
  title: string;
}

export default class TrainerDashboardWebPart extends BaseClientSideWebPart<ITrainerDashboardWebPartProps> {

  public render(): void {
    const element: React.ReactElement = React.createElement(
      TrainerDashboard,
      {
        title: this.properties.title,
        context: this.context,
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
            description: "Trainer Dashboard Settings"
          },
          groups: [
            {
              groupName: "General Settings",
              groupFields: [
                PropertyPaneTextField('title', {
                  label: "Dashboard Title"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}