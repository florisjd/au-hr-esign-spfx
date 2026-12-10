import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'HrComplianceDashboardWebPartStrings';
import { getSP } from '../hrOnboardingBuilder/services/pnpjsConfig';
import HrComplianceDashboard from './components/HrComplianceDashboard';
import { IHrComplianceDashboardProps } from './components/IHrComplianceDashboardProps';

export interface IHrComplianceDashboardWebPartProps {
  description: string;
  vpsApiUrl: string;
  vpsApiKey: string;
}

export default class HrComplianceDashboardWebPart extends BaseClientSideWebPart<IHrComplianceDashboardWebPartProps> {
  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IHrComplianceDashboardProps> = React.createElement(
      HrComplianceDashboard,
      {
        description: this.properties.description,
        vpsApiUrl: this.properties.vpsApiUrl || '',
        vpsApiKey: this.properties.vpsApiKey || '',
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }

    this._root.render(element);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    getSP(this.context);
    this._environmentMessage = await this._getEnvironmentMessage();
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext().then(context => {
        let environmentMessage: string = '';
        switch (context.app.host.name) {
          case 'Office':
            environmentMessage = this.context.isServedFromLocalhost
              ? strings.AppLocalEnvironmentOffice
              : strings.AppOfficeEnvironment;
            break;
          case 'Outlook':
            environmentMessage = this.context.isServedFromLocalhost
              ? strings.AppLocalEnvironmentOutlook
              : strings.AppOutlookEnvironment;
            break;
          case 'Teams':
          case 'TeamsModern':
            environmentMessage = this.context.isServedFromLocalhost
              ? strings.AppLocalEnvironmentTeams
              : strings.AppTeamsTabEnvironment;
            break;
          default:
            environmentMessage = strings.UnknownEnvironment;
        }
        return environmentMessage;
      });
    }

    return Promise.resolve(
      this.context.isServedFromLocalhost
        ? strings.AppLocalEnvironmentSharePoint
        : strings.AppSharePointEnvironment
    );
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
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
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                }),
                PropertyPaneTextField('vpsApiUrl', {
                  label: 'VPS Legal Sync API URL (Optional)',
                  placeholder: 'https://hr-api.yourdomain.com',
                  description: 'Enables 1-click Fair Work MAPD Awards sync & Official FWIS/CEIS/FTCIS/ATO PDF sync.'
                }),
                PropertyPaneTextField('vpsApiKey', {
                  label: 'VPS API Key (Optional)',
                  description: 'Matches VPS_API_KEY in your VPS .env file.'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
