import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IHrComplianceDashboardProps {
  description: string;
  vpsApiUrl: string;
  vpsApiKey: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  userDisplayName: string;
  context: WebPartContext;
}
