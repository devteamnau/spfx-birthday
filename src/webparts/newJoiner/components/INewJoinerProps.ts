import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface INewJoinerProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  listName: string;
  daysBack: number;
  daysAhead: number;
}

