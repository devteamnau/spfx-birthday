import { WebPartContext } from '@microsoft/sp-webpart-base';
import { DataSource, DaysAhead } from '../BirthdayWebPart';

export interface IBirthdayProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  dataSource: DataSource;
  listName: string;
  daysAhead: DaysAhead;
}
