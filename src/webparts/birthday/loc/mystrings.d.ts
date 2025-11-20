declare interface IBirthdayWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  DescriptionFieldLabel: string;
  DataSourceLabel: string;
  DataSourceSharePointList: string;
  DataSourceAzureAD: string;
  ListNameLabel: string;
  ListNameDescription: string;
  DaysAheadLabel: string;
  DaysAheadSeven: string;
  DaysAheadFourteen: string;
  DaysAheadThirty: string;
  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppLocalEnvironmentOffice: string;
  AppLocalEnvironmentOutlook: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
  AppOfficeEnvironment: string;
  AppOutlookEnvironment: string;
  UnknownEnvironment: string;
}

declare module 'BirthdayWebPartStrings' {
  const strings: IBirthdayWebPartStrings;
  export = strings;
}
