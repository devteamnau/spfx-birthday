declare interface INewJoinerWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  DescriptionFieldLabel: string;
  ListNameLabel: string;
  ListNameDescription: string;
  DaysBackLabel: string;
  DaysAheadLabel: string;
  DaysRangeSeven: string;
  DaysRangeFourteen: string;
  DaysRangeThirty: string;
  DaysRangeSixty: string;
  DaysRangeNinety: string;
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

declare module 'NewJoinerWebPartStrings' {
  const strings: INewJoinerWebPartStrings;
  export = strings;
}

