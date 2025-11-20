import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import * as strings from 'CalendarWebPartStrings';
import Calendar from './components/Calendar';
import { ICalendarProps } from './components/ICalendarProps';

export enum DaysAhead {
  Seven = 7,
  Fourteen = 14,
  Thirty = 30,
  Sixty = 60,
  Ninety = 90
}

export interface ICalendarWebPartProps {
  description: string;
  listName: string;
  daysAhead: DaysAhead;
}

export default class CalendarWebPart extends BaseClientSideWebPart<ICalendarWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoading: boolean = false;
  private readonly DEFAULT_LIST_NAME: string = 'Events Calendar';

  protected async onInit(): Promise<void> {
    // Set default property values
    if (!this.properties.daysAhead) {
      this.properties.daysAhead = DaysAhead.Thirty;
    }
    if (!this.properties.description) {
      this.properties.description = '';
    }

    // Initialize environment message
    const message = await this._getEnvironmentMessage();
    this._environmentMessage = message;

    // Ensure the default calendar exists
    const defaultCalendarExists = await this._checkListExists(this.DEFAULT_LIST_NAME);
    
    if (!defaultCalendarExists) { 
      console.log(`Creating calendar "${this.DEFAULT_LIST_NAME}"...`);
      const created = await this._createCalendarList(this.DEFAULT_LIST_NAME);
      if (created) {
        console.log(`Successfully created calendar "${this.DEFAULT_LIST_NAME}"`); 
      }
    } else {
      console.log(`Calendar "${this.DEFAULT_LIST_NAME}" already exists`);
    }

    // If no calendar is configured, use the default calendar
    if (!this.properties.listName) {
      this.properties.listName = this.DEFAULT_LIST_NAME;
    } else {
      // Verify the configured calendar exists, if not fall back to default
      const configuredCalendarExists = await this._checkListExists(this.properties.listName);
      if (!configuredCalendarExists) {
        console.warn(`Configured calendar "${this.properties.listName}" does not exist, using default calendar`);
        this.properties.listName = this.DEFAULT_LIST_NAME;
      }
    }
  }

  protected async onPropertyPaneFieldChanged(propertyPath: string, oldValue: unknown, newValue: unknown): Promise<void> {
    if (propertyPath === 'listName' && newValue !== oldValue) {
      await this._loadSharePointLists();
      this.context.propertyPane.refresh();
    }
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  public render(): void {
    const element: React.ReactElement<ICalendarProps> = React.createElement(
      Calendar,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        listName: this.properties.listName || this.DEFAULT_LIST_NAME,
        daysAhead: this.properties.daysAhead || DaysAhead.Thirty
      }
    );

    ReactDom.render(element, this.domElement);
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams':
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }
          return environmentMessage;
        });
    }
    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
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
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    if (!this._listsLoading) {
      await this._loadSharePointLists();
    }
  }

  private async _checkListExists(listName: string): Promise<boolean> {
    try {
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      const listUrl = `${siteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')?$select=Id,Title`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        listUrl,
        SPHttpClient.configurations.v1
      );

      return response.ok;
    } catch (error) {
      console.error(`Error checking if calendar "${listName}" exists:`, error);
      return false;
    }
  }

  private async _createCalendarList(listName: string): Promise<boolean> {
    try {
      const listExists = await this._checkListExists(listName);
      if (listExists) {
        console.log(`Calendar "${listName}" already exists, skipping creation`);
        return true;
      }

      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      // Create Calendar list using BaseTemplate 106
      const createListUrl = `${siteUrl}/_api/web/lists`;
      const listPayload = {
        'AllowContentTypes': true,
        'BaseTemplate': 106, // Calendar list template
        'ContentTypesEnabled': true,
        'Description': 'Calendar to store upcoming events',
        'Title': listName
      };

      const createResponse: SPHttpClientResponse = await this.context.spHttpClient.post(
        createListUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: JSON.stringify(listPayload)
        }
      );

      if (!createResponse.ok) {
        const errorText = await createResponse.text();
        if (errorText.indexOf('already exists') !== -1 || errorText.indexOf('duplicate') !== -1) {
          console.log(`Calendar "${listName}" already exists (detected during creation), skipping`);
          return true;
        }
        console.error('Error creating calendar:', errorText);
        return false;
      }

      const listData = await createResponse.json();
      const listId = listData.d?.Id || listData.Id;

      if (!listId) {
        console.error('Failed to get calendar ID after creation');
        return false;
      }

      console.log(`Calendar created with ID: ${listId}`);
      // Calendar lists already have Event content type with all required fields
      // No need to create custom fields
      console.log(`Successfully created calendar "${listName}"`);
      return true;
    } catch (error) {
      console.error(`Error creating calendar "${listName}":`, error);
      return false;
    }
  }

  private async _loadSharePointLists(): Promise<void> {
    this._listsLoading = true;
    try {
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Id,Title&$filter=Hidden eq false&$orderby=Title`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        if (data && data.value && Array.isArray(data.value)) {
          this._listOptions = data.value.map((list: { Id: string; Title: string }) => ({
            key: list.Title,
            text: list.Title
          }));
          console.log(`Loaded ${this._listOptions.length} lists`);
        } else {
          this._listOptions = [];
        }
      } else {
        const errorText = await response.text();
        console.error('Error loading SharePoint lists:', response.status, response.statusText, errorText);
        this._listOptions = [];
      }
    } catch (error) {
      console.error('Exception loading SharePoint lists:', error);
      this._listOptions = [];
    } finally {
      this._listsLoading = false;
      this.context.propertyPane.refresh();
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const daysAheadOptions: IPropertyPaneDropdownOption[] = [
      { key: DaysAhead.Seven, text: strings.DaysAheadSeven },
      { key: DaysAhead.Fourteen, text: strings.DaysAheadFourteen },
      { key: DaysAhead.Thirty, text: strings.DaysAheadThirty },
      { key: DaysAhead.Sixty, text: strings.DaysAheadSixty },
      { key: DaysAhead.Ninety, text: strings.DaysAheadNinety }
    ];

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
                PropertyPaneDropdown('listName', {
                  label: strings.ListNameLabel,
                  options: this._listOptions.length > 0 
                    ? this._listOptions 
                    : [{ key: '', text: 'Loading lists...' }],
                  selectedKey: this.properties.listName || '',
                  disabled: this._listsLoading || this._listOptions.length === 0
                }),
                PropertyPaneDropdown('daysAhead', {
                  label: strings.DaysAheadLabel,
                  options: daysAheadOptions,
                  selectedKey: this.properties.daysAhead || DaysAhead.Thirty
                })
              ]
            }
          ]
        }
      ]
    };
  }
}

