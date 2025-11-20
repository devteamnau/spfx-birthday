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

import * as strings from 'NewJoinerWebPartStrings';
import NewJoiner from './components/NewJoiner';
import { INewJoinerProps } from './components/INewJoinerProps';

export enum DaysRange {
  Seven = 7,
  Fourteen = 14,
  Thirty = 30,
  Sixty = 60,
  Ninety = 90
}

export interface INewJoinerWebPartProps {
  description: string;
  listName: string;
  daysBack: DaysRange;
  daysAhead: DaysRange;
}

export default class NewJoinerWebPart extends BaseClientSideWebPart<INewJoinerWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoading: boolean = false;
  private readonly DEFAULT_LIST_NAME: string = 'New Joiner List';

  protected async onInit(): Promise<void> {
    // Set default property values
    if (!this.properties.daysBack) {
      this.properties.daysBack = DaysRange.Thirty;
    }
    if (!this.properties.daysAhead) {
      this.properties.daysAhead = DaysRange.Thirty;
    }
    if (!this.properties.description) {
      this.properties.description = '';
    }

    // Initialize environment message
    const message = await this._getEnvironmentMessage();
    this._environmentMessage = message;

    // Ensure the default list exists
    const defaultListExists = await this._checkListExists(this.DEFAULT_LIST_NAME);
    
    if (!defaultListExists) { 
      console.log(`Creating new joiner list "${this.DEFAULT_LIST_NAME}"...`);
      const created = await this._createNewJoinerList(this.DEFAULT_LIST_NAME);
      if (created) {
        console.log(`Successfully created new joiner list "${this.DEFAULT_LIST_NAME}"`); 
      }
    } else {
      console.log(`New joiner list "${this.DEFAULT_LIST_NAME}" already exists`);
    }

    // If no list is configured, use the default list
    if (!this.properties.listName) {
      this.properties.listName = this.DEFAULT_LIST_NAME;
    } else {
      // Verify the configured list exists, if not fall back to default
      const configuredListExists = await this._checkListExists(this.properties.listName);
      if (!configuredListExists) {
        console.warn(`Configured list "${this.properties.listName}" does not exist, using default list`);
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
    const element: React.ReactElement<INewJoinerProps> = React.createElement(
      NewJoiner,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        listName: this.properties.listName || this.DEFAULT_LIST_NAME,
        daysBack: this.properties.daysBack || DaysRange.Thirty,
        daysAhead: this.properties.daysAhead || DaysRange.Thirty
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
      console.error(`Error checking if list "${listName}" exists:`, error);
      return false;
    }
  }

  private async _createNewJoinerList(listName: string): Promise<boolean> {
    try {
      const listExists = await this._checkListExists(listName);
      if (listExists) {
        console.log(`List "${listName}" already exists, skipping creation`);
        return true;
      }

      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      const createListUrl = `${siteUrl}/_api/web/lists`;
      const listPayload = {
        'AllowContentTypes': true,
        'BaseTemplate': 100,
        'ContentTypesEnabled': false,
        'Description': 'List to store new joiner information',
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
          console.log(`List "${listName}" already exists (detected during creation), skipping`);
          return true;
        }
        console.error('Error creating list:', errorText);
        return false;
      }

      const listData = await createResponse.json();
      const listId = listData.d?.Id || listData.Id;

      if (!listId) {
        console.error('Failed to get list ID after creation');
        return false;
      }

      console.log(`List created with ID: ${listId}`);
      await new Promise(resolve => setTimeout(resolve, 2000));

      const fieldsToCreate = [
        {
          name: 'Email',
          displayName: 'Email',
          type: 'Text',
          required: false
        },
        {
          name: 'Department',
          displayName: 'Department',
          type: 'Text',
          required: false
        },
        {
          name: 'JoiningDate',
          displayName: 'Joining Date',
          type: 'DateTime',
          required: true
        } 
      ];

      let fieldsCreated = 0;
      let fieldsFailed = 0;

      for (const field of fieldsToCreate) {
        const created = await this._createListField(listId, field);
        if (created) {
          fieldsCreated++;
          console.log(`Successfully created field: ${field.name}`);
        } else {
          fieldsFailed++;
          console.error(`Failed to create field: ${field.name}`);
        }
        await new Promise(resolve => setTimeout(resolve, 500));
      }

      if (fieldsFailed > 0) {
        console.warn(`Created ${fieldsCreated} fields, but ${fieldsFailed} fields failed to create`);
      } else {
        console.log(`Successfully created new joiner list "${listName}" with all ${fieldsCreated} required fields`);
      }
      return true;
    } catch (error) {
      console.error(`Error creating new joiner list "${listName}":`, error);
      return false;
    }
  }

  private async _createListField(listId: string, fieldConfig: { name: string; displayName: string; type: string; required: boolean }): Promise<boolean> {
    try {
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      const checkFieldUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/fields/getbyinternalnameorid('${fieldConfig.name}')?$select=Id,InternalName`;
      const checkResponse: SPHttpClientResponse = await this.context.spHttpClient.get(
        checkFieldUrl,
        SPHttpClient.configurations.v1
      );

      if (checkResponse.ok) {
        console.log(`Field "${fieldConfig.name}" already exists, skipping creation`);
        return true;
      }

      // Use the standard fields collection endpoint
      const addFieldUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/fields`;

      let fieldPayload: { [key: string]: unknown } = {
        '__metadata': {
          'type': fieldConfig.type === 'DateTime' ? 'SP.FieldDateTime' : 'SP.FieldText'
        },
        'Title': fieldConfig.displayName,
        'Required': fieldConfig.required
      };

      if (fieldConfig.type === 'Text') {
        fieldPayload['MaxLength'] = 255;
      } else if (fieldConfig.type === 'DateTime') {
        fieldPayload['DisplayFormat'] = 1; // DateOnly format
      } else {
        console.warn(`Unknown field type: ${fieldConfig.type}`);
        return false;
      }

      console.log(`Creating field "${fieldConfig.name}" (Display: "${fieldConfig.displayName}")`);

      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        addFieldUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: JSON.stringify(fieldPayload)
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        if (response.status === 400 && (errorText.indexOf('already exists') !== -1 || errorText.indexOf('duplicate') !== -1 || errorText.indexOf('already been used') !== -1)) {
          console.log(`Field "${fieldConfig.name}" already exists (detected during creation), skipping`);
          return true;
        }
        console.error(`Error creating field "${fieldConfig.name}":`, response.status, errorText);
        return false;
      }

      const fieldData = await response.json();
      if (fieldData && (fieldData.d || fieldData)) {
        console.log(`Field "${fieldConfig.name}" created successfully`);
        return true;
      }

      return true;
    } catch (error) {
      console.error(`Exception creating field "${fieldConfig.name}":`, error);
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
    const daysRangeOptions: IPropertyPaneDropdownOption[] = [
      { key: DaysRange.Seven, text: strings.DaysRangeSeven },
      { key: DaysRange.Fourteen, text: strings.DaysRangeFourteen },
      { key: DaysRange.Thirty, text: strings.DaysRangeThirty },
      { key: DaysRange.Sixty, text: strings.DaysRangeSixty },
      { key: DaysRange.Ninety, text: strings.DaysRangeNinety }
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
                PropertyPaneDropdown('daysBack', {
                  label: strings.DaysBackLabel,
                  options: daysRangeOptions,
                  selectedKey: this.properties.daysBack || DaysRange.Thirty
                }),
                PropertyPaneDropdown('daysAhead', {
                  label: strings.DaysAheadLabel,
                  options: daysRangeOptions,
                  selectedKey: this.properties.daysAhead || DaysRange.Thirty
                })
              ]
            }
          ]
        }
      ]
    };
  }
}

