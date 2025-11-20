import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IBirthdayService } from './IBirthdayService';
import { IBirthday } from '../models/IBirthday';

export class SharePointListService implements IBirthdayService {
  private context: WebPartContext;
  private listName: string;

  constructor(context: WebPartContext, listName: string) {
    this.context = context;
    this.listName = listName;
  }

  public async getUpcomingBirthdays(daysAhead: number): Promise<IBirthday[]> {
    try {
      const today = new Date();
      today.setHours(0, 0, 0, 0); // Reset to start of day
      const endDate = new Date(today.getTime() + (daysAhead * 24 * 60 * 60 * 1000));

      // Get the current site URL
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      // Build the REST API URL to get list items
      // Try common field name variations: Title/EmployeeName, Email/EmailAddress, DateOfBirth/Birthday
      const listUrl = `${siteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.listName)}')/items?$select=Id,Title,EmployeeName,Email,DateOfBirth&$filter=DateOfBirth ne null`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        listUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        if (response.status === 404) {
          throw new Error(`SharePoint list "${this.listName}" not found. Please check the list name in web part properties.`);
        } else {
          const errorData = await response.json().catch(() => ({}));
          const errorMessage = errorData.error?.message?.value || response.statusText;
          throw new Error(`Error fetching birthdays from list "${this.listName}": ${errorMessage} (Status: ${response.status})`);
        }
      }

      const data = await response.json();
      const items = data.value || [];

      const birthdays: IBirthday[] = [];
      const currentYear = today.getFullYear();

      items.forEach((item: any) => {
        // Try to find the birthday field (DateOfBirth or Birthday)
        const birthDateValue = item.DateOfBirth || item.Birthday;
        if (!birthDateValue) {
          return;
        }

        const birthDate = new Date(birthDateValue);
        if (isNaN(birthDate.getTime())) {
          return; // Invalid date
        }

        const thisYearBirthday = new Date(currentYear, birthDate.getMonth(), birthDate.getDate());
        const nextYearBirthday = new Date(currentYear + 1, birthDate.getMonth(), birthDate.getDate());

        let upcomingBirthday: Date;
        let daysUntil: number;

        // Check if birthday is this year or next year
        if (thisYearBirthday >= today && thisYearBirthday <= endDate) {
          upcomingBirthday = thisYearBirthday;
          daysUntil = Math.ceil((thisYearBirthday.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
        } else if (thisYearBirthday < today) {
          // Birthday already passed this year, check next year
          if (nextYearBirthday <= endDate) {
            upcomingBirthday = nextYearBirthday;
            daysUntil = Math.ceil((nextYearBirthday.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
          } else {
            return; // Skip if not within range
          }
        } else {
          return; // Skip if not within range
        }

        // Try to find name and email fields (handle common variations)
        const name = item.EmployeeName || item.Title || '';
        const email = item.EmailAddress || item.Email || '';

        birthdays.push({
          name: name,
          email: email,
          birthday: upcomingBirthday,
          daysUntil: daysUntil
        });
      });

      // Sort by days until birthday
      birthdays.sort((a, b) => a.daysUntil - b.daysUntil);

      return birthdays;
    } catch (error) {
      console.error('Error fetching birthdays from SharePoint list:', error);
      throw error;
    }
  }
}

