import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { INewJoinerService } from './INewJoinerService';
import { INewJoiner } from '../models/INewJoiner';

export class SharePointListService implements INewJoinerService {
  private context: WebPartContext;
  private listName: string;

  constructor(context: WebPartContext, listName: string) {
    this.context = context;
    this.listName = listName;
  }

  public async getNewJoiners(daysBack: number, daysAhead: number): Promise<INewJoiner[]> {
    try {
      const today = new Date();
      today.setHours(0, 0, 0, 0); // Reset to start of day
      const startDate = new Date(today.getTime() - (daysBack * 24 * 60 * 60 * 1000));
      const endDate = new Date(today.getTime() + (daysAhead * 24 * 60 * 60 * 1000));

      // Get the current site URL
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      // Build the REST API URL to get list items
      // Query for items with JoiningDate field
      const listUrl = `${siteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.listName)}')/items?$select=Id,Title,Email,Department,JoiningDate&$filter=JoiningDate ne null&$orderby=JoiningDate desc`;
      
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
          throw new Error(`Error fetching new joiners from list "${this.listName}": ${errorMessage} (Status: ${response.status})`);
        }
      }

      const data = await response.json();
      const items = data.value || [];

      const newJoiners: INewJoiner[] = [];

      items.forEach((item: { Title?: string; Email?: string; Department?: string; JoiningDate?: string }) => {
        // Get the joining date
        const joiningDateValue = item.JoiningDate;
        if (!joiningDateValue) {
          return;
        }

        const joiningDate = new Date(joiningDateValue);
        if (isNaN(joiningDate.getTime())) {
          return; // Invalid date
        }

        // Set time to start of day for comparison
        const joiningDateOnly = new Date(joiningDate.getFullYear(), joiningDate.getMonth(), joiningDate.getDate());
        joiningDateOnly.setHours(0, 0, 0, 0);

        // Check if joining date is within the range
        if (joiningDateOnly < startDate || joiningDateOnly > endDate) {
          return; // Skip if not within range
        }

        // Calculate days difference (negative for past, positive for future)
        const daysDifference = Math.ceil((joiningDateOnly.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));

        // Get name, email, and department
        const name = item.Title || '';
        const email = item.Email || '';
        const department = item.Department || '';

        newJoiners.push({
          name: name,
          email: email,
          department: department,
          joiningDate: joiningDateOnly,
          daysDifference: daysDifference
        });
      });

      // Sort by joining date: upcoming first (positive daysDifference), then recent (negative daysDifference)
      newJoiners.sort((a, b) => {
        // First sort by sign: positive (upcoming) first, then negative (recent)
        if (a.daysDifference > 0 && b.daysDifference < 0) return -1;
        if (a.daysDifference < 0 && b.daysDifference > 0) return 1;
        // If same sign, sort by absolute days difference (closer dates first)
        return Math.abs(a.daysDifference) - Math.abs(b.daysDifference);
      });

      return newJoiners;
    } catch (error) {
      console.error('Error fetching new joiners from SharePoint list:', error);
      throw error;
    }
  }
}

