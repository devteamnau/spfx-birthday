import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ICalendarService } from './ICalendarService';
import { ICalendarEvent } from '../models/ICalendarEvent';

export class SharePointCalendarService implements ICalendarService {
  private context: WebPartContext;
  private listName: string;

  constructor(context: WebPartContext, listName: string) {
    this.context = context;
    this.listName = listName;
  }

  public async getUpcomingEvents(daysAhead: number): Promise<ICalendarEvent[]> {
    try {
      const today = new Date();
      today.setHours(0, 0, 0, 0); // Reset to start of day
      const endDate = new Date(today.getTime() + (daysAhead * 24 * 60 * 60 * 1000));
      endDate.setHours(23, 59, 59, 999); // End of day

      // Get the current site URL
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      
      // Format dates for OData filter (ISO 8601 format without milliseconds)
      const todayISO = today.toISOString().split('.')[0] + 'Z';
      const endDateISO = endDate.toISOString().split('.')[0] + 'Z';
      
      // Build the REST API URL to get calendar events
      // Calendar lists use EventDate and EndDate fields
      // Filter events where EventDate >= today and EventDate <= endDate
      const listUrl = `${siteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.listName)}')/items?$select=Id,Title,EventDate,EndDate,Location,Description,Category&$filter=EventDate ge '${todayISO}' and EventDate le '${endDateISO}'&$orderby=EventDate asc`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        listUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        if (response.status === 404) {
          throw new Error(`SharePoint calendar "${this.listName}" not found. Please check the calendar name in web part properties.`);
        } else {
          const errorData = await response.json().catch(() => ({}));
          const errorMessage = errorData.error?.message?.value || response.statusText;
          throw new Error(`Error fetching events from calendar "${this.listName}": ${errorMessage} (Status: ${response.status})`);
        }
      }

      const data = await response.json();
      const items = data.value || [];

      const events: ICalendarEvent[] = [];

      items.forEach((item: { 
        Id?: string; 
        Title?: string; 
        EventDate?: string; 
        EndDate?: string; 
        Location?: string; 
        Description?: string; 
        Category?: string;
      }) => {
        // Get the event date
        const eventDateValue = item.EventDate;
        if (!eventDateValue) {
          return;
        }

        const startTime = new Date(eventDateValue);
        if (isNaN(startTime.getTime())) {
          return; // Invalid date
        }

        // Get end date, default to start time if not provided
        let endTime: Date;
        if (item.EndDate) {
          endTime = new Date(item.EndDate);
          if (isNaN(endTime.getTime())) {
            endTime = new Date(startTime.getTime() + (60 * 60 * 1000)); // Default to 1 hour
          }
        } else {
          endTime = new Date(startTime.getTime() + (60 * 60 * 1000)); // Default to 1 hour
        }

        // Calculate days until event
        const todayStart = new Date(today.getTime());
        todayStart.setHours(0, 0, 0, 0);
        const eventDateStart = new Date(startTime.getTime());
        eventDateStart.setHours(0, 0, 0, 0);
        const daysUntil = Math.ceil((eventDateStart.getTime() - todayStart.getTime()) / (1000 * 60 * 60 * 24));

        events.push({
          id: item.Id || '',
          title: item.Title || '',
          startTime: startTime,
          endTime: endTime,
          location: item.Location || undefined,
          description: item.Description || undefined,
          category: item.Category || undefined,
          daysUntil: daysUntil
        });
      });

      return events;
    } catch (error) {
      console.error('Error fetching events from SharePoint calendar:', error);
      throw error;
    }
  }
}

