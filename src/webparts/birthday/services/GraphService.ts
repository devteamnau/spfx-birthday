import { MSGraphClientV3 } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IBirthdayService } from './IBirthdayService';
import { IBirthday } from '../models/IBirthday';

export class GraphService implements IBirthdayService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  public async getUpcomingBirthdays(daysAhead: number): Promise<IBirthday[]> {
    try {
      const today = new Date();
      today.setHours(0, 0, 0, 0); // Reset to start of day
      const endDate = new Date(today.getTime() + (daysAhead * 24 * 60 * 60 * 1000));

      // Get MSGraphClient instance
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');

      // Get all users from the organization
      // Note: This requires User.Read.All permission
      // Note: We can't filter by birthday field in Graph API, so we fetch all and filter in code
      let allUsers: any[] = [];
      let nextLink: string | undefined;
      
      do {
        const usersResponse = await client
          .api(nextLink || '/users')
          .select('id,displayName,mail,userPrincipalName,birthday')
          .top(999)
          .get();
        
        allUsers = allUsers.concat(usersResponse.value || []);
        nextLink = usersResponse['@odata.nextLink'];
      } while (nextLink);

      // Filter users that have birthday information
      const users = allUsers.filter(user => user.birthday);

      const birthdays: IBirthday[] = [];
      const currentYear = today.getFullYear();

      for (const user of users) {
        if (user.birthday) {
          const birthDate = new Date(user.birthday);
          if (isNaN(birthDate.getTime())) {
            continue; // Invalid date, skip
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
              continue; // Skip if not within range
            }
          } else {
            continue; // Skip if not within range
          }

          // Get user photo - use the photo metadata endpoint to get the photo URL
          let photoUrl: string | undefined;
          try {
            const photoMeta = await client
              .api(`/users/${user.id}/photo`)
              .get();
            
            if (photoMeta && photoMeta['@odata.mediaReadLink']) {
              photoUrl = photoMeta['@odata.mediaReadLink'];
            }
          } catch (photoError) {
            // Photo not available, continue without it
            // This is expected for users without photos
          }

          birthdays.push({
            name: user.displayName || user.userPrincipalName || '',
            email: user.mail || user.userPrincipalName || '',
            birthday: upcomingBirthday,
            photoUrl: photoUrl,
            daysUntil: daysUntil
          });
        }
      }

      // Sort by days until birthday
      birthdays.sort((a, b) => a.daysUntil - b.daysUntil);

      return birthdays;
    } catch (error) {
      console.error('Error fetching birthdays from Graph:', error);
      throw error;
    }
  }
}

