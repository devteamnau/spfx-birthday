import { IBirthday } from '../models/IBirthday';

export interface IBirthdayService {
  getUpcomingBirthdays(daysAhead: number): Promise<IBirthday[]>;
}

