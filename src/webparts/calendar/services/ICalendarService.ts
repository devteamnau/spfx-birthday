import { ICalendarEvent } from '../models/ICalendarEvent';

export interface ICalendarService {
  getUpcomingEvents(daysAhead: number): Promise<ICalendarEvent[]>;
}

