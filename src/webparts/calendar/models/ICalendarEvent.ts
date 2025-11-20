export interface ICalendarEvent {
  id: string;
  title: string;
  startTime: Date;
  endTime: Date;
  location?: string;
  description?: string;
  category?: string;
  daysUntil: number;
}

