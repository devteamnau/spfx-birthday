import * as React from 'react';
import styles from './Calendar.module.scss';
import type { ICalendarProps } from './ICalendarProps';
import { ICalendarEvent } from '../models/ICalendarEvent';
import { ICalendarService } from '../services/ICalendarService';
import { SharePointCalendarService } from '../services/SharePointCalendarService';
import CalendarCard from './CalendarCard';
import { Spinner, MessageBar, MessageBarType } from '@fluentui/react';

export interface ICalendarState {
  events: ICalendarEvent[];
  loading: boolean;
  error: string | undefined;
}

export default class Calendar extends React.Component<ICalendarProps, ICalendarState> {
  constructor(props: ICalendarProps) {
    super(props);
    this.state = {
      events: [],
      loading: true,
      error: undefined
    };
  }

  public componentDidMount(): void {
    this._loadEvents().catch((error) => {
      console.error('Error loading events:', error);
    });
  }

  public componentDidUpdate(prevProps: ICalendarProps): void {
    if (
      prevProps.listName !== this.props.listName ||
      prevProps.daysAhead !== this.props.daysAhead
    ) {
      this._loadEvents().catch((error) => {
        console.error('Error loading events:', error);
      });
    }
  }

  private _getCalendarService(): ICalendarService | null {
    const { listName, context } = this.props;

    if (!listName) {
      return null;
    }
    return new SharePointCalendarService(context, listName);
  }

  private async _loadEvents(): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      const service = this._getCalendarService();
      
      if (!service) {
        this.setState({
          loading: false,
          error: 'Please configure the calendar name in the web part properties.'
        });
        return;
      }

      const daysAhead = this.props.daysAhead || 30;
      const events = await service.getUpcomingEvents(daysAhead);

      this.setState({
        events,
        loading: false,
        error: undefined
      });
    } catch (error) {
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'An error occurred while loading events.'
      });
    }
  }

  public render(): React.ReactElement<ICalendarProps> {
    const { events, loading, error } = this.state;

    return (
      <section className={`${styles.calendar}`}>
        <div className={styles.container}>
          <h2 className={styles.title}>Upcoming Events</h2>
          
          {error && (
            <MessageBar messageBarType={MessageBarType.error} className={styles.messageBar}>
              {error}
            </MessageBar>
          )}

          {loading && (
            <div className={styles.spinnerContainer}>
              <Spinner label="Loading events..." />
            </div>
          )}

          {!loading && !error && events.length === 0 && (
            <MessageBar messageBarType={MessageBarType.info} className={styles.messageBar}>
              No upcoming events found.
            </MessageBar>
          )}

          {!loading && !error && events.length > 0 && (
            <div className={styles.eventsGrid}>
              {events.map((event) => (
                <CalendarCard key={event.id} event={event} />
              ))}
            </div>
          )}
        </div>
      </section>
    );
  }
}

