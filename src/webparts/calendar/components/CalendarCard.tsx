import * as React from 'react';
import { Text, Icon } from '@fluentui/react';
import { ICalendarCardProps } from './ICalendarCardProps';
import styles from './CalendarCard.module.scss';

export default class CalendarCard extends React.Component<ICalendarCardProps> {
  private formatDateTime = (date: Date): string => {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const eventDate = new Date(date.getTime());
    eventDate.setHours(0, 0, 0, 0);
    
    const isToday = eventDate.getTime() === today.getTime();
    const isTomorrow = eventDate.getTime() === today.getTime() + (24 * 60 * 60 * 1000);
    
    const timeStr = date.toLocaleTimeString('en-US', { 
      hour: 'numeric', 
      minute: '2-digit',
      hour12: true
    });
    
    if (isToday) {
      return `Today at ${timeStr}`;
    } else if (isTomorrow) {
      return `Tomorrow at ${timeStr}`;
    } else {
      const daysUntil = Math.ceil((eventDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
      const dateStr = date.toLocaleDateString('en-US', { 
        month: 'short', 
        day: 'numeric',
        year: date.getFullYear() !== today.getFullYear() ? 'numeric' : undefined
      });
      return `In ${daysUntil} days (${dateStr}) at ${timeStr}`;
    }
  };

  private getDaysText = (daysUntil: number): string => {
    if (daysUntil === 0) {
      return '📅 Today';
    } else if (daysUntil === 1) {
      return '📅 Tomorrow';
    } else {
      return `${daysUntil} days away`;
    }
  };

  public render(): React.ReactElement<ICalendarCardProps> {
    const { event } = this.props;
    
    return (
      <div className={styles.calendarCard}>
        <div className={styles.cardHeader}>
          <Text className={styles.title} variant="medium" block>
            {event.title}
          </Text>
          {event.category && (
            <div className={styles.categoryBadge}>
              <Text className={styles.categoryText} variant="small">
                {event.category}
              </Text>
            </div>
          )}
        </div>
        
        <div className={styles.cardDetails}>
          <div className={styles.timeContainer}>
            <Icon iconName="Clock" className={styles.timeIcon} />
            <Text className={styles.startTime} variant="small" block>
              {this.formatDateTime(event.startTime)}
            </Text>
          </div>

          {event.location && (
            <div className={styles.locationContainer}>
              <Icon iconName="MapPin" className={styles.locationIcon} />
              <Text className={styles.location} variant="small" block>
                {event.location}
              </Text>
            </div>
          )}

          <div className={styles.daysContainer}>
            <Text className={styles.daysText} variant="small" block>
              {this.getDaysText(event.daysUntil)}
            </Text>
          </div>
        </div>
      </div>
    );
  }
}

