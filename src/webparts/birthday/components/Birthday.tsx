import * as React from 'react';
import styles from './Birthday.module.scss';
import type { IBirthdayProps } from './IBirthdayProps';
import { IBirthday } from '../models/IBirthday';
import { IBirthdayService } from '../services/IBirthdayService';
import { SharePointListService } from '../services/SharePointListService';
import { GraphService } from '../services/GraphService';
import { DataSource } from '../BirthdayWebPart';
import BirthdayCard from './BirthdayCard';
import { Spinner, MessageBar, MessageBarType } from '@fluentui/react';

export interface IBirthdayState {
  birthdays: IBirthday[];
  loading: boolean;
  error: string | null;
}

export default class Birthday extends React.Component<IBirthdayProps, IBirthdayState> {
  constructor(props: IBirthdayProps) {
    super(props);
    this.state = {
      birthdays: [],
      loading: true,
      error: null
    };
  }

  public componentDidMount(): void {
    this._loadBirthdays();
  }

  public componentDidUpdate(prevProps: IBirthdayProps): void {
    if (
      prevProps.dataSource !== this.props.dataSource ||
      prevProps.listName !== this.props.listName ||
      prevProps.daysAhead !== this.props.daysAhead
    ) {
      this._loadBirthdays();
    }
  }

  private _getBirthdayService(): IBirthdayService | null {
    const { dataSource, listName, context } = this.props;

    if (dataSource === DataSource.SharePointList) {
      if (!listName) {
        return null;
      }
      return new SharePointListService(context, listName);
    } else if (dataSource === DataSource.AzureAD) {
      return new GraphService(context);
    }

    return null;
  }

  private async _loadBirthdays(): Promise<void> {
    this.setState({ loading: true, error: null });

    try {
      const service = this._getBirthdayService();
      
      if (!service) {
        this.setState({
          loading: false,
          error: 'Please configure the data source and list name in the web part properties.'
        });
        return;
      }

      const daysAhead = this.props.daysAhead || 30;
      const birthdays = await service.getUpcomingBirthdays(daysAhead);

      this.setState({
        birthdays,
        loading: false,
        error: null
      });
    } catch (error) {
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'An error occurred while loading birthdays.'
      });
    }
  }

  public render(): React.ReactElement<IBirthdayProps> {
    const { birthdays, loading, error } = this.state;

    return (
      <section className={`${styles.birthday}`}>
        <div className={styles.container}>
          <h2 className={styles.title}>Upcoming Birthdays</h2>
          
          {error && (
            <MessageBar messageBarType={MessageBarType.error} className={styles.messageBar}>
              {error}
            </MessageBar>
          )}

          {loading && (
            <div className={styles.spinnerContainer}>
              <Spinner label="Loading birthdays..." />
            </div>
          )}

          {!loading && !error && birthdays.length === 0 && (
            <MessageBar messageBarType={MessageBarType.info} className={styles.messageBar}>
              No upcoming birthdays found.
            </MessageBar>
          )}

          {!loading && !error && birthdays.length > 0 && (
            <div className={styles.birthdayGrid}>
              {birthdays.map((birthday, index) => (
                <BirthdayCard key={index} birthday={birthday} />
              ))}
            </div>
          )}
        </div>
      </section>
    );
  }
}
