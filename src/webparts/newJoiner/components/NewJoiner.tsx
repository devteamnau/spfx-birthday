import * as React from 'react';
import styles from './NewJoiner.module.scss';
import type { INewJoinerProps } from './INewJoinerProps';
import { INewJoiner } from '../models/INewJoiner';
import { INewJoinerService } from '../services/INewJoinerService';
import { SharePointListService } from '../services/SharePointListService';
import NewJoinerCard from './NewJoinerCard';
import { Spinner, MessageBar, MessageBarType } from '@fluentui/react';

export interface INewJoinerState {
  newJoiners: INewJoiner[];
  loading: boolean;
  error: string | undefined;
}

export default class NewJoiner extends React.Component<INewJoinerProps, INewJoinerState> {
  constructor(props: INewJoinerProps) {
    super(props);
    this.state = {
      newJoiners: [],
      loading: true,
      error: undefined
    };
  }

  public componentDidMount(): void {
    this._loadNewJoiners().catch((error) => {
      console.error('Error loading new joiners:', error);
    });
  }

  public componentDidUpdate(prevProps: INewJoinerProps): void {
    if (
      prevProps.listName !== this.props.listName ||
      prevProps.daysBack !== this.props.daysBack ||
      prevProps.daysAhead !== this.props.daysAhead
    ) {
      this._loadNewJoiners().catch((error) => {
        console.error('Error loading new joiners:', error);
      });
    }
  }

  private _getNewJoinerService(): INewJoinerService | null {
    const { listName, context } = this.props;

    if (!listName) {
      return null;
    }
    return new SharePointListService(context, listName);
  }

  private async _loadNewJoiners(): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      const service = this._getNewJoinerService();
      
      if (!service) {
        this.setState({
          loading: false,
          error: 'Please configure the list name in the web part properties.'
        });
        return;
      }

      const daysBack = this.props.daysBack || 30;
      const daysAhead = this.props.daysAhead || 30;
      const newJoiners = await service.getNewJoiners(daysBack, daysAhead);

      this.setState({
        newJoiners,
        loading: false,
        error: undefined
      });
    } catch (error) {
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'An error occurred while loading new joiners.'
      });
    }
  }

  public render(): React.ReactElement<INewJoinerProps> {
    const { newJoiners, loading, error } = this.state;

    return (
      <section className={`${styles.newJoiner}`}>
        <div className={styles.container}>
          <h2 className={styles.title}>New Joiners</h2>
          
          {error && (
            <MessageBar messageBarType={MessageBarType.error} className={styles.messageBar}>
              {error}
            </MessageBar>
          )}

          {loading && (
            <div className={styles.spinnerContainer}>
              <Spinner label="Loading new joiners..." />
            </div>
          )}

          {!loading && !error && newJoiners.length === 0 && (
            <MessageBar messageBarType={MessageBarType.info} className={styles.messageBar}>
              No new joiners found.
            </MessageBar>
          )}

          {!loading && !error && newJoiners.length > 0 && (
            <div className={styles.newJoinerGrid}>
              {newJoiners.map((newJoiner, index) => (
                <NewJoinerCard key={index} newJoiner={newJoiner} />
              ))}
            </div>
          )}
        </div>
      </section>
    );
  }
}

