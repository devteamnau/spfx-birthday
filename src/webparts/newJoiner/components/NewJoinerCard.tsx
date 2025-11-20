import * as React from 'react';
import { Text, Icon } from '@fluentui/react';
import { INewJoinerCardProps } from './INewJoinerCardProps';
import styles from './NewJoinerCard.module.scss';

interface INewJoinerCardState {
  isCelebrating: boolean;
  imageError: boolean;
}

export default class NewJoinerCard extends React.Component<INewJoinerCardProps, INewJoinerCardState> {
  private cardRef: React.RefObject<HTMLDivElement>;

  constructor(props: INewJoinerCardProps) {
    super(props);
    this.state = {
      isCelebrating: false,
      imageError: false
    };
    this.cardRef = React.createRef();
  }

  private handleImageClick = (): void => {
    // Interactive behavior - triggers celebration animation
    this.setState({ isCelebrating: true });
    setTimeout(() => {
      this.setState({ isCelebrating: false });
    }, 600);
  };

  public render(): React.ReactElement<INewJoinerCardProps> {
    const { newJoiner } = this.props;
    
    const formatDate = (date: Date): string => {
      return date.toLocaleDateString('en-US', { 
        month: 'long', 
        day: 'numeric',
        year: 'numeric'
      });
    };

    const getDaysText = (daysDifference: number): string => {
      if (daysDifference === 0) {
        return '🎉 Joining Today! 🎉';
      } else if (daysDifference > 0) {
        // Future date
        if (daysDifference === 1) {
          return '📅 Joining Tomorrow';
        } else {
          return `${daysDifference} days until joining`;
        }
      } else {
        // Past date
        const daysSince = Math.abs(daysDifference);
        if (daysSince === 1) {
          return '✨ Joined Yesterday';
        } else {
          return `${daysSince} days since joining`;
        }
      }
    };

    const getInitials = (name: string): string => {
      const parts = name.trim().split(' ');
      if (parts.length >= 2) {
        return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
      }
      return name.substring(0, 2).toUpperCase();
    };

    const cardClassName = `${styles.newJoinerCard} ${this.state.isCelebrating ? styles.celebrate : ''}`;

    return (
      <div ref={this.cardRef} className={cardClassName}>
        <div className={styles.cardContent}>
          <div className={styles.imageContainer} onClick={this.handleImageClick}>
            {newJoiner.photoUrl && !this.state.imageError ? (
              <img 
                src={newJoiner.photoUrl} 
                alt={newJoiner.name}
                className={styles.profileImage}
                onError={() => {
                  // Fallback to initials if image fails to load
                  this.setState({ imageError: true });
                }}
              />
            ) : (
              <div className={styles.initials}>
                {getInitials(newJoiner.name)}
              </div>
            )}
            <div className={styles.imageOverlay}>
              <Icon iconName="UserSync" className={styles.celebrationIcon} />
            </div>
          </div>
          <div className={styles.cardDetails}>
            <Text className={styles.name} variant="xLarge" block>
              {newJoiner.name}
            </Text>
            {newJoiner.department && (
              <div className={styles.departmentContainer}>
                <Icon iconName="Building" className={styles.departmentIcon} />
                <Text className={styles.department} variant="medium" block>
                  {newJoiner.department}
                </Text>
              </div>
            )}
            <div className={styles.dateContainer}>
              <Icon iconName="Calendar" className={styles.calendarIcon} />
              <Text className={styles.date} variant="medium" block>
                {formatDate(newJoiner.joiningDate)}
              </Text>
            </div>
            <div className={styles.daysContainer}>
              <Text className={styles.daysText} variant="large" block>
                {getDaysText(newJoiner.daysDifference)}
              </Text>
            </div>
          </div>
        </div>
      </div>
    );
  }
}

