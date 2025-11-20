import * as React from 'react';
import { Text, Icon } from '@fluentui/react';
import { IBirthdayCardProps } from './IBirthdayCardProps';
import styles from './BirthdayCard.module.scss';

interface IBirthdayCardState {
  isCelebrating: boolean;
  imageError: boolean;
}

export default class BirthdayCard extends React.Component<IBirthdayCardProps, IBirthdayCardState> {
  private cardRef: React.RefObject<HTMLDivElement>;

  constructor(props: IBirthdayCardProps) {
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

  public render(): React.ReactElement<IBirthdayCardProps> {
    const { birthday } = this.props;
    
    const formatDate = (date: Date): string => {
      return date.toLocaleDateString('en-US', { 
        month: 'long', 
        day: 'numeric' 
      });
    };

    const getDaysText = (days: number): string => {
      if (days === 0) {
        return '🎉 Today! 🎉';
      } else if (days === 1) {
        return '🎂 Tomorrow';
      } else {
        return `${days} days to go!`;
      }
    };

    const getInitials = (name: string): string => {
      const parts = name.trim().split(' ');
      if (parts.length >= 2) {
        return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
      }
      return name.substring(0, 2).toUpperCase();
    };

    const cardClassName = `${styles.birthdayCard} ${this.state.isCelebrating ? styles.celebrate : ''}`;

    return (
      <div ref={this.cardRef} className={cardClassName}>
        <div className={styles.cardContent}>
          <div className={styles.imageContainer} onClick={this.handleImageClick}>
            {birthday.photoUrl && !this.state.imageError ? (
              <img 
                src={birthday.photoUrl} 
                alt={birthday.name}
                className={styles.profileImage}
                onError={() => {
                  // Fallback to initials if image fails to load
                  this.setState({ imageError: true });
                }}
              />
            ) : (
              <div className={styles.initials}>
                {getInitials(birthday.name)}
              </div>
            )}
            <div className={styles.imageOverlay}>
              <Icon iconName="PartyLeader" className={styles.celebrationIcon} />
            </div>
          </div>
          <div className={styles.cardDetails}>
            <Text className={styles.name} variant="xLarge" block>
              {birthday.name}
            </Text>
            <div className={styles.dateContainer}>
              <Icon iconName="Calendar" className={styles.calendarIcon} />
              <Text className={styles.date} variant="medium" block>
                {formatDate(birthday.birthday)}
              </Text>
            </div>
            <div className={styles.daysUntilContainer}>
              <Text className={styles.daysUntil} variant="large" block>
                {getDaysText(birthday.daysUntil)}
              </Text>
            </div>
          </div>
        </div>
      </div>
    );
  }
}

