import * as React from 'react';
import { makeStyles, tokens, Body1 } from '@fluentui/react-components';
import { ErrorCircleRegular } from '@fluentui/react-icons';

interface ErrorStateProps {
  message: string;
  details?: string;
  onRetry?: () => void;
}

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    padding: '24px',
    textAlign: 'center',
    gap: '12px',
  },
  icon: {
    fontSize: '32px',
    color: tokens.colorPaletteRedForeground1,
  },
  message: {
    color: tokens.colorNeutralForeground1,
    fontWeight: tokens.fontWeightSemibold,
  },
  details: {
    color: tokens.colorNeutralForeground2,
  },
});

export const ErrorState: React.FC<ErrorStateProps> = ({
  message,
  details,
  onRetry,
}) => {
  const styles = useStyles();

  return (
    <div className={styles.container}>
      <ErrorCircleRegular className={styles.icon} />
      <Body1 className={styles.message}>{message}</Body1>
      {details && <Body1 className={styles.details}>{details}</Body1>}
      {onRetry && (
        <button onClick={onRetry}>
          Try Again
        </button>
      )}
    </div>
  );
};