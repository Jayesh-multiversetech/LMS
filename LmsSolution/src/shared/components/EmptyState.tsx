import * as React from 'react';
import { makeStyles, tokens, Subtitle2, Body1 } from '@fluentui/react-components';

interface EmptyStateProps {
  title: string;
  message: string;
  icon?: React.ReactNode;
  action?: React.ReactNode;
}

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '40px',
    textAlign: 'center',
    gap: '16px',
    color: tokens.colorNeutralForeground2,
  },
  icon: {
    fontSize: '48px',
    color: tokens.colorNeutralForeground3,
  },
});

export const EmptyState: React.FC<EmptyStateProps> = ({
  title,
  message,
  icon,
  action,
}) => {
  const styles = useStyles();

  return (
    <div className={styles.container}>
      {icon && <div className={styles.icon}>{icon}</div>}
      <Subtitle2>{title}</Subtitle2>
      <Body1>{message}</Body1>
      {action && <div>{action}</div>}
    </div>
  );
};