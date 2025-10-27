import * as React from 'react';
import { makeStyles, tokens, Spinner } from '@fluentui/react-components';

interface LoadingStateProps {
  message?: string;
  size?: 'tiny' | 'small' | 'medium' | 'large';
  fullPage?: boolean;
}

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '12px',
    padding: '20px',
  },
  fullPage: {
    height: '100vh',
    width: '100vw',
    position: 'fixed',
    top: 0,
    left: 0,
    backgroundColor: tokens.colorNeutralBackground1,
    zIndex: 1000,
  },
});

export const LoadingState: React.FC<LoadingStateProps> = ({
  message = 'Loading...',
  size = 'medium',
  fullPage = false,
}) => {
  const styles = useStyles();

  return (
    <div className={`${styles.container} ${fullPage ? styles.fullPage : ''}`}>
      <Spinner size={size} label={message} />
    </div>
  );
};