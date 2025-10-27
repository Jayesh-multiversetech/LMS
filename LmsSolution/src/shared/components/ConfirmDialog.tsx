import * as React from 'react';
import { makeStyles, Button, Dialog, DialogTrigger, DialogSurface, DialogTitle, DialogContent, DialogBody, DialogActions } from '@fluentui/react-components';

interface ConfirmDialogProps {
  title: string;
  confirmLabel?: string;
  cancelLabel?: string;
  onConfirm: () => void | Promise<void>;
  isLoading?: boolean;
  children: React.ReactNode;
  trigger: React.ReactElement;
}

const useStyles = makeStyles({
  content: {
    minWidth: '400px',
  },
});

export const ConfirmDialog: React.FC<ConfirmDialogProps> = ({
  title,
  confirmLabel = 'Confirm',
  cancelLabel = 'Cancel',
  onConfirm,
  isLoading = false,
  children,
  trigger,
}) => {
  const styles = useStyles();

  return (
    <Dialog>
      <DialogTrigger disableButtonEnhancement>
        {trigger}
      </DialogTrigger>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>{title}</DialogTitle>
          <DialogContent className={styles.content}>
            {children}
          </DialogContent>
          <DialogActions>
            <DialogTrigger disableButtonEnhancement>
              <Button appearance="secondary">{cancelLabel}</Button>
            </DialogTrigger>
            <Button 
              appearance="primary"
              onClick={onConfirm}
              disabled={isLoading}
            >
              {isLoading ? `${confirmLabel}...` : confirmLabel}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
};