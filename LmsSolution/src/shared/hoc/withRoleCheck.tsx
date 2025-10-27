import * as React from 'react';
import { usePermissions } from '../contexts/PermissionContext';
import { UserRole } from '../../services/permissionService';
import { EmptyState } from '../components/EmptyState';
import { LoadingState } from '../components/LoadingState';

interface WithRoleCheckProps {
  allowedRoles: UserRole[];
  unauthorizedMessage?: string;
}

export function withRoleCheck<P extends object>(
  WrappedComponent: React.ComponentType<P>,
  { allowedRoles, unauthorizedMessage = "You don't have permission to access this page." }: WithRoleCheckProps
) {
  return function WithRoleCheckComponent(props: P) {
    const { permissions, isLoading, error } = usePermissions();

    if (isLoading) {
      return <LoadingState message="Loading permissions..." />;
    }

    if (error) {
      return (
        <EmptyState
          title="Error"
          message={error}
          action={<button onClick={() => window.location.reload()}>Retry</button>}
        />
      );
    }

    const hasAccess = allowedRoles.some(role => permissions?.roles.includes(role));

    if (!hasAccess) {
      return (
        <EmptyState
          title="Access Denied"
          message={unauthorizedMessage}
        />
      );
    }

    return <WrappedComponent {...props} />;
  };
}