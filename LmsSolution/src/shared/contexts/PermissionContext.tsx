import * as React from 'react';
import { createContext, useContext, useState, useEffect } from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { PermissionService, IUserPermissions } from '../../services/permissionService';

interface IPermissionContextProps {
  permissions: IUserPermissions | null;
  isLoading: boolean;
  error: string | null;
  refreshPermissions: () => Promise<void>;
}

const defaultPermissions: IUserPermissions = {
  roles: ['learner'],
  isAdmin: false,
  isTrainer: false,
  isManager: false,
  isLearner: true,
  canCreateCourses: false,
  canManageCourses: false,
  canApproveCourses: false,
  canGradeAssessments: false
};

const PermissionContext = createContext<IPermissionContextProps>({
  permissions: defaultPermissions,
  isLoading: true,
  error: null,
  refreshPermissions: async () => {}
});

export const usePermissions = () => useContext(PermissionContext);

interface IPermissionProviderProps {
  context: WebPartContext;
  children: React.ReactNode;
}

export const PermissionProvider: React.FC<IPermissionProviderProps> = ({
  context,
  children
}) => {
  const [permissions, setPermissions] = useState<IUserPermissions | null>(null);
  const [isLoading, setIsLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const permissionService = React.useMemo(() => new PermissionService(context), [context]);

  const loadPermissions = async () => {
    try {
      setIsLoading(true);
      setError(null);
      const userPermissions = await permissionService.getUserPermissions();
      setPermissions(userPermissions);
    } catch (err) {
      console.error('Error loading permissions:', err);
      setError('Failed to load user permissions');
      setPermissions(defaultPermissions);
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    loadPermissions();
  }, []);

  const value = {
    permissions: permissions || defaultPermissions,
    isLoading,
    error,
    refreshPermissions: loadPermissions
  };

  return (
    <PermissionContext.Provider value={value}>
      {children}
    </PermissionContext.Provider>
  );
};