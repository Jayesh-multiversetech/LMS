import { WebPartContext } from "@microsoft/sp-webpart-base";
import { getSP } from "./spService";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/site-users/web";
import "@pnp/sp/site-groups/web";

export type UserRole = 'admin' | 'trainer' | 'manager' | 'learner';

export interface IUserPermissions {
  roles: UserRole[];
  isAdmin: boolean;
  isTrainer: boolean;
  isManager: boolean;
  isLearner: boolean;
  canCreateCourses: boolean;
  canManageCourses: boolean;
  canApproveCourses: boolean;
  canGradeAssessments: boolean;
}

export class PermissionService {
  private sp: SPFI;
  private userGroups: string[] = [];
  private permissions: IUserPermissions | null = null;

  constructor(private context: WebPartContext) {
    this.sp = getSP(context);
  }

  private readonly GROUP_MAPPINGS = {
    'LMS Admins': 'admin',
    'LMS Trainers': 'trainer',
    'LMS Managers': 'manager',
    'LMS Learners': 'learner'
  } as const;

  /**
   * Get user permissions based on their group memberships
   */
  public async getUserPermissions(): Promise<IUserPermissions> {
    if (this.permissions) {
      return this.permissions;
    }

    try {
      const currentUser = await this.sp.web.currentUser();
      const userGroups = await this.sp.web.currentUser.groups();
      
  this.userGroups = userGroups.map((g: any) => g.Title);
      const roles = this.userGroups
        .map(g => this.GROUP_MAPPINGS[g as keyof typeof this.GROUP_MAPPINGS])
        .filter((role): role is UserRole => role !== undefined);

      this.permissions = {
        roles,
        isAdmin: roles.includes('admin'),
        isTrainer: roles.includes('trainer'),
        isManager: roles.includes('manager'),
        isLearner: roles.includes('learner'),
        canCreateCourses: roles.includes('admin') || roles.includes('trainer'),
        canManageCourses: roles.includes('admin') || roles.includes('trainer'),
        canApproveCourses: roles.includes('admin') || roles.includes('manager'),
        canGradeAssessments: roles.includes('admin') || roles.includes('trainer')
      };

      return this.permissions;
    } catch (error) {
      console.error('Error getting user permissions:', error);
      // Return default learner permissions if there's an error
      return {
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
    }
  }

  /**
   * Check if user has a specific role
   */
  public async hasRole(role: UserRole): Promise<boolean> {
    const permissions = await this.getUserPermissions();
    return permissions.roles.includes(role);
  }

  /**
   * Check if user has any of the specified roles
   */
  public async hasAnyRole(roles: UserRole[]): Promise<boolean> {
    const permissions = await this.getUserPermissions();
    return roles.some(role => permissions.roles.includes(role));
  }

  /**
   * Clear cached permissions (useful after group membership changes)
   */
  public clearCache(): void {
    this.permissions = null;
    this.userGroups = [];
  }
}