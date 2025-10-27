# AI Agent Instructions for SPFx LMS Project

This document provides essential context for AI agents working with this SharePoint Framework (SPFx) Learning Management System codebase.

## Architecture Overview

This is a SharePoint Framework-based Learning Management System with four main webparts:
- `AdminConsole` - Course and user management
- `CourseCatalog` - Course browsing and enrollment
- `CourseDetail` - Individual course view and materials
- `TrainerDashboard` - Session and assessment management

### Key Components

1. **Data Models** (`src/models/ILmsModels.ts`)
   - Core entities: Course, Session, Enrollment, Assessment, Question
   - All interfaces follow strict typing with required/optional fields clearly marked

2. **Services Layer** (`src/services/`)
   - `spService.ts` - Base SharePoint connectivity using PnPjs
   - Domain-specific services (assessment, course, material, permission)
   - Use constants from `LIST_NAMES` and `LIBRARY_NAMES` for SharePoint list/library references

3. **Shared Components** (`src/shared/`)
   - Common UI components under `components/`
   - Permission context for role-based access (`contexts/PermissionContext.tsx`)
   - HOC pattern for role checks (`hoc/withRoleCheck.tsx`)

## Development Workflow

1. **Local Development**
   ```powershell
   cd LmsSolution
   npm install
   gulp serve
   ```

2. **SharePoint Lists/Libraries Required**
   - Lists: Courses, Sessions, Enrollments, Assessments, Questions, Attempts, ApprovalRequests, CertificatesMeta
   - Libraries: CourseMaterials, Certificates

## Project Conventions

1. **State Management**
   - Use React Context for cross-component state (permissions, user roles)
   - Services handle all SharePoint data operations
   - No global state management library - rely on prop drilling and contexts

2. **Error Handling**
   - Use shared error components (`ErrorState.tsx`)
   - Service methods should throw typed errors for boundary handling

3. **UI Patterns**
   - Loading states handled by `LoadingState` component
   - Empty states use `EmptyState` component
   - Confirmations via `ConfirmDialog` component

## Integration Points

1. **SharePoint Integration**
   - All SP operations go through `spService.ts` using PnPjs
   - WebpartContext must be initialized before SP operations
   - Use batching for multiple operations when possible

2. **External Services**
   - Assessment service handles exam workflow
   - Material service manages course content
   - Permission service controls access levels

## Common Patterns

1. **Permission Checks**
   ```typescript
   // Use HOC for role-based component access
   export default withRoleCheck(ComponentName, ['Trainer', 'Admin']);
   ```

2. **Service Operations**
   ```typescript
   // Always use the service layer for data operations
   const courseService = new CourseService(context);
   const courses = await courseService.getCourses();
   ```

## Key Files for Reference

- `/src/models/ILmsModels.ts` - All data interfaces
- `/src/services/spService.ts` - SharePoint connectivity setup
- `/src/shared/contexts/PermissionContext.tsx` - Role-based access control
- `/src/shared/components/` - Reusable UI components