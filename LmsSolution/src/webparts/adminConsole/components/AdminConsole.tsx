import * as React from 'react';
import { useState, useEffect, useMemo } from 'react';
import {
  makeStyles,
  shorthands,
  tokens,
  DataGrid,
  DataGridBody,
  DataGridRow,
  DataGridCell,
  DataGridHeader,
  DataGridHeaderCell,
  Button,
  Dialog,
  DialogSurface,
  DialogBody,
  DialogTitle,
  DialogContent,
  DialogActions,
  Field,
  Input,
  Textarea,
  Select,
  Option,
  Checkbox,
  Spinner,
  Toast,
  ToastTitle,
  useToastController,
  createTableColumn,
  TableColumnDefinition
} from '@fluentui/react-components';
import { withRoleCheck } from '../../../shared/hoc/withRoleCheck';
import { AddRegular, EditRegular, DeleteRegular } from '@fluentui/react-icons';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { CourseService } from '../../../services/courseService';
import { ICourse } from '../../../models/ILmsModels';
import { LoadingState } from '../../../shared/components/LoadingState';
import { EmptyState } from '../../../shared/components/EmptyState';
import { ErrorState } from '../../../shared/components/ErrorState';
import { ConfirmDialog } from '../../../shared/components/ConfirmDialog';

interface IAdminConsoleProps {
  title: string;
  context: WebPartContext;
}

interface ICourseForm {
  Id?: number;
  Title: string;
  Description: string;
  Category: string;
  Duration: number;
  Prerequisites?: string;
  IsPublished: boolean;
}

const useStyles = (makeStyles(({
  container: {
    display: 'flex',
    flexDirection: 'column',
    gap: '20px',
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  form: {
    display: 'flex',
    flexDirection: 'column',
    gap: '16px',
  },
  formRow: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: '16px',
  },
  fullWidth: {
    gridColumn: '1 / -1',
  },
  actions: {
    display: 'flex',
    gap: '8px',
  },
} as any)) as any);

export const AdminConsole: React.FC<IAdminConsoleProps> = ({
  title,
  context
}) => {
  const styles = useStyles();
  const [courses, setCourses] = useState<ICourse[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [selectedCourse, setSelectedCourse] = useState<ICourseForm | null>(null);
  const [isDialogOpen, setIsDialogOpen] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  
  const toastController = useToastController();
  const courseService = useMemo(() => new CourseService(context), [context]);

  const loadCourses = async () => {
    try {
      setIsLoading(true);
      const data = await courseService.getCourses();
      setCourses(data);
    } catch (err) {
      setError('Failed to load courses');
      console.error('Error loading courses:', err);
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    loadCourses();
  }, []);

  if (error) {
    return <ErrorState message={error} onRetry={loadCourses} />;
  }

  const handleSave = async (form: ICourseForm) => {
    setIsSaving(true);
    try {
      const course = form.Id
        ? await courseService.updateCourse(form.Id, form)
        : await courseService.createCourse(form);

      setCourses(prev => 
        form.Id
          ? prev.map(c => c.Id === form.Id ? course : c)
          : [...prev, course]
      );

      setIsDialogOpen(false);
      toastController.dispatchToast(
        <Toast>
          <ToastTitle>{form.Id ? 'Course Updated' : 'Course Created'}</ToastTitle>
        </Toast>
      );
    } catch (err) {
      console.error('Save error:', err);
      toastController.dispatchToast(
        <Toast>
          <ToastTitle>Error saving course</ToastTitle>
        </Toast>
      );
    } finally {
      setIsSaving(false);
    }
  };

  const handleDelete = async (courseId: number) => {
    try {
      await courseService.deleteCourse(courseId);
      setCourses(prev => prev.filter(c => c.Id !== courseId));
      toastController.dispatchToast(
        <Toast>
          <ToastTitle>Course Deleted</ToastTitle>
        </Toast>
      );
    } catch (err) {
      console.error('Delete error:', err);
      toastController.dispatchToast(
        <Toast>
          <ToastTitle>Error deleting course</ToastTitle>
        </Toast>
      );
    }
  };

  const columns: TableColumnDefinition<ICourse>[] = [
    createTableColumn<ICourse>({
      columnId: "title",
      compare: (a, b) => a.Title.localeCompare(b.Title),
      renderHeaderCell: () => "Title",
      renderCell: (item) => item.Title,
    }),
    createTableColumn<ICourse>({
      columnId: "category",
      compare: (a, b) => a.Category.localeCompare(b.Category),
      renderHeaderCell: () => "Category",
      renderCell: (item) => item.Category,
    }),
    createTableColumn<ICourse>({
      columnId: "duration",
      compare: (a, b) => a.Duration - b.Duration,
      renderHeaderCell: () => "Duration (hours)",
      renderCell: (item) => item.Duration,
    }),
    createTableColumn<ICourse>({
      columnId: "status",
      renderHeaderCell: () => "Status",
      renderCell: (item) => item.IsPublished ? "Published" : "Draft",
    }),
    createTableColumn<ICourse>({
      columnId: "actions",
      renderHeaderCell: () => "Actions",
      renderCell: (item) => (
        <div className={styles.actions}>
          <Button
            icon={<EditRegular />}
            onClick={() => {
              setSelectedCourse({
                Id: item.Id,
                Title: item.Title,
                Description: item.Description,
                Category: item.Category,
                Duration: item.Duration,
                Prerequisites: item.Prerequisites,
                IsPublished: item.IsPublished
              });
              setIsDialogOpen(true);
            }}
          >
            Edit
          </Button>
          <ConfirmDialog
            title="Delete Course"
            onConfirm={() => handleDelete(item.Id)}
            trigger={
              <Button
                icon={<DeleteRegular />}
                appearance="subtle"
              >
                Delete
              </Button>
            }
          >
            Are you sure you want to delete this course? This action cannot be undone.
          </ConfirmDialog>
        </div>
      ),
    }),
  ];

  if (isLoading) {
    return <LoadingState message="Loading courses..." />;
  }

  return (
    <div className={`lms-template ${styles.container}`}>
      <div className={styles.header}>
        <h2>{title}</h2>
        <Button
          icon={<AddRegular />}
          appearance="primary"
          onClick={() => {
            setSelectedCourse({
              Title: '',
              Description: '',
              Category: '',
              Duration: 1,
              IsPublished: false
            });
            setIsDialogOpen(true);
          }}
        >
          Add Course
        </Button>
      </div>

      {courses.length === 0 ? (
        <EmptyState
          title="No Courses Found"
          message="Get started by adding your first course"
          icon={<AddRegular />}
        />
      ) : (
        <DataGrid
          items={courses}
          columns={columns}
          sortable
          getRowId={(item) => item.Id.toString()}
        >
          <DataGridHeader>
            <DataGridRow>
              {({ renderHeaderCell }) => (
                <DataGridHeaderCell>{renderHeaderCell()}</DataGridHeaderCell>
              )}
            </DataGridRow>
          </DataGridHeader>
          <DataGridBody>
            {({ item, rowId }) => (
              <DataGridRow key={rowId}>
                {({ renderCell }) => (
                  <DataGridCell>{renderCell(item)}</DataGridCell>
                )}
              </DataGridRow>
            )}
          </DataGridBody>
        </DataGrid>
      )}

      <Dialog open={isDialogOpen} onOpenChange={(_, { open }) => setIsDialogOpen(open)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>
              {selectedCourse?.Id ? 'Edit Course' : 'New Course'}
            </DialogTitle>
            <DialogContent>
              <form className={styles.form}>
                <div className={styles.formRow}>
                  <Field label="Title" required>
                    <Input
                      value={selectedCourse?.Title || ''}
                      onChange={(e) => setSelectedCourse(prev => ({
                        ...prev!,
                        Title: e.target.value
                      }))}
                    />
                  </Field>
                  <Field label="Category" required>
                    <Select
                      value={selectedCourse?.Category || ''}
                      onChange={(_, data) => setSelectedCourse(prev => ({
                        ...prev!,
                        Category: data.value,
                      }))}
                    >
                      <Option value="technical">Technical</Option>
                      <Option value="softskills">Soft Skills</Option>
                      <Option value="compliance">Compliance</Option>
                      <Option value="professional">Professional Development</Option>
                    </Select>
                  </Field>
                </div>
                <Field label="Description" required className={styles.fullWidth}>
                  <Textarea
                    value={selectedCourse?.Description || ''}
                    onChange={(e) => setSelectedCourse(prev => ({
                      ...prev!,
                      Description: e.target.value
                    }))}
                  />
                </Field>
                <div className={styles.formRow}>
                  <Field label="Duration (hours)" required>
                    <Input
                      type="number"
                      value={selectedCourse?.Duration?.toString() || '1'}
                      onChange={(e) => setSelectedCourse(prev => ({
                        ...prev!,
                        Duration: parseInt(e.target.value) || 1
                      }))}
                      min={1}
                    />
                  </Field>
                  <Field label="Prerequisites">
                    <Input
                      value={selectedCourse?.Prerequisites || ''}
                      onChange={(e) => setSelectedCourse(prev => ({
                        ...prev!,
                        Prerequisites: e.target.value
                      }))}
                    />
                  </Field>
                </div>
                <Checkbox
                  label="Publish course"
                  checked={selectedCourse?.IsPublished || false}
                  onChange={(_, data) => setSelectedCourse(prev => ({
                    ...prev!,
                    // `data.checked` can be boolean or 'mixed' - coerce to boolean
                    IsPublished: !!data.checked
                  }))}
                />
              </form>
            </DialogContent>
            <DialogActions>
              <Button
                appearance="secondary"
                onClick={() => setIsDialogOpen(false)}
              >
                Cancel
              </Button>
              <Button
                appearance="primary"
                disabled={
                  !selectedCourse?.Title ||
                  !selectedCourse?.Description ||
                  !selectedCourse?.Category ||
                  isSaving
                }
                onClick={() => selectedCourse && handleSave(selectedCourse)}
              >
                {isSaving ? <Spinner size="tiny" /> : 'Save'}
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
};

export default withRoleCheck(AdminConsole, { allowedRoles: ['admin'] });