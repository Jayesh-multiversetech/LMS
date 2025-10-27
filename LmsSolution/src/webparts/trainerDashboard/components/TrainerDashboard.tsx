import * as React from 'react';
import {
  makeStyles,
  shorthands,
  mergeClasses,
  TabList,
  Tab,
  SelectTabEvent,
  SelectTabData,
  Card,
  CardHeader,
  Button,
  TableColumnDefinition,
  createTableColumn,
  DataGrid,
  DataGridBody,
  DataGridRow,
  DataGridCell,
  DataGridHeader,
  DataGridHeaderCell,
  Subtitle1,
  Body1,
  tokens
} from '@fluentui/react-components';
import { withRoleCheck } from '../../../shared/hoc/withRoleCheck';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { CourseService } from '../../../services/courseService';
import { ICourse, ICourseSession } from '../../../models/ILmsModels';
import { Materials } from '../../../shared/components/Materials';
import { LoadingState } from '../../../shared/components/LoadingState';
import { EmptyState } from '../../../shared/components/EmptyState';
import { useState, useEffect, useMemo } from 'react';

interface ITrainerDashboardProps {
  title: string;
  context: WebPartContext;
}

const useStyles = (makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
      ...shorthands.gap(tokens.spacingVerticalXL),
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  tabContent: {
    ...shorthands.padding(tokens.spacingVerticalXL, '0'),
  },
  card: {
      ...shorthands.margin(0, 0, tokens.spacingVerticalL, 0),
  },
  cardHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  stats: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))',
      ...shorthands.gap(tokens.spacingHorizontalL),
      ...shorthands.margin(0, 0, tokens.spacingVerticalXL, 0),
  },
  statCard: {
    backgroundColor: tokens.colorNeutralBackground2,
      ...shorthands.padding(tokens.spacingVerticalL),
      ...shorthands.borderRadius(tokens.borderRadiusMedium),
    textAlign: 'center',
  }
} as any)) as any;

export const TrainerDashboard: React.FC<ITrainerDashboardProps> = ({
  title,
  context
}) => {
  const styles = useStyles();
  const [selectedTab, setSelectedTab] = useState<string>("courses");
  const [courses, setCourses] = useState<ICourse[]>([]);
  const [sessions, setSessions] = useState<ICourseSession[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const courseService = useMemo(() => new CourseService(context), [context]);

  const loadData = async () => {
    try {
      setIsLoading(true);
      const userEmail = context.pageContext.user.email;
      
      // Get courses where user is author
      const coursesData = await courseService.getCourses();
      const trainerCourses = coursesData.filter(c => c.Author.EMail === userEmail);
      setCourses(trainerCourses);

      // Get all sessions for trainer's courses
      const sessionsPromises = trainerCourses.map(c => 
        courseService.getSessionsByCourse(c.Id)
      );
      const allSessions = await Promise.all(sessionsPromises);
      setSessions(allSessions.flat().filter(s => s.Trainer.EMail === userEmail));
    } catch (err) {
      setError('Failed to load dashboard data');
      console.error('Dashboard error:', err);
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    loadData();
  }, []);

  const handleTabSelect = (event: SelectTabEvent, data: SelectTabData) => {
    setSelectedTab(data.value as string);
  };

  const sessionColumns: TableColumnDefinition<ICourseSession>[] = [
    createTableColumn<ICourseSession>({
      columnId: "course",
      compare: (a, b) => {
        const courseA = courses.find(c => c.Id === a.CourseId)?.Title || '';
        const courseB = courses.find(c => c.Id === b.CourseId)?.Title || '';
        return courseA.localeCompare(courseB);
      },
      renderHeaderCell: () => {
        return "Course";
      },
      renderCell: (session) => {
        const course = courses.find(c => c.Id === session.CourseId);
        return course?.Title || '';
      },
    }),
    createTableColumn<ICourseSession>({
      columnId: "dates",
      renderHeaderCell: () => "Dates",
      renderCell: (session) => {
        return `${new Date(session.StartDate).toLocaleDateString()} - 
                ${new Date(session.EndDate).toLocaleDateString()}`;
      },
    }),
    createTableColumn<ICourseSession>({
      columnId: "participants",
      renderHeaderCell: () => "Participants",
      renderCell: (session) => {
        return `${session.CurrentParticipants}/${session.MaxParticipants}`;
      },
    }),
    createTableColumn<ICourseSession>({
      columnId: "location",
      renderHeaderCell: () => "Location",
      renderCell: (session) => {
        return session.VirtualMeetingUrl ? "Virtual" : session.Location || "TBD";
      },
    }),
  ];

  if (isLoading) {
    return <LoadingState message="Loading dashboard..." />;
  }

  if (error) {
    return (
      <EmptyState
        title="Error Loading Dashboard"
        message={error}
        action={
          <Button onClick={loadData}>Retry</Button>
        }
      />
    );
  }

  const upcomingSessions = sessions.filter(
    s => new Date(s.StartDate) >= new Date()
  );

  const activeSessions = sessions.filter(
    s => new Date(s.StartDate) <= new Date() && new Date(s.EndDate) >= new Date()
  );

  return (
    <div className={`lms-template ${styles.container}`}>
      <div className={styles.header}>
        <h2>{title}</h2>
      </div>

      <div className={styles.stats}>
        <div className={styles.statCard}>
          <Subtitle1>{courses.length}</Subtitle1>
          <Body1>Courses</Body1>
        </div>
        <div className={styles.statCard}>
          <Subtitle1>{upcomingSessions.length}</Subtitle1>
          <Body1>Upcoming Sessions</Body1>
        </div>
        <div className={styles.statCard}>
          <Subtitle1>{activeSessions.length}</Subtitle1>
          <Body1>Active Sessions</Body1>
        </div>
      </div>

      <TabList selectedValue={selectedTab} onTabSelect={handleTabSelect}>
        <Tab value="courses">My Courses</Tab>
        <Tab value="sessions">Sessions</Tab>
      </TabList>

      <div className={styles.tabContent}>
        {selectedTab === "courses" ? (
          <div>
            {courses.map(course => (
              <Card key={course.Id} className={styles.card}>
                <CardHeader className={styles.cardHeader}>
                  <div>
                    <Subtitle1>{course.Title}</Subtitle1>
                    <Body1>{course.Category}</Body1>
                  </div>
                  <Button>Manage Course</Button>
                </CardHeader>
                <Materials
                  context={context}
                  courseId={course.Id}
                  isTrainer={true}
                />
              </Card>
            ))}
            {courses.length === 0 && (
              <EmptyState
                title="No Courses Found"
                message="You haven't created any courses yet."
                action={
                  <Button>Create Course</Button>
                }
              />
            )}
          </div>
        ) : (
          <div>
            <DataGrid
              items={sessions}
              columns={sessionColumns}
              sortable
              getRowId={(session) => session.Id.toString()}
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
            {sessions.length === 0 && (
              <EmptyState
                title="No Sessions Found"
                message="You don't have any training sessions scheduled."
              />
            )}
          </div>
        )}
      </div>
    </div>
  );
};

export default withRoleCheck(TrainerDashboard, { allowedRoles: ['trainer'] });