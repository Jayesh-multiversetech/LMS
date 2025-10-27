import * as React from 'react';
import {
  makeStyles,
  shorthands,
  Subtitle1,
  Body1,
  Caption1,
  Button,
  Dialog,
  DialogTrigger,
  DialogSurface,
  DialogTitle,
  DialogContent,
  DialogBody,
  DialogActions,
  Field,
  Select,
  Option,
  Spinner,
  TabList,
  Tab,
  Card,
  CardHeader
  , tokens
} from "@fluentui/react-components";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { ICourse, ICourseSession, IEnrollment } from "../../../models/ILmsModels";
import { CourseService } from "../../../services/courseService";
import { useState, useEffect } from "react";

interface ICourseDetailProps {
  courseId: number;
  context: WebPartContext;
}

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    ...shorthands.gap('20px'),
  },
  header: {
    backgroundColor: tokens.colorNeutralBackground2,
    ...shorthands.padding('24px'),
    ...shorthands.borderRadius('4px'),
  },
  metadata: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))',
    ...shorthands.gap('16px'),
    marginTop: '16px',
  },
  section: {
    ...shorthands.padding('20px'),
    ...shorthands.borderRadius('4px'),
    backgroundColor: tokens.colorNeutralBackground1,
  },
  sessionCard: {
    marginBottom: '12px',
  },
  tabContent: {
    ...shorthands.padding('20px', '0'),
  }
});

export const CourseDetail: React.FC<ICourseDetailProps> = (props) => {
  const styles = useStyles();
  const [course, setCourse] = useState<ICourse | null>(null);
  const [sessions, setSessions] = useState<ICourseSession[]>([]);
  const [selectedSession, setSelectedSession] = useState<ICourseSession | null>(null);
  const [isEnrolling, setIsEnrolling] = useState(false);
  const [enrollmentError, setEnrollmentError] = useState<string | null>(null);
  const [selectedTab, setSelectedTab] = useState<string>("overview");
  const [isLoading, setIsLoading] = useState(true);
  const [existingEnrollment, setExistingEnrollment] = useState<IEnrollment | null>(null);

  useEffect(() => {
    const loadCourseData = async () => {
      try {
        const courseService = new CourseService(props.context);
        const [courseData, sessionsData, enrollmentsData] = await Promise.all([
          courseService.getCourseById(props.courseId),
          courseService.getSessionsByCourse(props.courseId),
          courseService.getEnrollmentsByUser(props.context.pageContext.user.email)
        ]);

        setCourse(courseData);
        setSessions(sessionsData);
        const existing = enrollmentsData.find(e => e.CourseId === props.courseId);
        setExistingEnrollment(existing || null);
      } catch (error) {
        console.error('Error loading course data:', error);
      } finally {
        setIsLoading(false);
      }
    };

    loadCourseData();
  }, [props.courseId, props.context]);

  const handleEnroll = async () => {
    if (!selectedSession) return;

    setIsEnrolling(true);
    setEnrollmentError(null);

    try {
      const courseService = new CourseService(props.context);
      await courseService.enrollUser(selectedSession.Id, props.context.pageContext.user.email);
      
      // Refresh enrollments
      const enrollments = await courseService.getEnrollmentsByUser(props.context.pageContext.user.email);
      setExistingEnrollment(enrollments.find(e => e.CourseId === props.courseId) || null);
    } catch (error) {
      setEnrollmentError('Failed to enroll in the course. Please try again.');
      console.error('Enrollment error:', error);
    } finally {
      setIsEnrolling(false);
    }
  };

  if (isLoading) {
    return <Spinner label="Loading course details..." />;
  }

  if (!course) {
    return <div>Course not found.</div>;
  }

  return (
    <div className={`lms-template ${styles.container}`}>
      <div className={styles.header}>
        <Subtitle1>{course.Title}</Subtitle1>
        <div className={styles.metadata}>
          <div>
            <Caption1>Category</Caption1>
            <Body1>{course.Category}</Body1>
          </div>
          <div>
            <Caption1>Duration</Caption1>
            <Body1>{course.Duration} hours</Body1>
          </div>
          <div>
            <Caption1>Instructor</Caption1>
            <Body1>{course.Author.Title}</Body1>
          </div>
        </div>
      </div>

      <TabList selectedValue={selectedTab} onTabSelect={(_, data) => setSelectedTab(data.value as string)}>
        <Tab value="overview">Overview</Tab>
        <Tab value="sessions">Available Sessions</Tab>
        {existingEnrollment && <Tab value="materials">Course Materials</Tab>}
      </TabList>

  <div className={styles.tabContent}>
        {selectedTab === "overview" && (
          <div className={styles.section}>
            <Body1>{course.Description}</Body1>
            {course.Prerequisites && (
              <>
                <Subtitle1>Prerequisites</Subtitle1>
                <Body1>{course.Prerequisites}</Body1>
              </>
            )}
          </div>
        )}

        {selectedTab === "sessions" && (
          <div className={styles.section}>
            {existingEnrollment ? (
              <Card>
                <CardHeader>
                  <Subtitle1>You are already enrolled in this course</Subtitle1>
                  <Body1>Current Progress: {existingEnrollment.Progress}%</Body1>
                </CardHeader>
              </Card>
            ) : (
              <>
                {sessions.map(session => (
                  <Card key={session.Id} className={styles.sessionCard}>
                    <CardHeader>
                      <div>
                        <Body1>
                          {new Date(session.StartDate).toLocaleDateString()} - 
                          {new Date(session.EndDate).toLocaleDateString()}
                        </Body1>
                        <Caption1>
                          Trainer: {session.Trainer.Title}
                        </Caption1>
                        <Caption1>
                          Available Spots: {session.MaxParticipants - session.CurrentParticipants}
                        </Caption1>
                      </div>
                      <Dialog>
                        <DialogTrigger disableButtonEnhancement>
                          <Button 
                            appearance="primary"
                            disabled={session.CurrentParticipants >= session.MaxParticipants}
                            onClick={() => setSelectedSession(session)}
                          >
                            Enroll
                          </Button>
                        </DialogTrigger>
                        <DialogSurface>
                          <DialogBody>
                            <DialogTitle>Confirm Enrollment</DialogTitle>
                            <DialogContent>
                              Are you sure you want to enroll in this session?
                              {session.VirtualMeetingUrl && (
                                <div>
                                  <Caption1>This is a virtual session</Caption1>
                                  <Body1>Meeting link will be provided after enrollment</Body1>
                                </div>
                              )}
                            </DialogContent>
                            <DialogActions>
                              <DialogTrigger disableButtonEnhancement>
                                <Button appearance="secondary">Cancel</Button>
                              </DialogTrigger>
                              <Button 
                                appearance="primary"
                                onClick={handleEnroll}
                                disabled={isEnrolling}
                              >
                                {isEnrolling ? "Enrolling..." : "Confirm"}
                              </Button>
                            </DialogActions>
                          </DialogBody>
                        </DialogSurface>
                      </Dialog>
                    </CardHeader>
                  </Card>
                ))}
                {sessions.length === 0 && (
                  <Body1>No sessions are currently available for this course.</Body1>
                )}
                {enrollmentError && (
                  <div style={{ color: tokens.colorPaletteRedForeground1 }}>
                    {enrollmentError}
                  </div>
                )}
              </>
            )}
          </div>
        )}

        {selectedTab === "materials" && existingEnrollment && (
          <div className={styles.section}>
            {/* Materials component will be implemented separately */}
            <Body1>Course materials will be available here once the session starts.</Body1>
          </div>
        )}
      </div>
    </div>
  );
};