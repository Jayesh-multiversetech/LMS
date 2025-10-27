import { SPFI } from "@pnp/sp";
import "@pnp/sp/items/get-all";
import "@pnp/sp/fields";
import "@pnp/sp/lists";
import "@pnp/sp/webs";
import { getSP, LIST_NAMES } from "./spService";
import { ICourse, ICourseSession, IEnrollment } from "../models/ILmsModels";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export class CourseService {
  private sp: SPFI;

  constructor(context: WebPartContext) {
    this.sp = getSP(context);
  }

  /**
   * Get all published courses
   */
  public async getCourses(): Promise<ICourse[]> {
    return await (this.sp.web.lists
      .getByTitle(LIST_NAMES.COURSES)
      .items as any)
      .filter("IsPublished eq 1")
      .select("Id", "Title", "Description", "Category", "Duration", "Prerequisites", "IsPublished", "Author/Title", "Author/EMail")
      .expand("Author")
      .get();
  }

  /**
   * Get a specific course by ID with all details
   */
  public async getCourseById(courseId: number): Promise<ICourse> {
    return await this.sp.web.lists
      .getByTitle(LIST_NAMES.COURSES)
      .items
      .getById(courseId)
      .select("*", "Author/Title", "Author/EMail")
      .expand("Author")();
  }

  /**
   * Create a new course
   */
  public async createCourse(course: Omit<ICourse, 'Id' | 'Author'>): Promise<ICourse> {
    const result = await this.sp.web.lists
      .getByTitle(LIST_NAMES.COURSES)
      .items
      .add({
        Title: course.Title,
        Description: course.Description,
        Category: course.Category,
        Duration: course.Duration,
        Prerequisites: course.Prerequisites,
        IsPublished: course.IsPublished
      });

    return await this.getCourseById(result.data.Id);
  }

  /**
   * Update an existing course
   */
  public async updateCourse(courseId: number, course: Partial<ICourse>): Promise<ICourse> {
    await this.sp.web.lists
      .getByTitle(LIST_NAMES.COURSES)
      .items
      .getById(courseId)
      .update({
        Title: course.Title,
        Description: course.Description,
        Category: course.Category,
        Duration: course.Duration,
        Prerequisites: course.Prerequisites,
        IsPublished: course.IsPublished
      });

    return await this.getCourseById(courseId);
  }

  /**
   * Delete a course
   */
  public async deleteCourse(courseId: number): Promise<void> {
    await this.sp.web.lists
      .getByTitle(LIST_NAMES.COURSES)
      .items
      .getById(courseId)
      .delete();
  }

  /**
   * Get all sessions for a course
   */
  public async getSessionsByCourse(courseId: number): Promise<ICourseSession[]> {
    return await (this.sp.web.lists
      .getByTitle(LIST_NAMES.SESSIONS)
      .items as any)
      .filter(`CourseId eq ${courseId}`)
      .select("*", "Trainer/Title", "Trainer/EMail")
      .expand("Trainer")
      .get();
  }

  /**
   * Get enrollments by user email
   */
  public async getEnrollmentsByUser(userEmail: string): Promise<IEnrollment[]> {
    return await (this.sp.web.lists
      .getByTitle(LIST_NAMES.ENROLLMENTS)
      .items as any)
      .filter(`Student/EMail eq '${userEmail}'`)
      .select("*", "Course/Title", "Course/Category", "Session/StartDate", "Session/EndDate")
      .expand("Course", "Session")
      .get();
  }

  /**
   * Enroll a user in a course session
   */
  public async enrollUser(sessionId: number, userEmail: string): Promise<void> {
    const session = await this.sp.web.lists
      .getByTitle(LIST_NAMES.SESSIONS)
      .items
      .getById(sessionId)
      .select("CourseId")();

    await this.sp.web.lists
      .getByTitle(LIST_NAMES.ENROLLMENTS)
      .items
      .add({
        SessionId: sessionId,
        CourseId: session.CourseId,
        StudentEmail: userEmail,
        Status: "Enrolled",
        EnrollmentDate: new Date().toISOString(),
        Progress: 0
      });
  }
}