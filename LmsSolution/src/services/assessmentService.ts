import { SPFI } from "@pnp/sp";
import { getSP, LIST_NAMES } from "./spService";
import '@pnp/sp/items/get-all';
import '@pnp/sp/webs';
import { IAssessment, IAttempt, IQuestion } from "../models/ILmsModels";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export class AssessmentService {
  private sp: SPFI;

  constructor(context: WebPartContext) {
    this.sp = getSP(context);
  }

  /**
   * Get assessment details for a course
   */
  public async getAssessmentByCourse(courseId: number): Promise<IAssessment> {
    const items = await (this.sp.web.lists
      .getByTitle(LIST_NAMES.ASSESSMENTS)
      .items as any)
      .filter(`CourseId eq ${courseId}`)
      .select("*")
      .get();
    return items[0];
  }

  /**
   * Get all questions for an assessment
   */
  public async getQuestions(assessmentId: number): Promise<IQuestion[]> {
    return await (this.sp.web.lists
      .getByTitle(LIST_NAMES.QUESTIONS)
      .items as any)
      .filter(`AssessmentId eq ${assessmentId}`)
      .select("*")
      .orderBy("QuestionOrder")
      .get();
  }

  /**
   * Submit an assessment attempt
   */
  public async submitAttempt(attempt: IAttempt): Promise<void> {
    const assessment = await this.getAssessmentByCourse(attempt.CourseId);
    const totalQuestions = attempt.Answers.length;
    const correctAnswers = attempt.Answers.filter(a => a.IsCorrect).length;
    const score = (correctAnswers / totalQuestions) * 100;
    const passed = score >= assessment.PassingScore;

    // Create the attempt record
    await (this.sp.web.lists
      .getByTitle(LIST_NAMES.ATTEMPTS)
      .items as any)
      .add({
        AssessmentId: assessment.Id,
        CourseId: attempt.CourseId,
        StudentEmail: attempt.StudentEmail,
        Score: score,
        Passed: passed,
        AttemptDate: new Date().toISOString(),
        Answers: JSON.stringify(attempt.Answers)
      });

    // If passed, update enrollment progress
    if (passed) {
      const items = await (this.sp.web.lists
        .getByTitle(LIST_NAMES.ENROLLMENTS)
        .items as any)
        .filter(`CourseId eq ${attempt.CourseId} and StudentEmail eq '${attempt.StudentEmail}'`)
        .get();

      if (items.length > 0) {
        await this.sp.web.lists
          .getByTitle(LIST_NAMES.ENROLLMENTS)
          .items
          .getById(items[0].Id)
          .update({
            Progress: 100,
            CompletionDate: new Date().toISOString()
          });
      }
    }
  }

  /**
   * Get all attempts for a user in a course
   */
  public async getAttemptsByUser(courseId: number, userEmail: string): Promise<IAttempt[]> {
    return await (this.sp.web.lists
      .getByTitle(LIST_NAMES.ATTEMPTS)
      .items as any)
      .filter(`CourseId eq ${courseId} and StudentEmail eq '${userEmail}'`)
      .select("*")
      .orderBy("AttemptDate", false)
      .get();
  }
}