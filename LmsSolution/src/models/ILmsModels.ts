export interface ICourse {
  Id: number;
  Title: string;
  Description: string;
  Category: string;
  Duration: number;
  Prerequisites?: string;
  IsPublished: boolean;
  Author: {
    Title: string;
    EMail: string;
  };
}

export interface ICourseSession {
  Id: number;
  CourseId: number;
  StartDate: string;
  EndDate: string;
  MaxParticipants: number;
  CurrentParticipants: number;
  Location?: string;
  VirtualMeetingUrl?: string;
  Trainer: {
    Title: string;
    EMail: string;
  };
}

export interface IEnrollment {
  Id: number;
  CourseId: number;
  SessionId: number;
  StudentEmail: string;
  Status: "Enrolled" | "Completed" | "Withdrawn";
  EnrollmentDate: string;
  CompletionDate?: string;
  Progress: number;
  Course?: ICourse;
  Session?: ICourseSession;
}

export interface IAssessment {
  Id: number;
  CourseId: number;
  Title: string;
  Description?: string;
  TimeLimit: number;
  PassingScore: number;
  MaxAttempts: number;
  RandomizeQuestions: boolean;
}

export interface IQuestion {
  Id: number;
  AssessmentId: number;
  QuestionText: string;
  QuestionType: "MultipleChoice" | "TrueFalse" | "Essay";
  Options?: string[];
  CorrectAnswer: string;
  Points: number;
  QuestionOrder: number;
}

export interface IAnswer {
  QuestionId: number;
  SelectedAnswer: string;
  IsCorrect: boolean;
  Points: number;
}

export interface IAttempt {
  Id?: number;
  AssessmentId: number;
  CourseId: number;
  StudentEmail: string;
  Score: number;
  Passed: boolean;
  AttemptDate: string;
  Answers: IAnswer[];
}

export interface ICertificateMeta {
  Id: number;
  CourseId: number;
  StudentEmail: string;
  CertificateNumber: string;
  IssueDate: string;
  ExpiryDate?: string;
  CertificateUrl: string;
}