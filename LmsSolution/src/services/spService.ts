import { WebPartContext } from "@microsoft/sp-webpart-base";
import { spfi, SPFI, SPFx } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import '@pnp/sp/items/get-all';
import '@pnp/sp/attachments';
import '@pnp/sp/site-users/web';

let _sp: SPFI | undefined = undefined;

export const getSP = (context?: WebPartContext): SPFI => {
  if (_sp === undefined && context != null) {
    // Initialize the SP instance with SPFx context
    _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
  }
  return _sp as SPFI;
};

// List Names as constants to avoid typos
export const LIST_NAMES = {
  COURSES: "Courses",
  SESSIONS: "Sessions",
  ENROLLMENTS: "Enrollments",
  ASSESSMENTS: "Assessments",
  QUESTIONS: "Questions",
  ATTEMPTS: "Attempts",
  APPROVAL_REQUESTS: "ApprovalRequests",
  CERTIFICATES_META: "CertificatesMeta",
} as const;

// Library Names
export const LIBRARY_NAMES = {
  COURSE_MATERIALS: "CourseMaterials",
  CERTIFICATES: "Certificates",
} as const;