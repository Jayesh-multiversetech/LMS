# SharePoint Framework LMS Solution - Schema Documentation

## Security Groups

The solution uses the following SharePoint security groups:

* **LMS Admins** - Full control of all lists and libraries
* **LMS Trainers** - Manage courses, sessions, and assessments
* **LMS Managers** - View reports and approve requests
* **LMS Learners** - Access course catalog and materials

## SharePoint Lists

### 1. Courses

Primary list for storing course information.

| Column Name   | Type           | Description                | Required |
|--------------|----------------|----------------------------|----------|
| Title        | Single line    | Course title              | Yes      |
| Description  | Multiple lines | Course description        | Yes      |
| Category     | Choice         | Course category           | Yes      |
| Duration     | Number         | Duration in hours         | Yes      |
| Prerequisites| Note           | Required prerequisites    | No       |
| IsPublished  | Boolean        | Publication status        | Yes      |
| Author       | Person         | Course author             | Yes      |

**Choice Values for Category:**
- Technical
- Soft Skills
- Compliance
- Professional Development

### 2. Sessions

Tracks individual course sessions and schedules.

| Column Name         | Type           | Description              | Required |
|--------------------|----------------|--------------------------|----------|
| Title              | Single line    | Session title           | Yes      |
| CourseId           | Lookup         | Reference to Course     | Yes      |
| StartDate          | DateTime       | Session start date/time | Yes      |
| EndDate            | DateTime       | Session end date/time   | Yes      |
| MaxParticipants    | Number         | Capacity limit          | Yes      |
| CurrentParticipants| Number         | Current enrollment count| Yes      |
| Location           | Single line    | Physical location       | No       |
| VirtualMeetingUrl  | URL            | Online meeting link     | No       |
| Trainer            | Person         | Session trainer         | Yes      |

### 3. Enrollments

Manages student enrollments in courses.

| Column Name     | Type           | Description              | Required |
|----------------|----------------|--------------------------|----------|
| CourseId       | Lookup         | Reference to Course     | Yes      |
| SessionId      | Lookup         | Reference to Session    | Yes      |
| StudentEmail   | Single line    | Student identifier      | Yes      |
| Status         | Choice         | Enrollment status       | Yes      |
| EnrollmentDate | DateTime       | Date of enrollment      | Yes      |
| CompletionDate | DateTime       | Date of completion      | No       |
| Progress       | Number         | Progress percentage     | Yes      |

**Choice Values for Status:**
- Enrolled
- Completed
- Withdrawn

### 4. Assessments

Stores course assessments and quizzes.

| Column Name        | Type           | Description              | Required |
|-------------------|----------------|--------------------------|----------|
| Title             | Single line    | Assessment title        | Yes      |
| CourseId          | Lookup         | Reference to Course     | Yes      |
| Description       | Note           | Assessment description  | Yes      |
| TimeLimit         | Number         | Time limit in minutes   | Yes      |
| PassingScore      | Number         | Required score to pass  | Yes      |
| MaxAttempts       | Number         | Maximum attempts allowed| Yes      |
| RandomizeQuestions| Boolean        | Randomize order        | Yes      |

### 5. Questions

Contains assessment questions.

| Column Name    | Type           | Description              | Required |
|---------------|----------------|--------------------------|----------|
| AssessmentId  | Lookup         | Reference to Assessment | Yes      |
| QuestionText  | Note           | Question content        | Yes      |
| QuestionType  | Choice         | Type of question        | Yes      |
| Options       | Note           | Answer options          | No       |
| CorrectAnswer | Single line    | Correct answer          | Yes      |
| Points        | Number         | Question points         | Yes      |
| QuestionOrder | Number         | Display order           | Yes      |

**Choice Values for QuestionType:**
- MultipleChoice
- TrueFalse
- Essay

### 6. Attempts

Records assessment attempts by students.

| Column Name   | Type           | Description              | Required |
|--------------|----------------|--------------------------|----------|
| AssessmentId | Lookup         | Reference to Assessment | Yes      |
| CourseId     | Lookup         | Reference to Course     | Yes      |
| StudentEmail | Single line    | Student identifier      | Yes      |
| Score        | Number         | Attempt score           | Yes      |
| Passed       | Boolean        | Pass/Fail status        | Yes      |
| AttemptDate  | DateTime       | Date of attempt         | Yes      |
| Answers      | Note           | JSON string of answers  | Yes      |

### 7. ApprovalRequests

Manages course publication approvals.

| Column Name    | Type           | Description              | Required |
|---------------|----------------|--------------------------|----------|
| Title         | Single line    | Request title           | Yes      |
| Requestor     | Person         | Person requesting       | Yes      |
| CourseId      | Lookup         | Reference to Course     | Yes      |
| Status        | Choice         | Approval status         | Yes      |
| RequestedDate | DateTime       | Date requested          | Yes      |
| Comments      | Note           | Additional notes        | No       |

**Choice Values for Status:**
- Pending
- Approved
- Rejected

### 8. CertificatesMeta

Tracks issued certificates.

| Column Name       | Type           | Description              | Required |
|------------------|----------------|--------------------------|----------|
| CourseId         | Lookup         | Reference to Course     | Yes      |
| StudentEmail     | Single line    | Student identifier      | Yes      |
| CertificateNumber| Single line    | Unique cert number      | Yes      |
| IssueDate        | DateTime       | Date issued             | Yes      |
| ExpiryDate       | DateTime       | Expiration date         | No       |
| CertificateUrl   | URL            | Certificate file link   | Yes      |

## Document Libraries

### 1. CourseMaterials

Stores course content and materials.

| Column Name  | Type           | Description              | Required |
|-------------|----------------|--------------------------|----------|
| Title       | Single line    | Material title          | Yes      |
| CourseId    | Lookup         | Reference to Course     | Yes      |
| SessionId   | Lookup         | Reference to Session    | No       |
| FileType    | Single line    | MIME type              | Yes      |
| UploadedBy  | Person         | Person who uploaded     | Yes      |

**Folder Structure:**
```
CourseMaterials/
  ├── {CourseId}/
      └── Sessions/
          └── {SessionId}/
```

### 2. Certificates

Stores generated certificates.

| Column Name       | Type           | Description              | Required |
|------------------|----------------|--------------------------|----------|
| Title            | Single line    | Certificate title       | Yes      |
| CourseId         | Lookup         | Reference to Course     | Yes      |
| StudentEmail     | Single line    | Student identifier      | Yes      |
| CertificateNumber| Single line    | Unique cert number      | Yes      |
| IssueDate        | DateTime       | Date issued             | Yes      |
| ExpiryDate       | DateTime       | Expiration date         | No       |

## Notes

1. All lists include system columns (ID, Created, Modified, Created By, Modified By)
2. Lookups are configured to show the Title field of the referenced item
3. Person fields default to the user's email address
4. DateTime fields store both date and time in UTC
5. Number fields for progress and scores use decimal precision where needed
6. Note fields (multiple lines of text) are configured as "Plain text" unless specified

## Security Considerations

1. List permissions are managed through SharePoint groups
2. Document libraries inherit permissions from the parent site
3. Version history is enabled for all lists and libraries
4. Major versions are tracked for all items
5. Content approval is required for course materials
6. Certificates library has restricted access

## Data Relationships

1. Courses ← Sessions (1:Many)
2. Sessions ← Enrollments (1:Many)
3. Courses ← Assessments (1:Many)
4. Assessments ← Questions (1:Many)
5. Assessments ← Attempts (1:Many)
6. Courses ← ApprovalRequests (1:Many)
7. Courses ← CertificatesMeta (1:Many)