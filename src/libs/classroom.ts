import { LibConfig } from "./config.js";
import { LibGithub } from "./github.js";
import { LibUtils } from "./utils.js";

export namespace LibGClassroom {

  export const rosterHeaders: string[] = ["Classroom", "CourseID", "Name", "Surname", "Email", "UserID"];

  // TODO: refactor so instead it gives an array of classroom objects
  /**
   * Creates a list of active classrooms the current user has access to
   * @returns {string[][]} A two-dimensional array; an array of rows containing classroom data. First row is headers. Each row (inner array) will contain) columns: Course name, CourseID
   */
  export function GetClassrooms(): string[][] {
    let classroomValues: string[][] = [["Course name", "CourseID"]];
    let nextPageToken: string = "";

    do {

      // -- GET CLASSROOMS
      const classrooms = Classroom?.Courses?.list(
        {
          courseStates: ["ACTIVE"],
          pageToken: nextPageToken,
          teacherId: "me"
        }
      )

      if (classrooms?.courses == undefined) {
        SpreadsheetApp.getUi().alert("No classrooms found!");
        return [];
      }

      // -- PROCESS CLASSROOMS
      classrooms.courses.forEach(course => {
        classroomValues.push(
          [
            course.name ?? "",
            course.id ?? ""
          ]
        )
      });

    } while (nextPageToken != "");

    return classroomValues;
  }

  // TODO: refactor so instead it gives Student objects?
  /**
   * Creates a roster of students by combining student lists from 1+ Google Classrooms
   * @param {Config} config - The config object to use; will contain info on what classrooms to get rosters from
   * @returns {string[][]} A two-dimensional array; an array of rows containing student data. First row is headers. Each row (inner array) will contain) columns: Classroom (name), Course ID, Name, Surname, Email, UserID.
   */
  export function GetRoster(config: LibConfig.Config): string[][] {
    let rosterValues: string[][] = [rosterHeaders];

    // -- PROCESS CONFIG PAIRS
    config.pairs.forEach(pair => {

      // -- GET STUDENT LIST OF CLASSROOM

      // "1" means second column, where CourseID is stored
      if (rosterValues.some(row => row[1] === pair.courseID)) return; // Skip if course's roster is already processed

      const classroomName = Classroom?.Courses?.get(pair.courseID).name ?? "unnamed classroom";

      let nextPageToken: string = "";

      // -- PROCESS STUDENT LIST

      do { // For each page of results

        // -- GET ROSTER
        const roster = Classroom?.Courses?.Students?.list(pair.courseID,
          { pageToken: nextPageToken }
        );

        if (roster?.students == undefined) {
          SpreadsheetApp.getUi().alert("No roster found");
          return;
        }

        // -- PROCESS ROSTER
        roster.students.forEach(student => {

          // Skip if student already exists in roster
          //  "5" is the column for "UserID"
          if (rosterValues.some(row => row[5] === student.profile?.id)) return;

          rosterValues.push(
            [
              classroomName,
              pair.courseID,
              student.profile?.name?.givenName ?? "",
              student.profile?.name?.familyName ?? "",
              student.profile?.emailAddress ?? "",
              student.profile?.id ?? ""
            ]
          )
        })

        nextPageToken = roster.nextPageToken ?? "";

      } while (nextPageToken != "");
    });

    return rosterValues;
  }

  /**
   * Creates a list of assignments by combining assignment lists from 1+ Google Classrooms
   * @param {Config} config - The config object to use; will contain info on what classrooms to get assignments from
   * @returns {string[][]} A two-dimensional array; an array of rows containing assignment data.
   *   First row is headers. Each row (inner array) will contain) columns: Title, CourseID, CourseworkID
   */
  export function GetAssignments(config: LibConfig.Config): Assignment[] {
    let values: Assignment[] = [];
    // let values: string[][] = [["Title", "CourseID", "CourseworkID"]];

    config.pairs.forEach(pair => {

      // -- GET ASSIGNMENTS
      const assignments = Classroom?.Courses?.CourseWork?.list(pair.courseID);
      if (assignments?.courseWork == undefined) {
        SpreadsheetApp.getUi().alert("No assignments found");
        return;
      }

      // -- PROCESS ASSIGNMENTS
      assignments.courseWork.forEach(assignment => {
        values.push(
          {
            title: assignment.title ?? "",
            courseID: pair.courseID,
            courseworkID: assignment.id ?? ""
          }
        )
      });
    });

    return values;
  }

  /**
   * Creates a list of student submission attachments by combining such attachments from 1+ Google Classroom assignments
   * @param {Config} config - The config object to use; will contain info on what classrooms & assignments to get submissions from
   * @returns {string[][]} A two-dimensional array; an array of rows containing submission attachment data. 
   *   First row is headers. Each row (inner array) will contain) columns: UserID, CourseID, CourseworkID (assignment ID), 
   *   State (turned in, created etc), MIME, Submission URL.
   */
  export function GetStudentSubmissions(config: LibConfig.Config): Submission[] {
    // let submissionValues: string[][] = [["UserID", "CourseID", "CourseworkID", "State", "Type", "MIME", "Submission URL"]];

    const submissions: Submission[] = [];

    config.pairs.forEach(pair => {

      let nextPageToken: string = "";

      do {
        // -- GET SUBMISSIONS
        const gSubmissions = Classroom?.Courses?.CourseWork?.StudentSubmissions?.list(pair.courseID, pair.courseworkID,
          { pageToken: nextPageToken }
        );

        if (gSubmissions?.studentSubmissions == undefined) {
          SpreadsheetApp.getUi().alert("No submissions found");
          return;
        }

        // -- PROCESS SUBMISSIONS
        gSubmissions.studentSubmissions.forEach(submission => {
          if (submission.assignmentSubmission?.attachments == undefined) return;

          // -- PROCESS ATTACHMENTS
          submission.assignmentSubmission?.attachments.forEach(attachment => {

            // Prepare data
            const attachmentUrl = attachment.driveFile?.alternateLink ?? attachment.link?.url ?? attachment.youTubeVideo?.alternateLink ?? "unknown url";
            let attachmentType = GetAttachmentType(attachment)
            let attachmentMimeType = GetFileMimeType(attachment);

            submissions.push({
              userID: submission.userId ?? "",
              courseID: pair.courseID,
              courseworkID: pair.courseID,
              state: submission.state ?? "",
              type: attachmentType,
              mime: attachmentMimeType,
              url: LibGithub.UrlSanitize(attachmentUrl)
            });

            // submissionValues.push([
            //   submission.userId ?? "",
            //   pair.courseID,
            //   pair.courseworkID,
            //   submission.state ?? "",
            //   attachmentType,
            //   attachmentMimeType,
            //   LibGithub.UrlSanitize(attachmentUrl)
            // ])
          });
        });

        nextPageToken = gSubmissions.nextPageToken ?? "";

      } while (nextPageToken != "");

    })

    return submissions;
  }

  /**
   * Get the type of a Google Classroom assignment attachment as a string
   * @param {GoogleAppsScript.Classroom.Schema.Attachment} attachment - The attachment to check
   * @returns {string} - A string describing the attachment's type
   */
  export function GetAttachmentType(attachment: GoogleAppsScript.Classroom.Schema.Attachment): string {

    if (attachment.driveFile != undefined) return "Drive file";
    if (attachment.link != undefined) return "Link";
    if (attachment.youTubeVideo != undefined) return "Youtube video";

    return "Unknown type";
  }

  /**
   * Securely get the Mime type of a Classroom attachment
   * @param {GoogleAppsScript.Classroom.Schema.Attachment} attachment - The attachment to analyze
   * @returns {string} The attachment's mimetype
   */
  export function GetFileMimeType(attachment: GoogleAppsScript.Classroom.Schema.Attachment): string {
    if (attachment.driveFile == undefined
      || attachment.driveFile.id == undefined
    ) return "";

    const file = Drive?.Files?.get(attachment.driveFile.id);
    if (!file?.mimeType) return "";

    return file.mimeType
  }

  /* -----------------------------------------------------------------------------
    INTERFACES
  ------------------------------------------------------------------------------*/
  //#region Interfaces
  export interface Submission {
    userID: string,
    courseID: string,
    courseworkID: string,
    state: string,
    type: string,
    mime: string,
    url: string
  }

  export interface SubmissionColumnSetup {
    userID: LibUtils.ColumnMetadata,
    courseID: LibUtils.ColumnMetadata,
    courseworkID: LibUtils.ColumnMetadata,
    state: LibUtils.ColumnMetadata,
    type: LibUtils.ColumnMetadata,
    mime: LibUtils.ColumnMetadata,
    url: LibUtils.ColumnMetadata,
  }

  export interface Assignment {
    title: string,
    courseID: string,
    courseworkID: string
  }

  export interface AssignmentColumnSetup {
    title: LibUtils.ColumnMetadata
    courseID: LibUtils.ColumnMetadata
    courseworkID: LibUtils.ColumnMetadata
  }

  //#endregion

}