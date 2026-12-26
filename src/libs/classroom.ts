import { LibConfig } from "./config.js";
import { LibGithub } from "./github.js";
import { LibStudents } from "./students.js";
import { LibUtils } from "./utils.js";

export namespace LibGClassroom {

  /**
   * Creates a list of active classrooms the current user has access to
   * @returns {Classroom[]} An array of classroom objects
   */
  export function GetClassrooms(): Classroom[] {
    let classrooms: Classroom[] = [];
    let nextPageToken: string = "";

    do {

      // -- GET CLASSROOMS
      const gClassrooms = Classroom?.Courses?.list(
        {
          courseStates: ["ACTIVE"],
          pageToken: nextPageToken,
          teacherId: "me"
        }
      )

      if (gClassrooms?.courses == undefined) {
        SpreadsheetApp.getUi().alert("No classrooms found!");
        return [];
      }

      // -- PROCESS CLASSROOMS
      gClassrooms.courses.forEach(course => {
        classrooms.push({
          name: course.name ?? "",
          id: course.id ?? ""
        })
      });

    } while (nextPageToken != "");

    return classrooms;
  }

  /**
   * Creates a roster of students by combining student lists from 1+ Google Classrooms
   * @param {Config} config - The config object to use; will contain info on what classrooms to get rosters from
   * @returns {LibStudents.StudentData[]} An array of StudentData objects
   */
  export function GetRoster(config: LibConfig.Config): LibStudents.StudentData[] {
    const roster: LibStudents.StudentData[] = [];

    // -- PROCESS CONFIG PAIRS
    config.pairs.forEach(pair => {

      // -- GET STUDENT LIST OF CLASSROOM
      if (roster.some(student => student.courseId === pair.courseID)) return; // Skip if course's roster is already processed

      const classroomName = Classroom?.Courses?.get(pair.courseID).name ?? "unnamed classroom";

      let nextPageToken: string = "";

      // -- PROCESS STUDENT LIST

      do { // For each page of results

        // -- GET ROSTER
        const gRoster = Classroom?.Courses?.Students?.list(pair.courseID,
          { pageToken: nextPageToken }
        );

        if (gRoster?.students == undefined) {
          SpreadsheetApp.getUi().alert("No roster found");
          return;
        }

        // -- PROCESS ROSTER
        gRoster.students.forEach(gStudent => {

          // Skip if student already exists in roster
          if (roster.some(student => student.id === gStudent.profile?.id)) return;

          roster.push({
            courseName: classroomName,
            courseId: pair.courseID,
            name: gStudent.profile?.name?.givenName ?? "",
            surname: gStudent.profile?.name?.familyName ?? "",
            email: gStudent.profile?.emailAddress ?? "",
            id: gStudent.profile?.id ?? ""
          })
        })

        nextPageToken = gRoster.nextPageToken ?? "";

      } while (nextPageToken != "");
    });

    return roster;
  }

  /**
   * Creates a list of assignments by combining assignment lists from 1+ Google Classrooms
   * @param {Config} config - The config object to use; will contain info on what classrooms to get assignments from
   * @returns {Assignment[]} An array of Assignment objects
   */
  export function GetAssignments(config: LibConfig.Config): Assignment[] {
    let values: Assignment[] = [];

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
   * @returns {Submission[]} An array Submission objects
   */
  export function GetStudentSubmissions(config: LibConfig.Config): Submission[] {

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

  export interface Classroom {
    name: string,
    id: string
  }

  export interface ClassroomColumnSetup {
    name: LibUtils.ColumnMetadata,
    id: LibUtils.ColumnMetadata,
  }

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

  export interface SubmissionFilterProfile {
    name: string,
    mimeFilter: RegExp | null,
    typeFilter: RegExp | null,
    urlFilter: RegExp | null
  }



  //#endregion

  /* -----------------------------------------------------------------------------
  INTERFACES
  ------------------------------------------------------------------------------*/
  //#region Interfaces

  /**
   * Matches anything
   */
  export const FilterProfileNothing: LibGClassroom.SubmissionFilterProfile = {
    name: "all",
    mimeFilter: null,
    typeFilter: null,
    urlFilter: null
  }

  /**
   * Matches submissions with URLs pointing to github
   */
  export const FilterProfileGithub: LibGClassroom.SubmissionFilterProfile = {
    name: "git",
    mimeFilter: null,
    typeFilter: null,
    urlFilter: /github\.com/
  }

  /**
   * Matches submissions with a MIME type of 'video'
   */
  export const FilterProfileVideo: LibGClassroom.SubmissionFilterProfile = {
    name: "video",
    mimeFilter: /video/,
    typeFilter: null,
    urlFilter: null
  }

  /**
   * Matches submissions with a MIME type of 'image'
   */
  export const FilterProfileImage: LibGClassroom.SubmissionFilterProfile = {
    name: "image",
    mimeFilter: /image/,
    typeFilter: null,
    urlFilter: null
  }

  //#endregion

}