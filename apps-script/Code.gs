/**
 * PFLX Course Submissions: receives student evidence from the PFLX standalone courses
 * (https://thetomorrowteacher.github.io/pflx-courses/) and files it in Google Drive:
 *   PFLX Course Submissions / <Course> / <Student name> / file + submission note
 * and logs one row per submission in "PFLX Course Submissions Log" (Google Sheet in the same folder).
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 */
const ROOT_ID = '1FI_uUj-rTH6IzCdrFJmDJVO0P58q6QgR'; // "PFLX Course Submissions" in ejohnson@asb.ac.th Drive

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const root = DriveApp.getFolderById(ROOT_ID);
    const course = sub_(root, clean_(d.course || 'Course'));
    const student = sub_(course, clean_(d.name || 'Unknown student'));
    let fileUrl = '';
    if (d.file && d.file.data) {
      const blob = Utilities.newBlob(Utilities.base64Decode(d.file.data),
        d.file.type || 'application/octet-stream', stamp_() + ' ' + clean_(d.file.name || 'upload'));
      fileUrl = student.createFile(blob).getUrl();
    }
    student.createFile(stamp_() + ' submission.txt', [
      'Course: ' + (d.course || ''), 'Name: ' + (d.name || ''), 'Link: ' + (d.link || ''),
      'File: ' + fileUrl, '', 'Reflection:', d.reflection || '', '', (d.summary || '')
    ].join('\n'), MimeType.PLAIN_TEXT);
    log_(root, [new Date(), d.course || '', d.name || '', d.link || '', fileUrl, d.reflection || '',
      d.quizBest, d.attempts, (String(d.summary || '').match(/Code: (\S+)/) || [])[1] || '', student.getUrl()]);
    return out_({ ok: true, fileUrl: fileUrl, folderUrl: student.getUrl() });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doGet() { return out_({ ok: true, service: 'pflx-course-submissions' }); }

function sub_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function clean_(s) { return String(s).replace(/[\\/:*?"<>|#%]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 80) || 'untitled'; }
function stamp_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function log_(root, row) {
  const props = PropertiesService.getScriptProperties();
  let ss = null, id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('PFLX Course Submissions Log');
    DriveApp.getFileById(ss.getId()).moveTo(root);
    ss.getSheets()[0].appendRow(['Time', 'Course', 'Name', 'Link', 'File', 'Reflection', 'Quiz best', 'Quiz tries', 'Code', 'Student folder']);
    ss.getSheets()[0].setFrozenRows(1);
    props.setProperty('SHEET_ID', ss.getId());
  }
  ss.getSheets()[0].appendRow(row);
}

/** Run once from the editor to authorize Drive + Sheets access. */
function setup() { log_(DriveApp.getFolderById(ROOT_ID), [new Date(), 'SETUP', 'Teacher test', '', '', 'Setup check', '', '', '', '']); }
