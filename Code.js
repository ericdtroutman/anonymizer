/**
 * STUDENT WORK ANONYMIZER  (Google Apps Script, bound to a Google Sheet)
 * ---------------------------------------------------------------------
 * Takes the zip from Canvas "Download Submissions", gives every student a
 * random code (S-4821), removes names, emails and Canvas IDs from INSIDE each
 * file, and saves clean PDFs named by code. The code-to-name key stays in
 * this Sheet and never leaves your Google account.
 *
 * Handles: Word, PowerPoint, Excel, PDF, Google Docs/Slides/Sheets (incl.
 * shortcuts and .gslides/.gdoc files), Canvas text entries and Google-link
 * submissions, and zips inside the Canvas zip. Pictures (a Canva deck saved
 * as 1.png, 2.png...) are combined into ONE PDF per student, in slide order.
 * Flags anything it can't clean (video, Apple files, Canva links, pictures)
 * so you can check it by eye.
 *
 * Version 2 (2026-10-29): student zips of pictures, .gslides/.gdoc files,
 * whole-assignment counts in the Done box, wider Log code column.
 * Version 3 (2026-10-29): PDFs keep their original look. Each page is checked
 * for a name; only pages with a name are swapped for a plain version with the
 * code. Uses the free pdf-lib add-on (loaded from cdnjs), so Google asks once
 * for permission to "connect to an external service".
 * Version 4 (2026-10-29): late work. Process the Inbox asks which assignment
 * the files are for and lists earlier ones by number. Late files keep the
 * student's original code and go in an "Added <date> (send these)" folder
 * inside that assignment's folder. New assignment names no longer get a date.
 * Version 5 (2026-10-29): Canvas connection (pull submissions, send grades and
 * comments, update roster) using your own Canvas token; auto-run every 10
 * minutes; Claude writes grades into a separate codes-only Sheet and
 * "Bring in Claude's grades" copies them into Results; "Finish an assignment"
 * permanently deletes that assignment's files and rows. Originals are now kept
 * in a folder per assignment.
 * Version 6 (2026-10-29): fixes "Canvas said the token is not valid (401)" in
 * Pull submissions. Canvas hands file downloads to a separate file server, and
 * version 5 sent your Canvas token there too, which that server rejects. Now
 * the token only goes to Canvas itself. Also: a file that won't download is
 * skipped (and tried again next pull) instead of stopping the whole pull, and
 * students already pulled are always recorded, even if the pull stops early.
 * Version 7 (2026-10-29): the "Claude Grades (codes only)" Sheet can live in
 * the top Student Work Anonymizer folder OR inside "2 Ready for Claude" (where
 * Claude can reach it). Bring in Claude's grades and Send grades look in both.
 * Version 8 (2026-10-29): dropdowns instead of typing a number. Pull
 * submissions, Send grades, Process the Inbox (loose files), Make an Inbox
 * folder and Finish an assignment open a small window with a list to pick
 * from. For Pull and Send the list also shows the other assignments in your
 * Canvas courses, so you no longer have to paste a link the first time.
 * Pasting a link or typing a new name still works.
 * Version 9 (2026-11-02): Send grades never lowers a grade. Before sending,
 * it checks what Canvas already has for each student. A grade only goes to
 * Canvas when the student has no grade yet or the new score is higher. Equal
 * or higher grades already in Canvas (and excused students) are left alone,
 * with no new comment, and marked "Kept Canvas grade" on the Results tab.
 * Version 10 (2026-11-03): a Review window (4. Review what Rowan was not
 *  sure about): each answer Rowan flagged, with the student's page. Click Full
 *  credit, Rowan's points or No credit (or type points); the total updates in
 *  the Claude Grades Sheet. Send grades warns if anything is still waiting.
 * Version 11 (2026-11-03): paper tests WITHOUT cover sheets (they replace the
 *  version 10 cover sheets). Scan the whole class into the test's scan folder.
 *  The tool splits it into pages and reads them. Then Paper tests > Match
 *  names and remove them walks you through it: check where each test starts,
 *  drag a line under the name area at the top, and pick whose test each one
 *  is (the tool fills in the names it could read). The name area is painted
 *  white and the page saved as a flat picture, so the name is really gone.
 *  A test where a name still shows up is held back, NOT sent to Claude.
 * Version 38 (2026-12-17): after Set up a test, the home page refreshes right away, so the new test's card
 *  shows even if you close the "is set up" box without clicking OK.
 * Version 37 (2026-12-17): the PDF report also breaks down by class.
 *  - When one scan holds tests from more than one class (sections of the same Canvas course), the report
 *    shows both classes together first, then a short page for each class: score summary, results by
 *    standard and what to reteach. Which class a test belongs to comes from Canvas, once the test is matched
 *    to a student. Still class totals only: no names, no codes.
 * Version 36 (2026-12-17): a test report by standard, as a PDF.
 *  - Each question can carry its NYS science standard (HS-ESS1-4 and so on). Rowan tags them while grading;
 *    you can type or change any of them in the points table (Answer key and notes). Yours always win.
 *  - Class report > Download PDF report: score summary (average, middle, high, low, how many at mastery,
 *    meeting and below, a score chart), results by standard, what to reteach first, and every question
 *    (class percent, right / part / wrong, most common wrong answers). Class totals only: no names, no codes.
 *    Meeting = 65% and mastery = 85%, the NYS Regents cut points.
 * Version 35 (2026-12-17): set up a test before you scan.
 *  - A "Set up a test" button on the home page: pick the test from Canvas, then add the answer key, a blank
 *    copy of the test, the points for each question and your notes. The test gets its card right away, with
 *    "Upload the class scan" ready for when the tests are scanned. Change any of it later from the card.
 *  - The home page's "Paper test or quiz" button is now called "Upload a class scan".
 * Version 34 (2026-12-17): points for each question.
 *  - The answer key window (and the upload window) has a points table: type how many questions, then the
 *    points each one is worth (all 1 to start; "Set all" fills them at once). The total shows as you type.
 *    It is saved as "Points - <test>.txt" next to the key, goes in the zip for Rowan, and wins over any
 *    points written in the key or on the test.
 * Version 33 (2026-12-17): paper tests in fewer steps. Blank first, match later.
 *  - Upload the class scan (a PDF) from the app. Your browser opens it right there, splits it into tests
 *    (you type how many pages each test has), and covers the name area on every test. One screen to check
 *    the split and the name line, then one click. The scan with names is never saved to Drive.
 *  - Every test gets a code at once and goes to "2 Ready for Claude", so Rowan can grade right away.
 *  - Match names any time before you send grades: one window shows the name strip from each test (only in
 *    your school account) with the tool's guesses filled in. Each grade stays with its test.
 *  - Send to Canvas warns you if a graded test is not matched to a student yet.
 *  - Phone pictures, or a scan that doesn't split evenly, still go the step-by-step way.
 *  - Fixed: the card's status chip (Needs you, Waiting for Rowan...) was not showing.
 * Version 32 (2026-12-09): paper tests are back, with less work for you.
 *  - Download for Rowan: one button on a test's card makes a zip of the coded tests (plus the answer key,
 *    notes and blank test) in your browser and saves it to your computer. Drag it into your Rowan chat and say
 *    "grade." Big classes come as two zips so each fits in the chat.
 *  - Match names asks less: when the stack splits evenly, the window skips "where tests start", and it
 *    remembers your name line from last time, so it opens on "Who is it". Tests whose name the tool read are
 *    filled in and listed below the ones that need you.
 *  - After you upload the class scan, a "Match names now" button takes you straight there.
 *  - Class report: each graded test's card shows which questions the class missed most, the most common wrong
 *    answer on each, and who scored lowest (names show only to you).
 * Version 31 (2026-12-07): a missing folder no longer stops everything.
 *  - The _temp folder (scratch space inside "3 Processed originals") had gone missing, and every button
 *    said "Folders not found. Run Anonymizer > Set up first." Now, if _temp is missing or in the Trash, the
 *    tool makes a new one by itself and carries on. Nothing was ever kept in it.
 *  - If one of the other folders can't be opened, the message names that folder and says why (in the Trash,
 *    deleted, or out of reach), instead of the same message for everything.
 * Version 30 (2026-11-12): a full review. Safer, and it looks and works like one tool.
 *  - Really gone: a page you didn't box used to be copied whole and then have its links and comments
 *    unhooked. Unhooked was not gone: a comment's author name, a link's address and (through a link to another
 *    page) that page's words were still stored in the clean file where no reader shows them. Now each page is
 *    stripped to what draws it BEFORE it is copied, and the new file is swept for anything no page uses.
 *  - Photos lose their hidden info (place, time, camera, owner). The picture is untouched.
 *  - A page with typed-in comments or filled-in form boxes is saved as a picture, exactly as you saw it in
 *    Check names. (Before, those answers were silently left out of the copy Rowan got.)
 *  - A cleaned page is drawn again and compared when anything was taken off it; if it doesn't look the same,
 *    it is saved as a picture instead.
 *  - Settings > Privacy check: who can open each folder, whether Canvas works, leftovers, and a button to
 *    re-clean coded files saved by older versions.
 *  - The PDF add-ons are pinned to their exact contents, and pdf.js is told not to run code from a PDF
 *    (CVE-2024-4367).
 *  - Canvas: when Canvas says "slow down" the tool waits and tries again instead of failing.
 *  - The app: an "Up next" list of what needs you, clearer cards, Settings in sections, Esc closes a window,
 *    older runs tucked away, one name for each button everywhere ("Get files ready", "Check names").
 * Version 29 (2026-11-12): faster.
 *  - Check names: "Checked, next student" moves on right away and saves in
 *    the background (a save that doesn't go through puts that student back
 *    on the not-checked list and says so at the top). Each save is quicker.
 *  - Commit all checked: every file is planned in one step and finished in
 *    groups, so several really do save at the same time.
 *  - Get projects from Canvas: when new work comes in, it goes straight on to
 *    getting the files ready, and the result has a "Check names now" button.
 *  - Send to Canvas: what Canvas has is read once (not again after you say
 *    Yes), and grades go 10 at a time. Bring in Rowan's grades writes once.
 *  - The home page reads each Sheet in one request (with the old way as a
 *    backup) and skips the paper test tabs.
 *  - Finish deletes rows in blocks instead of one at a time, and puts the
 *    Results tab's name formulas back if they were deleted.
 *  - Temporary copies made while turning files into PDFs (they have names in
 *    them) are deleted for good right away, not left in the Trash 30 days.
 *  - Committed and covered PDFs no longer carry the code in their hidden file
 *    info, so moving a file to another student can't leave the old code in it.
 *  - A hidden "Timing" tab notes how long each button took (seconds only).
 * Version 28 (2026-11-09): you box the names yourself. The tool no longer
 *  tries to find and swap names inside each file (slow, and it missed some).
 *  Cleaning now just turns each submission into a PDF named by its code and
 *  keeps it PRIVATE in "3 Processed originals/<assignment>/Check names". The
 *  card's "Check names" button shows every student's pages: the tool draws a
 *  suggested box wherever it finds a class-list name in the typed words; you
 *  fix those, box anything it missed (pictures, faces, handwriting) and press
 *  Checked. Boxes save as you go. "Commit all checked" then paints out every
 *  box (those pages become flat pictures; the others stay as they are, minus
 *  links, comments and file info) and saves the clean files to "2 Ready for
 *  Claude", right from your browser. If a class-list name still shows in the
 *  typed words, that student is held back and nothing is sent.
 *  Switch: NAME_BOXES below (false puts back the version 27 name swapping).
 * Version 27 (2026-11-04): projects and assignments only. Paper tests and
 *  quizzes are turned off (you grade those by hand). The app no longer shows
 *  the Paper test tile, scan uploads, Match names, answer keys, held tests or
 *  the curve button; auto-run and Clean leave any "(scans)" folder alone; the
 *  Paper tests menu items just say they're off. Projects, Canvas, Review,
 *  See the work and Send work exactly as before. Grades already in the
 *  Sheet for a test (like the Unit 2 Test) can still be sent or finished.
 *  Switch: PAPER_TESTS_OFF below.
 * Version 26 (2026-11-04): square root curve for tests. Each test's card has
 *  "Square root curve". Every score becomes total x the square root of
 *  (raw / total): 6.5/16 becomes 10.2/16, 12/16 becomes 13.9/16, 16/16 stays
 *  16/16. Nobody goes down and order stays the same. The raw score is kept on
 *  the Claude Grades Sheet (column F) and the feedback shows both ("Raw
 *  6.5/16, curved to 10.2/16."). Review choices and mark changes still work:
 *  they change the raw score and the curve follows. "Undo the curve" puts
 *  the raw scores back. Typing a new score yourself takes that student off
 *  the curve.
 *  Also: when a Review choice or a mark you click changes a score, the
 *  feedback's "6.5/16." and the question-by-question breakdown now change
 *  with it (before, the comment kept Rowan's first number). After you click
 *  a mark, the app tells you if that test still has a question waiting.
 * Version 25 (2026-11-04): much faster See the work and Match names.
 *  Your browser now downloads the files straight from your Drive, several at
 *  a time (before, each one went through the script one by one, turned into
 *  text). Removing names saves several tests at once and builds their coded
 *  PDFs side by side instead of one after another.
 * Version 24 (2026-11-04): your classes. Settings > Your classes lists every
 *  Canvas course you teach in; tick the ones you use. Only ticked classes show
 *  in the assignment lists (Pull, Send, Paper test), and Update roster adds
 *  the students from every ticked class (how a second class, like Earth
 *  Science, gets on the class list).
 * Version 23 (2026-11-04): notes for Rowan on tests. The Answer key window
 *  (and the Paper test upload) now has "Notes for Rowan" (how you want it
 *  graded: lenient, points per part, follow-through credit, other answers to
 *  accept) and an optional blank copy of the test. Notes are saved as
 *  "Grading notes - <test>.txt" and the blank as "Blank test - <test>" next
 *  to the key in "2 Ready for Claude/<test>". Rowan reads them before grading;
 *  your notes win over the key. Change them any time and ask Rowan to regrade.
 * Version 22 (2026-11-04): cover a name the tool missed. In See the work,
 *  "Cover a name or face" lets you drag a box over anything on any page
 *  (a name in a picture, a face, a signature). Save paints those spots white
 *  and saves each of those pages as a flat picture, so it's really gone; the
 *  other pages stay as they were. Big files (over 15 MB) now open in See the
 *  work too, so they can be covered.
 * Version 21 (2026-11-04): fixing a match. In See the work, every file has
 *  "Wrong student?": pick the right student and the file moves to them (its
 *  grade, review and marks go with it when nothing else is under that code).
 *  The student list always shows everyone, with a button to update the class
 *  list from Canvas when someone is missing. Matching no longer leaves the
 *  page stuck on Loading. Pull updates the class list from Canvas first, so
 *  new students' work matches by itself.
 * Version 20 (2026-11-04): one slow file can't block the Inbox any more.
 *  Google stops any run after 6 minutes. Before, a file too big to clean in
 *  that time stayed in the Inbox and every Clean started over on it. Now each
 *  file's tries are counted: on the 3rd try a PDF is rebuilt from its text
 *  in one step (faster), and a file that still stops Google is set aside in
 *  Processed originals and flagged "No file made", so the rest get cleaned.
 *  The app also waits up to 6 minutes for an answer and says plainly when
 *  Google stopped a run.
 * Version 19 (2026-11-04): runs from the starter. Code.gs in Apps Script is
 *  now a small starter you paste once (Rowan's copy page). It builds the
 *  Anonymizer menu and keeps this code in a file in your school Drive
 *  ("Student Work Anonymizer/Tool code (do not edit)"). Install puts a new
 *  version in that file; Anonymizer > Undo the last update puts the old one
 *  back. The menu, Install and Undo live in the starter, so they work even if
 *  an update has a problem. (Google doesn't let school accounts use the Apps
 *  Script API that version 17 used.)
 * Version 18 (2026-11-04): the app shows which version you have (next to
 *  the title). The first update installed with the Install button.
 * Version 17 (2026-11-04): faster, and the tool updates itself.
 *  - The app opens right away with what it showed last time, then fills in
 *    the newest numbers. Refresh reads your folders in a few big requests
 *    instead of one folder at a time, and opens each Sheet once.
 *  - See the work loads the next student while you look at this one, and
 *    keeps the ones you've seen, so flipping back and forth is quick.
 *  - Your Canvas assignment list is remembered for 10 minutes.
 *  - Updates: when Rowan makes a new version, the app shows "Update ready"
 *    with an Install button. Install saves a copy of the current code in
 *    Apps Script's Project history (so it can be undone) and puts the new
 *    code in place. No more copying and pasting. Needs a one-time setup: the
 *    Apps Script API switched on, and the manifest from Rowan's copy page.
 * Version 16 (2026-11-04): Send to Canvas always works. The Send step on
 *  each card (and a "Send to Canvas again" button) can be clicked even after
 *  everything was sent. The tool then checks Canvas and re-sends only the
 *  grades Canvas is missing (or has lower), with the feedback comment if
 *  Canvas doesn't have it yet. Canvas grades are still never lowered. Send
 *  and Pull also say how many students turned in work in Canvas that has no
 *  grade from Rowan, and Pull no longer marks a student as pulled when there
 *  was nothing it could download (Google Assignments, recordings, tool links).
 *  See the work shows each student's name (with the code beside it), sorted
 *  by name. The names come from the Key tab and only show in your app.
 * Version 15 (2026-11-03): everything in the app. Each card has See the work:
 *  flip through every student's coded file in the app, with the score and
 *  feedback beside it (change them right there), Rowan's review items, and
 *  anything the tool flagged (Looks fine) or couldn't match (Who is it?). Tests
 *  show Rowan's red-pen marks (checks, X's, points, short notes, the score).
 *  Click a test's check, X or points to change it (full credit, no credit, or
 *  points); the score moves with it. Settings has the class list (nicknames).
 * Version 14 (2026-11-03): no Sheet or folders needed for paper tests. In the
 *  app: upload the class scan, add the answer key (upload a file or type the
 *  answers), and see held tests with a button to send one to Rowan once you've
 *  checked it has no name. An answer key no longer makes the first scan look
 *  like late work.
 * Version 13 (2026-11-03): web app fixes. Coded work is counted by student
 *  (a second file from the same student no longer looks like one more to
 *  grade). Steps after the one you're on no longer show green. An old run
 *  with nothing left in the folders says so and offers Finish to clear it.
 * Version 12 (2026-11-03): a web app. The same tool as one page with its own
 *  link (Anonymizer > Open the app shows how to get it). Each assignment has a
 *  card with where it stands and the next button to press; Review and Match
 *  names open inside the page; Canvas, roster and auto-run are in Settings.
 *  The Sheet menu still works exactly as before.
 *
 * STUDENT DATA (NY Ed Law 2-d): names, IDs and original work only move between
 * Canvas and this school Google account. Claude only ever sees the coded PDFs
 * in "2 Ready for Claude" and the codes-only grades Sheet (including its
 * Review tab). Scans and their single pages have names, so they stay in the
 * PRIVATE folder.
 *
 * ONE-TIME SETUP
 *  1. Use your SCHOOL Google account. New Google Sheet -> name it
 *     "Student Work Anonymizer".
 *  2. Extensions > Apps Script. Delete what's there, paste this whole file, Save.
 *  3. In Apps Script, left side: Services (+) > Drive API > Add.
 *  4. Reload the Sheet. Menu "Anonymizer" > "1. Set up (run once)".
 *     Approve the permissions (Google says "unverified" because you wrote
 *     it: Advanced > Go to Student Work Anonymizer).
 *  5. Roster tab: in Canvas, Grades > Export > CSV. Copy the "Student" and
 *     "ID" columns into Roster columns A and B. (Optional: "SIS Login ID"
 *     into column E if it's their school email.)
 *
 * EACH PROJECT
 *  1. Canvas assignment > Download Submissions. Drag the zip into the
 *     "1 Inbox" folder (Anonymizer > Open the folders).
 *     For Google Docs/Slides submitted as links, you can also drop a
 *     shortcut or copy of the file into the Inbox.
 *  2. Anonymizer > "2. Process the Inbox". Name the assignment.
 *     Big batches stop around 5 minutes: just run it again to continue.
 *  3. Open "2 Ready for Claude/<assignment>". Skim anything the Log tab
 *     flags, then download that folder and give it to Claude with the rubric.
 *  4. Paste Claude's Code | Score | Feedback table into the Results tab
 *     at A2. Student names fill in automatically.
 *
 * EACH PAPER TEST OR QUIZ (version 11)
 *  1. Anonymizer > Paper tests > Make a scan folder for a test. Pick the test.
 *  2. Scan the class stack (one PDF is fine) into that folder.
 *  3. Auto-run (or Process the Inbox) reads the pages.
 *  4. Anonymizer > Paper tests > Match names and remove them. Follow the steps.
 *  5. Ask Claude to grade, then Anonymizer > 4. Review, then Send grades.
 */

const APP = 'Anonymizer';
const APP_VERSION = 38;
const NAME_BOXES = true;       // Version 28: you box names in Check names; the tool doesn't swap them
const PAPER_TESTS_OFF = false;  // Version 27 turned paper tests off; version 32 turns them back on (true hides them again)   // Version 17: the app compares this with the newest version from Rowan
const TAB_ROSTER = 'Roster';
const TAB_KEY = 'Key';
const TAB_RESULTS = 'Results';
const TAB_LOG = 'Log';
const TIME_LIMIT_MS = 4 * 60 * 1000;      // stop starting new files after 4 minutes
const HARD_STOP_MS = 5.2 * 60 * 1000;     // stop mid-PDF after 5.2 minutes (Google's limit is 6)
const OUT_OF_TIME = 'OUT_OF_TIME';
const PDFLIB_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js';

const DOC_EXT = ['docx', 'doc', 'odt', 'rtf', 'txt'];
const SLIDE_EXT = ['pptx', 'ppt', 'odp'];
const SHEET_EXT = ['xlsx', 'xls', 'ods', 'csv'];
const IMG_EXT = ['jpg', 'jpeg', 'png', 'gif', 'bmp'];

const MIME_BY_EXT = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  odt: 'application/vnd.oasis.opendocument.text',
  rtf: 'application/rtf',
  txt: 'text/plain',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  odp: 'application/vnd.oasis.opendocument.presentation',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  csv: 'text/csv',
  pdf: 'application/pdf',
  html: 'text/html',
  htm: 'text/html',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  bmp: 'image/bmp',
  heic: 'image/heic',
  webp: 'image/webp',
  mp4: 'video/mp4',
  mov: 'video/quicktime',
  zip: 'application/zip'
};

/* ============================== MENU ============================== */
/* Version 19: the Anonymizer menu (onOpen) is built by the starter in Code.gs. */

/* ============================== SETUP ============================= */

function setup() {
  const ss = ss_();
  const ui = SpreadsheetApp.getUi();

  if (typeof Drive === 'undefined') {
    ui.alert('One more step first',
      'In Extensions > Apps Script, click Services (+) on the left, choose "Drive API", click Add, then run Set up again.',
      ui.ButtonSet.OK);
    return;
  }

  const roster = ensureSheet_(TAB_ROSTER, ['Student (Last, First)', 'Canvas ID',
    'Other names to hide (comma-separated nicknames)', 'Full name only? (Y)', 'Email (optional)']);
  roster.getRange('B:B').setNumberFormat('@');
  roster.getRange('A1').setNote('Paste the "Student" column from the Canvas gradebook export here. ' +
    'Column D: put Y for a student whose first or last name is also a common word (Moon, Star, Will, Hope) ' +
    'so only their full name gets hidden.');

  const key = ensureSheet_(TAB_KEY, ['Assignment', 'Code', 'Student', 'Canvas ID', 'Files', 'Notes']);
  key.getRange('D:D').setNumberFormat('@');
  key.getRange('A1').setNote('PRIVATE. This is the only place codes connect to names. Never share this Sheet.');

  const res = ensureSheet_(TAB_RESULTS, ['Code', 'Score', 'Feedback', 'Student', 'Canvas ID', 'Sent to Canvas', 'sent copy (do not edit)']);
  res.getRange('D2').setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,Key!B:D,2,FALSE),"code not found")))');
  res.getRange('E2').setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,Key!B:D,3,FALSE),"")))');
  res.getRange('A1').setNote('Filled by Anonymizer > Bring in Claude\'s grades (or paste Claude\'s Code | Score | Feedback table under the last row).');

  ensureSheet_(TAB_LOG, ['Time', 'Assignment', 'Code', 'Result', 'Note']);

  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);

  const props = PropertiesService.getDocumentProperties();
  let root;
  try { root = DriveApp.getFolderById(props.getProperty('ROOT')); } catch (e) { root = null; }
  if (!root) {
    root = DriveApp.createFolder('Student Work Anonymizer');
    props.setProperties({
      ROOT: root.getId(),
      INBOX: root.createFolder('1 Inbox - drop the Canvas zip here').getId(),
      READY: root.createFolder('2 Ready for Claude').getId(),
      DONE: root.createFolder('3 Processed originals (PRIVATE)').getId()
    });
    const done = DriveApp.getFolderById(props.getProperty('DONE'));
    props.setProperty('TEMP', done.createFolder('_temp').getId());
    try { DriveApp.getFileById(ss.getId()).moveTo(root); } catch (e) { /* fine if it can't move */ }
  }

  ss.setActiveSheet(roster);
  ui.alert('Set up done',
    'Next: paste your class roster into the Roster tab (Canvas Grades > Export > CSV, then copy the "Student" and "ID" columns).\n\n' +
    'Then drop a Canvas submissions zip into the "1 Inbox" folder and run Anonymizer > Process the Inbox.',
    ui.ButtonSet.OK);
}

function showFolders() {
  const f = folders_();
  const link = (folder, label) => '<p><a target="_blank" href="' + folder.getUrl() + '">' + label + '</a></p>';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;font-size:14px">' +
    link(f.inbox, '1 Inbox: drop the Canvas zip here') +
    link(f.ready, '2 Ready for Claude: clean, coded PDFs') +
    link(f.done, '3 Processed originals (PRIVATE, has names)') +
    '</div>').setWidth(380).setHeight(160);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Anonymizer folders');
}

function cancelRun() {
  PropertiesService.getDocumentProperties().deleteProperty('ACTIVE_RUN');
  PropertiesService.getDocumentProperties().deleteProperty('ACTIVE_RUN_FOLDER');
  SpreadsheetApp.getUi().alert('Cleared. The next "Process the Inbox" will ask for a new assignment name.');
}

/* ============================ MAIN RUN ============================ */
/*
 * Two ways files come in:
 *  - Loose files dropped straight into "1 Inbox": you're asked which assignment.
 *  - Files inside an assignment folder in the Inbox ("1 Inbox/Apollo 13 Project"),
 *    which is where "Pull submissions from Canvas" puts them. No question asked:
 *    the folder name is the assignment. Auto-run handles these on its own.
 */

async function processInbox() {
  const start = Date.now();
  const ui = SpreadsheetApp.getUi();
  const f = folders_();
  const roster = readRoster_();
  if (!roster.length) {
    ui.alert('The Roster tab is empty. Use Anonymizer > Canvas > Update roster from Canvas, or paste your class list (see the note on cell A1).');
    return;
  }
  const props = PropertiesService.getDocumentProperties();
  const results = [];

  // A) Loose files in the Inbox
  let run = props.getProperty('ACTIVE_RUN');
  if (hasFiles_(f.inbox) || run) {
    if (!run) {
      // Ask with a dropdown. Picking one sets ACTIVE_RUN and runs this again (see pickerChose).
      showNamePicker_('loose', 'Which assignment are these files for?',
        'There are loose files in the Inbox. Pick the assignment they belong to (late work goes with the earlier one).', true);
      return;
    }
    const r = await processBatch_(run, f.inbox, f, roster, start);
    results.push(r);
    if (r.timedOut) return notDoneAlert_(ui, r);
    props.deleteProperty('ACTIVE_RUN');
  }

  // B) Assignment folders inside the Inbox (from Canvas, or ones you made)
  const subs = assignmentInboxes_(f.inbox);
  for (let i = 0; i < subs.length; i++) {
    const r = await batchFor_(subs[i], f, roster, start);
    results.push(r);
    if (r.timedOut) return notDoneAlert_(ui, r);
  }

  // C) Paper tests saved in the Match window: make their coded PDFs (version 11)
  const built = await buildScanPlans_(f, start);
  if (built.done) results.push({ text: built.text });

  if (!results.length) {
    ui.alert('Nothing to process. The Inbox is empty.\n\nUse Anonymizer > Canvas > Pull submissions, or drop files into the Inbox.');
    return;
  }
  ui.alert('Done', results.map(doneLine_).join('\n\n') +
    '\n\nSkim the PDFs before Claude grades them. The tool catches names in text, but not in pictures, handwriting or video.',
    ui.ButtonSet.OK);
}

/** Runs on a timer when auto-run is on. No pop-ups; results go to the Log tab. */
async function autoProcess() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return;           // a run is already going
  try {
    const start = Date.now();
    const f = folders_();
    const roster = readRoster_();
    if (!roster.length) return;
    const subs = assignmentInboxes_(f.inbox);
    for (let i = 0; i < subs.length; i++) {
      const r = await batchFor_(subs[i], f, roster, start);
      if (r.timedOut) break;
      if (r.finished && r.scansRead === undefined) log_(r.run, '-', 'Auto-run finished', doneLine_(r));
    }
    if (Date.now() - start < TIME_LIMIT_MS) {
      const built = await buildScanPlans_(f, start);
      if (built.done) log_('-', '-', 'Auto-run finished', built.text);
    }
  } finally {
    lock.releaseLock();
  }
}

/** An Inbox folder named "<test> (scans)" holds scanned paper tests; any other folder is regular work. */
async function batchFor_(folder, f, roster, start) {
  const name = folder.getName();
  if (isScanFolder_(name)) return await processScanBatch_(runFromScanFolder_(name), folder, f, roster, start);
  return await processBatch_(name, folder, f, roster, start);
}

function notDoneAlert_(ui, r) {
  ui.alert('Not done yet',
    'Google limits how long a script can run. ' + (r.progress || (r.made + ' file(s) finished so far')) + ' for ' + r.run + '.\n\n' +
    'Run Anonymizer > Process the Inbox again to keep going' + (autoRunIsOn_() ? ', or just wait: auto-run will pick it up.' : '.'),
    ui.ButtonSet.OK);
}

function doneLine_(r) {
  if (r.text) return r.text;
  if (r.scansRead !== undefined) return r.run + ': ' + r.progress + ' from the scans. Next: Match names (the button on the test\'s card in the app, or Anonymizer > Paper tests > Match names and remove them).';
  if (NAME_BOXES) return r.run + ': ' + r.made + ' file(s) ready for you to check for names. Click "Check names" on its card. Nothing goes to Rowan until you commit it.' +
    (r.flagged ? ' ' + r.flagged + ' have a note for you (you will see it in Check names, or on the Log tab if no file was made).' : '');
  return r.run + ': ' + r.made + ' clean file(s) in "2 Ready for Claude/' + r.run +
    (r.added ? '/' + r.outName + '" (late or extra work; same codes as before)' : '"') +
    (r.flagged ? '. ' + r.flagged + ' need a quick look (see the Log tab).' : '.') +
    '';
}

/* ===================== ASSIGNMENT PICKER (dropdown) ================ */
/*
 * Version 8. Google's plain pop-up boxes can only take typed text, so the
 * tool opens a small window with a dropdown instead. When you click the
 * button, the window calls pickerChose(action, value), which does the job.
 * Only assignment names are in the list (no student information).
 */

const PICKER_ACTIONS = {
  pull:   { button: 'Pull submissions', working: 'Pulling from Canvas. This can take a few minutes...' },
  send:   { button: 'Send grades', working: 'Getting the grades ready...' },
  loose:  { button: 'Clean these files', working: 'Cleaning the files. This can take a few minutes...' },
  inbox:  { button: 'Make the folder', working: 'Making the folder...' },
  finish: { button: 'Next', working: 'One moment...' },
  // Version 10. This returns a message with links for the window to show (fn = the function the window calls).
  scans:  { button: 'Make the folder', working: 'One moment...', fn: 'paperTestChose' }
};

/** Dropdown of assignment names already on the Key tab (newest first), plus an optional box for a new name. */
function showNamePicker_(action, title, intro, allowNew) {
  const options = pastAssignments_().map(a => ({ group: 'Assignments you have used', label: a, value: 'name:' + a }));
  if (!options.length && !allowNew) {
    SpreadsheetApp.getUi().alert('There are no assignments on the Key tab yet.');
    return;
  }
  showPicker_(action, title, intro, options,
    allowNew ? { label: 'Or type a NEW assignment name:', placeholder: 'for example: Hidden Figures Project' } : null);
}

/** Dropdown of Canvas assignments: the saved ones first, then the rest of your current Canvas courses. */
function showCanvasPicker_(action, title, intro) {
  canvasSettings_();   // stops here with a clear message if Canvas is not connected
  showPicker_(action, title, intro, canvasPickerOptions_(),
    { label: 'Not in the list? Paste the assignment link from Canvas:', placeholder: 'https://.../courses/123/assignments/456' });
}

/** The saved Canvas assignments, then the rest of your current Canvas courses: [{group, label, value}]. Version 12: shared with the web app. */
function canvasPickerOptions_() {
  const sh = ensureSheet_(TAB_CANVAS, ['Assignment', 'Canvas link', 'Course ID', 'Assignment ID', 'Last pulled']);
  const rows = sh.getDataRange().getValues().slice(1).filter(r => r[0] && r[3] !== '');
  const options = rows.map(r => ({ group: 'Saved (used before)', label: String(r[0]), value: 'saved:' + String(r[3]) }));
  const savedIds = {};
  rows.forEach(r => { savedIds[String(r[3])] = true; });
  canvasCourseAssignments_(rows.map(r => String(r[2]))).forEach(c => {
    c.assignments.forEach(a => {
      if (savedIds[String(a.id)]) return;
      options.push({ group: 'In Canvas: ' + c.name, label: String(a.name), value: 'canvas:' + c.id + ':' + a.id });
    });
  });
  return options;
}

/* ---------- version 24: which Canvas classes are yours ---------- */
/** The class ids you ticked in Settings > Your classes, or null if you haven't picked yet (then all show). */
function shownCourses_() {
  try {
    const a = JSON.parse(PropertiesService.getDocumentProperties().getProperty('COURSES_SHOWN') || 'null');
    return Array.isArray(a) ? a.map(String) : null;
  } catch (e) { return null; }
}
/** Every Canvas course you teach in, with whether it's ticked. Through rpc. */
function webCourseList() {
  try { canvasSettings_(); } catch (e) { return { ok: false, error: 'Connect to Canvas first (above).' }; }
  const shown = shownCourses_();
  const seen = {};
  const courses = canvasGetAll_('/api/v1/courses?enrollment_type=teacher&enrollment_state=active&include[]=term&include[]=total_students')
    .filter(c => c && c.id && !seen[c.id] && (seen[c.id] = true))
    .map(c => ({ id: String(c.id), name: c.name || c.course_code || ('Course ' + c.id), term: (c.term && c.term.name && c.term.name !== 'Default Term') ? c.term.name : '',
                 students: (typeof c.total_students === 'number') ? c.total_students : null, shown: !shown || shown.indexOf(String(c.id)) > -1 }));
  return { ok: true, courses: courses, chosen: !!shown };
}
/** Saves which classes are ticked. Through rpc. */
function webSaveCourses(ids) {
  const a = (ids || []).map(String).filter(x => /^\d+$/.test(x));
  PropertiesService.getDocumentProperties().setProperty('COURSES_SHOWN', JSON.stringify(a));
  return { ok: true, text: a.length + ' class' + (a.length === 1 ? '' : 'es') + ' on. Only these show in the assignment lists, and Update roster adds their students.' };
}

/** Version 17: the Canvas list is remembered for 10 minutes, so Pull and Send open quickly. */
function canvasCourseAssignments_(savedCourseIds) {
  const cache = CacheService.getUserCache();
  const key = 'canvasList:' + (savedCourseIds || []).slice().sort().join(',') + '|' + JSON.stringify(shownCourses_());   // version 24
  try { const hit = cache.get(key); if (hit) return JSON.parse(hit); } catch (e) { /* ignore */ }
  const out = canvasCourseAssignmentsFresh_(savedCourseIds);
  try {
    const slim = out.map(c => ({ id: c.id, name: c.name, assignments: c.assignments.map(a => ({ id: a.id, name: a.name })) }));
    const text = JSON.stringify(slim);
    if (out.length && text.length < 90000) cache.put(key, text, 600);
  } catch (e) { /* ignore */ }
  return out;
}

/** Your current Canvas courses (and any saved ones) with their assignments, newest due date first. Never stops the picker. */
function canvasCourseAssignmentsFresh_(savedCourseIds) {
  const out = [];
  try {
    const courses = {};
    const order = [];
    canvasGetAll_('/api/v1/courses?enrollment_type=teacher&enrollment_state=active').forEach(c => {
      if (c && c.id && !courses[c.id]) { courses[c.id] = c.name || c.course_code || ('Course ' + c.id); order.push(String(c.id)); }
    });
    (savedCourseIds || []).forEach(id => {
      if (id && !courses[id]) {
        try { courses[id] = JSON.parse(canvasFetch_('/api/v1/courses/' + id).getContentText()).name || ('Course ' + id); order.push(id); }
        catch (e) { /* course closed or not reachable */ }
      }
    });
    const shown = shownCourses_();   // version 24: only the classes you ticked
    order.filter(id => !shown || shown.indexOf(String(id)) > -1).forEach(id => {
      try {
        const list = canvasGetAll_('/api/v1/courses/' + id + '/assignments?order_by=due_at')
          .filter(a => a && a.id && a.name && a.published !== false).reverse();
        if (list.length) out.push({ id: id, name: courses[id], assignments: list });
      } catch (e) { /* skip this course */ }
    });
  } catch (e) { /* Canvas list not available; saved ones and the link box still work */ }
  return out;
}

function escHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Builds the picker window. options: [{group, label, value}]. other: {label, placeholder} or null. */
function pickerHtml_(action, intro, options, other) {
  const a = PICKER_ACTIONS[action];
  let opts = '<option value="">Choose an assignment...</option>';
  let group = null;
  options.forEach(o => {
    if (o.group !== group) {
      if (group !== null) opts += '</optgroup>';
      group = o.group;
      opts += '<optgroup label="' + escHtml_(group) + '">';
    }
    opts += '<option value="' + escHtml_(o.value) + '">' + escHtml_(o.label) + '</option>';
  });
  if (group !== null) opts += '</optgroup>';
  return '<div id="box" style="font-family:Arial,sans-serif;font-size:14px;line-height:1.4">' +
    '<p style="margin:0 0 10px">' + escHtml_(intro) + '</p>' +
    '<select id="pick" style="width:100%;font-size:14px;padding:6px">' + opts + '</select>' +
    (other ? '<p style="margin:14px 0 4px">' + escHtml_(other.label) + '</p>' +
      '<input id="other" type="text" style="width:100%;box-sizing:border-box;font-size:14px;padding:6px" placeholder="' + escHtml_(other.placeholder) + '">' : '') +
    '<p id="msg" style="color:#b00020;min-height:18px;margin:10px 0"></p>' +
    '<button id="go" style="font-size:14px;padding:6px 14px;background:#1a73e8;color:#fff;border:0;border-radius:4px;cursor:pointer">' + escHtml_(a.button) + '</button> ' +
    '<button id="cancel" style="font-size:14px;padding:6px 14px;margin-left:6px">Cancel</button>' +
    '</div>' +
    '<script>' +
    'var pick=document.getElementById("pick"),other=document.getElementById("other"),msg=document.getElementById("msg"),go=document.getElementById("go");' +
    'pick.onchange=function(){if(other&&pick.value)other.value="";};' +
    'if(other)other.oninput=function(){if(other.value.trim())pick.value="";};' +
    'document.getElementById("cancel").onclick=function(){google.script.host.close();};' +
    'go.onclick=function(){' +
    ' var v=(other&&other.value.trim())?"typed:"+other.value.trim():pick.value;' +
    ' if(!v){msg.textContent="Choose an assignment from the list first.";return;}' +
    ' go.disabled=true;pick.disabled=true;if(other)other.disabled=true;' +
    ' msg.style.color="#444";msg.textContent=' + JSON.stringify(a.working) + ';' +
    ' google.script.run.withSuccessHandler(function(r){if(r&&r.message){showDone(r);}else{google.script.host.close();}})' +
    '  .withFailureHandler(function(e){msg.style.color="#b00020";msg.textContent=(e&&e.message)?e.message:String(e);' +
    '   go.disabled=false;pick.disabled=false;if(other)other.disabled=false;})' +
    '  [' + JSON.stringify(a.fn || 'pickerChose') + '](' + JSON.stringify(action) + ',v);' +
    '};' +
    // Version 10: a finished job can hand back a message and links to show here
    'function showDone(r){var box=document.getElementById("box");box.innerHTML="";' +
    ' String(r.message).split("\\n").forEach(function(t){if(!t)return;var p=document.createElement("p");p.style.margin="0 0 10px";p.textContent=t;box.appendChild(p);});' +
    ' (r.links||[]).forEach(function(l){var p=document.createElement("p");p.style.margin="0 0 10px";var a=document.createElement("a");a.href=l.url;a.target="_blank";a.textContent=l.label;a.style.fontWeight="bold";p.appendChild(a);box.appendChild(p);});' +
    ' var c=document.createElement("button");c.textContent="Close";c.style.cssText="font-size:14px;padding:6px 14px;margin-top:6px";c.onclick=function(){google.script.host.close();};box.appendChild(c);}' +
    '</script>';
}

function showPicker_(action, title, intro, options, other) {
  const html = HtmlService.createHtmlOutput(pickerHtml_(action, intro, options, other))
    .setWidth(460).setHeight(other ? 300 : 230);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

/** Called by the picker window. action is one of PICKER_ACTIONS; value is what was picked or typed. */
async function pickerChose(action, value) {
  value = String(value || '').trim();
  if (!PICKER_ACTIONS[action]) throw new Error('Unknown choice. Close this window and try again.');
  if (!value) throw new Error('Choose an assignment from the list first.');
  if (action === 'pull' || action === 'send') {
    const asg = resolveCanvasAssignment_(value);   // throws a plain message if the link is wrong
    if (action === 'pull') return pullSubmissionsFor_(asg);
    return sendGradesFor_(asg);
  }
  const run = resolveAssignmentName_(value);
  if (!run) throw new Error('Choose an assignment from the list, or type a name.');
  if (action === 'loose') {
    PropertiesService.getDocumentProperties().setProperty('ACTIVE_RUN', run);
    return await processInbox();
  }
  if (action === 'inbox') return makeAssignmentInboxFor_(run);
  if (action === 'finish') {
    if (pastAssignments_().indexOf(run) < 0) throw new Error('Pick the assignment from the list.');
    return finishAssignmentFor_(run);
  }
}

/** "name:Apollo 13 Project" or "typed:apollo 13 project" -> the assignment name (matches an earlier one regardless of capitals). */
function resolveAssignmentName_(value) {
  const m = String(value).match(/^(name|typed):([\s\S]*)$/);
  const answer = (m ? m[2] : String(value)).trim().replace(/[\/\\]/g, '-');
  if (!answer) return '';
  const earlier = pastAssignments_();
  return earlier.filter(a => a.toLowerCase() === answer.toLowerCase())[0] || answer;
}

function hasFiles_(folder) { return folder.getFiles().hasNext(); }

function assignmentInboxes_(inbox) {
  const out = [];
  const it = inbox.getFolders();
  while (it.hasNext()) { const fo = it.next(); if (PAPER_TESTS_OFF && isScanFolder_(fo.getName())) continue; if (hasFiles_(fo)) out.push(fo); }   // version 27
  return out;
}

/**
 * Cleans every file in one Inbox folder for one assignment.
 * Returns { run, made, flagged, timedOut, finished, added, outName }.
 */
async function processBatch_(run, inbox, f, roster, start) {
  const props = PropertiesService.getDocumentProperties();
  const outKey = 'OUT::' + run, madeKey = 'MADE::' + run, flagKey = 'FLAG::' + run;
  try { ss_().getSheetByName(TAB_LOG).setColumnWidth(3, 90); } catch (e) { /* ignore */ }

  // Where this batch's clean files go
  let outFolder = null, stageLate = false;
  if (NAME_BOXES) {
    // Version 28: every file waits in the PRIVATE Check names folder until you box the names and commit it
    outFolder = stagingFolder_(run);
    stageLate = hasWork_(folderByName_(f.ready, run));
    if (props.getProperty(madeKey) === null) props.setProperties({ [madeKey]: '0', [flagKey]: '0' });
  } else {
    try { outFolder = DriveApp.getFolderById(props.getProperty(outKey)); if (outFolder.isTrashed()) outFolder = null; } catch (e) { outFolder = null; }
  }
  if (!outFolder) {
    const main = folderByName_(f.ready, run);
    const already = hasWork_(main);
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    outFolder = already ? main.createFolder('Added ' + today + ' (send these)') : main;
    props.setProperties({ [outKey]: outFolder.getId(), [madeKey]: '0', [flagKey]: '0' });
  }
  const doneFolder = folderByName_(f.done, run);   // originals, kept per assignment so cleanup is easy

  unzipAll_(inbox, doneFolder);
  const codeMap = ensureCodes_(run, roster);
  const ctx = {
    run: run, roster: roster, codeMap: codeMap,
    rules: buildRules_(roster, codeMap),
    outFolder: outFolder, temp: f.temp,
    fuzzy: buildFuzzy_(roster), start: start,
    added: NAME_BOXES ? stageLate : outFolder.getName().indexOf('Added ') === 0,
    boxMode: NAME_BOXES
  };

  let made = 0, flagged = 0, timedOut = false;
  const allIds = [];
  const it = inbox.getFiles();
  while (it.hasNext()) allIds.push(it.next().getId());

  // Pictures (a Canva deck saved as 1.png, 2.png...) become ONE PDF per student
  const groups = {}, groupOrder = [], ids = [];
  allIds.forEach(id => {
    const file = DriveApp.getFileById(id);
    const ext = extOf_(file.getName()).toLowerCase();
    if (IMG_EXT.indexOf(ext) === -1) { ids.push(id); return; }
    const s = matchStudent_(file.getName(), roster, '');
    const key = s ? 'S:' + studentKey_(s) : 'U:' + groupStem_(file.getName());
    if (!groups[key]) { groups[key] = { student: s, files: [] }; groupOrder.push(key); }
    groups[key].files.push(file);
  });

  for (let g = 0; g < groupOrder.length; g++) {
    if (Date.now() - start > TIME_LIMIT_MS) { timedOut = true; break; }
    const grp = groups[groupOrder[g]];
    const code = grp.student ? codeMap[studentKey_(grp.student)] : unmatchedCode_(run, grp.files[0].getName());
    let outName = null;
    const notes = [];
    const tryId = grp.files[0].getId();
    if (bumpTries_(tryId) > MAX_TRIES) {   // version 20: set aside a group that keeps stopping Google
      flagged++;
      log_(run, code, 'No file made', TOO_SLOW + grp.files.map(x => x.getName()).join(', '));
      grp.files.forEach(file => { try { file.moveTo(doneFolder); } catch (e) { /* leave it */ } });
      clearTries_(tryId);
      continue;
    }
    if (!grp.student) notes.push('Could not match these pictures to a student. First file: ' + grp.files[0].getName());
    try {
      const r = combineImages_(grp.files, code, ctx);
      outName = r.outName;
      notes.push(grp.files.length + ' picture(s) combined into one PDF. Check them by eye for names, faces or handwriting.');
      if (r.skipped.length) notes.push('Could not add: ' + r.skipped.join(', '));
    } catch (e) {
      notes.push('Error combining pictures: ' + e.message);
    }
    if (outName) made++;
    flagged++;
    if (bumpKey_(run, code, outName, notes.join(' ')) > 0 && ctx.added) notes.push(ALREADY_HAD);
    log_(run, code, outName ? (NAME_BOXES ? 'Waiting in Check names: ' : 'Saved ') + outName : 'No file made', notes.join(' '));
    if (NAME_BOXES && outName) stageRow_(run, outFolder, outName, code, stageLate, notes.join(' '));
    grp.files.forEach(file => { try { file.moveTo(doneFolder); } catch (e) { /* leave it */ } });
    clearTries_(tryId);
  }

  // Every other file, one at a time
  for (let i = 0; i < ids.length && !timedOut; i++) {
    if (Date.now() - start > TIME_LIMIT_MS) { timedOut = true; break; }
    const file = DriveApp.getFileById(ids[i]);
    const startedAt = Date.now();
    const tries = bumpTries_(ids[i]);   // version 20
    if (tries > MAX_TRIES) {
      const s = matchStudent_(file.getName(), roster, '');
      const code = s ? codeMap[studentKey_(s)] : unmatchedCode_(run, file.getName());
      flagged++;
      bumpKey_(run, code, null, 'Set aside: too slow to clean.');
      log_(run, code, 'No file made', TOO_SLOW + file.getName());
      try { file.moveTo(doneFolder); } catch (e) { /* leave it */ }
      clearTries_(ids[i]);
      continue;
    }
    ctx.lastTry = tries >= MAX_TRIES;   // last try: PDFs are rebuilt from their text in one step
    let result;
    try {
      result = await processFile_(file, ctx);
    } catch (e) {
      if (e && e.message === OUT_OF_TIME) {
        if (startedAt - start > 60 * 1000) undoTry_(ids[i]);   // it only got the end of a run: not its fault
        timedOut = true; break;   // file stays in the Inbox for the next round
      }
      result = { code: '', outName: null,
        note: 'Error: ' + e.message + ' (original is in Processed originals: ' + file.getName() + ')' };
    }
    if (result.outName) made++;
    if (result.note) flagged++;
    if (result.code && bumpKey_(run, result.code, result.outName, result.note) > 0 && ctx.added) {
      result.note = (result.note ? result.note + ' ' : '') + ALREADY_HAD;
    }
    log_(run, result.code || '?', result.outName ? (NAME_BOXES ? 'Waiting in Check names: ' : 'Saved ') + result.outName : 'No file made', result.note || '');
    if (NAME_BOXES && result.outName) stageRow_(run, outFolder, result.outName, result.code, stageLate, result.note);
    try { file.moveTo(doneFolder); } catch (e) { /* leave it */ }
    clearTries_(ids[i]);
  }

  const totalMade = (Number(props.getProperty(madeKey)) || 0) + made;
  const totalFlagged = (Number(props.getProperty(flagKey)) || 0) + flagged;
  const finished = !timedOut && !hasFiles_(inbox);
  if (finished) {
    [outKey, madeKey, flagKey].forEach(k => props.deleteProperty(k));
    if (inbox.getId() !== f.inbox.getId()) { try { inbox.setTrashed(true); } catch (e) { /* ignore */ } }   // empty assignment folder
  } else {
    props.setProperties({ [madeKey]: String(totalMade), [flagKey]: String(totalFlagged) });
  }
  return { run: run, made: totalMade, flagged: totalFlagged, timedOut: timedOut, finished: finished,
           added: ctx.added, outName: outFolder.getName() };
}

/* ========================= PAPER TESTS (version 11) ================ */
/*
 * Scan the whole class stack into "1 Inbox/<test> (scans)". The tool:
 *  1. (auto-run or Process the Inbox) splits the scan into single pages,
 *     kept in "3 Processed originals/<test>/_pages (has names)", and reads
 *     each page with Google's text reading. Every page read is saved on the
 *     hidden "Scan Pages" tab, so a stopped run picks up where it left off.
 *  2. (Paper tests > Match names and remove them) a step-by-step window in
 *     your school account: check where each test starts, drag a line under
 *     the name area at the top, pick who each test belongs to. Your browser
 *     then paints the name area white and saves the page as a flat picture,
 *     so the name is really gone (not just covered).
 *  3. (auto-run or Process the Inbox) builds one PDF per student, named by
 *     code, in "2 Ready for Claude/<test>". Before saving, each cleaned page
 *     is read again; if a name still shows up, that test is held back in
 *     "3 Processed originals/<test>/Check these first" and NOT sent to Claude.
 */

const SCAN_SUFFIX = ' (scans)';
const TAB_SCANS = 'Scan Pages';
const TAB_PLAN = 'Scan Plan';
const HELD_FOLDER = 'Check these first (NOT sent to Claude)';
const PAGES_FOLDER = '_pages (has names)';
const SCAN_IMG_EXT = ['jpg', 'jpeg', 'png', 'gif', 'bmp', 'heic', 'webp'];
const SCAN_HEADERS = ['Assignment', 'Seq', 'Page file ID', 'From file', 'From page', 'Words', 'Guess (Canvas ID)', 'Guess score', 'Name found', 'Read at'];
const PLAN_HEADERS = ['Assignment', 'Test', 'Code', 'Canvas ID', 'Pages', 'Clean pages', 'Status', 'Saved at'];

function isScanFolder_(name) { return String(name).slice(-SCAN_SUFFIX.length) === SCAN_SUFFIX; }
function runFromScanFolder_(name) { return String(name).slice(0, -SCAN_SUFFIX.length).trim(); }

function makeScanFolder() {
  if (PAPER_TESTS_OFF) { SpreadsheetApp.getUi().alert('Paper tests are turned off (version 27). Tests and quizzes are graded by hand now; this tool is for projects and other assignments.'); return; }
  const title = 'Scan folder for a paper test';
  try {
    showCanvasPicker_('scans', title, 'Which test or quiz? Pick it from your Canvas list so the grades can go back to the right assignment later.');
  } catch (e) {
    showNamePicker_('scans', title, 'Which test or quiz? Pick an earlier one or type a new name (use the same name as the Canvas assignment).', true);
  }
}

/** Called by the picker window. Returns { message, links } for the window to show. */
function paperTestChose(action, value) {
  value = String(value || '').trim();
  if (!value) throw new Error('Choose a test from the list first.');
  if (action !== 'scans') throw new Error('Unknown choice. Close this window and try again.');
  let run;
  if (/^(saved|canvas):/.test(value) || /courses\/\d+\/assignments\/\d+/.test(value)) run = resolveCanvasAssignment_(value).name;
  else run = resolveAssignmentName_(value);
  if (!run) throw new Error('Choose a test from the list, or type a name.');
  return scanFolderMessage_(run);
}

function scanFolderMessage_(run) {
  const fo = folderByName_(folders_().inbox, run + SCAN_SUFFIX);
  return {
    message: 'Put the scan of the whole class for "' + run + '" in this folder. One big PDF is fine (several PDFs or phone pictures work too).\n' +
      (autoRunIsOn_() ? 'Auto-run reads it within about 10 minutes.' : 'Then click Anonymizer > 2. Process the Inbox.') +
      ' When the Log says the pages are read, open Anonymizer > Paper tests > Match names and remove them.',
    links: [{ label: 'Open the scan folder', url: fo.getUrl() }]
  };
}

function ensureScanTab_() {
  const sh = ensureSheet_(TAB_SCANS, SCAN_HEADERS);
  try { if (!sh.isSheetHidden()) sh.hideSheet(); } catch (e) { /* ignore */ }
  return sh;
}
function ensurePlanTab_() {
  const sh = ensureSheet_(TAB_PLAN, PLAN_HEADERS);
  try { if (!sh.isSheetHidden()) sh.hideSheet(); } catch (e) { /* ignore */ }
  return sh;
}

/** Google's reading of one page. Returns the text, or null if Google could not read it. */
function ocrBytes_(blob, ctx) {
  let id = null;
  try {
    id = importAs_(blob, MimeType.GOOGLE_DOCS, ctx.temp.getId(), true);
    return DocumentApp.openById(id).getBody().getText();
  } catch (e) {
    return null;
  } finally {
    if (id) trashQuietly_(id);
  }
}

/** The distinct words (4+ letters) on a page, used to tell page 1 of a test from the others. */
function pageWords_(text) {
  const seen = {}, out = [];
  String(text || '').toLowerCase().split(/[^a-z]+/).forEach(w => {
    if (w.length >= 4 && !seen[w]) { seen[w] = true; out.push(w); }
  });
  return out.slice(0, 400);
}

/**
 * Best guess at whose handwriting-read name is on a page. Returns { id, score }.
 * Full name = 3, last name = 2, first name = 1; a name one letter off (5+ letters) counts half.
 * Only a clear winner (1.5 or more, ahead of the next by 1+) counts as a guess. First name alone never does.
 */
function guessStudent_(text, roster) {
  const toks = String(text || '').split(/[^A-Za-zÀ-ɏ'-]+/).map(letters_).filter(t => t.length >= 2);
  const set = {};
  toks.forEach(t => { set[t] = true; });
  const near = (w) => {
    if (!w) return 0;
    if (set[w]) return 1;
    if (w.length < 5) return 0;
    for (let i = 0; i < toks.length; i++) {
      const t = toks[i];
      if (t[0] === w[0] && Math.abs(t.length - w.length) <= 1 && editDistance_(t, w, 1) <= 1) return 0.5;
    }
    return 0;
  };
  const scored = roster.map(s => {
    const first = letters_(s.first.split(/\s+/)[0]), last = letters_(s.last);
    let score = 2 * near(last) + 1 * near(first);
    for (let i = 0; i + 1 < toks.length; i++) if (toks[i] === first && toks[i + 1] === last) { score = 3; break; }
    s.extras.forEach(x => { if (near(letters_(x)) === 1) score = Math.max(score, 1); });
    return { id: s.id, score: score };
  }).sort((a, b) => b.score - a.score);
  if (!scored.length || scored[0].score < 1.5) return { id: '', score: scored.length ? scored[0].score : 0 };
  if (scored.length > 1 && scored[0].score - scored[1].score < 1) return { id: '', score: scored[0].score };
  return scored[0];
}

/** Puts a picture on a letter-size page of a new one-page PDF. */
async function imagePagePdf_(PDFLib, blob, ext) {
  const out = await PDFLib.PDFDocument.create();
  let img;
  if (ext === 'jpg' || ext === 'jpeg') img = await out.embedJpg(new Uint8Array(blob.getBytes()));
  else if (ext === 'png') img = await out.embedPng(new Uint8Array(blob.getBytes()));
  else img = await out.embedPng(new Uint8Array(blob.getAs('image/png').getBytes()));
  const landscape = img.width > img.height;
  const W = landscape ? 792 : 612, H = landscape ? 612 : 792;
  const s = Math.min(W / img.width, H / img.height);
  const page = out.addPage([W, H]);
  page.drawImage(img, { x: (W - img.width * s) / 2, y: (H - img.height * s) / 2, width: img.width * s, height: img.height * s });
  return out.save();
}

/**
 * Step 1: splits one test's scans into single pages and reads each one.
 * Returns { run, made, flagged, held, timedOut, finished, added, outName, progress }.
 */
async function processScanBatch_(run, inbox, f, roster, start) {
  try { ss_().getSheetByName(TAB_LOG).setColumnWidth(3, 90); } catch (e) { /* ignore */ }
  const doneFolder = folderByName_(f.done, run);
  const pagesFolder = folderByName_(doneFolder, PAGES_FOLDER);
  const base = { run: run, made: 0, flagged: 0, held: 0, added: false, outName: run, timedOut: false, finished: false };
  unzipAll_(inbox, doneFolder);
  const codeMap = ensureCodes_(run, roster);
  const ctx = { rules: buildRules_(roster, codeMap), fuzzy: { singles: [], pairs: buildFuzzy_(roster).pairs }, temp: f.temp, start: start };

  const list = [];
  const it = inbox.getFiles();
  while (it.hasNext()) {
    const file = it.next();
    const ext = extOf_(file.getName()).toLowerCase();
    if (ext === 'pdf' || SCAN_IMG_EXT.indexOf(ext) > -1) { list.push(file); continue; }
    log_(run, '-', 'Not a scan', 'Skipped ' + file.getName() + ' (only PDFs and pictures are read). Moved to Processed originals.');
    try { file.moveTo(doneFolder); } catch (e) { /* leave it */ }
  }
  list.sort((a, b) => naturalCompare_(a.getName(), b.getName()));
  if (!list.length) return Object.assign(base, { finished: true });

  const PDFLib = loadPdfLib_();
  const sh = ensureScanTab_();
  const seen = {};
  let seq = 0;
  sh.getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] !== run) return;
    seen[String(r[3]) + ':' + r[4]] = true;
    seq = Math.max(seq, Number(r[1]) || 0);
  });
  let read = 0;
  for (let i = 0; i < list.length; i++) {
    const file = list[i];
    const ext = extOf_(file.getName()).toLowerCase();
    let src = null, count = 1;
    if (ext === 'pdf') {
      try {
        src = await PDFLib.PDFDocument.load(new Uint8Array(file.getBlob().getBytes()), { ignoreEncryption: true, updateMetadata: false });
        count = src.getPageCount();
      } catch (e) {
        log_(run, '-', 'Scan could not be opened', file.getName() + ': ' + e.message + '. Moved to Processed originals. Scan it again.');
        try { file.moveTo(doneFolder); } catch (e2) { /* leave it */ }
        continue;
      }
    }
    for (let p = 1; p <= count; p++) {
      if (seen[file.getId() + ':' + p]) continue;
      if (Date.now() - start > TIME_LIMIT_MS) {
        return Object.assign(base, { timedOut: true, progress: (seq) + ' page(s) read so far' });
      }
      let bytes;
      if (src) {
        const one = await PDFLib.PDFDocument.create();
        const [pg] = await one.copyPages(src, [p - 1]);
        pg.node.delete(PDFLib.PDFName.of('Annots'));
        one.addPage(pg);
        bytes = await one.save();
      } else {
        bytes = await imagePagePdf_(PDFLib, file.getBlob(), ext);
      }
      seq++;
      const pageFile = pagesFolder.createFile(u8ToBlob_(bytes, seq + '.pdf'));
      const text = ocrBytes_(u8ToBlob_(bytes, 'page.pdf'), ctx);
      const g = guessStudent_(text, roster);
      sh.appendRow([run, seq, pageFile.getId(), file.getId(), p, pageWords_(text).join(' '), g.id, g.score,
        text === null ? '?' : (hasIdentifier_(text, ctx) ? 'Y' : ''), new Date()]);
      seen[file.getId() + ':' + p] = true;
      read++;
    }
    try { file.moveTo(doneFolder); } catch (e) { /* leave it */ }   // the scan has names: PRIVATE folder
  }
  log_(run, '-', 'Scans read', seq + ' page(s) read. Next: Anonymizer > Paper tests > Match names and remove them.');
  return Object.assign(base, { finished: true, progress: seq + ' page(s) read', scansRead: seq });
}

/* ---------- the Match window (all of this runs in your school account) ---------- */

function openNameMatcher() {
  if (PAPER_TESTS_OFF) { SpreadsheetApp.getUi().alert('Paper tests are turned off (version 27). Tests and quizzes are graded by hand now; this tool is for projects and other assignments.'); return; }
  const html = HtmlService.createHtmlOutput(matchHtml_()).setWidth(1180).setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'Match names and remove them');
}

/** Pages read for this test that are not part of a saved test yet. */
function unplannedPages_(run) {
  const planned = {};
  const plan = ss_().getSheetByName(TAB_PLAN);
  if (plan) plan.getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] === run) String(r[4]).split(',').forEach(s => { if (s) planned[String(s).trim()] = true; });
  });
  const sh = ss_().getSheetByName(TAB_SCANS);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(r => r[0] === run && !planned[String(r[1])])
    .map(r => ({ seq: Number(r[1]), fileId: String(r[2]), words: String(r[5] || ''), guess: String(r[6] || ''),
                 score: Number(r[7]) || 0, name: String(r[8] || '') }))
    .sort((a, b) => a.seq - b.seq);
}

/** Tests with pages ready to match (and none still waiting in the scan folder). */
function matchList() {
  const sh = ss_().getSheetByName(TAB_SCANS);
  if (!sh) return [];
  const runs = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) runs[String(r[0])] = true; });
  const inbox = folders_().inbox;
  return Object.keys(runs).map(run => {
    let waiting = false;
    const it = inbox.getFoldersByName(run + SCAN_SUFFIX);
    while (it.hasNext()) if (hasFiles_(it.next())) waiting = true;
    return { run: run, pages: unplannedPages_(run).length, waiting: waiting };
  }).filter(x => x.pages > 0);
}

/** Similarity of two pages' word lists (shared words / all words). */
function wordSim_(a, b) {
  const A = {}, B = {};
  a.split(' ').forEach(w => { if (w) A[w] = true; });
  b.split(' ').forEach(w => { if (w) B[w] = true; });
  let both = 0, all = 0;
  Object.keys(A).forEach(w => { all++; if (B[w]) both++; });
  Object.keys(B).forEach(w => { if (!A[w]) all++; });
  return all ? both / all : 0;
}

/**
 * Where each test starts. A page that looks like the stack's first page (the printed words of page 1)
 * starts a new test. The cut-off is the biggest gap in how alike the pages are.
 * Returns the indexes (into pages) where a test starts.
 */
function suggestStarts_(pages) {
  if (!pages.length) return [];
  const sims = pages.map((p, i) => (i === 0 ? 1 : wordSim_(pages[0].words, p.words)));
  const vals = sims.slice(1).filter((s, i) => pages[i + 1].words.split(' ').length >= 5).sort((a, b) => a - b);
  let cut = null;
  if (vals.length) {
    let gap = 0;
    for (let i = 1; i < vals.length; i++) if (vals[i] - vals[i - 1] > gap) { gap = vals[i] - vals[i - 1]; cut = (vals[i] + vals[i - 1]) / 2; }
    if (gap < 0.1) cut = vals[0] >= 0.3 ? 0 : null;   // all alike: a one-page quiz (every page starts one); none alike: no guess
  }
  if (cut === null) return [0];
  const starts = [];
  sims.forEach((s, i) => { if (i === 0 || (s > cut && pages[i].words.split(' ').length >= 5)) starts.push(i); });
  return starts;
}

function courseIdFor_(run) {
  const sh = ss_().getSheetByName(TAB_CANVAS);
  if (!sh) return '';
  const row = sh.getDataRange().getValues().slice(1).filter(r => String(r[0]) === run)[0];
  return row ? String(row[2]) : '';
}

/** Everything the window needs for one test: pages, a suggested split, and the class list. */
function matchData(run) {
  const pages = unplannedPages_(run);
  const roster = readRoster_();
  let students = roster;
  const course = courseIdFor_(run);
  if (course) {
    try {
      const ids = {};
      canvasGetAll_('/api/v1/courses/' + course + '/users?enrollment_type[]=student').forEach(u => { ids[String(u.id)] = true; });
      const inCourse = roster.filter(s => ids[s.id]);
      if (inCourse.length) students = inCourse;
    } catch (e) { /* whole roster */ }
  }
  const taken = {};
  const plan = ss_().getSheetByName(TAB_PLAN);
  if (plan) plan.getDataRange().getValues().slice(1).forEach(r => { if (r[0] === run && r[3]) taken[String(r[3])] = true; });
  return {
    run: run,
    pages: pages.map(p => ({ seq: p.seq, fileId: p.fileId, guess: p.guess, name: p.name, blank: p.words.split(' ').filter(Boolean).length < 5 })),
    starts: suggestStarts_(pages),
    area: matchArea_(),   // version 32
    students: students.slice().sort((a, b) => a.raw.localeCompare(b.raw))
      .map(s => ({ id: s.id, label: s.raw, taken: !!taken[s.id] }))
  };
}

/** One page's PDF, for the window to draw. Only pages in a "_pages" folder of this tool. */
function matchPage(fileId) {
  const file = DriveApp.getFileById(String(fileId));
  const parents = file.getParents();
  let ok = false;
  while (parents.hasNext()) if (parents.next().getName() === PAGES_FOLDER) ok = true;
  if (!ok || !/^\d+(-clean)?\.(pdf|jpg)$/.test(file.getName())) throw new Error('That page is not part of a scanned test.');
  return Utilities.base64Encode(file.getBlob().getBytes());
}

/**
 * Saves one test from the window: who it is, its pages, and the cleaned pictures of the pages with the name area blanked.
 * test: { pages: [seq...], studentId: '<Canvas ID>' | 'hold', clean: [{ seq, jpg: base64 }] }
 */
function matchSave(run, test) {
  // Version 25: the cleaned pictures are saved before taking the lock, so several tests can save at once
  const pagesFolder0 = folderByName_(folderByName_(folders_().done, run), PAGES_FOLDER);
  const made = (test.clean || []).map(c => ({ seq: Number(c.seq), id: pagesFolder0.createFile(Utilities.newBlob(Utilities.base64Decode(String(c.jpg)), 'image/jpeg', c.seq + '-clean.jpg')).getId() }));
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const pages = unplannedPages_(run);
    const bySeq = {};
    pages.forEach(p => { bySeq[p.seq] = p; });
    const seqs = (test.pages || []).map(Number);
    if (!seqs.length || seqs.some(s => !bySeq[s])) throw new Error('Some of these pages were already saved. Close the window and open it again.');
    let code = '', canvasId = '';
    if (test.studentId && test.studentId !== 'hold') {
      const roster = readRoster_();
      const s = roster.filter(x => x.id === String(test.studentId))[0];
      if (!s) throw new Error('That student is not on the Roster.');
      code = ensureCodes_(run, roster)[studentKey_(s)];
      canvasId = s.id;
    }
    const clean = made.filter(c => seqs.indexOf(c.seq) > -1).map(c => c.seq + '=' + c.id);
    const sh = ensurePlanTab_();
    const n = sh.getDataRange().getValues().slice(1).filter(r => r[0] === run).length + 1;
    sh.appendRow([run, n, code, canvasId, seqs.join(','), clean.join(';'), 'Ready to save', '']);
    return { ok: true, code: code, test: n };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Version 25: a short-lived key so YOUR browser can download your own files straight from Drive (much faster
 * than sending them through the script). It never leaves your browser and stops working within an hour. Through rpc.
 */
function webDriveToken() { return ScriptApp.getOAuthToken(); }

/** Version 25: gets everything ready once before several tests are built at the same time. Through rpc. */
function matchPrepareBuild(run) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const f = folders_();
    const props = PropertiesService.getDocumentProperties();
    const doneFolder = folderByName_(f.done, run);
    folderByName_(doneFolder, HELD_FOLDER);
    ensureCodes_(run, readRoster_());
    const outKey = 'SOUT::' + run;
    let outFolder = null;
    try { outFolder = DriveApp.getFolderById(props.getProperty(outKey)); if (outFolder.isTrashed()) outFolder = null; } catch (e) { outFolder = null; }
    if (!outFolder) {
      const main = folderByName_(f.ready, run);
      outFolder = hasWork_(main) ? main.createFolder('Added ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + ' (send these)') : main;
      props.setProperty(outKey, outFolder.getId());
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Version 25: builds the coded PDFs for these tests only (the window runs a few of these at the same time). Through rpc. */
async function matchBuildTests(run, tests) {
  const r = await buildScanPlans_(folders_(), Date.now(), { run: String(run || ''), tests: (tests || []).map(Number) });
  return { done: r.done, counts: r.counts || {}, stopped: r.stopped };
}

/** Last step of the window: try to build the PDFs now. (If this window can't, auto-run or Process the Inbox will.) */
async function matchBuild() {
  const f = folders_();
  const r = await buildScanPlans_(f, Date.now());
  return { message: r.text, done: r.done };
}

/**
 * Step 3: builds one PDF per saved test. Cleaned pages go in as the flat pictures; the rest as scanned.
 * Each cleaned picture is read again: a name still there holds the test back.
 */
async function buildScanPlans_(f, start, only) {
  if (PAPER_TESTS_OFF) return { done: 0, text: '' };   // version 27
  const plan = ss_().getSheetByName(TAB_PLAN);
  if (!plan) return { done: 0, text: '' };
  const rows = plan.getDataRange().getValues();
  const todo = [];
  // Version 25: a test being built by another run is "Saving"; one left "Saving" for 7+ minutes (the run was stopped) is tried again
  const stale = r => r[6] === 'Saving' && Date.now() - (Number(String(r[7]).replace('claimed ', '')) || 0) > 7 * 60 * 1000;
  for (let i = 1; i < rows.length; i++) {
    if (only && (String(rows[i][0]) !== only.run || only.tests.indexOf(Number(rows[i][1])) < 0)) continue;
    if (rows[i][6] === 'Ready to save' || (!only && stale(rows[i]))) todo.push(i + 1);
  }
  if (!todo.length) { if (!only) cleanupScanRuns_(f, plan); return { done: 0, text: '', counts: {} }; }
  const PDFLib = loadPdfLib_();
  const roster = readRoster_();
  const scanRows = ss_().getSheetByName(TAB_SCANS).getDataRange().getValues().slice(1);
  const props = PropertiesService.getDocumentProperties();
  const tz = Session.getScriptTimeZone();
  const counts = {};
  let done = 0, stopped = false;
  for (let k = 0; k < todo.length; k++) {
    if (Date.now() - start > TIME_LIMIT_MS) { stopped = true; break; }
    const rowNo = todo[k];
    // Version 25: claim this test so two runs at the same time never build it twice
    let r;
    const claim = LockService.getScriptLock();
    claim.waitLock(30000);
    try {
      r = plan.getRange(rowNo, 1, 1, PLAN_HEADERS.length).getValues()[0];
      if (!(r[6] === 'Ready to save' || (!only && stale(r)))) r = null;
      else plan.getRange(rowNo, 7, 1, 2).setValues([['Saving', 'claimed ' + Date.now()]]);
    } finally {
      claim.releaseLock();
    }
    if (!r) continue;
    const run = String(r[0]), code = String(r[2]);
    const c = counts[run] || (counts[run] = { made: 0, held: 0 });
    const doneFolder = folderByName_(f.done, run);

    // Where this test's clean file goes: Ready/<run>, or an Added folder for late/make-up tests
    const outKey = 'SOUT::' + run;
    let outFolder = null;
    try { outFolder = DriveApp.getFolderById(props.getProperty(outKey)); if (outFolder.isTrashed()) outFolder = null; } catch (e) { outFolder = null; }
    if (!outFolder) {
      const main = folderByName_(f.ready, run);
      const already = hasWork_(main);
      outFolder = already ? main.createFolder('Added ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') + ' (send these)') : main;
      props.setProperty(outKey, outFolder.getId());
    }
    const added = outFolder.getName().indexOf('Added ') === 0;
    const codeMap = ensureCodes_(run, roster);
    const ctx = { rules: buildRules_(roster, codeMap), fuzzy: { singles: [], pairs: buildFuzzy_(roster).pairs }, temp: f.temp };

    const pageFile = {};
    const nameOn = {};
    scanRows.forEach(s => { if (s[0] === run) { pageFile[String(s[1])] = String(s[2]); nameOn[String(s[1])] = String(s[8]); } });
    const clean = {};
    String(r[5] || '').split(';').forEach(x => { const m = x.split('='); if (m[1]) clean[m[0]] = m[1]; });
    const seqs = String(r[4]).split(',').filter(Boolean);

    const notes = [];
    let hold = !code;
    const out = await PDFLib.PDFDocument.create();
    for (let i = 0; i < seqs.length; i++) {
      const s = seqs[i];
      if (code && clean[s]) {
        const jpg = DriveApp.getFileById(clean[s]).getBlob();
        const again = ocrBytes_(jpg.setContentType('image/jpeg'), ctx);
        if (again === null || hasIdentifier_(again, ctx)) { hold = true; notes.push('Page ' + (i + 1) + ': a name may still be there after blanking (it may be written lower on the page).'); }
        const img = await out.embedJpg(new Uint8Array(jpg.getBytes()));
        const landscape = img.width > img.height;
        const W = landscape ? 792 : 612, H = landscape ? 612 : 792;
        const sc = Math.min(W / img.width, H / img.height);
        out.addPage([W, H]).drawImage(img, { x: (W - img.width * sc) / 2, y: (H - img.height * sc) / 2, width: img.width * sc, height: img.height * sc });
      } else {
        if (code && nameOn[s] === 'Y') { hold = true; notes.push('Page ' + (i + 1) + ' has a name and was not blanked.'); }
        if (code && nameOn[s] === '?') { hold = true; notes.push('Google could not read page ' + (i + 1) + ', so it could not be checked for a name.'); }
        const src = await PDFLib.PDFDocument.load(new Uint8Array(DriveApp.getFileById(pageFile[s]).getBlob().getBytes()));
        const [p] = await out.copyPages(src, [0]);
        out.addPage(p);
      }
    }
    out.setTitle('');   /* version 29: no code in the hidden file info */ out.setAuthor(''); out.setSubject(''); out.setKeywords([]);
    out.setCreator('Student Work Anonymizer'); out.setProducer('Student Work Anonymizer');
    const bytes = await out.save();
    const target = hold ? folderByName_(doneFolder, HELD_FOLDER) : outFolder;
    const outName = nextOutName_(code || ('Not matched (test ' + r[1] + ')'), '.pdf', target);
    target.createFile(u8ToBlob_(bytes, outName));
    if (!code) notes.push('You chose "not sure" for this test. Grade it by hand (it still has the name).');
    else if (hold) notes.push('Held back, NOT sent to Claude. Open it in "' + HELD_FOLDER + '": if no name shows, move it into "2 Ready for Claude/' + run + '".');
    if (code && bumpKey_(run, code, outName, notes.join(' ')) > 0 && added) notes.push(ALREADY_HAD);
    log_(run, code || '?', (hold ? 'Held ' : 'Saved ') + outName, (seqs.length + ' page(s). ' + notes.join(' ')).trim());
    plan.getRange(rowNo, 7, 1, 2).setValues([[hold ? 'Held' : 'Saved', Utilities.formatDate(new Date(), tz, 'MMM d, h:mm a')]]);
    if (hold) c.held++; else c.made++;
    done++;
  }

  if (!only) cleanupScanRuns_(f, plan);   // version 25: never while other runs are still building
  const text = Object.keys(counts).map(run => run + ': ' + counts[run].made + ' test(s) saved in "2 Ready for Claude"' +
    (counts[run].held ? ', ' + counts[run].held + ' held back in "3 Processed originals/' + run + '/' + HELD_FOLDER + '" (the Log tab says why)' : '') + '.').join('\n') +
    (stopped ? '\nNot finished (Google time limit). Auto-run or Process the Inbox will finish the rest.' : '');
  return { done: done, text: text, stopped: stopped, counts: counts };
}

/**
 * A test whose pages are all saved: remove the single pages (they have names) and the working rows.
 * Version 25: checks every test on the Scan Plan tab (not only ones built in this run), since the window builds in several runs.
 */
function cleanupScanRuns_(f, plan) {
  const props = PropertiesService.getDocumentProperties();
  const runs = {};
  plan.getDataRange().getValues().slice(1).forEach(x => { if (x[0]) runs[String(x[0])] = true; });
  Object.keys(runs).forEach(run => {
    const saving = Number(props.getProperty('QUICK::' + run)) || 0;   // version 33: the Cover the names window is still saving this test
    if (saving && Date.now() - saving < QUICK_BUSY_MS) return;
    const left = unplannedPages_(run).length;
    const waiting = plan.getDataRange().getValues().slice(1).some(x => String(x[0]) === run && (x[6] === 'Ready to save' || x[6] === 'Saving'));
    if (left || waiting) return;
    const doneFolder = folderByName_(f.done, run);
    const it = doneFolder.getFoldersByName(PAGES_FOLDER);
    while (it.hasNext()) deleteForever_(it.next().getId());
    deleteRows_(ss_().getSheetByName(TAB_SCANS), x => String(x[0]) === run, 2);
    deleteRows_(plan, x => String(x[0]) === run, 2);
    props.deleteProperty('SOUT::' + run);
  });
}

function matchHtml_(run) {
  return '<!doctype html><html><head><meta charset="utf-8">' + pdfHead_(false, String(run || '')) + '</head>' + MATCH_PAGE_HTML + '</html>';
}

/* Version 32: the name line is remembered, so the next test can skip that step. */
function matchArea_() {
  try {
    const a = JSON.parse(PropertiesService.getDocumentProperties().getProperty('MATCH_AREA') || 'null');
    return a && Number(a.strip) > 0.01 && Number(a.strip) < 0.7 ? { strip: Number(a.strip), blankAll: !!a.blankAll, per: Math.max(0, Math.floor(Number(a.per) || 0)) } : null;
  } catch (e) { return null; }
}
/** Saves where the name line was (a fraction of the page from the top). Through rpc. */
function matchRemember(strip, blankAll, per) {
  const s = Number(strip);
  if (!(s > 0.01 && s < 0.7)) return { ok: false };
  const old = matchArea_();   // version 33: also pages per test (the Match window doesn't send it, so the last one is kept)
  const k = Math.floor(Number(per) || 0) > 0 ? Math.floor(Number(per)) : (old ? old.per : 0);
  PropertiesService.getDocumentProperties().setProperty('MATCH_AREA', JSON.stringify({ strip: Math.round(s * 1000) / 1000, blankAll: !!blankAll, per: k }));
  return { ok: true };
}


/* ===================== QUICK PAPER TESTS (version 33) ===================== */
/*
 * Blank first, match later.
 *  1. Upload the class scan from the app. Your browser opens it right there, splits it into tests (every test
 *     the same number of pages), paints the name area white on each test and turns every page into a flat
 *     picture. The scan with names is never saved to Drive.
 *  2. Each test gets its own code at once and goes to "2 Ready for Claude" (after Google reads each page again
 *     to make sure no name is left), so Rowan can grade right away.
 *  3. The strip with the name is saved only in your private folder
 *     "3 Processed originals/<test>/Names to match (has names)". Match names shows those strips, with the
 *     tool's guesses filled in, any time before you send grades to Canvas. The test keeps its code, so its
 *     grade, Review items and marks stay with it.
 */
const NAMES_FOLDER = 'Names to match (has names)';
const QUICK_NOTE = 'Scanned test';
const QUICK_LABEL = 'UNMATCHED: scanned test ';
const QUICK_BUSY_MS = 45 * 60 * 1000;   // a window still saving a test: the clean-up waits this long at most

/** A Key tab row made for a scanned test (version 33). */
function isQuickRow_(r) { return String(r[5] || '').indexOf(QUICK_NOTE) > -1; }
function quickUnmatched_(r) { return isQuickRow_(r) && /^UNMATCHED: /.test(String(r[2])); }

/** The class that took this test (from its Canvas course), else the whole Roster. Course lists are kept 10 minutes. */
function testRoster_(run) {
  const roster = readRoster_();
  const course = courseIdFor_(run);
  if (!course) return roster;
  const cache = CacheService.getScriptCache();
  let ids = null;
  try { ids = JSON.parse(cache.get('COURSE_IDS::' + course) || 'null'); } catch (e) { ids = null; }
  if (!ids) {
    try {
      ids = canvasGetAll_('/api/v1/courses/' + course + '/users?enrollment_type[]=student').map(u => String(u.id));
      try { cache.put('COURSE_IDS::' + course, JSON.stringify(ids), 600); } catch (e) { /* too big to keep */ }
    } catch (e) { return roster; }
  }
  const set = {};
  ids.forEach(i => { set[i] = true; });
  const inCourse = roster.filter(s => set[s.id]);
  return inCourse.length ? inCourse : roster;
}

/** The window opens: the name line and pages per test from last time. Through rpc. */
function quickStart(run) {
  if (PAPER_TESTS_OFF) throw new Error('Paper tests are turned off in this version of the tool.');
  run = String(run || '').trim();
  if (!run) throw new Error('Pick the test first.');
  return { ok: true, run: run, area: matchArea_() };
}

/** Right before saving: folders, codes, and a note that this test is being saved (so the clean-up waits). Through rpc. */
function quickPrepare(run) {
  run = String(run || '').trim();
  if (!run) throw new Error('Pick the test first.');
  ensureScanTab_();
  ensurePlanTab_();
  PropertiesService.getDocumentProperties().setProperty('QUICK::' + run, String(Date.now()));
  matchPrepareBuild(run);
  folderByName_(folderByName_(folders_().done, run), NAMES_FOLDER);
  return { ok: true };
}

/**
 * Saves one test from the window. test: { pages: [base64 JPEG, ...] (name area already white), crop: base64 JPEG
 * (the name strip, kept private) }. Gives the test a code and queues it to be built. Returns { ok, test, code }. Through rpc.
 */
function quickSave(run, test) {
  run = String(run || '').trim();
  const pages = (test && test.pages) || [];
  if (!run || !pages.length) throw new Error('Nothing to save for this test.');
  const f = folders_();
  const doneFolder = folderByName_(f.done, run);
  const pagesFolder = folderByName_(doneFolder, PAGES_FOLDER);
  const stamp = 'q' + Date.now().toString(36) + Math.floor(Math.random() * 1e6).toString(36);
  const seqs = pages.map((x, j) => stamp + 'p' + (j + 1));
  const made = pages.map((b64, j) => pagesFolder.createFile(Utilities.newBlob(Utilities.base64Decode(String(b64)), 'image/jpeg', seqs[j] + '-clean.jpg')).getId());
  // Who wrote it, if Google can read the name strip. Only a suggestion for Match names.
  let guess = '', cropBlob = null;
  if (test.crop) {
    cropBlob = Utilities.newBlob(Utilities.base64Decode(String(test.crop)), 'image/jpeg', 'name.jpg');
    try {
      const text = ocrBytes_(cropBlob, { temp: f.temp });
      guess = text ? (guessStudent_(text, testRoster_(run)).id || '') : '';
    } catch (e) { guess = ''; }
  }
  let code = '', n = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const key = ss_().getSheetByName(TAB_KEY);
    const used = {};
    key.getDataRange().getValues().slice(1).forEach(r => { used[String(r[1])] = true; });
    code = newCode_(used);
    const plan = ensurePlanTab_();
    n = plan.getDataRange().getValues().slice(1).filter(r => String(r[0]) === run).length + 1;
    const when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d');
    key.appendRow([run, code, QUICK_LABEL + n + ' (' + when + ')', '', 0, QUICK_NOTE + '.']);
    plan.appendRow([run, n, code, '', seqs.join(','), seqs.map((s, j) => s + '=' + made[j]).join(';'), 'Ready to save', '']);
  } finally {
    lock.releaseLock();
  }
  if (cropBlob) {
    try {
      const fo = folderByName_(doneFolder, NAMES_FOLDER);
      fo.createFile(cropBlob.setName(code + '.jpg')).setDescription(guess ? 'guess:' + guess : '');
    } catch (e) { /* Match names shows "no picture" for this one */ }
  }
  return { ok: true, test: n, code: code };
}

/** The window is done saving (the clean-up may run again). Through rpc. */
function quickDone(run) {
  PropertiesService.getDocumentProperties().deleteProperty('QUICK::' + String(run || '').trim());
  return { ok: true };
}

/** For Match names: each scanned test's name strip (from your private folder), who it is now, and the tool's guess. Through rpc. */
function webNameCrops(run) {
  run = String(run || '').trim();
  const rows = ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).filter(r => String(r[0]) === run);
  const crops = {};
  const dit = folders_().done.getFoldersByName(run);
  while (dit.hasNext()) {
    const d = dit.next();
    if (d.isTrashed()) continue;
    const it = d.getFoldersByName(NAMES_FOLDER);
    while (it.hasNext()) {
      const fo = it.next();
      if (fo.isTrashed()) continue;
      const fi = fo.getFiles();
      while (fi.hasNext()) {
        const x = fi.next();
        const m = x.getName().match(/^(S-\d{4})\.jpg$/);
        if (m) crops[m[1]] = { id: x.getId(), guess: String(x.getDescription() || '').replace(/^guess:/, '') };
      }
    }
  }
  const tests = rows.filter(isQuickRow_).map((r, i) => {
    const code = String(r[1]), c = crops[code] || {};
    return { code: code, n: i + 1, crop: c.id || '', guess: c.guess || '', student: quickUnmatched_(r) ? '' : String(r[3]) };
  });
  const testCodes = {};
  tests.forEach(t => { testCodes[t.code] = true; });
  const otherWork = {};   // students with another test or file here (not one of these scanned tests)
  rows.forEach(r => { if (String(r[3]) !== '' && Number(r[4]) > 0 && !testCodes[String(r[1])]) otherWork[String(r[3])] = true; });
  const full = readRoster_();
  const list = testRoster_(run).slice();
  const inList = {};
  list.forEach(s => { inList[s.id] = true; });
  tests.forEach(t => { if (t.student && !inList[t.student]) full.filter(s => s.id === t.student).forEach(s => { list.push(s); inList[s.id] = true; }); });
  return {
    ok: true, run: run, tests: tests,
    students: list.sort((a, b) => a.raw.localeCompare(b.raw)).map(s => ({ id: s.id, label: s.raw, other: !!otherWork[s.id] }))
  };
}

/**
 * Saves who each scanned test belongs to. picks: [{ code, studentId }]. The test keeps its code and the Key tab
 * learns whose it is, so Rowan's grade, Review items and marks stay with it. Through rpc.
 */
function webMatchTests(run, picks) {
  run = String(run || '').trim();
  const want = (picks || []).filter(p => p && p.code && p.studentId).map(p => ({ code: String(p.code), id: String(p.studentId) }));
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const roster = readRoster_();
    const byId = {};
    roster.forEach(s => { byId[s.id] = s; });
    const twice = {};
    for (let k = 0; k < want.length; k++) {
      if (twice[want[k].id]) return { ok: false, error: (byId[want[k].id] ? byId[want[k].id].raw : 'One student') + ' is picked for two tests. Pick one of them.' };
      twice[want[k].id] = true;
    }
    const graded = {};
    const book = claudeGradesBook_();
    if (book) book.getSheets()[0].getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]).trim() === run && String(r[2]) !== '') graded[String(r[1]).trim()] = true; });
    const key = ss_().getSheetByName(TAB_KEY);
    const res = ss_().getSheetByName(TAB_RESULTS);
    const skipped = [], notes = [];
    let matched = 0;
    want.forEach(p => {
      const data = key.getDataRange().getValues();
      let at = -1;
      for (let i = 1; i < data.length; i++) if (String(data[i][0]) === run && String(data[i][1]) === p.code && isQuickRow_(data[i])) { at = i; break; }
      if (at < 0) { skipped.push(p.code + ' is not one of this test’s scanned tests any more.'); return; }
      const s = byId[p.id];
      if (!s) { skipped.push(p.code + ': that student is not on your class list. Update the class list in Settings, then try again.'); return; }
      const row = data[at];
      if (String(row[3]) === s.id && !quickUnmatched_(row)) return;
      // the student's other codes for this test: unused ones are dropped; one with work means they already have a test
      const others = [];
      for (let i = 1; i < data.length; i++) {
        if (i === at || String(data[i][0]) !== run || String(data[i][3]) !== s.id) continue;
        others.push({ row: i + 1, code: String(data[i][1]), used: Number(data[i][4]) > 0 || !!graded[String(data[i][1])] });
      }
      const busy = others.filter(o => o.used)[0];
      if (busy) { skipped.push(s.raw + ' already has work here (' + busy.code + '). Change that one first, or check the right student is picked.'); return; }
      const was = quickUnmatched_(row) ? '' : String(row[2]);
      key.getRange(at + 1, 3, 1, 2).setValues([[s.raw, s.id]]);
      key.getRange(at + 1, 6).setValue(String(row[5] || '') + ' | Matched in the app' + (was ? ' (changed)' : '') + '.');
      deleteRowNumbers_(key, others.map(o => o.row));
      if (was && res) {   // it was sent to Canvas for someone else: send it again, to the right student
        const rd = res.getDataRange().getValues();
        for (let i = 1; i < rd.length; i++) {
          if (String(rd[i][0]).trim() !== p.code || String(rd[i][6] || '') === '') continue;
          res.getRange(i + 1, 6, 1, 2).setValues([['', '']]);
          if (!/^Kept/.test(String(rd[i][5]))) notes.push(p.code + ' was already sent to Canvas for ' + was + '. It will go to ' + s.raw + ' on the next send. Clear ' + was + '’s grade in Canvas by hand.');
        }
      }
      log_(run, p.code, 'Matched in the app', was ? 'Scanned test, changed to another student.' : 'Scanned test.');
      matched++;
    });
    const left = key.getDataRange().getValues().slice(1).filter(r => String(r[0]) === run && quickUnmatched_(r)).length;
    return { ok: true, matched: matched, left: left, skipped: skipped, notes: notes };
  } finally {
    lock.releaseLock();
  }
}

function quickHtml_(run) {
  return '<!doctype html><html><head><meta charset="utf-8">' + pdfHead_(false, String(run || '')) + '</head>' + QUICK_PAGE_HTML + '</html>';
}

const QUICK_PAGE_HTML = `
<body>
<style>
  :root{--fg:#17202e;--muted:#566376;--line:#d8dee8;--soft:#f2f4f8;--blue:#23395d;--blue-soft:#e6ebf5;--green:#0b6e5f;--green-soft:#e0f2ee;--red:#b42318;--amber-soft:#fff3d1}
  *{box-sizing:border-box}
  body{margin:0;font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;font-size:14px;color:var(--fg);background:#fff;height:100vh;display:flex;flex-direction:column}
  .steps{display:flex;gap:6px;padding:10px 16px;border-bottom:1px solid var(--line);align-items:center;flex-wrap:wrap}
  .steps span{padding:5px 10px;border-radius:14px;background:var(--soft);color:var(--muted);font-size:13px}
  .steps span.on{background:var(--blue);color:#fff;font-weight:bold}
  .steps span.done{background:var(--green-soft);color:var(--green)}
  .steps .run{margin-left:auto;font-weight:bold;color:var(--fg);background:none}
  .body{flex:1;overflow:auto;padding:16px 20px;min-height:0}
  .foot{display:flex;gap:10px;align-items:center;padding:10px 16px;border-top:1px solid var(--line)}
  .foot .msg{flex:1;color:var(--muted)}
  .foot .msg.err{color:var(--red);font-weight:bold}
  button{font-family:inherit;font-size:14px;padding:8px 14px;border-radius:6px;border:1px solid var(--line);background:#fff;cursor:pointer}
  button.go{background:var(--blue);color:#fff;border-color:var(--blue);font-weight:bold}
  button:disabled{opacity:.5;cursor:default}
  button:focus-visible,input:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
  h2{font-size:18px;margin:0 0 6px}
  h3{font-size:15px;margin:14px 0 8px}
  p.lead{margin:0 0 14px;color:var(--muted);max-width:820px;line-height:1.45}
  .opts{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px;font-size:15px}
  .opts input[type=number]{width:64px;font-size:15px;padding:5px}
  .row{display:flex;gap:18px;align-items:flex-start;flex-wrap:wrap}
  .big{position:relative;width:520px;max-width:100%;border:1px solid var(--line);background:var(--soft);user-select:none}
  .big canvas{width:100%;display:block}
  .shade{position:absolute;left:0;right:0;top:0;background:rgba(255,255,255,.9);border-bottom:3px solid var(--red);pointer-events:none}
  .handle{position:absolute;left:0;right:0;height:24px;margin-top:-12px;cursor:ns-resize}
  .handle b{position:absolute;right:6px;top:3px;background:var(--red);color:#fff;font-size:11px;padding:2px 6px;border-radius:3px}
  .side{flex:1;min-width:280px}
  .mini{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:8px}
  .mini>div{position:relative;border:1px solid var(--line);background:var(--soft)}
  .mini canvas{width:100%;display:block}
  .mini .cap{position:absolute;left:4px;bottom:4px;background:#fff;font-size:11px;padding:1px 5px;border-radius:3px;color:var(--muted)}
  .box{background:var(--soft);border-radius:8px;padding:14px 16px;max-width:780px;line-height:1.5;white-space:pre-wrap;margin-bottom:12px}
  .box.bad{background:#fde8e6}
  .bar{height:10px;background:var(--soft);border-radius:5px;overflow:hidden;max-width:520px;margin:12px 0}
  .bar i{display:block;height:100%;width:0;background:var(--green);transition:width .3s}
  .center{padding:60px;text-align:center;color:var(--muted)}
  label.tick{display:flex;gap:8px;align-items:flex-start;line-height:1.4}
</style>
<div class="steps" id="steps"></div>
<div class="body" id="body"><div class="center">Loading...</div></div>
<div class="foot"><span class="msg" id="msg"></span><button id="back" type="button">Cancel</button><button id="third" type="button" hidden></button><button id="next" class="go" type="button" disabled>Next</button></div>
<script>
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function say(t, bad){ $('msg').textContent = t || ''; $('msg').className = 'msg' + (bad ? ' err' : ''); }
function call(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(ok, no){ var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, args); }); }
function rpc(name, args){ return call('rpc', name, args || []); }
function errText(e){ return (e && e.message) ? e.message : String(e); }
function queue(jobs, n){ var i = 0; function next(){ if (i >= jobs.length) return Promise.resolve(); var j = jobs[i++]; return j().then(next, next); } var w = []; for (var k = 0; k < (n || 3); k++) w.push(next()); return Promise.all(w); }
function plural(n, w){ return n + ' ' + w + (n === 1 ? '' : 's'); }

var S = { run: RUN, pages: [], per: 1, strip: 0.12, blankAll: false, files: [], saved: {}, busy: false };
var STEPS = ['Check the split and the name line', 'Cover the names and save', 'Done'];
function steps(n){
  var b = $('steps'); b.innerHTML = '';
  STEPS.forEach(function(t, i){ b.appendChild(el('span', i === n ? 'on' : (i < n ? 'done' : ''), (i + 1) + '. ' + t)); });
  b.appendChild(el('span', 'run', S.run));
}
$('back').onclick = function(){ if (!S.busy) google.script.host.close(); };
steps(0);

/* ---------- getting the scan ---------- */
function fromParent(){
  try { var q = parent.QUICK; if (q && q.run === RUN && q.files && q.files.length) { parent.QUICK = null; return q; } } catch (e) {}
  return null;
}
rpc('quickStart', [RUN]).then(function(r){
  if (r && r.area) { S.strip = r.area.strip; S.blankAll = r.area.blankAll; S.lastPer = r.area.per || 0; }
  var q = fromParent();
  if (q) return load(q.files, q.blank);
  picker();
}).catch(function(e){ $('body').innerHTML = ''; say(errText(e), true); });

function picker(){
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Pick the class scan'));
  b.appendChild(el('p', 'lead', 'One PDF of the whole class is best. Several PDFs work too (they go in name order). The names are covered here, in your browser, before anything is saved to Drive.'));
  var f = el('input'); f.type = 'file'; f.multiple = true; f.accept = '.pdf,application/pdf'; b.appendChild(f);
  f.onchange = function(){ var list = Array.prototype.slice.call(f.files || []); if (list.length) load(list, null); };
}
function isPdf(f){ return /[.]pdf$/i.test(f.name) || f.type === 'application/pdf'; }
function load(files, blank){
  files = Array.prototype.slice.call(files).filter(isPdf).sort(function(a, b){ return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }); });
  if (!files.length) { say('Pick a PDF of the scan.', true); return picker(); }
  S.files = files; S.pages = [];
  $('body').innerHTML = ''; $('body').appendChild(el('div', 'center', 'Opening the scan...'));
  var chain = Promise.resolve(), blankPages = 0;
  files.forEach(function(file){
    chain = chain.then(function(){ return file.arrayBuffer(); }).then(function(buf){ return openPdf(new Uint8Array(buf)); }).then(function(doc){
      for (var i = 1; i <= doc.numPages; i++) S.pages.push({ doc: doc, n: i });
    });
  });
  if (blank && isPdf(blank)) chain = chain.then(function(){ return blank.arrayBuffer().then(function(buf){ return openPdf(new Uint8Array(buf)); }).then(function(d){ blankPages = d.numPages; }).catch(function(){}); });
  chain.then(function(){
    var total = S.pages.length;
    if (!total) throw new Error('The scan has no pages.');
    var fits = [blankPages, S.lastPer].filter(function(k){ return k > 0 && total % k === 0; });
    S.per = fits.length ? fits[0] : (blankPages || S.lastPer || 1);
    say(''); check();
  }).catch(function(e){ say('Could not open the scan: ' + errText(e), true); picker(); });
}

/* ---------- drawing pages (all in this browser) ---------- */
function pageObj(i){ var p = S.pages[i]; if (!p.pg) p.pg = p.doc.getPage(p.n); return p.pg; }
function renderFull(i, widthPx){
  return pageObj(i).then(function(pg){
    var base = pg.getViewport({ scale: 1 });
    var vp = pg.getViewport({ scale: widthPx / base.width });
    var cv = document.createElement('canvas'); cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
    var x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height);
    return pg.render({ canvasContext: x, viewport: vp }).promise.then(function(){ return cv; });
  });
}
function drawTop(i, cv, widthPx, bottom){
  return renderFull(i, widthPx).then(function(full){
    var h = Math.max(1, Math.ceil(full.height * Math.min(1, bottom)));
    cv.width = full.width; cv.height = h;
    cv.getContext('2d').drawImage(full, 0, 0, full.width, h, 0, 0, full.width, h);
  });
}
function firsts(){ var t = []; for (var i = 0; i + S.per <= S.pages.length; i += S.per) t.push(i); return t; }
function even(){ return S.per >= 1 && S.pages.length % S.per === 0 && S.pages.length / S.per >= 1; }

/* ---------- step 1: the split and the name line, on one screen ---------- */
function check(){
  steps(0);
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Check the split and the name line'));
  var o = el('div', 'opts');
  o.appendChild(el('span', '', plural(S.pages.length, 'page') + ' scanned. Pages in each student’s test:'));
  var n = el('input'); n.type = 'number'; n.min = '1'; n.max = String(S.pages.length); n.value = String(S.per); o.appendChild(n);
  var sum = el('strong'); o.appendChild(sum);
  b.appendChild(o);
  var warn = el('div', 'box bad'); warn.hidden = true; b.appendChild(warn);
  var row = el('div', 'row'); b.appendChild(row);
  var left = el('div');
  left.appendChild(el('p', 'lead', 'Drag the red line just below the name. Everything above it is covered on the first page of every test.')).style.maxWidth = '520px';
  var big = el('div', 'big'); var cv = el('canvas'); big.appendChild(cv);
  var shade = el('div', 'shade'); big.appendChild(shade);
  var handle = el('div', 'handle'); handle.appendChild(el('b', '', 'drag')); big.appendChild(handle);
  left.appendChild(big); row.appendChild(left);
  var side = el('div', 'side'); row.appendChild(side);
  var lab = el('label', 'tick'); var cb = el('input'); cb.type = 'checkbox'; cb.checked = S.blankAll;
  lab.appendChild(cb); lab.appendChild(el('span', '', 'Also cover the top of every other page (students wrote their name on every page)'));
  side.appendChild(lab);
  side.appendChild(el('h3', '', 'The top of every test'));
  side.appendChild(el('p', 'lead', 'Each one should be a first page, with the name under the white. If one shows the middle of a test, the pages-per-test number is off or a page is missing.'));
  var mini = el('div', 'mini'); side.appendChild(mini);
  var minis = [];
  function place(){
    var pct = (S.strip * 100) + '%';
    shade.style.height = pct; handle.style.top = pct;
    minis.forEach(function(m){ m.shade.style.height = (100 * S.strip / m.bottom) + '%'; });
  }
  function split(){
    var k = parseInt(n.value, 10);
    S.per = k > 0 ? k : 1;
    mini.innerHTML = ''; minis = [];
    if (!even()) {
      sum.textContent = '';
      warn.hidden = false; warn.innerHTML = '';
      warn.appendChild(document.createTextNode(plural(S.pages.length, 'page') + ' don’t split evenly into tests of ' + S.per + '. A page may be missing or scanned twice. Fix the number, or do this test step by step (you click where each test starts). '));
      var alt = el('button', '', 'Do it step by step instead'); alt.type = 'button'; alt.onclick = stepByStep; warn.appendChild(alt);
      $('next').disabled = true; $('next').textContent = 'Cover the names and save';
      return;
    }
    warn.hidden = true;
    var t = firsts();
    sum.textContent = '= ' + plural(t.length, 'test');
    $('next').disabled = false; $('next').textContent = 'Cover the names and save ' + plural(t.length, 'test');
    var bottom = Math.min(1, Math.max(0.25, S.strip + 0.14));
    var jobs = [];
    t.forEach(function(first, k){
      var d = el('div'); var c2 = el('canvas'); d.appendChild(c2); var s2 = el('div', 'shade'); d.appendChild(s2); d.appendChild(el('span', 'cap', 'Test ' + (k + 1)));
      mini.appendChild(d); var m = { cv: c2, shade: s2, bottom: bottom }; minis.push(m);
      jobs.push(function(){ return drawTop(first, c2, 340, bottom); });
    });
    place(); queue(jobs, 4);
  }
  var timer = null;
  n.oninput = function(){ clearTimeout(timer); timer = setTimeout(split, 350); };
  cb.onchange = function(){ S.blankAll = cb.checked; };
  renderFull(0, 1040).then(function(full){ cv.width = full.width; cv.height = full.height; cv.getContext('2d').drawImage(full, 0, 0); place(); });
  split(); place();
  var dragging = false;
  function move(e){
    if (!dragging) return;
    var r = big.getBoundingClientRect();
    var y = (e.touches ? e.touches[0].clientY : e.clientY) - r.top;
    S.strip = Math.min(0.6, Math.max(0.02, y / r.height)); place();
    e.preventDefault();
  }
  handle.onmousedown = function(e){ dragging = true; e.preventDefault(); };
  big.onmousedown = function(e){ dragging = true; move(e); };
  document.onmousemove = move;
  document.onmouseup = function(){ if (dragging) { dragging = false; split(); } };
  $('next').onclick = save;
}

/* Uneven scan: the old way (upload the scan, then click where each test starts in Match names) */
function stepByStep(){
  S.busy = true; steps(1);
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Uploading the scan for the step-by-step way'));
  b.appendChild(el('p', 'lead', 'The scan goes to your private scan folder (it still has names). Next, Match names lets you click where each test starts.'));
  var bar = el('div', 'bar'); var fill = el('i'); bar.appendChild(fill); b.appendChild(bar);
  $('next').disabled = true; $('back').disabled = true;
  var total = S.files.reduce(function(s, x){ return s + x.size; }, 0), base = 0, chain = Promise.resolve();
  S.files.forEach(function(x, i){
    chain = chain.then(function(){
      say('Uploading ' + x.name + ' (' + (i + 1) + ' of ' + S.files.length + ')...');
      var start = base;
      return parent.uploadFile('scan', RUN, x, function(got){ fill.style.width = (100 * (start + got) / total) + '%'; }).then(function(){ base = start + x.size; });
    });
  });
  chain.then(function(){ S.busy = false; parent.quickToOld(RUN); }).catch(function(e){ S.busy = false; $('back').disabled = false; say('Upload stopped: ' + errText(e), true); });
}

/* ---------- step 2: cover the names and save ---------- */
function cropOf(full){
  var h = Math.max(1, Math.ceil(full.height * Math.min(1, S.strip + 0.015)));
  var w = Math.min(1000, full.width), sc = w / full.width;
  var c = document.createElement('canvas'); c.width = w; c.height = Math.max(1, Math.round(h * sc));
  var x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
  x.drawImage(full, 0, 0, full.width, h, 0, 0, c.width, c.height);
  return c.toDataURL('image/jpeg', 0.85).split(',')[1];
}
function save(){
  if (!even()) return;
  S.busy = true; steps(1);
  var t = firsts();
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Covering the names'));
  b.appendChild(el('p', 'lead', 'Your browser paints the name area white and turns every page into a flat picture, so the name is gone for good. Then Google reads each page once more: a test where a name still shows is held back for you, not sent to Rowan. Keep this open until it says Done.'));
  var bar = el('div', 'bar'); var fill = el('i'); bar.appendChild(fill); b.appendChild(bar);
  $('next').disabled = true; $('back').disabled = true;
  rpc('matchRemember', [S.strip, S.blankAll, S.per]).catch(function(){});
  var savedTests = [], done = 0, failed = null;
  function saveOne(first){
    var pages = [], crop = '', chain = Promise.resolve();
    for (var j = 0; j < S.per; j++) (function(j){
      chain = chain.then(function(){ return renderFull(first + j, 1700); }).then(function(full){
        if (j === 0) crop = cropOf(full);
        if (j === 0 || S.blankAll) { var x = full.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, full.width, Math.ceil(full.height * S.strip)); }
        pages.push(full.toDataURL('image/jpeg', 0.82).split(',')[1]);
        full.width = 1; full.height = 1;
      });
    })(j);
    return chain.then(function(){ return rpc('quickSave', [RUN, { pages: pages, crop: crop }]); }).then(function(r){
      S.saved[first] = true;
      if (r && r.test) savedTests.push(r.test);
      done++; fill.style.width = (55 * done / todo.length) + '%';
      say('Covered the names on ' + done + ' of ' + todo.length + ' tests...');
    }).catch(function(e){ failed = failed || e; });
  }
  function buildAll(){
    if (!savedTests.length) return Promise.resolve({ made: 0, held: 0 });
    var groups = [], built = 0, made = 0, held = 0;
    for (var g = 0; g < savedTests.length; g += 2) groups.push(savedTests.slice(g, g + 2));
    say('Checking each page for names and making the coded PDFs...');
    return queue(groups.map(function(grp){ return function(){
      return rpc('matchBuildTests', [RUN, grp]).then(function(r){
        built += grp.length; fill.style.width = (55 + 40 * built / savedTests.length) + '%';
        var c = r && r.counts && r.counts[RUN]; if (c) { made += c.made; held += c.held; }
        say('Made ' + built + ' of ' + savedTests.length + ' coded PDFs...');
      });
    }; }), 4).then(function(){ return { made: made, held: held }; });
  }
  var todo = t.filter(function(first){ return !S.saved[first]; });
  rpc('quickPrepare', [RUN]).then(function(){
    return queue(todo.map(function(first){ return function(){ return saveOne(first); }; }), 3);
  }).then(function(){
    return buildAll().catch(function(){ return { made: 0, held: 0, late: true }; });
  }).then(function(counts){
    return rpc('quickDone', [RUN]).catch(function(){}).then(function(){ return call('matchBuild').catch(function(){ return null; }); }).then(function(){ finish(counts, failed, t.length); });
  }).catch(function(e){ failed = failed || e; finish({ made: 0, held: 0 }, failed, t.length); });
}
function finish(counts, failed, total){
  S.busy = false; steps(2); fill100();
  var b = $('body'); b.innerHTML = '';
  var left = Object.keys(S.saved).length < total;
  b.appendChild(el('h2', '', left ? 'Stopped partway' : 'Done: the names are covered'));
  var lines = [];
  if (counts.made) lines.push(plural(counts.made, 'test') + ' saved in “2 Ready for Claude” with codes, no names.');
  if (counts.held) lines.push(plural(counts.held, 'test') + ' held back because a name may still show. They are listed on the test’s card: open one, and if no name shows, send it to Rowan.');
  if (!counts.made && !counts.held && !left) lines.push('Saved. The coded PDFs are still being made (auto-run finishes them within about 10 minutes, or click Refresh on the home page in a minute).');
  if (left) lines.push('Stopped after ' + Object.keys(S.saved).length + ' of ' + total + ' tests: ' + errText(failed) + '. Click Try the rest again. The ones already saved stay saved.');
  else {
    lines.push('');
    lines.push('Next: Download for Rowan, drag the zip into your Rowan chat and say “grade.”');
    lines.push('While Rowan grades, match the names. Do it any time before you send grades to Canvas; each grade stays with its test.');
  }
  b.appendChild(el('div', 'box' + (left ? ' bad' : ''), lines.join(String.fromCharCode(10))));
  say('');
  $('back').disabled = false; $('back').textContent = 'Close';
  if (left) {
    $('next').disabled = false; $('next').textContent = 'Try the rest again'; $('next').onclick = save;
    return;
  }
  $('third').hidden = false; $('third').textContent = 'Match names'; $('third').onclick = function(){ parent.quickAfter(RUN, 'names'); };
  $('next').disabled = false; $('next').textContent = 'Download for Rowan'; $('next').onclick = function(){ parent.quickAfter(RUN, 'zip'); };
}
function fill100(){ var f = document.querySelector('.bar i'); if (f) f.style.width = '100%'; }
</script>
</body>
`;

const MATCH_PAGE_HTML = `
<body>
<style>
  :root{--fg:#17202e;--muted:#566376;--line:#d8dee8;--soft:#f2f4f8;--blue:#23395d;--blue-soft:#e6ebf5;--green:#0b6e5f;--green-soft:#e0f2ee;--red:#b42318;--amber-soft:#fff3d1}
  *{box-sizing:border-box}
  body{margin:0;font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;font-size:14px;color:var(--fg);background:#fff;height:100vh;display:flex;flex-direction:column}
  .steps{display:flex;gap:6px;padding:10px 16px;border-bottom:1px solid var(--line);align-items:center;flex-wrap:wrap}
  .steps span{padding:5px 10px;border-radius:14px;background:var(--soft);color:var(--muted);font-size:13px}
  .steps span.on{background:var(--blue);color:#fff;font-weight:bold}
  .steps span.done{background:var(--green-soft);color:var(--green)}
  .steps .run{margin-left:auto;font-weight:bold;color:var(--fg);background:none}
  .body{flex:1;overflow:auto;padding:16px 20px;min-height:0}
  .foot{display:flex;gap:10px;align-items:center;padding:10px 16px;border-top:1px solid var(--line)}
  .foot .msg{flex:1;color:var(--muted)}
  .foot .msg.err{color:var(--red);font-weight:bold}
  button{font-size:14px;padding:8px 14px;border-radius:6px;border:1px solid var(--line);background:#fff;cursor:pointer}
  button.go{background:var(--blue);color:#fff;border-color:var(--blue);font-weight:bold}
  button:disabled{opacity:.5;cursor:default}
  h2{font-size:18px;margin:0 0 6px}
  p.lead{margin:0 0 14px;color:var(--muted);max-width:820px;line-height:1.45}
  .grid{display:flex;flex-wrap:wrap;gap:10px}
  .thumb{width:124px;border:2px solid var(--line);border-radius:6px;padding:4px;cursor:pointer;background:#fff;position:relative;text-align:center}
  .thumb canvas{width:112px;display:block;margin:0 auto;background:var(--soft);min-height:140px}
  .thumb .cap{font-size:11px;color:var(--muted);margin-top:3px}
  .thumb.start{border-color:var(--blue);background:var(--blue-soft)}
  .thumb.start .cap{color:var(--blue);font-weight:bold}
  .thumb .flag{position:absolute;top:6px;right:6px;background:#fff3cd;color:#6b4e00;font-size:10px;padding:1px 4px;border-radius:3px}
  .row{display:flex;gap:16px;align-items:flex-start;flex-wrap:wrap}
  .opts{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:14px}
  .opts input[type=number]{width:60px;font-size:14px;padding:5px}
  .big{position:relative;width:560px;max-width:100%;border:1px solid var(--line);background:var(--soft)}
  .big canvas{width:100%;display:block}
  .shade{position:absolute;left:0;right:0;top:0;background:rgba(255,255,255,.88);border-bottom:3px solid var(--red);pointer-events:none}
  .handle{position:absolute;left:0;right:0;height:22px;margin-top:-11px;cursor:ns-resize}
  .handle b{position:absolute;right:6px;top:2px;background:var(--red);color:#fff;font-size:11px;padding:2px 6px;border-radius:3px}
  .side{flex:1;min-width:260px}
  .mini{display:flex;flex-wrap:wrap;gap:8px}
  .mini>div{position:relative;width:150px;border:1px solid var(--line)}
  .mini canvas{width:100%;display:block}
  .who{display:grid;grid-template-columns:70px 1fr 300px;gap:10px 14px;align-items:center}
  .who .crop{border:1px solid var(--line);background:var(--soft);min-height:40px}
  .who .crop canvas{width:100%;display:block}
  .who select{font-size:14px;padding:6px;width:100%}
  .who .n{font-weight:bold}
  .who .n small{display:block;font-weight:normal;color:var(--muted)}
  .warn{color:var(--red);font-size:12px;margin-top:3px}
  .guess{color:var(--green);font-size:12px;margin-top:3px}
  .bar{height:10px;background:var(--soft);border-radius:5px;overflow:hidden;max-width:520px;margin:12px 0}
  .bar i{display:block;height:100%;width:0;background:var(--green);transition:width .3s}
  .box{background:var(--soft);border-radius:8px;padding:14px 16px;max-width:760px;line-height:1.5;white-space:pre-wrap}
  .center{padding:60px;text-align:center;color:var(--muted)}
  button{font-family:inherit}
  button:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
</style>
<div class="steps" id="steps"></div>
<div class="body" id="body"><div class="center">Loading...</div></div>
<div class="foot"><span class="msg" id="msg"></span><button id="back" type="button">Back</button><button id="next" class="go" type="button">Next</button></div>
<script>
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function say(t, bad){ $('msg').textContent = t || ''; $('msg').className = 'msg' + (bad ? ' err' : ''); }
function call(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(ok, no){ var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, args); }); }

var STEPS = ['Where tests start', 'Name area', 'Who is it', 'Save'];
var S = { step: 0, run: '', pages: [], starts: {}, students: [], strip: 0.12, blankAll: false, who: {}, docs: {} };

function steps(){
  var b = $('steps'); b.innerHTML = '';
  STEPS.forEach(function(t, i){
    var c = el('span', i === S.step ? 'on' : (i < S.step ? 'done' : ''), (i + 1) + '. ' + t);
    if (i < 3 && i !== S.step && S.pages.length) { c.style.cursor = 'pointer'; c.title = 'Go to this step'; c.onclick = function(){ go(i); }; }   /* version 32 */
    b.appendChild(c);
  });
  if (S.run) b.appendChild(el('span', 'run', S.run));
  $('back').disabled = S.step === 0;
}

/* ---------- pages ---------- */
/* Version 25: pages come straight from Drive to this browser (fast); the old way is the backup */
var TOKEN_P = null, TOKEN_AT = 0;
function token(){ if (TOKEN_P && Date.now() - TOKEN_AT < 40 * 60 * 1000) return TOKEN_P; TOKEN_AT = Date.now(); TOKEN_P = call('rpc', 'webDriveToken', []).catch(function(e){ TOKEN_P = null; throw e; }); return TOKEN_P; }
function driveBytes(id){
  return token().then(function(t){ return fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?alt=media', { headers: { Authorization: 'Bearer ' + t } }); })
    .then(function(r){ if (!r.ok) throw new Error('Drive ' + r.status); return r.arrayBuffer(); }).then(function(b){ return new Uint8Array(b); });
}
function doc(p){
  if (S.docs[p.fileId]) return S.docs[p.fileId];
  S.docs[p.fileId] = driveBytes(p.fileId).catch(function(){
    return call('matchPage', p.fileId).then(function(b64){
      var raw = atob(b64), bytes = new Uint8Array(raw.length);
      for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
      return bytes;
    });
  }).then(function(bytes){ return openPdf(bytes).then(function(d){ return d.getPage(1); }); });
  return S.docs[p.fileId];
}
/* Draws page p into canvas cv, widthPx wide. top/bottom = the part of the page to show (0 to 1). white = blank the top this much. */
function draw(p, cv, widthPx, opts){
  opts = opts || {};
  return doc(p).then(function(pg){
    var base = pg.getViewport({ scale: 1 });
    var vp = pg.getViewport({ scale: widthPx / base.width });
    var full = document.createElement('canvas'); full.width = Math.round(vp.width); full.height = Math.round(vp.height);
    var fx = full.getContext('2d'); fx.fillStyle = '#fff'; fx.fillRect(0, 0, full.width, full.height);
    return pg.render({ canvasContext: fx, viewport: vp }).promise.then(function(){
      if (opts.white) { fx.fillStyle = '#fff'; fx.fillRect(0, 0, full.width, Math.ceil(full.height * opts.white)); }
      var t = opts.top || 0, btm = opts.bottom || 1;
      var y0 = Math.floor(full.height * t), h = Math.max(1, Math.ceil(full.height * (btm - t)));
      cv.width = full.width; cv.height = h;
      cv.getContext('2d').drawImage(full, 0, y0, full.width, h, 0, 0, full.width, h);
      return full;
    });
  });
}
function queue(jobs, n){ var i = 0; function next(){ if (i >= jobs.length) return Promise.resolve(); var j = jobs[i++]; return j().catch(function(){}).then(next); } var w = []; for (var k = 0; k < (n || 6); k++) w.push(next()); return Promise.all(w); }

/* ---------- tests from the starts ---------- */
function tests(){
  var out = [], cur = null;
  S.pages.forEach(function(p, i){
    if (S.starts[i] || !cur) { cur = { first: i, pages: [] }; out.push(cur); }
    cur.pages.push(i);
  });
  return out;
}

/* ---------- step 0: pick the test, then load ---------- */
call('matchList').then(function(list){
  if (typeof RUN !== 'undefined' && RUN && list.some(function(x){ return x.run === RUN; })) return load(RUN);   /* version 32: opened from a test's card */
  if (!list.length) { $('body').innerHTML = ''; $('body').appendChild(el('div', 'center', 'No scanned tests are ready yet. Put the class scan in the test’s scan folder (Anonymizer > Paper tests > Make a scan folder), wait for auto-run or click Process the Inbox, then open this again.')); $('next').disabled = true; $('back').disabled = true; return; }
  if (list.length === 1) return load(list[0].run);
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Which test?'));
  var sel = el('select'); sel.style.cssText = 'font-size:15px;padding:6px;min-width:320px';
  list.forEach(function(x){ var o = el('option', '', x.run + ' (' + x.pages + ' pages)' + (x.waiting ? ', more scans still being read' : '')); o.value = x.run; sel.appendChild(o); });
  b.appendChild(sel);
  $('next').onclick = function(){ load(sel.value); };
}).catch(function(e){ say(e.message || String(e), true); });

function load(run){
  S.run = run; say('Loading the pages...');
  call('matchData', run).then(function(d){
    S.pages = d.pages; S.students = d.students; S.starts = {};
    (d.starts || [0]).forEach(function(i){ S.starts[i] = true; });
    S.guessStarts = JSON.parse(JSON.stringify(S.starts));
    /* Version 32: skip the steps that don't need you. An even split (every test the same number of pages, no more
       tests than students) skips "where tests start"; the name line from last time skips "name area". */
    if (d.area) { S.strip = d.area.strip; S.blankAll = d.area.blankAll; }
    var t = tests(), sizes = {};
    t.forEach(function(x){ sizes[x.pages.length] = true; });
    S.even = t.length > 1 && Object.keys(sizes).length === 1 && t.length <= S.students.length;
    S.skipSplit = S.even; S.skipStrip = S.even && !!d.area;
    say(''); go(S.skipSplit ? (S.skipStrip ? 2 : 1) : 0);
  }).catch(function(e){ say(e.message || String(e), true); });
}

function go(n){
  S.step = n; steps(); say('');
  $('next').disabled = false; $('next').textContent = n === 3 ? 'Remove names and save' : 'Next';
  [stepSplit, stepStrip, stepWho, stepSave][n]();
}
$('back').onclick = function(){ if (S.step > 0) go(S.step - 1); };

/* Version 32: says what was skipped, with a way back */
function skipNote(b, here){
  var bits = [];
  if (S.skipSplit && here >= 1) {
    var t = tests();
    bits.push(['Split into ' + t.length + ' tests of ' + t[0].pages.length + ' page' + (t[0].pages.length === 1 ? '' : 's') + ' each. ', 'Check the split', 0]);
  }
  if (S.skipStrip && here >= 2) bits.push(['Name area: the same as last time. ', 'Change it', 1]);
  if (!bits.length) return;
  var p = el('p', 'lead'); p.style.cssText = 'background:var(--blue-soft);border-radius:6px;padding:8px 12px;color:var(--fg)';
  bits.forEach(function(x, i){
    if (i) p.appendChild(document.createTextNode(' '));
    p.appendChild(document.createTextNode(x[0]));
    var a = el('button', '', x[1]); a.type = 'button'; a.style.cssText = 'padding:2px 8px;font-size:13px';
    a.onclick = function(){ if (x[2] === 0) S.skipSplit = false; else S.skipStrip = false; go(x[2]); };
    p.appendChild(a);
  });
  b.appendChild(p);
}

/* ---------- step 1: where each test starts ---------- */
function stepSplit(){
  var b = $('body'); b.innerHTML = '';
  b.appendChild(el('h2', '', 'Where does each student’s test start?'));
  b.appendChild(el('p', 'lead', 'The blue pages start a new test. Click a page to change it. Check that every first page is blue and nothing else is.'));
  var o = el('div', 'opts');
  var auto = el('button', '', 'Use the tool’s guess'); auto.type = 'button';
  var n = el('input'); n.type = 'number'; n.min = '1'; n.value = String(Math.max(1, Math.round(S.pages.length / Math.max(1, tests().length))));
  var every = el('button', '', 'Every'); every.type = 'button';
  o.appendChild(auto); o.appendChild(el('span', '', 'or a new test')); o.appendChild(every); o.appendChild(n); o.appendChild(el('span', '', 'pages'));
  var sum = el('strong'); sum.style.marginLeft = '12px'; o.appendChild(sum);
  b.appendChild(o);
  var g = el('div', 'grid'); b.appendChild(g);
  var cells = [];
  function paint(){
    var t = tests(), counts = {};
    t.forEach(function(x){ counts[x.pages.length] = (counts[x.pages.length] || 0) + 1; });
    var most = Object.keys(counts).sort(function(a, c){ return counts[c] - counts[a]; })[0];
    sum.textContent = t.length + ' test' + (t.length === 1 ? '' : 's') + ', most have ' + most + ' page' + (most === '1' ? '' : 's') + '.';
    var ti = 0;
    cells.forEach(function(c, i){
      if (S.starts[i] || i === 0) ti++;
      c.className = 'thumb' + (S.starts[i] || i === 0 ? ' start' : '');
      c.cap.textContent = (S.starts[i] || i === 0) ? 'Test ' + ti + ' starts' : 'page ' + (i + 1);
    });
  }
  auto.onclick = function(){ S.starts = JSON.parse(JSON.stringify(S.guessStarts)); paint(); };
  every.onclick = function(){ var k = Math.max(1, parseInt(n.value, 10) || 1); S.starts = {}; for (var i = 0; i < S.pages.length; i += k) S.starts[i] = true; paint(); };
  var jobs = [];
  S.pages.forEach(function(p, i){
    var c = el('div', 'thumb'); var cv = el('canvas'); c.appendChild(cv); c.cap = el('div', 'cap'); c.appendChild(c.cap);
    if (p.name === 'Y') c.appendChild(el('span', 'flag', 'name'));
    if (p.blank) c.appendChild(el('span', 'flag', 'blank'));
    c.onclick = function(){ if (i === 0) return; if (S.starts[i]) delete S.starts[i]; else S.starts[i] = true; paint(); };
    g.appendChild(c); cells.push(c);
    jobs.push(function(){ return draw(p, cv, 224); });
  });
  paint(); queue(jobs);
  $('next').onclick = function(){ S.starts[0] = true; go(1); };
}

/* ---------- step 2: the name area ---------- */
function stepStrip(){
  var b = $('body'); b.innerHTML = '';
  var t = tests();
  b.appendChild(el('h2', '', 'Drag the red line just below where the name is written'));
  skipNote(b, 1);
  b.appendChild(el('p', 'lead', 'Everything above the line is blanked out on the first page of every test. Leave the first question below the line. The small pages on the right show other students’ tests, so you can check their names are covered too. The tool remembers this line: if your next test has the name in the same spot, you can skip this step.'));
  var row = el('div', 'row'); b.appendChild(row);
  var big = el('div', 'big'); var cv = el('canvas'); big.appendChild(cv);
  var shade = el('div', 'shade'); big.appendChild(shade);
  var handle = el('div', 'handle'); handle.appendChild(el('b', '', 'drag')); big.appendChild(handle);
  row.appendChild(big);
  var side = el('div', 'side'); row.appendChild(side);
  var lab = el('label'); var cb = el('input'); cb.type = 'checkbox'; cb.checked = S.blankAll;
  lab.appendChild(cb); lab.appendChild(el('span', '', ' Also blank the top of every other page (use this if students write their name on every page)'));
  side.appendChild(lab);
  side.appendChild(el('p', 'lead', 'Pages where the tool read a name are blanked the same way automatically. If a name is still found after blanking, that test is held back for you and not sent to Rowan.'));
  var mini = el('div', 'mini'); side.appendChild(mini);
  var minis = [];
  t.slice(1, 7).forEach(function(x){ var d = el('div'); var c2 = el('canvas'); d.appendChild(c2); var s2 = el('div', 'shade'); d.appendChild(s2); mini.appendChild(d); minis.push({ p: S.pages[x.first], cv: c2, shade: s2 }); });
  function place(){
    var pct = (S.strip * 100) + '%';
    shade.style.height = pct; handle.style.top = pct;
    minis.forEach(function(m){ m.shade.style.height = pct; });
  }
  cb.onchange = function(){ S.blankAll = cb.checked; };
  draw(S.pages[t[0].first], cv, 1100).then(place);
  queue(minis.map(function(m){ return function(){ return draw(m.p, m.cv, 300); }; }));
  place();
  var dragging = false;
  function move(e){
    if (!dragging) return;
    var r = big.getBoundingClientRect();
    var y = (e.touches ? e.touches[0].clientY : e.clientY) - r.top;
    S.strip = Math.min(0.6, Math.max(0.02, y / r.height)); place();
    e.preventDefault();
  }
  handle.onmousedown = function(e){ dragging = true; e.preventDefault(); };
  big.onmousedown = function(e){ dragging = true; move(e); };
  document.onmousemove = move; document.onmouseup = function(){ dragging = false; };
  $('next').onclick = function(){ go(2); };
}

/* ---------- step 3: who is each test ---------- */
/* Version 32: tests the tool could read a name on are filled in and listed after the ones that need you */
function stepWho(){
  var b = $('body'); b.innerHTML = '';
  var t = tests();
  b.appendChild(el('h2', '', 'Whose test is each one?'));
  skipNote(b, 2);
  var known = {};
  S.students.forEach(function(s){ known[s.id] = s; });
  t.forEach(function(x){ var p = S.pages[x.first]; if (S.who[x.first] === undefined && p.guess && known[p.guess] && !known[p.guess].taken) S.who[x.first] = p.guess; });
  var guessed = {};
  t.forEach(function(x){ var g = S.pages[x.first].guess; if (g && S.who[x.first] === g) guessed[g] = (guessed[g] || 0) + 1; });
  var sure = [], need = [];
  S.sure = S.sure || {};   /* each test stays in the list it started in, so nothing jumps around when you come back */
  t.forEach(function(x, k){
    var g = S.pages[x.first].guess;
    if (S.sure[x.first] === undefined) S.sure[x.first] = !!g && S.who[x.first] === g && guessed[g] === 1;
    (S.sure[x.first] ? sure : need).push({ x: x, k: k });
  });
  b.appendChild(el('p', 'lead', need.length
    ? need.length + ' test' + (need.length === 1 ? '' : 's') + ' need' + (need.length === 1 ? 's' : '') + ' you: pick the student. ' + (sure.length ? sure.length + ' more ' + (sure.length === 1 ? 'is' : 'are') + ' filled in from the name the tool read (below). Glance down that list too. ' : '') + 'Pick “Not sure” to keep a test out and grade it by hand.'
    : 'The tool read the name on every test and filled them all in. Glance down the list: the name on the left should match the pick on the right.'));
  var selects = [], jobs = [];
  function row(grid, item){
    var x = item.x, k = item.k, p = S.pages[x.first];
    var n = el('div', 'n', 'Test ' + (k + 1)); n.appendChild(el('small', '', x.pages.length + ' page' + (x.pages.length === 1 ? '' : 's')));
    var crop = el('div', 'crop'); var cv = el('canvas'); crop.appendChild(cv);
    var cell = el('div'); var sel = el('select');
    var o0 = el('option', '', 'Pick the student...'); o0.value = ''; sel.appendChild(o0);
    var oh = el('option', '', 'Not sure (keep it out, I’ll grade it by hand)'); oh.value = 'hold'; sel.appendChild(oh);
    S.students.forEach(function(s){ var o = el('option', '', s.label + (s.taken ? '  (already saved)' : '')); o.value = s.id; sel.appendChild(o); });
    var key = x.first;
    if (S.who[key] !== undefined) sel.value = S.who[key];
    var note = el('div', ''); cell.appendChild(sel); cell.appendChild(note);
    sel.onchange = function(){ S.who[key] = sel.value; check(); };
    selects.push({ sel: sel, note: note, key: key, guess: p.guess || '' });
    grid.appendChild(n); grid.appendChild(crop); grid.appendChild(cell);
    jobs.push(function(){ return draw(p, cv, 900, { top: 0, bottom: Math.min(1, S.strip + 0.05) }); });
  }
  if (need.length) {
    if (sure.length) b.appendChild(el('h2', '', 'Needs you')).style.cssText = 'font-size:15px;margin:6px 0 8px';
    var g1 = el('div', 'who'); b.appendChild(g1);
    need.forEach(function(it){ row(g1, it); });
  }
  if (sure.length) {
    if (need.length) b.appendChild(el('h2', '', 'Filled in from the name the tool read')).style.cssText = 'font-size:15px;margin:22px 0 8px';
    var g2 = el('div', 'who'); b.appendChild(g2);
    sure.forEach(function(it){ row(g2, it); });
  }
  function check(){
    var used = {};
    selects.forEach(function(x){ if (x.sel.value && x.sel.value !== 'hold') used[x.sel.value] = (used[x.sel.value] || 0) + 1; });
    var missing = 0, dup = 0;
    selects.forEach(function(x){
      x.note.className = ''; x.note.textContent = '';
      if (!x.sel.value) missing++;
      else if (x.sel.value !== 'hold' && used[x.sel.value] > 1) { dup++; x.note.className = 'warn'; x.note.textContent = 'This student is picked for more than one test.'; }
      else if (x.guess && x.sel.value === x.guess) { x.note.className = 'guess'; x.note.textContent = 'Filled in from the name the tool read.'; }
    });
    $('next').disabled = missing > 0 || dup > 0;
    say(missing ? missing + ' test(s) still need a student.' : (dup ? 'One student is picked twice.' : 'All set. Next removes the names and saves.'), dup > 0);
  }
  check(); queue(jobs);
  $('next').onclick = function(){ go(3); };
}

/* ---------- step 4: blank the names and save ---------- */
function stepSave(){
  var b = $('body'); b.innerHTML = '';
  var t = tests();
  var keep = t.filter(function(x){ return S.who[x.first] && S.who[x.first] !== 'hold'; }).length;
  b.appendChild(el('h2', '', 'Ready to remove the names'));
  b.appendChild(el('p', 'lead', keep + ' test(s) will have the name area blanked and go to “2 Ready for Claude.” ' + (t.length - keep) + ' marked “Not sure” stay in your private folder. Your browser paints the name area white and saves each of those pages as a flat picture, so the name is gone for good.'));
  var bar = el('div', 'bar'); var fill = el('i'); bar.appendChild(fill); b.appendChild(bar);
  var out = el('div', 'box', ''); out.style.display = 'none'; b.appendChild(out);
  $('next').onclick = function(){
    $('next').disabled = true; $('back').disabled = true;
    call('rpc', 'matchRemember', [S.strip, S.blankAll]).catch(function(){});   /* version 32 */
    /* Version 25: three tests save at once, then the coded PDFs are built four at a time */
    var savedTests = [], doneCount = 0, failed = null;
    function saveOne(x){
      var who = S.who[x.first];
      var need = who === 'hold' ? [] : x.pages.filter(function(pi, j){ return j === 0 || S.blankAll || S.pages[pi].name === 'Y'; });
      var clean = [];
      var chain = Promise.resolve();
      need.forEach(function(pi){
        chain = chain.then(function(){
          var cv = document.createElement('canvas');
          return draw(S.pages[pi], cv, 1700, { white: S.strip }).then(function(full){
            clean.push({ seq: S.pages[pi].seq, jpg: full.toDataURL('image/jpeg', 0.85).split(',')[1] });
          });
        });
      });
      return chain.then(function(){
        return call('matchSave', S.run, { pages: x.pages.map(function(pi){ return S.pages[pi].seq; }), studentId: who, clean: clean });
      }).then(function(r){
        if (r && r.test) savedTests.push(r.test);
        doneCount++; fill.style.width = (50 * doneCount / t.length) + '%';
        say('Removed the names on ' + doneCount + ' of ' + t.length + ' tests...');
      }).catch(function(e){ failed = failed || e; });
    }
    function buildAll(){
      if (!savedTests.length) return Promise.resolve();
      say('Making the coded PDFs (several at once)...');
      var groups = [], built = 0, made = 0, held = 0;
      for (var g = 0; g < savedTests.length; g += 2) groups.push(savedTests.slice(g, g + 2));
      return call('rpc', 'matchPrepareBuild', [S.run]).then(function(){
        return queue(groups.map(function(grp){ return function(){
          return call('rpc', 'matchBuildTests', [S.run, grp]).then(function(r){
            built += grp.length; fill.style.width = (50 + 50 * built / savedTests.length) + '%';
            var c = r && r.counts && r.counts[S.run]; if (c) { made += c.made; held += c.held; }
            say('Made ' + built + ' of ' + savedTests.length + ' coded PDFs...');
          });
        }; }), 4);
      }).then(function(){ S.buildMade = made; S.buildHeld = held; });
    }
    function one(){
      return queue(t.map(function(x){ return function(){ return saveOne(x); }; }), 3).then(function(){
        if (failed) throw failed;
        return buildAll().catch(function(){}).then(finish);
      });
    }
    function finish(){
      say('Finishing up...');
      return call('matchBuild').then(function(r){
        if (S.buildMade || S.buildHeld) {
          var extra = (r && r.message) ? r.message : '';
          r = { message: S.run + ': ' + S.buildMade + ' test(s) saved in “2 Ready for Claude”' + (S.buildHeld ? ', ' + S.buildHeld + ' held back for you to check (a name may still show)' : '') + '.' + (extra ? ' ' + extra : '') };
        }
        out.style.display = 'block';
        out.textContent = (r && r.message) ? r.message + '\\n\\nNext: tell Rowan “grade.” You can close this window.'
          : 'Saved. The coded PDFs will be made by auto-run within about 10 minutes (or click Anonymizer > 2. Process the Inbox now). Then tell Rowan “grade.”';
        say(''); $('next').textContent = 'Close'; $('next').disabled = false;
        $('next').onclick = function(){ google.script.host.close(); };
      }).catch(function(){
        out.style.display = 'block';
        out.textContent = 'Saved. Click Anonymizer > 2. Process the Inbox to make the coded PDFs (or wait for auto-run). Then tell Rowan “grade.”';
        say(''); $('next').textContent = 'Close'; $('next').disabled = false;
        $('next').onclick = function(){ google.script.host.close(); };
      });
    }
    one().catch(function(e){ say('Stopped: ' + ((e && e.message) || e) + '. The tests that saved are kept; open this window again to finish the rest.', true); });
  };
}
</script>
</body>`;

/* ============================ AUTO-RUN ============================ */

function autoRunIsOn_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'autoProcess');
}

function toggleAutoRun() {
  const ui = SpreadsheetApp.getUi();
  if (autoRunIsOn_()) {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoProcess').forEach(t => ScriptApp.deleteTrigger(t));
    ui.alert('Auto-run is OFF. Use Process the Inbox when you want files cleaned.');
    return;
  }
  ScriptApp.newTrigger('autoProcess').timeBased().everyMinutes(10).create();
  ui.alert('Auto-run is ON',
    'Every 10 minutes the tool cleans any files sitting in an assignment folder inside the Inbox ' +
    '(that is where Pull submissions puts them). No clicking and no "Not done yet."\n\n' +
    'Loose files dropped straight into the Inbox still need Process the Inbox, because the tool has to ask which assignment they belong to.',
    ui.ButtonSet.OK);
}

function makeAssignmentInbox() {
  showNamePicker_('inbox', 'Make an Inbox folder',
    'Which assignment is the folder for? Pick an earlier one or type a new name.', true);
}

function makeAssignmentInboxFor_(run) {
  const ui = SpreadsheetApp.getUi();
  const fo = folderByName_(folders_().inbox, run);
  const html = HtmlService.createHtmlOutput('<div style="font-family:Arial;font-size:14px"><p>Drop files for <b>' +
    run.replace(/</g, '&lt;') + '</b> here:</p><p><a target="_blank" href="' + fo.getUrl() + '">Open the folder</a></p></div>')
    .setWidth(360).setHeight(130);
  ui.showModelessDialog(html, 'Inbox folder ready');
}

/* ============================== CANVAS ============================ */
/*
 * Optional. Uses YOUR Canvas access token, stored only in your Google account
 * (this script's private user settings). Student work goes Canvas -> your
 * school Google Drive and grades go your Google Sheet -> Canvas. Nothing here
 * sends names to Claude.
 */

const TAB_CANVAS = 'Canvas Assignments';
const TAB_PULLS = 'Canvas Pulls';

function canvasSettings_() {
  const base = PropertiesService.getDocumentProperties().getProperty('CANVAS_BASE');
  const token = PropertiesService.getUserProperties().getProperty('CANVAS_TOKEN');
  if (!base || !token) throw new Error('Canvas is not connected yet. Use Anonymizer > Canvas > Connect to Canvas first.');
  return { base: base, token: token };
}

function canvasFetch_(pathOrUrl, opts) {
  const s = canvasSettings_();
  const url = /^https?:/.test(pathOrUrl) ? pathOrUrl : s.base + pathOrUrl;
  const o = Object.assign({ muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + s.token } }, opts || {});
  const resp = patientFetch_(url, o, !o.method || String(o.method).toLowerCase() === 'get');   // version 30: waits when Canvas says slow down
  const code = resp.getResponseCode();
  if (throttled_(resp)) throw new Error('Canvas is busy and asked the tool to slow down. Wait a minute and try again.');
  if (code === 401) throw new Error('Canvas said the token is not valid (401) for ' + url.replace(s.base, '').split('?')[0] + '. Make a new token and use Connect to Canvas again.');
  if (code >= 400) throw new Error('Canvas error ' + code + ' for ' + url.replace(s.base, ''));
  return resp;
}

/** The "ktufsd.instructure.com" part of a web address, lowercase. */
function hostOf_(url) {
  const m = String(url || '').match(/^https?:\/\/([^\/?#]+)/i);
  return m ? m[1].toLowerCase() : '';
}

/**
 * Downloads one submitted file and returns it as a blob.
 * A Canvas file link sends you on to Canvas's file server, a different web
 * address. The token is sent ONLY to the Canvas address you connected with;
 * the file server gets the link Canvas made for it, without the token
 * (sending the token there is what caused the 401 in version 5).
 */
function canvasDownload_(url) {
  const s = canvasSettings_();
  const baseHost = hostOf_(s.base);
  let next = url;
  for (let hop = 0; hop < 8; hop++) {
    const o = { muteHttpExceptions: true, followRedirects: false };
    if (hostOf_(next) === baseHost) o.headers = { Authorization: 'Bearer ' + s.token };
    let resp = patientFetch_(next, o, true);
    let code = resp.getResponseCode();
    if ((code === 401 || code === 403) && o.headers) {   // the link may carry its own permission; try it without the token
      delete o.headers;
      resp = UrlFetchApp.fetch(next, o);
      code = resp.getResponseCode();
    }
    if (code >= 300 && code < 400) {
      const h = resp.getHeaders() || {};
      const loc = h['Location'] || h['location'];
      if (!loc) throw new Error('Canvas sent the download somewhere without saying where');
      next = /^https?:/i.test(loc) ? loc
        : (String(next).match(/^https?:\/\/[^\/?#]+/i)[0] + (loc.charAt(0) === '/' ? '' : '/') + loc);
      continue;
    }
    if (code >= 400) throw new Error('the file would not download (error ' + code + ' from ' + hostOf_(next) + ')');
    return resp.getBlob();
  }
  throw new Error('the file download was sent on too many times');
}

/** GET every page of a Canvas list. */
function canvasGetAll_(path) {
  let url = canvasSettings_().base + path + (path.indexOf('?') > -1 ? '&' : '?') + 'per_page=100';
  const out = [];
  while (url) {
    const resp = canvasFetch_(url);
    JSON.parse(resp.getContentText()).forEach(x => out.push(x));
    const link = String(resp.getHeaders()['Link'] || resp.getHeaders()['link'] || '');
    const next = link.split(',').filter(p => /rel="next"/.test(p))[0];
    url = next ? next.match(/<([^>]+)>/)[1] : null;
  }
  return out;
}

function connectCanvas() {
  const ui = SpreadsheetApp.getUi();
  const r1 = ui.prompt('Connect to Canvas (1 of 2)',
    'Paste the web address you use for Canvas, for example https://ktufsd.instructure.com',
    ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const m = r1.getResponseText().trim().match(/^(https?:\/\/[^\/\s]+)/i);
  if (!m) { ui.alert('That does not look like a web address. Try again.'); return; }
  const r2 = ui.prompt('Connect to Canvas (2 of 2)',
    'Paste your Canvas access token.\n\nTo make one: in Canvas click Account > Settings, scroll to "Approved Integrations," ' +
    'click "+ New Access Token," name it "Student Work Anonymizer," set an expiration date (end of the school year), and copy the token.\n\n' +
    'The token is saved only in your own Google account. Never paste it anywhere else, including chats with Claude.',
    ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  PropertiesService.getDocumentProperties().setProperty('CANVAS_BASE', m[1].toLowerCase());
  PropertiesService.getUserProperties().setProperty('CANVAS_TOKEN', r2.getResponseText().trim());
  try {
    canvasFetch_('/api/v1/users/self');
    ensureSheet_(TAB_CANVAS, ['Assignment', 'Canvas link', 'Course ID', 'Assignment ID', 'Last pulled']);
    ensureSheet_(TAB_PULLS, ['Assignment', 'Canvas ID', 'Attempt', 'Pulled']);
    ui.alert('Connected to Canvas. You can now use Pull submissions, Send grades, and Update roster.');
  } catch (e) {
    PropertiesService.getUserProperties().deleteProperty('CANVAS_TOKEN');
    ui.alert('Could not connect', e.message + '\n\nIf your district does not allow access tokens, keep using Download Submissions and the gradebook import.', ui.ButtonSet.OK);
  }
}

function disconnectCanvas() {
  PropertiesService.getUserProperties().deleteProperty('CANVAS_TOKEN');
  SpreadsheetApp.getUi().alert('Disconnected. The token was removed from your Google account. You can also delete it in Canvas (Account > Settings > Approved Integrations).');
}

/**
 * Turns the picker's choice into a Canvas assignment, saving it on the Canvas Assignments tab the first time.
 * value: "saved:<assignment id>", "canvas:<course id>:<assignment id>", or "typed:<pasted link>".
 * Returns { name, course, assignment, row }. Throws a plain message if it can't.
 */
function resolveCanvasAssignment_(value) {
  const sh = ensureSheet_(TAB_CANVAS, ['Assignment', 'Canvas link', 'Course ID', 'Assignment ID', 'Last pulled']);
  const rows = sh.getDataRange().getValues().slice(1);
  const rowOfId = id => rows.findIndex(r => r[0] && String(r[3]) === String(id));
  value = String(value || '').trim();

  let course, assignment, link = '';
  let m = value.match(/^saved:(\d+)$/);
  if (m) {
    const at = rowOfId(m[1]);
    if (at < 0) throw new Error('That assignment is no longer on the Canvas Assignments tab. Close this window and try again.');
    return { name: String(rows[at][0]), course: String(rows[at][2]), assignment: String(rows[at][3]), row: at + 2 };
  }
  m = value.match(/^canvas:(\d+):(\d+)$/);
  if (m) {
    course = m[1]; assignment = m[2];
  } else {
    link = value.replace(/^typed:/, '').trim();
    m = link.match(/courses\/(\d+)\/assignments\/(\d+)/);
    if (!m) throw new Error('That is not a Canvas assignment link. Open the assignment in Canvas and copy the whole address bar. It should look like .../courses/123/assignments/456');
    course = m[1]; assignment = m[2];
  }
  const existing = rowOfId(assignment);
  if (existing > -1) return { name: String(rows[existing][0]), course: course, assignment: assignment, row: existing + 2 };

  const info = JSON.parse(canvasFetch_('/api/v1/courses/' + course + '/assignments/' + assignment).getContentText());
  const name = String(info.name || ('Assignment ' + assignment)).replace(/[\/\\]/g, '-').trim();
  if (!link) link = canvasSettings_().base + '/courses/' + course + '/assignments/' + assignment;
  sh.appendRow([name, link, course, assignment, '']);
  sh.getRange(sh.getLastRow(), 3, 1, 2).setNumberFormat('@');
  return { name: name, course: course, assignment: assignment, row: sh.getLastRow() };
}

/** Downloads new submissions (and new attempts) for one assignment into "1 Inbox/<assignment>". */
function pullSubmissions() {
  const ui = SpreadsheetApp.getUi();
  try {
    showCanvasPicker_('pull', 'Pull submissions from Canvas', 'Which assignment do you want to pull?');
  } catch (e) {
    ui.alert('Pull submissions stopped', e.message, ui.ButtonSet.OK);
  }
}

function pullSubmissionsFor_(asg) {
  const ui = ui_();
  try {
    pullSubmissions_(ui, asg);
  } catch (e) {
    ui.alert('Pull submissions stopped', e.message, ui.ButtonSet.OK);
  }
}

function pullSubmissions_(ui, asg) {
  const start = Date.now();
  if (!asg) return;
  try { updateRoster_('courses/' + asg.course); } catch (e) { /* pull anyway; names may not match */ }   // version 21
  const f = folders_();
  const inbox = folderByName_(f.inbox, asg.name);
  const pulls = ensureSheet_(TAB_PULLS, ['Assignment', 'Canvas ID', 'Attempt', 'Pulled']);
  const seen = {};
  pulls.getDataRange().getValues().slice(1).forEach(r => { if (r[0] === asg.name) seen[r[1] + ':' + r[2]] = true; });

  const subs = canvasGetAll_('/api/v1/courses/' + asg.course + '/assignments/' + asg.assignment + '/submissions');
  let students = 0, files = 0, skipped = 0, stopped = false, noFile = 0;
  const newRows = [], problems = [];
  try {
    for (let i = 0; i < subs.length; i++) {
      const s = subs[i];
      if (!s.submitted_at || !s.user_id) continue;
      // Version 16: Google Assignments, recordings and tool links have no file Pull can download.
      // Count them (every pull) and don't mark them as pulled.
      if (!hasDownload_(s)) { noFile++; continue; }
      const key = s.user_id + ':' + (s.attempt || 1);
      if (seen[key]) { skipped++; continue; }
      if (Date.now() - start > TIME_LIMIT_MS) { stopped = true; break; }
      const tag = s.user_id + '_' + (s.attempt || 1) + '_';

      // Download everything for this student first. If one file fails, nothing is saved
      // for them and they are not marked as pulled, so the next pull tries again.
      const blobs = [];
      try {
        (s.attachments || []).forEach(att => {
          const blob = canvasDownload_(att.url).setName(tag + att.filename);
          const ext = extOf_(att.filename).toLowerCase();
          if (MIME_BY_EXT[ext]) blob.setContentType(MIME_BY_EXT[ext]);
          blobs.push(blob);
        });
      } catch (e) {
        problems.push('Canvas ID ' + s.user_id + ': ' + e.message);
        continue;
      }
      if (s.submission_type === 'online_text_entry' && s.body) {
        blobs.push(Utilities.newBlob('<html><body>' + s.body + '</body></html>', 'text/html', tag + 'text.html'));
      }
      if (s.submission_type === 'online_url' && s.url) {
        blobs.push(Utilities.newBlob('<html><body><a href="' + s.url + '">' + s.url + '</a></body></html>', 'text/html', tag + 'link.html'));
      }
      blobs.forEach(b => { inbox.createFile(b); files++; });
      newRows.push([asg.name, String(s.user_id), s.attempt || 1, new Date()]);
      students++;
    }
  } finally {
    // Always record who was pulled, even if something above stopped the loop
    if (newRows.length) pulls.getRange(pulls.getLastRow() + 1, 1, newRows.length, 4).setValues(newRows);
  }
  ss_().getSheetByName(TAB_CANVAS).getRange(asg.row, 5).setValue(new Date());
  WEB_EXTRA = { pulled: students, run: asg.name, more: stopped };   // version 29: the app goes straight on to getting these ready

  ui.alert('Pulled from Canvas: ' + asg.name,
    students + ' student(s), ' + files + ' file(s) are in "1 Inbox/' + asg.name + '".' +
    (skipped ? '\n' + skipped + ' submission(s) were already pulled before, so they were skipped.' : '') +
    (problems.length ? '\n\n' + problems.length + ' student(s) could not be downloaded this time. Run Pull submissions again later to retry them:\n' +
      problems.slice(0, 10).join('\n') + (problems.length > 10 ? '\n...and ' + (problems.length - 10) + ' more.' : '') : '') +
    (stopped ? '\n\nNot finished (Google time limit). Run Pull submissions again to get the rest.' : '') +
    '\n\n' + (autoRunIsOn_() ? 'Auto-run will clean them within about 10 minutes.' : 'Next: click "Get files ready" in the app (or Anonymizer > 2. Process the Inbox).') +
    (noFile ? '\n\n' + noFile + ' student(s) turned in something Pull can\'t download (usually Google Assignments, a recording, or a link from another tool). ' +
      'They are not marked as pulled. In Canvas, open each one, download it as a PDF with the student\'s name in the file name, and drop it in Settings > 1 Inbox.' : ''),
    ui.ButtonSet.OK);
}

/** Version 16: true if a submission has something Pull can download (a file, a text entry or a web link). */
function hasDownload_(s) {
  if ((s.attachments || []).length) return true;
  if (s.submission_type === 'online_text_entry' && s.body) return true;
  if (s.submission_type === 'online_url' && s.url) return true;
  return false;
}

/** Fills the Roster from every course you've pulled from, or a course link. Keeps your notes in columns C to E. */
function updateRosterFromCanvas() {
  const ui = SpreadsheetApp.getUi();
  try {
    const resp = ui.prompt('Update roster from Canvas',
      'Paste a link to any page in each course (separate several with spaces), or leave blank to use the courses on the Canvas Assignments tab.',
      ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    ui.alert(updateRoster_(resp.getResponseText()));
  } catch (e) {
    ui.alert(e.message);
  }
}

/** Adds Canvas students who aren't on the Roster yet. links: course links (or blank for the saved courses). Returns a message. */
function updateRoster_(links) {
  const sh = ensureSheet_(TAB_CANVAS, ['Assignment', 'Canvas link', 'Course ID', 'Assignment ID', 'Last pulled']);
  let courses = shownCourses_() || sh.getDataRange().getValues().slice(1).map(r => String(r[2])).filter(Boolean);   // version 24: your ticked classes
  courses = courses.slice();
  (String(links || '').match(/courses\/(\d+)/g) || []).forEach(m => courses.push(m.replace('courses/', '')));
  courses = courses.filter((c, i) => courses.indexOf(c) === i);
  if (!courses.length) return 'No classes yet. Tick your classes under Your classes (or paste a link from a Canvas course).';
  const roster = ss_().getSheetByName(TAB_ROSTER);
  const data = roster.getDataRange().getValues();
  const byId = {};
  data.slice(1).forEach((r, i) => { if (r[1] !== '') byId[String(r[1])] = i + 2; });
  let added = 0;
  courses.forEach(c => {
    canvasGetAll_('/api/v1/courses/' + c + '/users?enrollment_type[]=student').forEach(u => {
      const id = String(u.id);
      if (byId[id]) return;
      roster.appendRow([u.sortable_name || u.name, id, '', '', (u.email || u.login_id || '')]);
      byId[id] = roster.getLastRow();
      added++;
    });
  });
  roster.getRange('B:B').setNumberFormat('@');
  return added + ' new student(s) added to the Roster. Students already there were left as they are.';
}

/* ===================== CLAUDE'S GRADES (codes only) ================ */
/*
 * Claude writes Code | Score | Feedback into a separate Sheet called
 * "Claude Grades (codes only)" in the Student Work Anonymizer folder.
 * It has no names in it. This menu copies new grades into the Results tab.
 */

const CLAUDE_SHEET_NAME = 'Claude Grades (codes only)';

/** Finds the Claude Grades Sheet in the top folder or in "2 Ready for Claude". Returns its first tab, or null. */
function claudeGradesSheet_() {
  const book = claudeGradesBook_();
  return book ? book.getSheets()[0] : null;
}

/** The Claude Grades Sheet itself (all its tabs), or null. Version 10: the Review tab lives here too.
 *  Version 17: found once per run (opening a Sheet takes about a second). */
let CG_BOOK = undefined;
function claudeGradesBook_() {
  if (CG_BOOK !== undefined) return CG_BOOK;
  CG_BOOK = findClaudeGradesBook_();
  return CG_BOOK;
}
function findClaudeGradesBook_() {
  const props = PropertiesService.getDocumentProperties();
  const places = [props.getProperty('ROOT'), props.getProperty('READY')];
  for (let i = 0; i < places.length; i++) {
    let folder;
    try { folder = DriveApp.getFolderById(places[i]); } catch (e) { continue; }
    const it = folder.getFilesByName(CLAUDE_SHEET_NAME);
    while (it.hasNext()) {
      const file = it.next();
      if (!file.isTrashed() && file.getMimeType() === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.open(file);
    }
  }
  return null;
}

/** Copies Claude's grades into Results. New codes are added; changed scores or feedback are updated. Returns how many changed. */
function bringInClaudeGrades_() {
  const src = claudeGradesSheet_();
  if (!src) return -1;
  const rows = src.getDataRange().getValues().slice(1).filter(r => String(r[1]).trim());
  const res = ss_().getSheetByName(TAB_RESULTS);
  const data = res.getDataRange().getValues();
  const rowOf = {};
  data.slice(1).forEach((r, i) => { if (r[0]) rowOf[String(r[0]).trim()] = i + 2; });
  let changed = 0;
  // Version 29: column A is read once (not once per new grade), and new grades go in one write
  const colA = res.getRange('A:A').getValues().map(x => x[0]);
  const fresh = [];
  rows.forEach(r => {
    const code = String(r[1]).trim(), score = r[2], fb = String(r[3] || '');
    const at = rowOf[code];
    if (at) {
      const cur = data[at - 1];
      if (String(cur[1]) !== String(score) || String(cur[2]) !== fb) { res.getRange(at, 2, 1, 2).setValues([[score, fb]]); changed++; }
    } else {
      fresh.push([code, score, fb]);
      rowOf[code] = -1;
      changed++;
    }
  });
  if (fresh.length) {
    let next = 2;
    while (next <= colA.length && colA[next - 1] !== '') next++;
    let roomy = true;
    for (let k = next; k < next + fresh.length; k++) if (k <= colA.length && colA[k - 1] !== '') roomy = false;
    if (roomy) res.getRange(next, 1, fresh.length, 3).setValues(fresh);
    else fresh.forEach(row => {   // a gap in the middle of the tab: fill the gaps one by one, as before
      while (next <= colA.length && colA[next - 1] !== '') next++;
      res.getRange(next, 1, 1, 3).setValues([row]);
      if (next <= colA.length) colA[next - 1] = row[0]; else colA.push(row[0]);
      next++;
    });
  }
  return changed;
}

function bringInClaudeGrades() {
  const n = bringInClaudeGrades_();
  SpreadsheetApp.getUi().alert(n < 0
    ? 'There is no "' + CLAUDE_SHEET_NAME + '" Sheet in the Student Work Anonymizer folder or in "2 Ready for Claude" yet. Ask Claude to grade an assignment and it will write the grades there.'
    : n + ' grade(s) added or updated in the Results tab.');
}

/** Sends scores (and feedback as a comment) for one assignment to Canvas. Skips anything already sent unchanged. */
function sendGradesToCanvas() {
  const ui = SpreadsheetApp.getUi();
  try {
    showCanvasPicker_('send', 'Send grades to Canvas', 'Which assignment are these grades for? Pick the same one you pulled from.');
  } catch (e) {
    ui.alert(e.message);
  }
}

function sendGradesFor_(asg) {
  const ui = ui_();
  if (!asg) return;
  const t0 = Date.now();
  bringInClaudeGrades_();

  // Version 10: answers Rowan flagged that are still waiting for you
  const waiting = undecidedReviewCount_(asg.name);
  if (waiting > 0) {
    const go = ui.alert('Some answers are still waiting for you',
      waiting + ' answer(s) for "' + asg.name + '" are still waiting in Review (the Review button on the card in the app).\n\n' +
      'Send anyway, using Rowan\'s suggested points for those?', ui.ButtonSet.YES_NO);
    if (go !== ui.Button.YES) return;
  }

  const key = ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1);
  // Version 33: scanned tests not matched to a student yet can't go to Canvas
  const unnamed = key.filter(r => (String(r[0]) === asg.name || String(r[0]).replace(/ \d{4}-\d{2}-\d{2}$/, '') === asg.name) && quickUnmatched_(r)).length;
  if (unnamed > 0) {
    const go2 = ui.alert('Some tests are not matched to a student yet',
      unnamed + ' scanned test(s) for "' + asg.name + '" are not matched to a student, so their grades can\'t go to Canvas yet. Click Match names on the test\'s card in the app first.\n\n' +
      'Send the matched ones now anyway?', ui.ButtonSet.YES_NO);
    if (go2 !== ui.Button.YES) return;
  }
  const codeInfo = {};
  key.forEach(r => { codeInfo[String(r[1])] = { run: String(r[0]), canvasId: String(r[3]) }; });
  const res = ss_().getSheetByName(TAB_RESULTS);
  if (res.getRange(1, 6).getValue() === '') res.getRange(1, 6, 1, 2).setValues([['Sent to Canvas', 'sent copy (do not edit)']]).setFontWeight('bold');
  const data = res.getDataRange().getValues();

  // Assignment names on the Key are what this tool called it; match by the Canvas name, with or without an old date ending
  const sameRun = run => run === asg.name || run.replace(/ \d{4}-\d{2}-\d{2}$/, '') === asg.name;
  let todo = [];
  const all = [];
  const gradedIds = {};
  for (let i = 1; i < data.length; i++) {
    const code = String(data[i][0]).trim();
    const info = codeInfo[code];
    if (!code || !info || !sameRun(info.run) || data[i][1] === '' || !info.canvasId) continue;
    const sig = String(data[i][1]) + '||' + String(data[i][2]);
    const t = { row: i + 1, canvasId: info.canvasId, score: data[i][1], fb: String(data[i][2]),
                oldFb: String(data[i][6]).split('||').slice(1).join('||'), sig: sig };
    all.push(t);
    gradedIds[info.canvasId] = true;
    if (String(data[i][6]) !== sig) todo.push(t);
  }
  const matched = all.length;
  if (!matched) {
    ui.alert('No graded students found for "' + asg.name + '".\n\nThe tool matches the Canvas assignment name to the assignment name on the Key tab. ' +
      'If they are different, change the name in the first column of the Canvas Assignments tab to match the Key tab exactly, then try again.');
    return;
  }
  // Version 16: everything was sent before. Check them all again: Canvas may be missing some (it gets
  // only the ones it doesn't have, or has lower). You are asked once Canvas has been checked.
  const again = !todo.length;
  if (again) todo = all;

  // Version 9: never lower a grade. Look up what Canvas has now; only send when the new score is higher
  // (or Canvas has no grade yet). Anything already equal or higher in Canvas, or excused, stays as it is.
  // Version 29: in the app, saying Yes runs this again; what Canvas had a moment ago is remembered for that (90 seconds)
  const cacheKey = 'cvs:' + asg.course + ':' + asg.assignment;
  let current = null;
  try { const hit = CacheService.getUserCache().get(cacheKey); if (hit) current = JSON.parse(hit); } catch (e) { current = null; }
  try {
    if (!current) current = canvasCurrentScores_(asg);
  } catch (e) {
    ui.alert('Send grades stopped', 'Could not read the grades already in Canvas, so nothing was sent (this keeps existing grades safe).\n\n' + e.message, ui.ButtonSet.OK);
    return;
  }
  const plan = splitByCanvasScore_(todo, current);
  const tz = Session.getScriptTimeZone();
  const stamp = () => Utilities.formatDate(new Date(), tz, 'MMM d, h:mm a');
  // Record the kept ones so they aren't asked about again (a later change to that score is checked again).
  // On a send-again they were already recorded as sent, so they are left as they are.
  // Version 29: columns F and G are written in one go, not one row at a time
  const fg = data.slice(1).map(r => [r[5], r[6]]);
  const writeFg = () => { if (fg.length) res.getRange(2, 6, fg.length, 2).setValues(fg); };
  if (!again && plan.keep.length) {
    plan.keep.forEach(t => { fg[t.row - 2] = ['Kept Canvas grade (' + t.canvasLabel + ') ' + stamp(), t.sig]; });
    writeFg();
  }
  try { res.hideColumns(7); } catch (e) { /* ignore */ }
  const keptLine = plan.keep.length
    ? (again
      ? plan.keep.length + ' student(s) already have this grade (or a higher one) in Canvas, so theirs were left alone.'
      : plan.keep.length + ' student(s) already have an equal or higher grade in Canvas, so theirs were left alone (marked "Kept Canvas grade" on the Results tab).')
    : '';
  const strayLine = ungradedInCanvasLine_(current, gradedIds);
  const where = canvasSettings_().base + '/courses/' + asg.course + '/assignments/' + asg.assignment;
  if (!plan.send.length) {
    ui.alert('Nothing to change in Canvas for ' + asg.name + '.' +
      (again ? '\n\nCanvas already has a grade for all ' + all.length + ' student(s) Rowan graded, on this assignment:\n' + where +
        '\nIf Canvas looks ungraded to you, check that it is the same assignment (another section or a copy of the assignment has its own grades).' : '') +
      (keptLine && !again ? '\n\n' + keptLine : '') +
      (strayLine ? '\n\n' + strayLine : ''));
    return;
  }
  try { const text = JSON.stringify(current); if (text.length < 90000) CacheService.getUserCache().put(cacheKey, text, 90); } catch (e) { /* fine without it */ }
  const ok = ui.alert('Send to Canvas',
    (again
      ? 'These grades were sent before, but Canvas is missing ' + plan.send.length + ' of them (no grade, or a lower one) for "' + asg.name + '". Send those ' + plan.send.length + ' again now?\n\n' +
        'Feedback comments only go to students who don\'t already have them. Canvas grades are never lowered.'
      : 'Send ' + plan.send.length + ' grade(s) for "' + asg.name + '" to Canvas now?\n\n' +
        'These are only students with no grade yet or a lower one. Canvas grades are never lowered.') +
    (keptLine ? '\n\n' + keptLine : ''), ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  try { CacheService.getUserCache().remove(cacheKey); } catch (e) { /* ignore */ }

  // Version 29: 10 grades at a time instead of one after another
  let sent = 0;
  const errors = [];
  const s = canvasSettings_();
  const reqs = plan.send.map(t => {
    const payload = { 'submission[posted_grade]': String(t.score) };
    if (needsComment_(t, current[String(t.canvasId)])) payload['comment[text_comment]'] = t.fb;
    return { url: s.base + '/api/v1/courses/' + asg.course + '/assignments/' + asg.assignment + '/submissions/' + t.canvasId,
             method: 'put', payload: payload, headers: { Authorization: 'Bearer ' + s.token }, muteHttpExceptions: true };
  });
  for (let i = 0; i < reqs.length; i += 10) {
    let resps;
    try { resps = UrlFetchApp.fetchAll(reqs.slice(i, i + 10)); }
    catch (e) { plan.send.slice(i, i + 10).forEach(t => errors.push(String(data[t.row - 1][0]) + ': ' + e.message)); continue; }
    resps.forEach((r, j) => {
      const t = plan.send[i + j];
      let code = r.getResponseCode();
      if (throttled_(r)) {   // version 30: Canvas said slow down, so it did not take this one; wait and send it again by itself
        try { r = patientFetch_(reqs[i + j].url, reqs[i + j], false, true); code = r.getResponseCode(); } catch (e) { /* reported below */ }
      }
      if (code >= 200 && code < 300) { fg[t.row - 2] = ['Sent ' + stamp(), t.sig]; sent++; }
      else errors.push(String(data[t.row - 1][0]) + ': ' + (throttled_(r) ? 'Canvas was too busy; click Send again in a minute' : 'Canvas error ' + code + (code === 401 ? ' (the token is not valid; make a new one and connect again)' : '')));
    });
  }
  writeFg();
  try { res.hideColumns(7); } catch (e) { /* ignore */ }
  timing_('Send to Canvas', t0, asg.name, sent + ' sent');
  ui.alert(sent + ' grade(s) sent to Canvas for ' + asg.name + '.' +
    (keptLine ? '\n\n' + keptLine : '') +
    (errors.length ? '\n\nThese did not go through:\n' + errors.join('\n') : '') +
    (strayLine ? '\n\n' + strayLine : '') +
    '\n\nIf your course hides grades until you post them, post them in Canvas when you are ready.');
}

/**
 * What Canvas has now for each student on this assignment:
 * { canvasId: { score: number|null, excused: bool, submitted: bool, comments: [text]|null } }.
 * Version 16: also whether they turned something in, and the comments already on it.
 */
function canvasCurrentScores_(asg) {
  const out = {};
  canvasGetAll_('/api/v1/courses/' + asg.course + '/assignments/' + asg.assignment + '/submissions?include[]=submission_comments').forEach(s => {
    if (!s || !s.user_id) return;
    const n = (s.score === null || s.score === undefined || s.score === '') ? null : Number(s.score);
    out[String(s.user_id)] = { score: (n === null || isNaN(n)) ? null : n, excused: !!s.excused,
      submitted: !!s.submitted_at,
      comments: Array.isArray(s.submission_comments) ? s.submission_comments.map(c => String((c && c.comment) || '').trim()) : null };
  });
  return out;
}

/** Version 16: send the feedback comment only when Canvas doesn't already have it (or, if Canvas didn't say, when it changed). */
function needsComment_(t, c) {
  const fb = String(t.fb || '').trim();
  if (!fb) return false;
  if (c && Array.isArray(c.comments)) return c.comments.indexOf(fb) < 0;
  return t.fb !== t.oldFb;
}

/** Version 16: students who turned something in, have no grade in Canvas, and have no grade from Rowan. Counts only. */
function ungradedInCanvasLine_(current, gradedIds) {
  const n = Object.keys(current).filter(id => {
    const c = current[id];
    return c.submitted && c.score === null && !c.excused && !gradedIds[id];
  }).length;
  if (!n) return '';
  return 'Canvas also shows ' + n + ' student(s) who turned something in with no grade yet, and Rowan has no grade for them. ' +
    'Either their work is still waiting for Rowan (say "grade"), or it never came over (Google Assignments, recordings and links from other tools can\'t be pulled; ' +
    'Pull tells you how many). Grade those in Canvas, or download them as PDFs into Settings > 1 Inbox.';
}

/**
 * Splits grades into ones to send and ones to keep as they are in Canvas.
 * Send only when Canvas has no grade yet, or the new score is higher. Excused students are always kept.
 * A score that isn't a number is only sent when Canvas has no grade yet.
 */
function splitByCanvasScore_(todo, current) {
  const send = [], keep = [];
  todo.forEach(t => {
    const c = current[String(t.canvasId)] || { score: null, excused: false };
    if (c.excused) { t.canvasLabel = 'excused'; keep.push(t); return; }
    if (c.score === null) { send.push(t); return; }
    const mine = Number(t.score);
    if (String(t.score).trim() !== '' && !isNaN(mine) && mine > c.score) { send.push(t); return; }
    t.canvasLabel = String(c.score);
    keep.push(t);
  });
  return { send: send, keep: keep };
}

/* ===================== REVIEW WINDOW (version 10) ================== */
/*
 * When Rowan isn't sure about an answer (can't read it, partly right, a fair
 * answer the key didn't expect), Rowan writes a row on the "Review" tab of
 * the Claude Grades (codes only) Sheet instead of guessing. The Score Rowan
 * writes already includes Rowan's suggested points. This window shows each
 * row with the student's page, and your choice moves the score up or down by
 * the difference. Codes only: no names are read or shown here.
 *
 * Review tab columns (Rowan fills A to I, this window fills J and K):
 * Assignment | Code | Question | Points possible | Rowan's points |
 * Student's answer (as Rowan read it) | Why Rowan was not sure | Page |
 * Where on page (top, middle, bottom) | Eric's points | Decided
 */

const REVIEW_TAB = 'Review';
const REVIEW_HEADERS = ['Assignment', 'Code', 'Question', 'Points possible', 'Rowan\'s points',
  'Student\'s answer (as Rowan read it)', 'Why Rowan was not sure', 'Page', 'Where on page',
  'Eric\'s points', 'Decided'];
const PDFJS_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
const PDFJS_WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

/** The Review tab of the Claude Grades Sheet (made if missing), or null if that Sheet can't be found. */
function ensureReviewTab_() {
  const book = claudeGradesBook_();
  if (!book) return null;
  let sh = book.getSheetByName(REVIEW_TAB);
  if (!sh) {
    sh = book.insertSheet(REVIEW_TAB, book.getSheets().length);   // after the grades tab, never first
    sh.getRange(1, 1, 1, REVIEW_HEADERS.length).setValues([REVIEW_HEADERS]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function sameRunName_(run, name) {
  run = String(run || '').trim();
  return run === name || run.replace(/ \d{4}-\d{2}-\d{2}$/, '') === name;
}

/** How many Review rows for this assignment are still waiting for a decision. */
function undecidedReviewCount_(name) {
  try {
    const book = claudeGradesBook_();
    const sh = book ? book.getSheetByName(REVIEW_TAB) : null;
    if (!sh) return 0;
    return sh.getDataRange().getValues().slice(1)
      .filter(r => String(r[1]).trim() && sameRunName_(r[0], name) && String(r[9]).trim() === '').length;
  } catch (e) {
    return 0;
  }
}

function openReview() {
  const ui = SpreadsheetApp.getUi();
  const sh = ensureReviewTab_();
  if (!sh) {
    ui.alert('There is no "' + CLAUDE_SHEET_NAME + '" Sheet yet. Ask Rowan to grade an assignment first.');
    return;
  }
  const html = HtmlService.createHtmlOutput(reviewHtml_()).setWidth(1180).setHeight(780);
  ui.showModalDialog(html, 'Review: what Rowan was not sure about');
}

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(v);
  return isNaN(n) ? null : n;
}

/** Everything the Review window needs (codes and points only). */
function reviewData() {
  const sh = ensureReviewTab_();
  if (!sh) throw new Error('The Claude Grades Sheet could not be found.');
  const tz = Session.getScriptTimeZone();
  const items = [];
  sh.getDataRange().getValues().slice(1).forEach((r, i) => {
    if (!String(r[1]).trim()) return;
    const decided = r[10] instanceof Date ? Utilities.formatDate(r[10], tz, 'MMM d, h:mm a') : String(r[10] || '');
    items.push({
      row: i + 2, assignment: String(r[0]).trim(), code: String(r[1]).trim(), question: String(r[2]),
      possible: num_(r[3]), rowan: num_(r[4]), answer: String(r[5] || ''), why: String(r[6] || ''),
      page: num_(r[7]) || 1, where: String(r[8] || '').toLowerCase(), eric: num_(r[9]), decided: decided
    });
  });
  const scores = {};
  const grades = claudeGradesSheet_();
  if (grades) grades.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[1]).trim()) scores[String(r[0]).trim() + '|' + String(r[1]).trim()] = String(r[2]);
  });
  items.forEach(it => { it.score = scores[it.assignment + '|' + it.code] || ''; });
  return { items: items };
}

/** The coded file Rowan graded, for the window to show. Only files named S-#### in "2 Ready for Claude". */
function reviewFile(assignment, code) {
  code = String(code || '').trim();
  if (!/^S-\d{4}$/.test(code)) throw new Error('That is not a student code.');
  const ready = folders_().ready;
  const pattern = new RegExp('^' + code + '(-\\d+)?\\.(pdf|png|jpe?g)$', 'i');
  const look = folder => {
    const it = folder.getFiles();
    const found = [];
    while (it.hasNext()) { const fl = it.next(); if (!fl.isTrashed() && pattern.test(fl.getName())) found.push(fl); }
    found.sort((a, b) => naturalCompare_(a.getName(), b.getName()));
    return found[0] || null;
  };
  let file = null;
  const fit = ready.getFoldersByName(String(assignment));
  while (!file && fit.hasNext()) {
    const fo = fit.next();
    if (fo.isTrashed()) continue;
    file = look(fo);
    const sub = fo.getFolders();
    while (!file && sub.hasNext()) file = look(sub.next());
  }
  if (!file) return { found: false };
  const out = { found: true, id: file.getId(), name: file.getName(), mime: file.getMimeType() };
  if (file.getSize() <= 15 * 1024 * 1024) out.data = Utilities.base64Encode(file.getBlob().getBytes());
  return out;
}

/**
 * Saves your choice for one Review row and moves that student's score by the difference.
 * expect: { assignment, code, question } so a row that moved since the window opened isn't changed by mistake.
 */
function reviewDecide(row, expect, points) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureReviewTab_();
    const r = sh.getRange(row, 1, 1, REVIEW_HEADERS.length).getValues()[0];
    if (String(r[0]).trim() !== expect.assignment || String(r[1]).trim() !== expect.code || String(r[2]) !== expect.question) {
      throw new Error('The Review tab changed while this window was open. Close the window and open it again.');
    }
    const possible = num_(r[3]);
    const p = num_(points);
    if (p === null || p < 0 || (possible !== null && p > possible)) {
      throw new Error('Points have to be a number from 0 to ' + (possible === null ? 'the points possible' : possible) + '.');
    }
    const before = num_(r[9]) !== null ? num_(r[9]) : (num_(r[4]) || 0);
    const delta = p - before;

    let score = null, note = '', fb, rubric;
    const grades = claudeGradesSheet_();
    const data = grades.getDataRange().getValues();
    let at = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === expect.assignment && String(data[i][1]).trim() === expect.code) { at = i; break; }
    }
    if (at < 0) {
      note = 'This code has no score in the Claude Grades Sheet yet, so only your choice was saved.';
    } else if (num_(data[at][2]) === null) {
      note = 'The score in the Claude Grades Sheet is not a number, so it was not changed. Fix it there by hand.';
    } else {
      const moved = applyDelta_(grades, at + 1, data[at], delta, expect.question, p);   // version 26: feedback, breakdown and curve follow
      score = moved.score; fb = moved.fb; rubric = moved.rubric;
    }
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, h:mm a');
    sh.getRange(row, 10, 1, 2).setValues([[p, stamp]]);
    SpreadsheetApp.flush();
    return { eric: p, decided: stamp, score: score === null ? '' : String(score), note: note, fb: fb, rubric: rubric };
  } finally {
    lock.releaseLock();
  }
}

function reviewHtml_() {
  return '<!doctype html><html><head><meta charset="utf-8">' + pdfHead_(false) + '</head>' + REVIEW_PAGE_HTML + '</html>';
}

const REVIEW_PAGE_HTML = `
<body>
<style>
  :root{--fg:#17202e;--muted:#566376;--line:#d8dee8;--soft:#f2f4f8;--blue:#23395d;--blue-soft:#e6ebf5;--green:#0b6e5f;--green-soft:#e0f2ee;--red:#b42318;--red-soft:#fde8e6;--amber:#8a5a00;--amber-soft:#fff3d1}
  *{box-sizing:border-box}
  body{margin:0;font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;font-size:14px;color:var(--fg);background:#fff;height:100vh;overflow:hidden}
  .top{display:flex;align-items:center;gap:12px;padding:10px 16px;border-bottom:1px solid var(--line);flex-wrap:wrap}
  .top select{font-size:14px;padding:6px 8px;max-width:360px}
  .top label{color:var(--muted);display:flex;align-items:center;gap:6px;cursor:pointer}
  .bar{flex:1;min-width:140px;height:8px;background:var(--soft);border-radius:4px;overflow:hidden}
  .bar i{display:block;height:100%;background:var(--green);width:0;transition:width .3s}
  .count{color:var(--muted);white-space:nowrap}
  .main{display:grid;grid-template-columns:400px 1fr;height:calc(100vh - 54px)}
  .card{padding:18px 18px 24px;overflow:auto;border-right:1px solid var(--line)}
  .code{font-size:13px;font-weight:bold;color:var(--muted);letter-spacing:.03em}
  h2{font-size:19px;line-height:1.3;margin:6px 0 4px}
  .worth{color:var(--muted);margin-bottom:14px}
  .label{font-size:12px;font-weight:bold;color:var(--muted);text-transform:uppercase;letter-spacing:.05em;margin:14px 0 4px}
  .answer{background:var(--soft);border-radius:8px;padding:10px 12px;white-space:pre-wrap;line-height:1.45}
  .why{background:var(--amber-soft);color:#4a2f00;border-radius:8px;padding:10px 12px;line-height:1.45;white-space:pre-wrap}
  .choices{display:grid;gap:8px;margin-top:16px}
  .choices button{font-size:15px;padding:11px 12px;border-radius:8px;border:1px solid var(--line);background:#fff;cursor:pointer;text-align:left;display:flex;justify-content:space-between;align-items:center}
  .choices button:hover{border-color:var(--blue)}
  .choices button b{font-size:16px}
  .choices .full{background:var(--green-soft);border-color:#b7dfc2}
  .choices .rowan{background:var(--blue-soft);border-color:#c6d9fb}
  .choices .none{background:var(--red-soft);border-color:#f4c7c3}
  .choices button.picked{outline:3px solid var(--fg);outline-offset:1px}
  .custom{display:flex;gap:8px;align-items:center;margin-top:4px}
  .custom input{width:90px;font-size:15px;padding:8px;border:1px solid var(--line);border-radius:8px}
  .custom button{font-size:14px;padding:9px 14px;border-radius:8px;border:0;background:var(--blue);color:#fff;cursor:pointer}
  .keys{color:var(--muted);font-size:12px;margin-top:10px}
  .nav{display:flex;justify-content:space-between;margin-top:18px}
  .nav button{font-size:13px;padding:6px 12px;border-radius:6px;border:1px solid var(--line);background:#fff;cursor:pointer}
  .msg{min-height:20px;margin-top:12px;font-weight:bold}
  .msg.ok{color:var(--green)} .msg.err{color:var(--red)}
  .decided{margin-top:10px;color:var(--green);font-weight:bold}
  .main>*{min-height:0}
  .view{display:flex;flex-direction:column;background:#eef1f5;min-width:0;overflow:hidden}
  .viewbar{display:flex;align-items:center;gap:8px;padding:8px 12px;background:#fff;border-bottom:1px solid var(--line);flex-wrap:wrap}
  .viewbar button{font-size:13px;padding:5px 10px;border-radius:6px;border:1px solid var(--line);background:#fff;cursor:pointer}
  .viewbar a{margin-left:auto;color:var(--blue)}
  .scroll{flex:1;min-height:0;overflow:auto;padding:12px;text-align:center}
  .scroll canvas,.scroll img{max-width:100%;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.18)}
  .scroll iframe{width:100%;height:100%;border:0;background:#fff}
  .center{padding:60px 30px;text-align:center;color:var(--muted);line-height:1.6}
  .done{padding:50px 40px;max-width:640px;line-height:1.6}
  .done h2{font-size:22px}
  .done li{margin-bottom:4px}
  button{font-family:inherit}
  button:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
</style>
<div class="top">
  <select id="asg" aria-label="Assignment"></select>
  <label><input type="checkbox" id="showAll"> Show ones I already decided</label>
  <div class="bar" aria-hidden="true"><i id="barFill"></i></div>
  <span class="count" id="count"></span>
</div>
<div class="main">
  <div class="card" id="card"><div class="center">Loading...</div></div>
  <div class="view">
    <div class="viewbar">
      <button id="prevPage" type="button">&#8592; Page</button>
      <span id="pageLabel"></span>
      <button id="nextPage" type="button">Page &#8594;</button>
      <a id="openFile" target="_blank" href="#" hidden>Open the whole file</a>
    </div>
    <div class="scroll" id="scroll"><div class="center">The student's page shows here.</div></div>
  </div>
</div>
<script>
var all = [], list = [], idx = 0, files = {}, viewing = null, viewPage = 1, busy = false;
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function pts(n){ return (n === null || n === undefined || n === '') ? '?' : String(n); }


google.script.run.withSuccessHandler(start).withFailureHandler(fail).reviewData();

function fail(e){ $('card').innerHTML = ''; $('card').appendChild(el('div', 'center', (e && e.message) ? e.message : String(e))); }

function start(d){
  all = d.items || [];
  var names = [], seen = {};
  all.forEach(function(it){ if (!seen[it.assignment]) { seen[it.assignment] = true; names.push(it.assignment); } });
  var sel = $('asg'); sel.innerHTML = '';
  if (!names.length) { sel.appendChild(el('option', '', 'Nothing to review')); sel.disabled = true; }
  names.forEach(function(n){ var o = el('option', '', n); o.value = n; sel.appendChild(o); });
  var firstOpen = names.filter(function(n){ return waiting(n) > 0; })[0];
  if (firstOpen) sel.value = firstOpen;
  refreshNames();
  sel.onchange = function(){ idx = 0; build(); };
  $('showAll').onchange = function(){ idx = 0; build(); };
  build();
}

function waiting(name){ return all.filter(function(it){ return it.assignment === name && it.eric === null; }).length; }
function refreshNames(){
  Array.prototype.forEach.call($('asg').options, function(o){ if (o.value) o.textContent = o.value + (waiting(o.value) ? '  (' + waiting(o.value) + ' to go)' : '  (done)'); });
}

function build(){
  var name = $('asg').value, showAll = $('showAll').checked;
  list = all.filter(function(it){ return it.assignment === name && (showAll || it.eric === null); });
  if (idx >= list.length) idx = Math.max(0, list.length - 1);
  progress();
  if (!list.length) return doneScreen(name);
  card(list[idx]);
}

function progress(){
  var name = $('asg').value;
  var mine = all.filter(function(it){ return it.assignment === name; });
  var done = mine.filter(function(it){ return it.eric !== null; }).length;
  $('barFill').style.width = mine.length ? (100 * done / mine.length) + '%' : '0';
  $('count').textContent = mine.length ? done + ' of ' + mine.length + ' decided' : '';
}

function doneScreen(name){
  var c = $('card'); c.innerHTML = '';
  var box = el('div', 'done');
  var mine = all.filter(function(it){ return it.assignment === name; });
  if (!mine.length) {
    box.appendChild(el('h2', '', 'Nothing to review'));
    box.appendChild(el('p', '', 'Rowan did not flag anything for this assignment.'));
  } else {
    box.appendChild(el('h2', '', 'All done with ' + name));
    box.appendChild(el('p', '', 'Every flagged answer has your decision, and the totals in the Claude Grades Sheet are updated.'));
    var ol = el('ol');
    ['Close this window.', 'Anonymizer > Canvas > Send grades and comments to Canvas.', 'Pick ' + name + '.'].forEach(function(t){ ol.appendChild(el('li', '', t)); });
    box.appendChild(el('p', '', 'Next:')); box.appendChild(ol);
    box.appendChild(el('p', '', 'Want to change one? Tick "Show ones I already decided."'));
  }
  c.appendChild(box);
  $('scroll').innerHTML = ''; $('scroll').appendChild(el('div', 'center', ''));
  $('pageLabel').textContent = ''; $('openFile').hidden = true;
}

function card(it){
  var c = $('card'); c.innerHTML = '';
  c.appendChild(el('div', 'code', it.code + (it.score !== '' ? '   ·   score now ' + it.score : '')));
  c.appendChild(el('h2', '', it.question));
  c.appendChild(el('div', 'worth', 'Worth ' + pts(it.possible) + ' point' + (it.possible === 1 ? '' : 's') + '   ·   page ' + it.page));
  c.appendChild(el('div', 'label', "Student's answer (as Rowan read it)"));
  c.appendChild(el('div', 'answer', it.answer || '(Rowan did not type it out. See the page.)'));
  c.appendChild(el('div', 'label', 'Why Rowan was not sure'));
  c.appendChild(el('div', 'why', it.why || '(no note)'));

  var ch = el('div', 'choices');
  var opts = [];
  if (it.possible !== null) opts.push({ cls: 'full', label: 'Full credit', v: it.possible, key: 'F' });
  if (it.rowan !== null && it.rowan !== it.possible && it.rowan !== 0) opts.push({ cls: 'rowan', label: "Rowan's suggestion", v: it.rowan, key: 'R' });
  opts.push({ cls: 'none', label: 'No credit', v: 0, key: 'N' });
  opts.forEach(function(o){
    var b = el('button', o.cls); b.type = 'button';
    b.appendChild(el('span', '', o.label + (o.key !== 'R' && it.rowan === o.v ? '  (Rowan’s pick)' : '')));
    b.appendChild(el('b', '', String(o.v)));
    if (it.eric !== null && it.eric === o.v) b.classList.add('picked');
    b.onclick = function(){ decide(it, o.v); };
    b.dataset.key = o.key;
    ch.appendChild(b);
  });
  var cu = el('div', 'custom');
  cu.appendChild(el('span', '', 'Or give'));
  var inp = el('input'); inp.type = 'number'; inp.min = '0'; inp.step = '0.5'; if (it.possible !== null) inp.max = String(it.possible);
  inp.setAttribute('aria-label', 'Points to give');
  if (it.eric !== null) inp.value = it.eric;
  var save = el('button', '', 'Save'); save.type = 'button';
  save.onclick = function(){ if (inp.value === '') { say('Type a number of points first.', true); return; } decide(it, Number(inp.value)); };
  inp.onkeydown = function(e){ if (e.key === 'Enter') save.onclick(); };
  cu.appendChild(inp); cu.appendChild(el('span', '', 'points')); cu.appendChild(save);
  ch.appendChild(cu);
  c.appendChild(ch);
  c.appendChild(el('div', 'keys', 'Keys: F full credit, ' + (opts.some(function(o){ return o.key === 'R'; }) ? 'R Rowan’s, ' : '') + 'N no credit, arrows to move.'));
  if (it.eric !== null) c.appendChild(el('div', 'decided', 'You gave ' + it.eric + (it.decided ? ' (' + it.decided + ')' : '') + '. Click another choice to change it.'));
  var m = el('div', 'msg'); m.id = 'msg'; c.appendChild(m);

  var nav = el('div', 'nav');
  var back = el('button', '', '← Back'); back.type = 'button'; back.disabled = idx === 0;
  back.onclick = function(){ if (idx > 0) { idx--; build(); } };
  var skip = el('button', '', 'Skip for now →'); skip.type = 'button'; skip.disabled = idx >= list.length - 1;
  skip.onclick = function(){ if (idx < list.length - 1) { idx++; build(); } };
  nav.appendChild(back); nav.appendChild(el('span', 'count', (idx + 1) + ' of ' + list.length)); nav.appendChild(skip);
  c.appendChild(nav);

  show(it);
}

function say(t, bad){ var m = $('msg'); if (!m) return; m.className = 'msg ' + (bad ? 'err' : 'ok'); m.textContent = t; }

function decide(it, v){
  if (busy) return;
  busy = true;
  say('Saving...', false);
  google.script.run.withSuccessHandler(function(r){
    busy = false;
    it.eric = r.eric; it.decided = r.decided;
    if (r.score !== '') all.forEach(function(x){ if (x.assignment === it.assignment && x.code === it.code) x.score = r.score; });
    refreshNames();
    var showAll = $('showAll').checked;
    if (showAll && idx < list.length - 1) idx++;
    build();
    say(r.note ? r.note : ('Saved. ' + it.code + ' is now ' + r.score + '.'), !!r.note);
  }).withFailureHandler(function(e){
    busy = false;
    say((e && e.message) ? e.message : String(e), true);
  }).reviewDecide(it.row, { assignment: it.assignment, code: it.code, question: it.question }, v);
}

document.addEventListener('keydown', function(e){
  if (e.target && e.target.tagName === 'INPUT') return;
  var k = e.key.toUpperCase();
  if (k === 'ARROWRIGHT' && idx < list.length - 1) { idx++; build(); return; }
  if (k === 'ARROWLEFT' && idx > 0) { idx--; build(); return; }
  var b = document.querySelector('.choices button[data-key="' + k + '"]');
  if (b) b.click();
});

/* ---------- the student's page ---------- */
function show(it){
  viewing = it;
  var key = it.assignment + '|' + it.code;
  if (files[key] && files[key].ready) return render(files[key], it.page, it.where);
  $('scroll').innerHTML = ''; $('scroll').appendChild(el('div', 'center', 'Loading the page...'));
  $('pageLabel').textContent = '';
  if (files[key] && files[key].loading) return;
  files[key] = { loading: true };
  google.script.run.withSuccessHandler(function(f){
    files[key] = f; f.ready = true;
    if (f.found && f.data && /pdf/.test(f.mime) && window.pdfjsLib) {
      var raw = atob(f.data), bytes = new Uint8Array(raw.length);
      for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
      f.data = null;
      f.doc = openPdf(bytes);
    }
    if (viewing && viewing.assignment + '|' + viewing.code === key) render(f, viewing.page, viewing.where);
  }).withFailureHandler(function(e){
    files[key] = null;
    $('scroll').innerHTML = ''; $('scroll').appendChild(el('div', 'center', 'Could not load the page: ' + ((e && e.message) ? e.message : e)));
  }).reviewFile(it.assignment, it.code);
}

function render(f, page, where){
  var sc = $('scroll');
  var link = $('openFile');
  if (!f.found) { sc.innerHTML = ''; sc.appendChild(el('div', 'center', 'The coded file for this student is not in "2 Ready for Claude" anymore.')); link.hidden = true; return; }
  link.href = 'https://drive.google.com/file/d/' + f.id + '/view'; link.hidden = false;
  viewPage = page || 1;
  if (f.doc) {
    f.doc.then(function(doc){
      viewPage = Math.min(Math.max(1, viewPage), doc.numPages);
      $('pageLabel').textContent = 'Page ' + viewPage + ' of ' + doc.numPages;
      $('prevPage').onclick = function(){ if (viewPage > 1) drawPdf(doc, --viewPage, 'top'); };
      $('nextPage').onclick = function(){ if (viewPage < doc.numPages) drawPdf(doc, ++viewPage, 'top'); };
      drawPdf(doc, viewPage, where);
    }).catch(function(){ f.doc = null; frame(f, page); });
    return;
  }
  if (f.data && String(f.mime).indexOf('image/') === 0) {
    sc.innerHTML = ''; var img = el('img'); img.src = 'data:' + f.mime + ';base64,' + f.data; img.alt = 'Student work'; sc.appendChild(img);
    $('pageLabel').textContent = ''; return;
  }
  frame(f, page);
}

function drawPdf(doc, n, where){
  doc.getPage(n).then(function(pg){
    $('pageLabel').textContent = 'Page ' + n + ' of ' + doc.numPages;
    var sc = $('scroll');
    var width = Math.max(300, sc.clientWidth - 30);
    var base = pg.getViewport({ scale: 1 });
    var scale = width / base.width;
    var ratio = window.devicePixelRatio || 1;
    var vp = pg.getViewport({ scale: scale * ratio });
    var cv = document.createElement('canvas');
    cv.width = vp.width; cv.height = vp.height;
    cv.style.width = (vp.width / ratio) + 'px'; cv.style.height = (vp.height / ratio) + 'px';
    return pg.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise.then(function(){
      sc.innerHTML = ''; sc.appendChild(cv);
      var at = { top: 0, middle: 0.5, bottom: 1 }[where] || 0;
      sc.scrollTop = (sc.scrollHeight - sc.clientHeight) * at;
    });
  });
}

/** Backup when the page can't be drawn here: Google's own viewer (scroll to the page yourself). */
function frame(f, page){
  var sc = $('scroll'); sc.innerHTML = '';
  $('pageLabel').textContent = 'Scroll to page ' + (page || 1);
  $('prevPage').onclick = null; $('nextPage').onclick = null;
  var fr = document.createElement('iframe');
  fr.src = 'https://drive.google.com/file/d/' + f.id + '/preview';
  fr.title = 'Student work';
  sc.appendChild(fr);
}
</script>
</body>`;

/* ===================== CHECK NAMES (version 28) ===================== */
/*
 * The tool no longer tries to find and swap names (that was slow and missed some). Each submission
 * is turned into a PDF, named by its code, and kept PRIVATE in
 * "3 Processed originals/<assignment>/Check names (has names, NOT sent to Claude)".
 * Check names (a button on the card) shows every page. The tool suggests a box wherever it finds a
 * class-list name in the typed words; Eric fixes the boxes, adds any it missed (pictures, faces,
 * handwriting) and marks each student Checked. Boxes save as he goes (hidden "Name Boxes" tab).
 * Commit all runs in Eric's browser: a page with a box becomes a flat picture with the boxes painted
 * white; every other page is copied as it is, minus links, comments and file info. The new file is
 * saved straight to "2 Ready for Claude/<assignment>" and the private copy is deleted. Before saving,
 * the typed words are searched again: if a class-list name still shows (not boxed, and not marked
 * "not a name"), that student is held back and nothing is sent.
 * Names and IDs only move inside Eric's school account (his browser and his Drive).
 */
const CHECK_FOLDER = 'Check names (has names, NOT sent to Claude)';
const TAB_BOXES = 'Name Boxes';
const BOX_HEADERS = ['Assignment', 'File ID', 'Code', 'Goes to', 'Status', 'Boxes', 'Note', 'Held because', 'Updated'];
const CODED_NAME_RE = /^(S-\d{4})(-\d+)?\.(pdf|png|jpe?g)$/i;

let BOX_SH = null;   // version 29: found once per run
function ensureBoxTab_() {
  if (BOX_SH) return BOX_SH;
  const sh = ensureSheet_(TAB_BOXES, BOX_HEADERS);
  try { if (!sh.isSheetHidden()) sh.hideSheet(); } catch (e) { /* ignore */ }
  BOX_SH = sh;
  return sh;
}

/** This assignment's private Check names folder (made if missing). */
function stagingFolder_(run) { return folderByName_(folderByName_(folders_().done, run), CHECK_FOLDER); }

/**
 * A file waiting in this assignment's Check names folder, or an error.
 * Version 29: once a Check names folder has been checked the long way (its name, its assignment folder, and
 * that it sits in Processed originals), its id is remembered, so later checks only compare one parent's id.
 */
function stagedFile_(run, fileId) {
  run = String(run || '');
  const file = DriveApp.getFileById(String(fileId));
  if (file.isTrashed()) throw new Error('That file is gone. Close Check names and open it again.');
  if (!CODED_NAME_RE.test(file.getName())) throw new Error('That is not a coded file.');
  const props = PropertiesService.getDocumentProperties();
  const known = props.getProperty('CHKF::' + run);
  const parents = [];
  const p = file.getParents();
  while (p.hasNext()) parents.push(p.next());
  if (known && parents.some(fo => fo.getId() === known)) return file;
  const doneId = folders_().done.getId();
  let ok = '';
  parents.forEach(fo => {
    if (ok || fo.getName() !== CHECK_FOLDER) return;
    const gp = fo.getParents();
    while (gp.hasNext()) {
      const g = gp.next();
      if (g.getName() !== run) continue;
      const g2 = g.getParents();
      while (g2.hasNext()) if (g2.next().getId() === doneId) ok = fo.getId();
    }
  });
  if (!ok) throw new Error('That file is not waiting in Check names for "' + run + '".');
  try { props.setProperty('CHKF::' + run, ok); } catch (e) { /* fine without it */ }
  return file;
}

/** A folder Rowan can see for this assignment: "2 Ready for Claude/<run>" or one of its Added folders. */
function readyTarget_(run, folderId) {
  const fo = DriveApp.getFolderById(String(folderId));
  const readyId = folders_().ready.getId();
  const isRun = x => {
    if (x.getName() !== run) return false;
    const pp = x.getParents();
    while (pp.hasNext()) if (pp.next().getId() === readyId) return true;
    return false;
  };
  if (isRun(fo)) return fo;
  const p = fo.getParents();
  while (p.hasNext()) if (isRun(p.next())) return fo;
  throw new Error('That is not a folder for "' + run + '" in "2 Ready for Claude".');
}

/** Name Boxes rows for one assignment, by file id: { row, code, goes, status, boxes, note, held }. */
function boxRows_(run) {
  const sh = ensureBoxTab_();
  const out = {};
  sh.getDataRange().getValues().forEach((r, i) => {
    if (!i || String(r[0]) !== run || !r[1]) return;
    out[String(r[1])] = { row: i + 1, code: String(r[2]), goes: String(r[3] || 'Ready'), status: String(r[4] || ''),
      boxes: String(r[5] || ''), note: String(r[6] || ''), held: String(r[7] || '') };
  });
  return out;
}

/** Called while the Inbox is cleaned: one row per file made, so Check names knows where it goes and any note. */
function stageRow_(run, folder, outName, code, late, note) {
  let id = '';
  const it = folder.getFilesByName(outName);
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) id = x.getId(); }
  if (!id) return;
  ensureBoxTab_().appendRow([run, id, code, late ? 'Added' : 'Ready', '', '', String(note || '').trim(), '', new Date()]);
}

/** Everything a class-list name can look like, longest first (for the boxes the tool suggests). */
function nameTerms_(roster) {
  const out = {};
  roster.forEach(s => {
    variantsFor_(s).forEach(v => { out[String(v).toLowerCase()] = true; });
    if (s.id && s.id.length >= 4) out[s.id] = true;
    if (s.email) out[s.email] = true;
  });
  return Object.keys(out).sort((a, b) => b.length - a.length);
}

/** Everything the Check names page needs. Runs in your school account; names show only to you. Through rpc. */
function checkData(run) {
  run = String(run || '');
  const t0 = Date.now();
  const folder = stagingFolder_(run);
  try { PropertiesService.getDocumentProperties().setProperty('CHKF::' + run, folder.getId()); } catch (e) { /* fine without it */ }   // version 29
  const rows = boxRows_(run);
  const files = [];
  let listed = null;
  try { listed = driveFilesIn_(folder.getId()); } catch (e) { listed = null; }   // version 29: one request for every file's details
  if (!listed) {
    listed = [];
    const it = folder.getFiles();
    while (it.hasNext()) { const fl = it.next(); if (!fl.isTrashed()) listed.push({ id: fl.getId(), name: fl.getName(), mime: fl.getMimeType(), size: fl.getSize() }); }
  }
  listed.forEach(fl => {
    const m = fl.name.match(CODED_NAME_RE);
    if (!m) return;
    const r = rows[fl.id] || {};
    let saved = null;
    try { saved = r.boxes ? JSON.parse(r.boxes) : null; } catch (e) { saved = null; }
    files.push({ id: fl.id, code: m[1].toUpperCase(), name: fl.name, mime: fl.mime, size: fl.size,
      status: r.status || '', saved: saved, note: r.note || '', held: r.held || '', late: r.goes === 'Added' });
  });
  const names = {}, unmatched = {};
  ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]) !== run) return;
    if (/^UNMATCHED: /.test(String(r[2]))) unmatched[String(r[1])] = String(r[2]).replace(/^UNMATCHED: /, '');
    else if (String(r[2]).trim()) names[String(r[1])] = String(r[2]).trim();
  });
  const roster = readRoster_();
  timing_('Check names: open', t0, run, files.length + ' file(s)');
  return {
    run: run, files: files, names: names, unmatched: unmatched, terms: nameTerms_(roster),
    students: roster.slice().sort((a, b) => a.raw.localeCompare(b.raw)).map(s => ({ id: s.id, label: s.raw }))
  };
}

/** Saves one student's boxes (and Checked, or not). status: '' or 'checked' ('held' stays held until you check it again). Through rpc. */
function checkSave(run, fileId, boxesJson, status) {
  run = String(run || '');
  status = String(status || '');
  if (['', 'checked', 'held'].indexOf(status) < 0) return { ok: false, error: 'Unknown status.' };
  try { JSON.parse(String(boxesJson || '{}')); } catch (e) { return { ok: false, error: 'The boxes did not save. Try again.' }; }
  const t0 = Date.now();
  const file = stagedFile_(run, fileId);   // version 29: checked before taking the lock
  const code = file.getName().match(CODED_NAME_RE)[1].toUpperCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureBoxTab_();
    const r = boxRows_(run)[file.getId()];
    if (r) {   // version 29: one write instead of two
      sh.getRange(r.row, 3, 1, 7).setValues([[code, r.goes, status, String(boxesJson || ''), r.note, status === 'checked' ? '' : r.held, new Date()]]);
    } else {
      const late = hasWork_(folderByName_(folders_().ready, run));
      sh.appendRow([run, file.getId(), code, late ? 'Added' : 'Ready', status, String(boxesJson || ''), '', '', new Date()]);
    }
  } finally {
    lock.releaseLock();
  }
  timing_(status === 'checked' ? 'Check names: Checked' : 'Check names: save boxes', t0, run, '');
  return { ok: true };
}

/** One waiting file, for the page (when the browser can't get it from Drive itself). Through rpc. */
function checkFileChunk(run, fileId, start, len) {
  const file = stagedFile_(run, fileId);
  start = Math.max(0, Number(start) || 0);
  const end = Math.min(file.getSize(), start + (Number(len) || 4718592)) - 1;
  if (end < start) return '';
  const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + file.getId() + '?alt=media', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), Range: 'bytes=' + start + '-' + end }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 206 && r.getResponseCode() !== 200) throw new Error('Drive would not send the file (error ' + r.getResponseCode() + ').');
  let bytes = r.getContent();
  if (r.getResponseCode() === 200 && bytes.length > end - start + 1) bytes = bytes.slice(start, end + 1);
  return Utilities.base64Encode(bytes);
}

/** A waiting file belongs to someone else (or the tool couldn't tell whose it is): give it that student's code. Through rpc. */
function checkMove(run, fileId, studentId) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const roster = readRoster_();
    const s = roster.filter(x => x.id === String(studentId))[0];
    if (!s) return { ok: false, error: 'Pick a student from the list.' };
    const real = ensureCodes_(run, roster)[studentKey_(s)];
    const file = stagedFile_(run, fileId);
    const m = file.getName().match(CODED_NAME_RE);
    const from = m[1].toUpperCase();
    if (from === real) return { ok: true, text: 'That file already belongs to ' + s.raw + '.' };
    const newName = nextOutName_(real, '.' + m[3].toLowerCase(), file.getParents().next());
    file.setName(newName);
    const sh = ensureBoxTab_();
    const r = boxRows_(run)[file.getId()];
    if (r) sh.getRange(r.row, 3).setValue(real);
    deleteRows_(ss_().getSheetByName(TAB_KEY), x => x[0] === run && String(x[1]) === from && /^UNMATCHED: /.test(String(x[2])), 2);
    bumpKey_(run, real, newName, 'Moved here from ' + from + ' in Check names.');
    log_(run, real, 'Moved in Check names', 'Was ' + from + '. Now ' + newName + '.');
    return { ok: true, code: real, text: 'Moved. That file now belongs to ' + s.raw + ' (' + real + ').' };
  } finally {
    lock.releaseLock();
  }
}

/** Where one checked file goes and its name there. Names handed out are held for 15 minutes so files saved at the same time never share one. Through rpc. */
function commitTarget(run, fileId) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const file = stagedFile_(run, fileId);
    const code = file.getName().match(CODED_NAME_RE)[1].toUpperCase();
    const r = boxRows_(run)[file.getId()];
    if (!r || r.status !== 'checked') return { ok: false, error: 'Mark this student Checked first.' };
    const main = folderByName_(folders_().ready, run);
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const target = r.goes === 'Added' ? folderByName_(main, 'Added ' + today + ' (send these)') : main;
    const cache = CacheService.getScriptCache();
    let name = code + '.pdf', n = 2;
    while (target.getFilesByName(name).hasNext() || cache.get('resv:' + target.getId() + ':' + name)) name = code + '-' + (n++) + '.pdf';
    cache.put('resv:' + target.getId() + ':' + name, '1', 900);
    return { ok: true, folderId: target.getId(), name: name, code: code };
  } finally {
    lock.releaseLock();
  }
}

/** Backup upload (when the browser can't save to Drive itself): starts it through the script. Through rpc. */
function commitUploadStart(run, folderId, name, size) {
  run = String(run || '');
  const folder = readyTarget_(run, folderId);
  name = String(name || '');
  if (!/^S-\d{4}(-\d+)?\.pdf$/.test(name)) throw new Error('That is not a coded file name.');
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': 'application/pdf', 'X-Upload-Content-Length': String(size) },
    payload: JSON.stringify({ name: name, parents: [folder.getId()], mimeType: 'application/pdf', description: CLEAN_LABEL })
  });
  const h = resp.getHeaders() || {};
  const url = h['Location'] || h['location'];
  if (resp.getResponseCode() >= 300 || !url) throw new Error('Google Drive would not start the upload (error ' + resp.getResponseCode() + ').');
  const token = Utilities.getUuid();
  CacheService.getUserCache().put('up:' + token, JSON.stringify({ url: url, kind: 'commit', run: run, parent: folder.getId(), size: Number(size) }), 21600);
  return { token: token, chunk: UPLOAD_CHUNK };
}

/** The clean file is saved: delete the private copy (it has names) and note it. Through rpc. */
function commitDone(run, fileId, newId, flat, all) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const staged = stagedFile_(run, fileId);
    const nf = DriveApp.getFileById(String(newId));
    if (!/^S-\d{4}(-\d+)?\.pdf$/.test(nf.getName())) return { ok: false, error: 'The saved file has the wrong name.' };
    let ok = false;
    const p = nf.getParents();
    while (p.hasNext()) { try { readyTarget_(run, p.next().getId()); ok = true; } catch (e) { /* not this one */ } }
    if (!ok) return { ok: false, error: 'The saved file is not in "2 Ready for Claude/' + run + '".' };
    const code = nf.getName().match(/^(S-\d{4})/)[1];
    deleteForever_(staged.getId());
    const r = boxRows_(run)[String(fileId)];
    if (r) ensureBoxTab_().deleteRow(r.row);
    flat = Number(flat) || 0;
    log_(run, code, 'Saved ' + nf.getName() + ' (names checked' + (all ? ', every page saved as a picture' : flat ? ', ' + flat + ' page(s) covered' : '') + ')', '');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Version 29: the staged files of this assignment that can be trusted without checking each one the long way:
 * { fileId: name } for files in the remembered Check names folder (one Drive request), or null if none is remembered.
 */
function stagedIndex_(run) {
  const known = PropertiesService.getDocumentProperties().getProperty('CHKF::' + run);
  if (!known) return null;
  try {
    const out = {};
    driveKids_([known]).forEach(x => { if (!x.folder && CODED_NAME_RE.test(x.name)) out[x.id] = x.name; });
    return out;
  } catch (e) { return null; }
}

/** Version 29: a staged file's id and name, from the index when it's there (fast) or the long check. */
function stagedInfo_(run, fileId, index) {
  fileId = String(fileId);
  if (index && index[fileId]) return { id: fileId, name: index[fileId] };
  const f = stagedFile_(run, fileId);
  return { id: f.getId(), name: f.getName() };
}

/**
 * Version 29: where EVERY checked file goes, in one step: one lock, the folders and the Name Boxes tab read once,
 * names handed out held for 15 minutes (as commitTarget does). Returns { ok, items: [{ fileId, ok, folderId, name, code, error }] }.
 * Through rpc.
 */
function commitPlan(run, fileIds) {
  run = String(run || '');
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = boxRows_(run);
    const index = stagedIndex_(run);
    const main = folderByName_(folders_().ready, run);
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    let added = null;
    const cache = CacheService.getScriptCache();
    const names = {};
    const namesIn = id => {
      if (!names[id]) { const s = {}; driveKids_([id]).forEach(x => { if (!x.folder) s[x.name] = true; }); names[id] = s; }
      return names[id];
    };
    const items = (fileIds || []).map(id => {
      try {
        const info = stagedInfo_(run, id, index);
        const code = info.name.match(CODED_NAME_RE)[1].toUpperCase();
        const r = rows[info.id];
        if (!r || r.status !== 'checked') return { fileId: String(id), ok: false, error: 'Mark this student Checked first.' };
        const target = r.goes === 'Added' ? (added || (added = folderByName_(main, 'Added ' + today + ' (send these)'))) : main;
        const tid = target.getId();
        const have = namesIn(tid);
        let name = code + '.pdf', n = 2;
        while (have[name] || cache.get('resv:' + tid + ':' + name)) name = code + '-' + (n++) + '.pdf';
        have[name] = true;
        cache.put('resv:' + tid + ':' + name, '1', 900);
        return { fileId: String(id), ok: true, folderId: tid, name: name, code: code };
      } catch (e) {
        return { fileId: String(id), ok: false, error: (e && e.message) ? e.message : String(e) };
      }
    });
    timing_('Commit: plan', t0, run, items.length + ' file(s)');
    return { ok: true, items: items };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Version 29: several clean files are saved: check each new file is a coded name in this assignment's Ready
 * folder, delete each private copy (it has names) for good, and remove their Name Boxes rows and write the Log
 * in one go. items: [{ fileId, newId, flat, all }]. Returns { ok, results: [{ fileId, ok, error }] }. Through rpc.
 */
function commitDoneMany(run, items) {
  run = String(run || '');
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const main = folderByName_(folders_().ready, run);
    const allowed = {};
    allowed[main.getId()] = true;
    driveKids_([main.getId()]).forEach(x => { if (x.folder) allowed[x.id] = true; });
    const index = stagedIndex_(run);
    const rows = boxRows_(run);
    const dropRows = [], logRows = [];
    const results = (items || []).map(it => {
      try {
        const info = stagedInfo_(run, it.fileId, index);
        const nf = DriveApp.getFileById(String(it.newId));
        const nm = nf.getName();
        if (!/^S-\d{4}(-\d+)?\.pdf$/.test(nm)) return { fileId: String(it.fileId), ok: false, error: 'The saved file has the wrong name.' };
        let ok = false;
        const p = nf.getParents();
        while (p.hasNext()) if (allowed[p.next().getId()]) ok = true;
        if (!ok) return { fileId: String(it.fileId), ok: false, error: 'The saved file is not in "2 Ready for Claude/' + run + '".' };
        deleteForever_(info.id);
        const r = rows[info.id];
        if (r) dropRows.push(r.row);
        const flat = Number(it.flat) || 0;
        logRows.push([new Date(), run, nm.match(/^(S-\d{4})/)[1], 'Saved ' + nm + ' (names checked' + (it.all ? ', every page saved as a picture' : flat ? ', ' + flat + ' page(s) covered' : '') + ')', '']);
        return { fileId: String(it.fileId), ok: true };
      } catch (e) {
        return { fileId: String(it.fileId), ok: false, error: (e && e.message) ? e.message : String(e) };
      }
    });
    deleteRowNumbers_(ensureBoxTab_(), dropRows);
    logMany_(logRows);
    timing_('Commit: finish', t0, run, logRows.length + ' saved');
    return { ok: true, results: results };
  } finally {
    lock.releaseLock();
  }
}

/** A name still shows: keep the file private and say why. Through rpc. */
function commitHold(run, fileId, reason) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const file = stagedFile_(run, fileId);
    const code = file.getName().match(CODED_NAME_RE)[1].toUpperCase();
    const r = boxRows_(run)[file.getId()];
    const why = String(reason || 'a name may still show.').slice(0, 400);
    if (r) {
      const sh = ensureBoxTab_();
      sh.getRange(r.row, 5).setValue('held');
      sh.getRange(r.row, 8, 1, 2).setValues([[why, new Date()]]);
    }
    log_(run, code, 'Held in Check names', 'Not sent to Rowan: ' + why);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function checkHtml_(run) {
  return '<!doctype html><html><head><meta charset="utf-8">' + pdfHead_(true, run) + '</head>' + CHECK_PAGE_HTML + '</html>';
}

const CHECK_PAGE_HTML = `
<body>
<style>
  :root{--fg:#17202e;--muted:#566376;--line:#d8dee8;--soft:#f2f4f8;--blue:#23395d;--blue-soft:#e6ebf5;--green:#0b6e5f;--green-soft:#e0f2ee;--red:#b42318;--red-soft:#fde8e6;--amber:#8a5a00;--amber-soft:#fff3d1}
  *{box-sizing:border-box}
  body{margin:0;font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;font-size:14px;color:var(--fg);height:100vh;display:flex;flex-direction:column;background:#fff}
  .top{display:flex;align-items:center;gap:10px;padding:8px 14px;border-bottom:1px solid var(--line);flex-wrap:wrap}
  .top select{font-size:14px;padding:5px}
  .top .who{font-weight:bold;font-size:15px}
  .top .spacer{flex:1}
  .prog{height:4px;background:var(--soft)}
  .prog i{display:block;height:100%;width:0;background:var(--green);transition:width .25s}
  button{font-size:13px;padding:6px 11px;border-radius:7px;border:1px solid var(--line);background:#fff;cursor:pointer;color:var(--fg)}
  button.go{background:var(--blue);border-color:var(--blue);color:#fff;font-weight:bold}
  button.ok{background:var(--green);border-color:var(--green);color:#fff;font-weight:bold;font-size:15px;padding:10px 14px;width:100%}
  button:disabled{opacity:.45;cursor:default}
  .grid{flex:1;display:grid;grid-template-columns:230px 1fr 320px;min-height:0}
  .grid>*{min-height:0;overflow:auto}
  .list{border-right:1px solid var(--line);background:var(--soft)}
  .list div{padding:8px 12px;border-bottom:1px solid var(--line);cursor:pointer;display:flex;justify-content:space-between;gap:6px}
  .list div.on{background:var(--blue-soft);font-weight:bold}
  .list .s{font-weight:normal;white-space:nowrap}
  .list .s.checked{color:var(--green)} .list .s.held{color:var(--red)} .list .s.todo{color:var(--muted)}
  .pages{background:#e9edf2;padding:14px;user-select:none}
  .pg{position:relative;margin:0 auto 14px;max-width:880px;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.2);cursor:crosshair}
  .pg canvas,.pg img{width:100%;display:block;pointer-events:none}
  .pg .no{position:absolute;left:8px;top:6px;font-size:11px;color:var(--muted);background:rgba(255,255,255,.85);padding:1px 5px;border-radius:3px;pointer-events:none}
  .cbox{position:absolute;background:rgba(255,255,255,.9);outline:2px solid var(--red);z-index:4}
  .cbox.sug{outline:2px dashed var(--amber);background:rgba(254,243,224,.85)}
  .cbox i{position:absolute;left:0;bottom:-17px;font-style:normal;font-size:11px;background:var(--amber);color:#fff;padding:1px 4px;border-radius:3px;white-space:nowrap}
  .cbox b,.nbox b{position:absolute;right:-11px;top:-11px;width:22px;height:22px;line-height:22px;text-align:center;border-radius:50%;background:var(--red);color:#fff;font-size:14px;cursor:pointer}
  .nbox{position:absolute;outline:1px dashed #9aa5b1;z-index:3}
  .nbox b{background:#9aa5b1;font-size:12px}
  .side{border-left:1px solid var(--line);padding:14px 16px}
  .side h3{margin:0 0 2px;font-size:18px}
  .muted{color:var(--muted);font-size:13px}
  .box{border-radius:8px;padding:9px 11px;margin-top:10px;line-height:1.4}
  .box.amber{background:var(--amber-soft);color:#4a2f00}
  .box.red{background:var(--red-soft);color:#5c1210}
  .box.green{background:var(--green-soft);color:var(--green);font-weight:bold}
  .box.soft{background:var(--soft)}
  .box select{width:100%;font-size:14px;padding:6px;margin:6px 0;border:1px solid var(--line);border-radius:7px}
  .msg{min-height:18px;margin-top:8px;font-weight:bold;color:var(--green)}
  .msg.err{color:var(--red)}
  .center{padding:50px;text-align:center;color:var(--muted);line-height:1.5}
  ul.tips{padding-left:18px;margin:8px 0;color:var(--muted);font-size:13px;line-height:1.45}
  .modal{position:fixed;inset:0;background:rgba(15,23,42,.45);display:flex;align-items:center;justify-content:center;z-index:20;padding:16px}
  .modal[hidden]{display:none}
  .dialog{background:#fff;border-radius:14px;width:540px;max-width:100%;max-height:90vh;overflow:auto;padding:20px 22px;box-shadow:0 10px 40px rgba(0,0,0,.2)}
  .dialog h3{margin:0 0 10px;font-size:17px}
  .dialog p{margin:0 0 10px;line-height:1.5}
  .dialog .row{display:flex;gap:8px;justify-content:flex-end;margin-top:16px}
  .bar{height:10px;background:var(--soft);border-radius:5px;overflow:hidden;margin:12px 0}
  .bar i{display:block;height:100%;width:0;background:var(--green);transition:width .3s}
  button{font-family:inherit}
  button:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
</style>
<div class="top">
  <select id="filter" aria-label="Show">
    <option value="todo">Not checked yet</option><option value="all">Everyone</option><option value="checked">Checked</option><option value="held">Held back</option>
  </select>
  <button id="prev" type="button">&#8592; Previous</button>
  <span class="who" id="who"></span>
  <button id="next" type="button">Next &#8594;</button>
  <span class="muted" id="count"></span>
  <span id="saveErr" style="color:var(--red);font-weight:bold"></span>
  <span class="spacer"></span>
  <button id="commit" class="go" type="button" disabled>Commit all checked</button>
</div>
<div class="prog" aria-hidden="true"><i id="progFill"></i></div>
<div class="grid">
  <div class="list" id="list"></div>
  <div class="pages" id="pages"><div class="center">Loading...</div></div>
  <div class="side" id="side"></div>
</div>
<div class="modal" id="modal" hidden><div class="dialog" id="dialog"></div></div>
<script>
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function call(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(ok, no){ var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, args); }); }
function rpc(name, args){ return call('rpc', name, args || []); }
function errText(e){ return (e && e.message) ? e.message : String(e); }

var D = null, files = [], shown = [], at = 0, drawing = 0, ST = {}, RX = null;
var EMAIL_RX = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}/g;

/* ---------- the class list, as one search pattern ---------- */
function escRe(s){ return s.replace(/[.*+?^\${}()|[\\]\\\\\\/-]/g, '\\\\$&'); }
function buildRx(terms){
  var parts = (terms || []).filter(function(t){ return t && t.length >= 2; }).map(function(t){ return escRe(t).replace(/\\s+/g, '\\\\s+'); });
  parts.push('[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\\\.[A-Za-z]{2,}');
  try { return new RegExp('(?<![\\\\p{L}\\\\p{N}_])(?:' + parts.join('|') + ')(?![\\\\p{L}\\\\p{N}_])', 'giu'); }
  catch (e) { return new RegExp('\\\\b(?:' + parts.join('|') + ')\\\\b', 'gi'); }
}

/* ---------- loading ---------- */
function loadData(keepId){
  return rpc('checkData', [RUN]).then(function(d){
    D = d; RX = buildRx(d.terms);
    files = d.files.slice().sort(function(a, b){ return nameOf(a.code).localeCompare(nameOf(b.code)) || a.name.localeCompare(b.name); });
    files.forEach(function(f){
      var old = ST[f.id];
      if (!old) {
        var sv = f.saved || null;
        ST[f.id] = { boxes: sv && sv.b ? sv.b : [], notNames: sv && sv.n ? sv.n : [], seen: !!sv };
      }
      ST[f.id].status = f.status; ST[f.id].held = f.held || '';
    });
    build(keepId);
  }).catch(function(e){ $('pages').innerHTML = ''; $('pages').appendChild(el('div', 'center', 'Could not load: ' + errText(e))); });
}
function nameOf(c){ var n = D && D.names && D.names[c]; return n || (D && D.unmatched && D.unmatched[c] !== undefined ? 'Not matched yet' : c); }
function statusOf(f){ var s = ST[f.id].status; return s === 'checked' ? 'checked' : s === 'held' ? 'held' : 'todo'; }
function build(keepId){
  var flt = $('filter').value;
  shown = files.filter(function(f){ return flt === 'all' || statusOf(f) === flt; });
  if (keepId) { var k = shown.map(function(f){ return f.id; }).indexOf(keepId); if (k > -1) at = k; }
  if (at >= shown.length) at = Math.max(0, shown.length - 1);
  counts();
  renderList();
  if (!shown.length) {
    $('pages').innerHTML = ''; $('side').innerHTML = ''; $('who').textContent = '';
    var msg = !files.length ? 'Nothing is waiting. Every file for this assignment has been committed to Rowan (or nothing came in yet).'
      : flt === 'todo' ? 'Everyone here is checked. Click “Commit all checked” at the top to send them to Rowan.' : 'Nobody here.';
    $('pages').appendChild(el('div', 'center', msg));
    return;
  }
  show();
}
function counts(){
  var c = files.filter(function(f){ return statusOf(f) === 'checked'; }).length;
  var h = files.filter(function(f){ return statusOf(f) === 'held'; }).length;
  $('count').textContent = c + ' of ' + files.length + ' checked' + (h ? ', ' + h + ' held back' : '');
  $('commit').textContent = c ? 'Commit all checked (' + c + ')' : 'Commit all checked';
  $('commit').disabled = !c;
  $('progFill').style.width = files.length ? (100 * c / files.length) + '%' : '0';
}
function renderList(){
  var l = $('list'); l.innerHTML = '';
  shown.forEach(function(f, i){
    var r = el('div', i === at ? 'on' : '');
    r.appendChild(el('span', '', nameOf(f.code) + (f.name.replace(/\\.[a-z]+$/i, '') !== f.code ? ' (' + f.name.replace(/\\.[a-z]+$/i, '').replace(f.code, 'file') + ')' : '')));
    var s = statusOf(f);
    r.appendChild(el('span', 's ' + s, s === 'checked' ? '✓ checked' : s === 'held' ? 'held' : ''));
    r.onclick = function(){ at = i; build(); };
    l.appendChild(r);
  });
}

/* ---------- files (straight from Drive; the script is the backup) ---------- */
var FILES = {}, FILE_ORDER = [];
var TOKEN_P = null, TOKEN_AT = 0;
function token(){ if (TOKEN_P && Date.now() - TOKEN_AT < 40 * 60 * 1000) return TOKEN_P; TOKEN_AT = Date.now(); TOKEN_P = rpc('webDriveToken').catch(function(e){ TOKEN_P = null; throw e; }); return TOKEN_P; }
function driveBytes(id){
  return token().then(function(t){ return fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?alt=media', { headers: { Authorization: 'Bearer ' + t } }); })
    .then(function(r){ if (!r.ok) throw new Error('Drive ' + r.status); return r.arrayBuffer(); }).then(function(b){ return new Uint8Array(b); });
}
function b64ToBytes(b){ var raw = atob(b), u = new Uint8Array(raw.length); for (var i = 0; i < raw.length; i++) u[i] = raw.charCodeAt(i); return u; }
function slowBytes(id, size){
  var CH = 4718592, parts = [], start = 0;
  function next(){
    if (start >= size) { var all = new Uint8Array(parts.reduce(function(n, p){ return n + p.length; }, 0)), o = 0; parts.forEach(function(p){ all.set(p, o); o += p.length; }); return all; }
    var s0 = start; start += CH;
    return rpc('checkFileChunk', [RUN, id, s0, CH]).then(function(b){ parts.push(b64ToBytes(b)); return next(); });
  }
  return next();
}
function getBytes(f){
  if (!FILES[f.id]) {
    FILES[f.id] = driveBytes(f.id).catch(function(){ return slowBytes(f.id, f.size); }).catch(function(e){ delete FILES[f.id]; throw e; });
    FILE_ORDER.push(f.id);
    while (FILE_ORDER.length > 10) { var old = FILE_ORDER.shift(); if (old !== f.id) delete FILES[old]; }
  }
  return FILES[f.id];
}
function isImage(f){ return /^image\\//.test(f.mime) || /\\.(png|jpe?g)$/i.test(f.name); }

/* ---------- names in the typed words of a page ---------- */
function pageHits(page, num){
  var vp = page.getViewport({ scale: 1 });
  return page.getTextContent().then(function(tc){
    var str = '', map = [], prev = null;
    tc.items.forEach(function(it, k){
      if (!it.str) { if (it.hasEOL && str && str[str.length - 1] !== ' ') { str += ' '; map.push(null); } return; }
      if (prev) {
        var sameLine = Math.abs(prev.transform[5] - it.transform[5]) < 1.5;
        var gap = it.transform[4] - (prev.transform[4] + prev.width);
        var h = Math.abs(it.transform[3]) || it.height || 10;
        if (!(sameLine && gap < h * 0.25 && gap > -h)) { str += ' '; map.push(null); }
      }
      for (var c = 0; c < it.str.length; c++) map.push({ k: k, c: c });
      str += it.str;
      prev = it;
      if (it.hasEOL) { str += ' '; map.push(null); prev = null; }
    });
    var hits = [], m;
    RX.lastIndex = 0;
    while ((m = RX.exec(str))) {
      if (!m[0]) { RX.lastIndex++; continue; }
      var r = null;
      for (var i = m.index; i < m.index + m[0].length; i++) {
        var mp = map[i]; if (!mp) continue;
        var it = tc.items[mp.k], t = it.transform, n = it.str.length || 1;
        var hh = Math.hypot(t[2], t[3]) || it.height || 10;
        var x0 = t[4] + it.width * (mp.c / n), x1 = t[4] + it.width * ((mp.c + 1) / n);
        var q = vp.convertToViewportRectangle([x0, t[5] - hh * 0.25, x1, t[5] + hh * 0.95]);
        var cr = { a: Math.min(q[0], q[2]), b: Math.min(q[1], q[3]), c: Math.max(q[0], q[2]), d: Math.max(q[1], q[3]) };
        r = r ? { a: Math.min(r.a, cr.a), b: Math.min(r.b, cr.b), c: Math.max(r.c, cr.c), d: Math.max(r.d, cr.d) } : cr;
      }
      if (!r) continue;
      var x = Math.max(0, r.a / vp.width - 0.006), y = Math.max(0, r.b / vp.height - 0.004);
      hits.push({ p: num, t: m[0].replace(/\\s+/g, ' '), x: x, y: y, w: Math.min(1 - x, (r.c - r.a) / vp.width + 0.012), h: Math.min(1 - y, (r.d - r.b) / vp.height + 0.008) });
    }
    return hits;
  }).catch(function(){ return []; });
}
function center(b){ return { x: b.x + b.w / 2, y: b.y + b.h / 2 }; }
function coveredBy(h, boxes){ var c = center(h); return boxes.some(function(b){ return b.p === h.p && c.x >= b.x - 0.01 && c.x <= b.x + b.w + 0.01 && c.y >= b.y - 0.01 && c.y <= b.y + b.h + 0.01; }); }
function dismissed(h, nn){ var c = center(h); return nn.some(function(n){ var d = center(n); return n.p === h.p && String(n.t).toLowerCase() === String(h.t).toLowerCase() && Math.abs(d.x - c.x) < 0.03 && Math.abs(d.y - c.y) < 0.03; }); }

/* ---------- showing one student ---------- */
var PAGES = {};
function show(){
  var f = shown[at], st = ST[f.id];
  renderList();
  $('who').textContent = nameOf(f.code) + (nameOf(f.code) !== f.code ? '  (' + f.code + ')' : '');
  $('prev').disabled = at === 0; $('next').disabled = at >= shown.length - 1;
  PAGES = {};
  var pages = $('pages'); pages.innerHTML = ''; pages.appendChild(el('div', 'center', 'Loading the pages...'));
  var mine = ++drawing;
  side(f);
  var done;
  st.ready = new Promise(function(ok){ done = ok; });
  getBytes(f).then(function(bytes){
    if (mine !== drawing) return;
    pages.innerHTML = '';
    if (isImage(f)) {
      var pg = el('div', 'pg'); pg.dataset.num = '1'; var im = el('img'); im.alt = 'Student work';
      im.src = URL.createObjectURL(new Blob([bytes], { type: f.mime || 'image/png' }));
      pg.appendChild(im); pages.appendChild(pg); PAGES[1] = pg; drawBoxes(f, 1);
      st.seen = true; done(); side(f); return;
    }
    return openPdf(bytes.slice()).then(function(doc){
      var n = 0, found = [];
      function one(){
        if (mine !== drawing) return;
        if (n >= doc.numPages) {
          if (!st.seen) { found.forEach(function(h){ if (!coveredBy(h, st.boxes)) st.boxes.push(h); }); st.seen = true; if (found.length) queueSave(f); }
          st.found = found.length; st.pagesCount = doc.numPages;
          Object.keys(PAGES).forEach(function(k){ drawBoxes(f, Number(k)); });
          done(); side(f); return;
        }
        n++;
        var num = n;
        return doc.getPage(num).then(function(page){
          var w = Math.max(320, Math.min(880, pages.clientWidth - 28));
          var base = page.getViewport({ scale: 1 });
          var ratio = window.devicePixelRatio || 1;
          var vp = page.getViewport({ scale: (w / base.width) * ratio });
          var pg = el('div', 'pg'); pg.dataset.num = String(num); PAGES[num] = pg;
          var cv = el('canvas'); cv.width = vp.width; cv.height = vp.height; pg.appendChild(cv);
          pg.appendChild(el('span', 'no', 'page ' + num + ' of ' + doc.numPages));
          pages.appendChild(pg);
          return page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise
            .then(function(){ return pageHits(page, num); })
            .then(function(h){ found = found.concat(h); drawBoxes(f, num); return one(); });
        });
      }
      return one();
    });
  }).catch(function(e){ if (mine === drawing) { pages.innerHTML = ''; pages.appendChild(el('div', 'center', 'Could not load this file: ' + errText(e))); done(); } });
  setTimeout(prefetch, 500);
}
function prefetch(){ [at + 1, at + 2].forEach(function(i){ var q = shown[i]; if (q) getBytes(q).catch(function(){}); }); }

/* ---------- boxes ---------- */
function drawBoxes(f, num){
  var pg = PAGES[num]; if (!pg) return;
  var st = ST[f.id];
  Array.prototype.slice.call(pg.querySelectorAll('.cbox,.nbox')).forEach(function(b){ b.remove(); });
  function place(d, b){ d.style.left = (b.x * 100) + '%'; d.style.top = (b.y * 100) + '%'; d.style.width = (b.w * 100) + '%'; d.style.height = (b.h * 100) + '%'; }
  st.boxes.filter(function(b){ return b.p === num; }).forEach(function(b){
    var d = el('div', 'cbox' + (b.t ? ' sug' : '')); place(d, b);
    if (b.t) { d.appendChild(el('i', '', 'found: ' + b.t)); d.title = 'The tool found "' + b.t + '" here. Click the x if it is not a name.'; }
    var x = el('b', '', '×'); x.title = b.t ? 'Not a name (leave it showing)' : 'Remove this box';
    x.onmousedown = function(e){ e.stopPropagation(); };
    x.onclick = function(e){ e.stopPropagation(); st.boxes = st.boxes.filter(function(q){ return q !== b; }); if (b.t) st.notNames.push(b); changed(f); drawBoxes(f, num); };
    d.appendChild(x); pg.appendChild(d);
  });
  st.notNames.filter(function(b){ return b.p === num; }).forEach(function(b){
    var d = el('div', 'nbox'); place(d, b); d.title = 'You said "' + b.t + '" is not a name. Click the arrow to cover it after all.';
    var u = el('b', '', '↺'); u.title = 'Cover it after all';
    u.onmousedown = function(e){ e.stopPropagation(); };
    u.onclick = function(e){ e.stopPropagation(); st.notNames = st.notNames.filter(function(q){ return q !== b; }); st.boxes.push(b); changed(f); drawBoxes(f, num); };
    d.appendChild(u); pg.appendChild(d);
  });
}
$('pages').onmousedown = function(e){
  if (e.button !== 0) return;
  var f = shown[at]; if (!f) return;
  var pg = e.target.closest ? e.target.closest('.pg') : null;
  if (!pg || e.target.tagName === 'B' || (e.target.closest && e.target.closest('.cbox,.nbox'))) return;
  e.preventDefault();
  var r = pg.getBoundingClientRect();
  var x0 = (e.clientX - r.left) / r.width, y0 = (e.clientY - r.top) / r.height;
  var box = { p: Number(pg.dataset.num), x: x0, y: y0, w: 0, h: 0 };
  var d = el('div', 'cbox'); pg.appendChild(d);
  function move(ev){
    var x1 = Math.min(1, Math.max(0, (ev.clientX - r.left) / r.width)), y1 = Math.min(1, Math.max(0, (ev.clientY - r.top) / r.height));
    box.x = Math.min(x0, x1); box.y = Math.min(y0, y1); box.w = Math.abs(x1 - x0); box.h = Math.abs(y1 - y0);
    d.style.left = (box.x * 100) + '%'; d.style.top = (box.y * 100) + '%'; d.style.width = (box.w * 100) + '%'; d.style.height = (box.h * 100) + '%';
  }
  function up(){
    document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
    d.remove();
    if (box.w < 0.005 || box.h < 0.003) return;
    ST[f.id].boxes.push(box); changed(f); drawBoxes(f, box.p);
  }
  document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
};

/* ---------- saving (as you go, so closing the page loses nothing) ---------- */
var SAVES = {}, PENDING = {};
function changed(f){ queueSave(f); side(f); }
function queueSave(f){
  clearTimeout(SAVES[f.id]);
  SAVES[f.id] = setTimeout(function(){ saveNow(f); }, 1200);
}
var CHAIN = {};   // version 29: one student's saves go one after another, each with the newest boxes and status
function saveNow(f, status){
  clearTimeout(SAVES[f.id]); delete SAVES[f.id];
  var st = ST[f.id];
  if (status !== undefined) st.status = status;
  var p = (CHAIN[f.id] || Promise.resolve()).catch(function(){}).then(function(){
    var body = JSON.stringify({ b: st.boxes, n: st.notNames });
    return rpc('checkSave', [RUN, f.id, body, st.status === 'held' ? 'held' : (st.status || '')]);
  }).then(function(r){
    if (r && r.ok === false) throw new Error(r.error);
    return r;
  });
  CHAIN[f.id] = p;
  PENDING[f.id] = p.catch(function(){});
  return p;
}
function saveErr(t){ var m = $('saveErr'); if (m) m.textContent = t || ''; }
function flushSaves(){
  Object.keys(SAVES).forEach(function(id){ var f = files.filter(function(x){ return x.id === id; })[0]; if (f) saveNow(f); });
  return Promise.all(Object.keys(PENDING).map(function(k){ return PENDING[k]; }));
}

/* ---------- the side panel ---------- */
function side(f){
  var s = $('side'); s.innerHTML = '';
  var st = ST[f.id];
  s.appendChild(el('h3', '', nameOf(f.code)));
  s.appendChild(el('div', 'muted', f.code + (f.late ? ' · late work' : '') + (f.name.replace(/\\.[a-z]+$/i, '') !== f.code ? ' · second file' : '')));
  var stat = statusOf(f);
  if (stat === 'checked') s.appendChild(el('div', 'box green', '✓ Checked. It goes to Rowan when you click Commit.'));
  if (stat === 'held') s.appendChild(el('div', 'box red', 'Held back: ' + (st.held || 'a name may still show.') + ' Fix the boxes, then mark it Checked again.'));
  if (f.note) s.appendChild(el('div', 'box amber', f.note));
  if (D.unmatched[f.code] !== undefined) {
    var u = el('div', 'box amber', 'The tool could not tell whose this is (file: ' + D.unmatched[f.code] + '). Who is it?');
    studentPicker(u, f, 'Match'); s.appendChild(u);
  } else {
    var w = el('details'); w.style.marginTop = '10px';
    w.appendChild(el('summary', 'muted', 'Wrong student? Move this file'));
    var wb = el('div', 'box soft'); studentPicker(wb, f, 'Move it'); w.appendChild(wb); s.appendChild(w);
  }
  var n = st.boxes.length, pagesWith = {};
  st.boxes.forEach(function(b){ pagesWith[b.p] = true; });
  var info = el('div', 'box soft');
  info.appendChild(el('div', '', n ? n + ' box' + (n === 1 ? '' : 'es') + ' on ' + Object.keys(pagesWith).length + ' page' + (Object.keys(pagesWith).length === 1 ? '' : 's') + '. Those pages become pictures; the rest keep their look and words.' : 'No boxes yet.'));
  if (st.found) info.appendChild(el('div', 'muted', 'The tool found ' + st.found + ' class-list name' + (st.found === 1 ? '' : 's') + ' in the typed words and boxed them (amber). Click the x on one that isn’t really a name.'));
  if (st.notNames.length) info.appendChild(el('div', 'muted', st.notNames.length + ' you marked “not a name” (gray dashes).'));
  s.appendChild(info);
  var tips = el('ul', 'tips');
  ['Drag a box over every name, face, signature or email.', 'The tool only finds typed names. Look at pictures, handwriting and title slides yourself.', 'Press Enter for Checked and go to the next student.'].forEach(function(t){ tips.appendChild(el('li', '', t)); });
  s.appendChild(tips);
  var ok = el('button', 'ok', stat === 'checked' ? 'Next student →' : 'Checked ✓  Next student'); ok.type = 'button'; ok.id = 'okBtn';
  ok.onclick = function(){ markChecked(f); };
  s.appendChild(ok);
  if (stat === 'checked') { var un = el('button', '', 'Mark not checked'); un.type = 'button'; un.style.marginTop = '8px'; un.onclick = function(){ saveNow(f, '').then(function(){ counts(); renderList(); side(f); }).catch(function(e){ say(errText(e), true); }); }; s.appendChild(un); }
  var msg = el('div', 'msg'); msg.id = 'msg'; s.appendChild(msg);
}
function say(t, bad){ var m = $('msg'); if (m) { m.className = 'msg' + (bad ? ' err' : ''); m.textContent = t; } }
/*
 * Version 29: moves on right away; the save happens in the background. If it doesn't go through, that student
 * goes back to "not checked" and the top bar says so. Waits only while the pages (and the tool's suggested
 * boxes) are still loading, so no suggested box is ever skipped.
 */
function markChecked(f){
  var st = ST[f.id];
  if (statusOf(f) === 'checked') { goNext(); return; }
  var go = function(){
    st.held = '';
    saveNow(f, 'checked').then(function(){ saveErr(''); }).catch(function(e){
      if (st.status === 'checked') st.status = '';
      var cur = shown[at] ? shown[at].id : null;
      build(cur);
      saveErr(nameOf(f.code) + ' was not marked Checked (' + errText(e) + '). Open them and press Checked again.');
    });
    counts();
    if ($('filter').value === 'todo') { build(); }   // this student drops off the "not checked" list
    else { goNext(); }
  };
  if (st.seen) return go();
  var b = $('okBtn'); if (b) { b.disabled = true; b.textContent = 'Loading the pages...'; }
  (st.ready || Promise.resolve()).then(go);
}
function goNext(){ if (at < shown.length - 1) { at++; show(); } else { build(); } }

function studentPicker(box, f, label){
  var sel = el('select'); sel.appendChild(el('option', '', 'Pick the student...')); sel.options[0].value = '';
  D.students.forEach(function(s){ var o = el('option', '', s.label); o.value = s.id; sel.appendChild(o); });
  var mb = el('button', 'go', label); mb.type = 'button';
  var msg = el('div', 'msg');
  mb.onclick = function(){
    if (!sel.value) { msg.className = 'msg err'; msg.textContent = 'Pick the student first.'; return; }
    mb.disabled = true; msg.className = 'msg'; msg.textContent = 'Moving...';
    flushSaves().then(function(){ return rpc('checkMove', [RUN, f.id, sel.value]); }).then(function(r){
      if (!r || !r.ok) throw new Error((r && r.error) || 'That did not work.');
      return loadData(f.id).then(function(){ say(r.text); });
    }).catch(function(e){ mb.disabled = false; msg.className = 'msg err'; msg.textContent = errText(e); });
  };
  box.appendChild(sel); box.appendChild(mb); box.appendChild(msg);
}

/* ---------- commit: paint out the boxes and send the clean files to Rowan's folder ---------- */
function canvasJpg(cv){ return new Promise(function(ok, no){ cv.toBlob(function(b){ if (!b) return no(new Error('Could not make the picture.')); b.arrayBuffer().then(function(a){ ok(new Uint8Array(a)); }, no); }, 'image/jpeg', 0.88); }); }
function paint(cv, boxes){
  var x = cv.getContext('2d'); x.fillStyle = '#fff';
  boxes.forEach(function(b){ x.fillRect(Math.floor(b.x * cv.width) - 2, Math.floor(b.y * cv.height) - 2, Math.ceil(b.w * cv.width) + 4, Math.ceil(b.h * cv.height) + 4); });
}
/* One page drawn big, boxes painted white: { jpg, W, H } with W and H in points (the page as it shows). */
function flatPage(doc, num, boxes){
  return doc.getPage(num).then(function(page){
    var base = page.getViewport({ scale: 1 });
    var vp = page.getViewport({ scale: Math.min(3, 1700 / base.width) });
    var cv = document.createElement('canvas'); cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
    var x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height);
    return page.render({ canvasContext: x, viewport: vp }).promise.then(function(){ paint(cv, boxes); return canvasJpg(cv); })
      .then(function(jpg){ return { jpg: jpg, W: base.width, H: base.height }; });
  });
}
function blankInfo(out){ return pdfBlankInfo_(out); }
function addFlat(out, fp){ return out.embedJpg(fp.jpg).then(function(img){ out.addPage([fp.W, fp.H]).drawImage(img, { x: 0, y: 0, width: fp.W, height: fp.H }); }); }
/*
 * Version 30. One student's clean file.
 *  - A page with a box becomes a flat picture with the boxes painted white (as before).
 *  - A page with typed-in comments, stamps, drawings or filled-in form boxes also becomes a picture, exactly
 *    as you saw it. (Before, those were silently dropped from the copy Rowan got.)
 *  - Every other page keeps its look and its words. It is stripped to what draws it BEFORE it is copied, then
 *    the new file is swept: hidden notes, photo info, pictures the page never draws, and anything no page
 *    uses are removed (the shared pdf...Functions, the same code the server uses).
 *  - If a class-list name is still stored anywhere outside the pages' words, or a cleaned page doesn't look
 *    the same as it did, the safe way is used instead: that page (or every page) is saved as a picture.
 */
function thumb(page){
  var base = page.getViewport({ scale: 1 });
  var vp = page.getViewport({ scale: 220 / base.width });
  var cv = document.createElement('canvas'); cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
  var x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height);
  return page.render({ canvasContext: x, viewport: vp }).promise.then(function(){ return x.getImageData(0, 0, cv.width, cv.height); });
}
function sameLook(a, b){
  if (a.width !== b.width || a.height !== b.height) return false;
  var off = 0, n = a.data.length;
  for (var i = 0; i < n; i += 4) if (Math.abs(a.data[i] - b.data[i]) + Math.abs(a.data[i + 1] - b.data[i + 1]) + Math.abs(a.data[i + 2] - b.data[i + 2]) > 60) off++;
  return off <= (n / 4) * 0.002;
}
/* A photo with its hidden info cut out must still open as the same size picture, or the original is kept */
function samePhoto(a, b){
  if (!window.createImageBitmap) return Promise.resolve(false);
  var mk = function(u){ return createImageBitmap(new Blob([u], { type: 'image/jpeg' })); };
  return Promise.all([mk(a), mk(b)]).then(function(r){
    var ok = r[0].width === r[1].width && r[0].height === r[1].height;
    r.forEach(function(x){ if (x.close) x.close(); });
    return ok;
  }).catch(function(){ return false; });
}
var CLEAN_STATS = { photos: 0, extras: 0, marked: 0, safe: 0 };   // for the Done box
async function buildPdf(f, doc, bytes, byPage, force){
  var L = window.PDFLib;
  force = force || {};
  var flatAll = async function(){
    var out = await L.PDFDocument.create();
    for (var n = 1; n <= doc.numPages; n++) await addFlat(out, await flatPage(doc, n, byPage[n] || []));
    CLEAN_STATS.safe++;
    return { bytes: await blankInfo(out).save(), flat: doc.numPages, all: true };
  };
  try {
    var src = await L.PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });
    if (src.isEncrypted || src.getPageCount() !== doc.numPages) return await flatAll();
    var total = doc.numPages, flatSet = {}, marked = 0, i;
    for (i = 1; i <= total; i++) {
      if (byPage[i] || force[i]) { flatSet[i] = true; continue; }
      var notes = await doc.getPage(i).then(function(pg){ return pg.getAnnotations(); }).catch(function(){ return [{ subtype: '?' }]; });
      if (notes.some(function(a){ return a.subtype !== 'Link' && a.subtype !== 'Popup'; })) { flatSet[i] = true; marked++; }
    }
    var kept = [];
    for (i = 1; i <= total; i++) if (!flatSet[i]) kept.push(i - 1);
    kept.forEach(function(k){ pdfBarePage_(L, src.getPage(k).node); });   // before the copy, so nothing it pointed at comes along
    var out = await L.PDFDocument.create();
    var copies = kept.length ? await out.copyPages(src, kept) : [];        // one copy for all of them: shared pictures are stored once
    var at = 0, flat = 0, keptNodes = [], keptNums = [];
    for (i = 1; i <= total; i++) {
      if (flatSet[i]) { flat++; await addFlat(out, await flatPage(doc, i, byPage[i] || [])); }
      else { var p = copies[at++]; out.addPage(p); keptNodes.push(p.node); keptNums.push(i); }
    }
    blankInfo(out);
    pdfStripMeta_(L, out);
    var jobs = pdfImageJobs_(L, out), photos = 0;
    for (var j = 0; j < jobs.length; j++) if (await samePhoto(jobs[j].stream.contents, jobs[j].clean)) { pdfApplyImage_(L, out, jobs[j]); photos++; }
    var un = pdfUnusedXObjects_(L, out, keptNodes);
    pdfPrune_(L, out);
    var hidden = pdfHiddenText_(L, out).filter(function(t){ return t !== 'Student Work Anonymizer' && !/^D:\\d{14}/.test(t); }).join(' \\n ');
    RX.lastIndex = 0;
    if (RX.test(hidden)) return await flatAll();
    var saved = await out.save();
    if (un.pages.length) {   // a picture list changed: draw those pages again and make sure they look the same
      var again = await openPdf(saved.slice()), bad = {}, any = false;
      for (var q = 0; q < un.pages.length; q++) {
        var num = keptNums[un.pages[q]];
        var before = await thumb(await doc.getPage(num)), after = await thumb(await again.getPage(num));
        if (!sameLook(before, after)) { bad[num] = true; any = true; }
      }
      try { again.destroy(); } catch (e) {}
      if (any) {
        if (force.again) return await flatAll();
        Object.keys(force).forEach(function(k){ bad[k] = force[k]; });
        bad.again = true;
        return await buildPdf(f, doc, bytes, byPage, bad);
      }
    }
    CLEAN_STATS.photos += photos; CLEAN_STATS.extras += un.removed; CLEAN_STATS.marked += marked;
    return { bytes: saved, flat: flat, all: false };
  } catch (e) {
    return await flatAll();
  }
}
function buildFromImage(f, bytes, boxes){
  var L = window.PDFLib;
  return new Promise(function(ok, no){
    var im = new Image(); im.onload = function(){ ok(im); }; im.onerror = function(){ no(new Error('The picture would not open.')); };
    im.src = URL.createObjectURL(new Blob([bytes], { type: f.mime || 'image/png' }));
  }).then(function(im){
    var cv = document.createElement('canvas'); cv.width = im.naturalWidth; cv.height = im.naturalHeight;
    var x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height); x.drawImage(im, 0, 0);
    paint(cv, boxes);
    return canvasJpg(cv).then(function(jpg){
      var land = cv.width > cv.height, W = land ? 792 : 612, H = land ? 612 : 792, s = Math.min(W / cv.width, H / cv.height);
      return L.PDFDocument.create().then(function(out){
        return out.embedJpg(jpg).then(function(img){
          out.addPage([W, H]).drawImage(img, { x: (W - cv.width * s) / 2, y: (H - cv.height * s) / 2, width: cv.width * s, height: cv.height * s });
          return blankInfo(out).save();
        });
      });
    }).then(function(b){ return { bytes: b, flat: 1, all: true }; });
  });
}
/* Saves straight to Drive from this page; the script's upload is the backup. */
function upload(folderId, name, bytes){
  var direct = token().then(function(t){
    return fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json; charset=UTF-8', 'X-Upload-Content-Type': 'application/pdf', 'X-Upload-Content-Length': String(bytes.length) },
      body: JSON.stringify({ name: name, parents: [folderId], mimeType: 'application/pdf', description: CLEAN_LABEL })
    });
  }).then(function(r){
    var loc = r.headers.get('Location') || r.headers.get('location');
    if (!r.ok || !loc) throw new Error('no upload address');
    return fetch(loc, { method: 'PUT', headers: { 'Content-Type': 'application/pdf' }, body: bytes });
  }).then(function(r){ if (!r.ok) throw new Error('Drive ' + r.status); return r.json(); }).then(function(j){ if (!j || !j.id) throw new Error('no file id'); return j.id; });
  return direct.catch(function(){ return slowUpload(folderId, name, bytes); });
}
function toB64(u8){ var s = '', step = 32768; for (var i = 0; i < u8.length; i += step) s += String.fromCharCode.apply(null, u8.subarray(i, i + step)); return btoa(s); }
function slowUpload(folderId, name, bytes){
  return rpc('commitUploadStart', [RUN, folderId, name, bytes.length]).then(function(st){
    var at0 = 0;
    function next(){
      var piece = bytes.subarray(at0, Math.min(bytes.length, at0 + st.chunk)), start = at0;
      return call('webUploadChunk', st.token, start, toB64(piece)).then(function(r){
        at0 = start + piece.length;
        if (r && r.done) { if (!r.id) throw new Error('Drive did not say where it saved the file.'); return r.id; }
        return next();
      });
    }
    return next();
  });
}
/*
 * One student: check the words again, build the clean file, save it. Returns 'held', or (version 29)
 * { fileId, newId, flat, all } for the tool to finish together with others. plan = where it goes (from commitPlan);
 * without one it asks the tool the version 28 way.
 */
function commitOne(f, plan){
  var st = ST[f.id], byPage = {};
  st.boxes.forEach(function(b){ (byPage[b.p] = byPage[b.p] || []).push(b); });
  return getBytes(f).then(function(bytes){
    if (isImage(f)) return buildFromImage(f, bytes, byPage[1] || []);
    return openPdf(bytes.slice()).then(function(doc){
      var hits = [], chain = Promise.resolve();
      for (var n = 1; n <= doc.numPages; n++) (function(n){ chain = chain.then(function(){ return doc.getPage(n).then(function(pg){ return pageHits(pg, n); }).then(function(h){ hits = hits.concat(h); }); }); })(n);
      return chain.then(function(){
        var open = hits.filter(function(h){ return !coveredBy(h, st.boxes) && !dismissed(h, st.notNames); });
        if (open.length) {
          var pgs = {}; open.forEach(function(h){ pgs[h.p] = true; });
          return { held: 'a class-list name (' + open.slice(0, 3).map(function(h){ return '“' + h.t + '”'; }).join(', ') + ') is still showing on page ' + Object.keys(pgs).join(', ') + '.' };
        }
        return buildPdf(f, doc, bytes, byPage);
      });
    });
  }).then(function(r){
    if (r.held) return rpc('commitHold', [RUN, f.id, r.held]).then(function(){ st.status = 'held'; st.held = r.held; return 'held'; });
    return (plan ? Promise.resolve(plan) : rpc('commitTarget', [RUN, f.id])).then(function(t){
      if (!t || !t.ok) throw new Error((t && t.error) || 'No place to save it.');
      return upload(t.folderId, t.name, r.bytes).then(function(newId){
        return { fileId: f.id, newId: newId, flat: r.flat, all: !!r.all };
      });
    });
  });
}
function queue(jobs, n){ var i = 0; function next(){ if (i >= jobs.length) return Promise.resolve(); var j = jobs[i++]; return j().then(next, next); } var w = []; for (var k = 0; k < (n || 3); k++) w.push(next()); return Promise.all(w); }
function openDialog(title){ var d = $('dialog'); d.innerHTML = ''; d.appendChild(el('h3', '', title)); $('modal').hidden = false; return d; }
function closeDialog(){ $('modal').hidden = true; }
$('commit').onclick = function(){
  var todo = files.filter(function(f){ return statusOf(f) === 'checked'; });
  if (!todo.length) return;
  var left = files.length - todo.length;
  var d = openDialog('Commit ' + todo.length + ' checked student' + (todo.length === 1 ? '' : 's') + '?');
  d.appendChild(el('p', '', 'Each boxed page is painted out and saved as a picture. The other pages keep their look and their words; links, comments, hidden notes and photo info (place, time, camera) are removed, and nothing from a boxed page is left in the file. The clean files go to “2 Ready for Claude” for Rowan.'));
  if (left) d.appendChild(el('p', '', left + ' not checked yet stay private and are not sent.'));
  d.appendChild(el('p', '', 'Keep this page open until it finishes.'));
  var row = el('div', 'row');
  var no = el('button', '', 'Cancel'); no.type = 'button'; no.onclick = closeDialog;
  var go = el('button', 'go', 'Commit ' + todo.length); go.type = 'button';
  row.appendChild(no); row.appendChild(go); d.appendChild(row);
  go.onclick = function(){
    var d2 = openDialog('Committing...');
    var bar = el('div', 'bar'); var fill = el('i'); bar.appendChild(fill); d2.appendChild(bar);
    var line = el('p', '', 'Getting ready...'); d2.appendChild(line);
    var saved = 0, held = [], failed = [], doneN = 0;
    var byId = {}; todo.forEach(function(f){ byId[f.id] = f; });
    function tick(){ doneN++; fill.style.width = (95 * doneN / todo.length) + '%'; line.textContent = doneN + ' of ' + todo.length + ' done...'; }
    /* Version 29: plan every file in one step, then finish the saved ones in groups of 5 (one stop each) while the rest upload */
    var plan = null, waiting = [], finishing = Promise.resolve();
    function finishSome(all){
      if (!waiting.length || (!all && waiting.length < 5)) return finishing;
      var batch = waiting.splice(0, waiting.length);
      finishing = finishing.then(function(){
        var job = plan ? rpc('commitDoneMany', [RUN, batch]).then(function(res){ return (res && res.results) || []; })
          : Promise.all(batch.map(function(b){   // backup: the version 28 way, one at a time
              return rpc('commitDone', [RUN, b.fileId, b.newId, b.flat, b.all]).then(function(d){ return { fileId: b.fileId, ok: !!(d && d.ok), error: d && d.error }; },
                function(e){ return { fileId: b.fileId, ok: false, error: errText(e) }; });
            }));
        return job.then(function(results){
          var seen = {};
          results.forEach(function(x){ seen[x.fileId] = true; if (x.ok) { saved++; delete FILES[x.fileId]; } else failed.push({ f: byId[x.fileId], e: x.error || 'Not saved.' }); });
          batch.forEach(function(b){ if (!seen[b.fileId]) failed.push({ f: byId[b.fileId], e: 'Not saved.' }); });
        }).catch(function(e){ batch.forEach(function(b){ failed.push({ f: byId[b.fileId], e: errText(e) }); }); });
      });
      return finishing;
    }
    flushSaves().then(function(){
      line.textContent = 'Planning where each file goes...';
      return rpc('commitPlan', [RUN, todo.map(function(f){ return f.id; })]).then(function(p){ if (p && p.ok) plan = {}; ((p && p.items) || []).forEach(function(x){ if (plan) plan[x.fileId] = x; }); }, function(){ plan = null; });
    }).then(function(){
      return queue(todo.map(function(f){ return function(){
        var pl = plan ? plan[f.id] : null;
        if (plan && (!pl || !pl.ok)) { failed.push({ f: f, e: (pl && pl.error) || 'No place to save it.' }); tick(); return Promise.resolve(); }
        return commitOne(f, pl).then(function(r){ if (r === 'held') held.push(f); else { waiting.push(r); finishSome(false); } })
          .catch(function(e){ failed.push({ f: f, e: errText(e) }); })
          .then(tick);
      }; }), 3).then(function(){ line.textContent = 'Finishing up...'; return finishSome(true); });
    }).then(function(){
      var d3 = openDialog('Done');
      var cs = CLEAN_STATS, bits = [];
      if (cs.photos) bits.push('hidden info removed from ' + cs.photos + ' photo' + (cs.photos === 1 ? '' : 's'));
      if (cs.extras) bits.push(cs.extras + ' picture' + (cs.extras === 1 ? '' : 's') + ' a page carried but never showed removed');
      if (cs.marked) bits.push(cs.marked + ' page' + (cs.marked === 1 ? '' : 's') + ' with typed-in comments or form answers saved as a picture so nothing was lost');
      if (cs.safe) bits.push(cs.safe + ' file' + (cs.safe === 1 ? '' : 's') + ' saved fully as pictures (the safe way)');
      d3.appendChild(el('p', '', saved + ' sent to “2 Ready for Claude.”' + (saved ? ' Tell Rowan “grade.”' : '')));
      if (bits.length) { var bp = el('p', '', 'Also: ' + bits.join('; ') + '.'); bp.style.color = 'var(--muted)'; d3.appendChild(bp); }
      CLEAN_STATS = { photos: 0, extras: 0, marked: 0, safe: 0 };
      if (held.length) d3.appendChild(el('p', '', held.length + ' held back because a name may still show: ' + held.map(function(f){ return nameOf(f.code); }).join(', ') + '. They are under “Held back.” Fix the boxes and mark them Checked again.'));
      if (failed.length) d3.appendChild(el('p', '', failed.length + ' did not save (they stay checked, so Commit again to retry): ' + failed.map(function(x){ return nameOf(x.f.code) + ' (' + x.e + ')'; }).join('; ')));
      var r2 = el('div', 'row'); var okb = el('button', 'go', 'OK'); okb.type = 'button'; okb.onclick = closeDialog; r2.appendChild(okb); d3.appendChild(r2);
      return loadData();
    });
  };
};

/* ---------- keys and buttons ---------- */
$('filter').onchange = function(){ at = 0; build(); };
$('prev').onclick = function(){ if (at > 0) { at--; show(); } };
$('next').onclick = function(){ if (at < shown.length - 1) { at++; show(); } };
document.addEventListener('keydown', function(e){
  if (!$('modal').hidden) return;
  if (e.target && /INPUT|TEXTAREA|SELECT|BUTTON/.test(e.target.tagName) && e.key === 'Enter') return;
  if (e.target && /INPUT|TEXTAREA|SELECT/.test(e.target.tagName)) return;
  if (e.key === 'ArrowRight') $('next').click();
  if (e.key === 'ArrowLeft') $('prev').click();
  if (e.key === 'Enter' && shown[at]) { e.preventDefault(); markChecked(shown[at]); }
});
loadData();
</script>
</body>
`;

/* ============================ WEB APP (version 12) ================== */
/*
 * The same tool as a web page with its own link (Deploy > Test deployments
 * > Web app). It runs in YOUR school Google account, as you, and only you can
 * open it. The Sheet stays behind it: every button here does exactly what the
 * Sheet menu does, on the same tabs and folders. Names never show on the home
 * page (codes and counts only); the Match window shows names to you only,
 * as it does from the Sheet.
 */

let SS_CACHE = null;
/** This Sheet, whether the code runs from the Sheet menu, a timer or the web app. */
function ss_() {
  if (SS_CACHE) return SS_CACHE;
  let ss = null;
  try { ss = SpreadsheetApp.getActive(); } catch (e) { ss = null; }
  if (ss) {
    try { if (PropertiesService.getScriptProperties().getProperty('SHEET_ID') !== ss.getId()) PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId()); } catch (e) { /* ignore */ }
    SS_CACHE = ss;
    return ss;
  }
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Open the Student Work Anonymizer Sheet once (or reload it), then try again.');
  SS_CACHE = SpreadsheetApp.openById(id);
  return SS_CACHE;
}

/* Pop-ups: in the Sheet they are Google's boxes; in the web app they are collected and shown on the page. */
let WEB_UI = null;
function ui_() { return WEB_UI || SpreadsheetApp.getUi(); }

/** A stand-in for Google's pop-ups. Says YES to the first yesCount questions, then stops at the next one. */
function webUi_(yesCount) {
  let yes = Number(yesCount) || 0;
  const ui = {
    msgs: [], asked: null,
    ButtonSet: { OK: 'OK', YES_NO: 'YES_NO', OK_CANCEL: 'OK_CANCEL' },
    Button: { OK: 'OK', YES: 'YES', NO: 'NO', CANCEL: 'CANCEL' },
    alert: function (a, b, c) {
      const title = b === undefined ? '' : String(a);
      const text = b === undefined ? String(a) : String(b);
      if (c === 'YES_NO') {
        if (yes > 0) { yes--; return 'YES'; }
        if (!ui.asked) ui.asked = { title: title, text: text };
        return 'NO';
      }
      ui.msgs.push(title ? title + '\n' + text : text);
      return 'OK';
    },
    showModalDialog: function () {}, showModelessDialog: function () {}
  };
  return ui;
}

/** Runs one job with the web stand-in. Returns { ok, text, confirm } for the page. */
function withWebUi_(yesCount, job) {
  WEB_UI = webUi_(yesCount);
  WEB_EXTRA = null;
  try {
    job();
    return { ok: true, text: WEB_UI.msgs.join('\n\n'), confirm: WEB_UI.asked, extra: WEB_EXTRA };
  } catch (e) {
    return { ok: false, error: (e && e.message) ? e.message : String(e) };
  } finally {
    WEB_UI = null;
    WEB_EXTRA = null;
  }
}
/** Version 29: facts a job hands back to the page beside its message (codes and counts only), e.g. { pulled, run }. */
let WEB_EXTRA = null;

function doGet() {
  // Version 17: the page starts with what it showed last time (codes and counts only), then refreshes
  let cached = 'null';
  try { cached = CacheService.getUserCache().get('status') || 'null'; } catch (e) { cached = 'null'; }
  const html = webHomeHtml_().replace('/*CACHED_STATUS*/null', cached.replace(/</g, '\\u003c')).replace('/*ESS_LIST*/{}', jsLit_(ESS_STANDARDS));
  return HtmlService.createHtmlOutput(html)
    .setTitle('Student Work Anonymizer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Sheet menu: how to open the web app. */
function openWebApp() {
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  const html = HtmlService.createHtmlOutput('<div style="font-family:Arial;font-size:14px;line-height:1.5">' +
    (url ? '<p><a target="_blank" href="' + url + '"><b>Open the Anonymizer app</b></a></p><p>If that link shows old buttons, use your Test deployment link instead (below).</p>' : '') +
    '<p><b>First time only:</b></p><ol>' +
    '<li>Extensions &gt; Apps Script.</li>' +
    '<li>Blue <b>Deploy</b> button (top right) &gt; <b>Test deployments</b>.</li>' +
    '<li>Click the gear next to "Select type" and pick <b>Web app</b>.</li>' +
    '<li>Copy the <b>URL</b> (it ends in /dev) and bookmark it.</li></ol>' +
    '<p>That link always runs your newest code, and only you can open it.</p></div>').setWidth(440).setHeight(320);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Anonymizer app');
}

/* ---------- what the home page shows ---------- */

/** Coded work in a Ready folder (and its Added folders): { students, files }. S-1234.pdf and S-1234-2.pdf are one student. */
function codedIn_(folder) {
  const codes = {};
  let files = 0;
  const count = fo => { const it = fo.getFiles(); while (it.hasNext()) { const m = it.next().getName().match(/^(S-\d{4})(-\d+)?\.(pdf|png|jpe?g)$/i); if (m) { files++; codes[m[1].toUpperCase()] = true; } } };
  count(folder);
  const sub = folder.getFolders();
  while (sub.hasNext()) count(sub.next());
  return { students: Object.keys(codes).length, files: files, codes: codes };
}
function filesIn_(parent, name) {
  let n = 0;
  const it = parent.getFoldersByName(name);
  while (it.hasNext()) { const fo = it.next(); if (fo.isTrashed()) continue; const f2 = fo.getFiles(); while (f2.hasNext()) { f2.next(); n++; } }
  return n;
}

/**
 * Version 17: children of several folders in a few big Drive requests (not one folder at a time).
 * Returns [{ id, name, folder, parents: [id] }], trashed files left out.
 */
function driveKids_(parentIds) {
  const out = [];
  const ids = (parentIds || []).filter(Boolean);
  const v3 = !!Drive.Files.create;
  for (let i = 0; i < ids.length; i += 40) {
    const q = '(' + ids.slice(i, i + 40).map(id => "'" + id + "' in parents").join(' or ') + ') and trashed = false';
    let token = '';
    do {
      const opt = v3 ? { q: q, pageSize: 1000, fields: 'nextPageToken,files(id,name,mimeType,parents,description)' }
                     : { q: q, maxResults: 1000, fields: 'nextPageToken,items(id,title,mimeType,parents(id),description)' };
      if (token) opt.pageToken = token;
      const r = Drive.Files.list(opt);
      (r.files || r.items || []).forEach(x => out.push({
        id: x.id, name: String(x.name || x.title || ''), folder: x.mimeType === 'application/vnd.google-apps.folder',
        parents: (x.parents || []).map(p => typeof p === 'string' ? p : p.id), desc: String(x.description || '')
      }));
      token = r.nextPageToken || '';
    } while (token);
  }
  return out;
}

/** Version 29: the files (not folders) in one folder, with type and size, in one Drive request: [{ id, name, mime, size }]. */
function driveFilesIn_(folderId) {
  const out = [];
  const v3 = !!Drive.Files.create;
  const q = "'" + folderId + "' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'";
  let token = '';
  do {
    const opt = v3 ? { q: q, pageSize: 1000, fields: 'nextPageToken,files(id,name,mimeType,size)' }
                   : { q: q, maxResults: 1000, fields: 'nextPageToken,items(id,title,mimeType,fileSize)' };
    if (token) opt.pageToken = token;
    const r = Drive.Files.list(opt);
    (r.files || r.items || []).forEach(x => out.push({ id: x.id, name: String(x.name || x.title || ''), mime: x.mimeType, size: Number(x.size || x.fileSize || 0) }));
    token = r.nextPageToken || '';
  } while (token);
  return out;
}

/** Every assignment with where it stands (codes and counts only). Version 17: fast version, with the old one as a backup. */
function webStatus() {
  const t0 = Date.now();
  let out;
  try { out = webStatusFast_(); }
  catch (e) { out = webStatusSlow_(); out.slowNote = e.message; }
  out.version = APP_VERSION;
  timing_('Home page status', t0, '', out.slowNote ? 'backup way: ' + String(out.slowNote).slice(0, 120) : (out.tabsNote || ''));
  delete out.tabsNote;
  try { const t = JSON.stringify(out); if (t.length < 95000) CacheService.getUserCache().put('status', t, 21600); } catch (e) { /* ignore */ }
  return out;
}

function webStatusFast_() {
  const props = PropertiesService.getDocumentProperties();
  const allProps = props.getProperties();   // version 29: every setting in one read
  const READY = allProps.READY, INBOX = allProps.INBOX, DONE = allProps.DONE;
  if (!READY || !INBOX || !DONE) throw new Error('Folders not found. Run Anonymizer > Set up first.');
  const folderUrl = id => 'https://drive.google.com/drive/folders/' + id;
  const fileUrl = id => 'https://drive.google.com/file/d/' + id + '/view';
  const sheetUrl = id => 'https://docs.google.com/spreadsheets/d/' + id + '/edit';
  let canvas = false;
  try { canvasSettings_(); canvas = true; } catch (e) { canvas = false; }

  // Drive: three levels, a few requests in all (version 29: level 1 first, since it also finds the Grades Sheet)
  const L1 = driveKids_([READY, INBOX, DONE]);

  // Sheets: version 29 reads each Sheet's tabs in one request (readTabs_), with the old way as its backup
  const sheetId = mySheetId_();
  const mine = readTabs_(sheetId, [TAB_KEY, TAB_RESULTS, TAB_CANVAS, TAB_LOG, TAB_BOXES].concat(PAPER_TESTS_OFF ? [] : [TAB_SCANS, TAB_PLAN]));
  const cgFile = L1.filter(x => !x.folder && x.name === CLAUDE_SHEET_NAME && x.parents.indexOf(READY) > -1)[0];
  let cgId = cgFile ? cgFile.id : '';
  if (!cgId) { const b = claudeGradesBook_(); cgId = b ? b.getId() : ''; }
  const cg = cgId ? readTabs_(cgId, [FIRST_TAB, REVIEW_TAB]) : { tabs: {}, way: '' };
  const tab = (t, name) => (t.tabs[name] || []).slice(1);
  const key = tab(mine, TAB_KEY);
  const pastNames = [], onKey = {};
  key.slice().reverse().forEach(r => { const a = String(r[0] || '').trim(); if (a && !onKey[a]) { onKey[a] = true; pastNames.push(a); } });
  const scanRows = tab(mine, TAB_SCANS);
  const planRows = tab(mine, TAB_PLAN);
  const planned = {}, toBuild = {};
  planRows.forEach(r => {
    if (r[6] === 'Ready to save') toBuild[r[0]] = (toBuild[r[0]] || 0) + 1;
    String(r[4]).split(',').forEach(x => { if (x) planned[r[0] + '|' + String(x).trim()] = true; });
  });
  const toMatch = {};
  scanRows.forEach(r => { if (r[0] && !planned[r[0] + '|' + String(r[1])]) toMatch[r[0]] = (toMatch[r[0]] || 0) + 1; });

  const graded = {}, sig = {}, testRows = {}, curvedRows = {};
  tab(cg, FIRST_TAB).forEach(r => {
    const code = String(r[1]).trim();
    if (!code || r[2] === '') return;
    const run = String(r[0]).trim();
    (graded[run] = graded[run] || []).push(code);
    sig[code] = String(r[2]) + '||' + String(r[3] || '');
    if (isTestRow_(r)) testRows[run] = (testRows[run] || 0) + 1;   // version 26
    if (String(r[6] || '').trim() === CURVE_LABEL) curvedRows[run] = (curvedRows[run] || 0) + 1;
  });
  const sentSig = {};
  tab(mine, TAB_RESULTS).forEach(r => { if (r[0]) sentSig[String(r[0]).trim()] = String(r[6] || ''); });
  const waitingReview = {};
  tab(cg, REVIEW_TAB).forEach(r => { if (String(r[1]).trim() && String(r[9]).trim() === '') waitingReview[String(r[0]).trim()] = (waitingReview[String(r[0]).trim()] || 0) + 1; });
  const saved = {};
  tab(mine, TAB_CANVAS).forEach(r => { if (r[0] && r[3] !== '') saved[String(r[0])] = 'saved:' + String(r[3]); });
  const logRows = tab(mine, TAB_LOG);
  const unmatchedCount = {};
  const toName = {}, quickRun = {};   // version 33: scanned tests (matched later; not "flagged")
  key.forEach(r => {
    const kr = String(r[0]);
    if (isQuickRow_(r)) { quickRun[kr] = true; if (quickUnmatched_(r)) toName[kr] = (toName[kr] || 0) + 1; return; }
    if (/^UNMATCHED: /.test(String(r[2]))) unmatchedCount[kr] = (unmatchedCount[kr] || 0) + 1;
  });
  const dismissedIn = run => { const d = {}; String(allProps['CHK::' + run] || '').split('\n').forEach(x => { if (x) d[x] = true; }); return d; };

  const under = (list, parentId) => list.filter(x => x.parents.indexOf(parentId) > -1);
  const byName = list => { const m = {}; list.forEach(x => { (m[x.name] = m[x.name] || []).push(x); }); return m; };
  const readyRuns = byName(under(L1, READY).filter(x => x.folder));
  const inboxRuns = byName(under(L1, INBOX).filter(x => x.folder));
  const doneRuns = byName(under(L1, DONE).filter(x => x.folder));
  const looseFiles = under(L1, INBOX).some(x => !x.folder);
  const L2 = driveKids_(L1.filter(x => x.folder).map(x => x.id));
  const level3Parents = [];
  Object.keys(readyRuns).forEach(n => readyRuns[n].forEach(fo => under(L2, fo.id).filter(x => x.folder).forEach(x => level3Parents.push(x.id))));
  Object.keys(doneRuns).forEach(n => doneRuns[n].forEach(fo => under(L2, fo.id).filter(x => x.folder && (x.name === HELD_FOLDER || x.name === CHECK_FOLDER)).forEach(x => level3Parents.push(x.id))));
  const L3 = level3Parents.length ? driveKids_(level3Parents) : [];
  const boxStatus = {};   // version 28
  tab(mine, TAB_BOXES).forEach(r => { if (r[1]) boxStatus[String(r[1])] = String(r[4] || ''); });
  const filesUnder = (folders, all) => { let n = []; (folders || []).forEach(fo => { n = n.concat(under(all, fo.id).filter(x => !x.folder)); }); return n; };

  const names = [];
  const add = n => { n = String(n || '').trim(); if (n && names.indexOf(n) < 0) names.push(n); };
  pastNames.forEach(add);
  Object.keys(readyRuns).forEach(add);
  Object.keys(inboxRuns).forEach(n => add(isScanFolder_(n) ? runFromScanFolder_(n) : n));
  scanRows.forEach(r => add(r[0]));

  const list = names.map(run => {
    const g = graded[run] || [];
    const gradedSet = {};
    g.forEach(c => { gradedSet[c] = true; });
    // coded work: files in the Ready folder and its Added folders
    const codes = {};
    let codedFiles = 0, keyFile = null, notesFile = null;
    (readyRuns[run] || []).forEach(fo => {
      const top = under(L2, fo.id);
      const files = top.filter(x => !x.folder);
      top.filter(x => x.folder).forEach(sub => { under(L3, sub.id).filter(x => !x.folder).forEach(x => files.push(x)); });
      files.forEach(x => { const m = x.name.match(/^(S-\d{4})(-\d+)?\.(pdf|png|jpe?g)$/i); if (m) { codedFiles++; codes[m[1].toUpperCase()] = true; } });
      if (!keyFile) keyFile = top.filter(x => !x.folder && /answer key/i.test(x.name))[0] || null;
      if (!notesFile) notesFile = top.filter(x => !x.folder && /^(grading notes|points - )/i.test(x.name))[0] || null;   // version 23 (34: or points)
    });
    const heldList = [];
    (doneRuns[run] || []).forEach(fo => under(L2, fo.id).filter(x => x.folder && x.name === HELD_FOLDER).forEach(h => {
      under(L3, h.id).filter(x => !x.folder).forEach(x => heldList.push({ id: x.id, name: x.name, url: fileUrl(x.id), canSend: /^S-\d{4}(-\d+)?\.pdf$/i.test(x.name) }));
    }));
    const students = Object.keys(codes).length;
    const staged = [];   // version 28: files waiting in Check names
    (doneRuns[run] || []).forEach(fo => under(L2, fo.id).filter(x => x.folder && x.name === CHECK_FOLDER).forEach(c => {
      under(L3, c.id).filter(x => !x.folder && CODED_NAME_RE.test(x.name)).forEach(x => staged.push(x));
    }));
    const a = {
      run: run,
      paper: !!inboxRuns[run + SCAN_SUFFIX],
      inbox: filesUnder(inboxRuns[run], L2).length,
      scans: filesUnder(inboxRuns[run + SCAN_SUFFIX], L2).length,
      toMatch: toMatch[run] || 0,
      toBuild: toBuild[run] || 0,
      coded: students,
      extraFiles: codedFiles - students,
      toGrade: Object.keys(codes).filter(c => !gradedSet[c]).length,
      onKey: !!onKey[run],
      checks: checksFor_(run, logRows, dismissedIn(run)).filter(c => c.kind === 'missing' || !gradedSet[c.code]).length + (unmatchedCount[run] || 0),
      held: heldList.length,
      graded: g.length,
      tests: testRows[run] || 0,
      curved: curvedRows[run] || 0,
      toCheck: staged.length,
      checked: staged.filter(x => boxStatus[x.id] === 'checked').length,
      heldNames: staged.filter(x => boxStatus[x.id] === 'held').length,
      review: waitingReview[run] || 0,
      toSend: g.filter(c => sentSig[c] !== sig[c]).length,
      canvas: saved[run] || '',
      key: keyFile ? { name: keyFile.name, url: fileUrl(keyFile.id) } : null,
      notes: !!notesFile,
      heldFiles: heldList
    };
    a.toName = toName[run] || 0;   // version 33
    if (a.toMatch || a.scans || quickRun[run]) a.paper = true;
    if (PAPER_TESTS_OFF) {   // version 27: no test features on the cards
      a.paper = false; a.scans = 0; a.toMatch = 0; a.toBuild = 0; a.held = 0; a.heldFiles = []; a.key = null; a.notes = false; a.toName = 0;
      if (a.tests !== undefined) { a.tests = 0; a.curved = 0; }
    }
    a.next = a.inbox || a.scans ? 'clean' : a.toMatch ? 'match' : a.toBuild ? 'clean' : a.toCheck ? 'check' : a.toGrade ? 'rowan'
      : a.review ? 'review' : a.toSend ? 'send' : a.graded ? 'finish' : (a.paper || a.canvas || !a.onKey) ? 'get' : 'old';
    if (a.toName && (a.next === 'send' || a.next === 'finish')) a.next = 'name';   // version 33: match names before sending
    return a;
  });
  let auto = false;
  try { auto = autoRunIsOn_(); } catch (e) { auto = false; }
  return {
    canvas: canvas, canvasBase: allProps.CANVAS_BASE || '', autoRun: auto,
    looseFiles: looseFiles,
    links: { sheet: sheetUrl(sheetId), inbox: folderUrl(INBOX), ready: folderUrl(READY), done: folderUrl(DONE), grades: cgId ? sheetUrl(cgId) : '' },
    assignments: list,
    tabsNote: mine.way === 'one request' && (!cgId || cg.way === 'one request') ? '' : 'Sheets read the old way: ' + (mine.note || cg.note || '')
  };
}

/* ---------- version 29: reading a Sheet's tabs in one request ---------- */
const FIRST_TAB = '@first';   // stands for a Sheet's first tab, whatever it is called (the Grades Sheet's is "Untitled")

/** This Sheet's id without opening it (the starter saves it whenever the Sheet opens). */
function mySheetId_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id || ss_().getId();
}

/**
 * The rows (header included) of several tabs of one Sheet: { tabs: { name: rows }, way, note }. A missing tab gives [].
 * One request to the Sheets service for the tab names and one for all the rows, using the access the tool already
 * has. Rows come back the same shape getValues() gives (short rows padded with ''). If that doesn't work, the
 * tabs are read the old way, one at a time.
 */
function readTabs_(spreadsheetId, names) {
  try {
    const base = 'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(spreadsheetId);
    const auth = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    const meta = UrlFetchApp.fetch(base + '?fields=sheets.properties(title,index)', { headers: auth, muteHttpExceptions: true });
    if (meta.getResponseCode() !== 200) throw new Error('Sheets said ' + meta.getResponseCode() + ': ' + meta.getContentText().slice(0, 160));
    const titles = (JSON.parse(meta.getContentText()).sheets || []).map(x => x.properties).sort((a, b) => a.index - b.index).map(p => p.title);
    const want = [];
    names.forEach(n => { const t = n === FIRST_TAB ? titles[0] : n; if (t && titles.indexOf(t) > -1 && want.indexOf(t) < 0) want.push(t); });
    const tabs = {};
    names.forEach(n => { tabs[n] = []; });
    if (want.length) {
      const q = want.map(t => 'ranges=' + encodeURIComponent("'" + t.replace(/'/g, "''") + "'")).join('&');
      const r = UrlFetchApp.fetch(base + '/values:batchGet?' + q + '&majorDimension=ROWS&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING',
        { headers: auth, muteHttpExceptions: true });
      if (r.getResponseCode() !== 200) throw new Error('Sheets said ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 160));
      const got = JSON.parse(r.getContentText()).valueRanges || [];
      want.forEach((t, i) => {
        const rows = (got[i] && got[i].values) || [];
        const width = rows.reduce((m, row) => Math.max(m, row.length), 0);
        const padded = rows.map(row => { const c = row.slice(); while (c.length < width) c.push(''); return c; });
        names.forEach(n => { if ((n === FIRST_TAB ? titles[0] : n) === t) tabs[n] = padded; });
      });
    }
    return { tabs: tabs, way: 'one request' };
  } catch (e) {
    const book = spreadsheetId === mySheetId_() ? ss_() : SpreadsheetApp.openById(spreadsheetId);
    const tabs = {};
    names.forEach(n => {
      const sh = n === FIRST_TAB ? book.getSheets()[0] : book.getSheetByName(n);
      tabs[n] = sh ? sh.getDataRange().getValues() : [];
    });
    return { tabs: tabs, way: 'old way', note: (e && e.message) ? e.message : String(e) };
  }
}

/** The version 16 status (one folder at a time). Kept as a backup in case the fast one can't run. */
function webStatusSlow_() {
  const f = folders_();
  const props = PropertiesService.getDocumentProperties();
  let canvas = false;
  try { canvasSettings_(); canvas = true; } catch (e) { canvas = false; }
  const names = [];
  const add = n => { n = String(n || '').trim(); if (n && names.indexOf(n) < 0) names.push(n); };
  pastAssignments_().forEach(add);
  [f.ready, f.inbox].forEach(parent => { const it = parent.getFolders(); while (it.hasNext()) { const fo = it.next(); if (!fo.isTrashed()) add(isScanFolder_(fo.getName()) ? runFromScanFolder_(fo.getName()) : fo.getName()); } });
  const scanSh = ss_().getSheetByName(TAB_SCANS);
  if (scanSh) scanSh.getDataRange().getValues().slice(1).forEach(r => add(r[0]));

  const key = ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1);
  const runOf = {};
  key.forEach(r => { runOf[String(r[1])] = String(r[0]); });
  const graded = {}, sig = {}, testRows = {}, curvedRows = {};
  const grades = claudeGradesSheet_();
  if (grades) grades.getDataRange().getValues().slice(1).forEach(r => {
    const code = String(r[1]).trim();
    if (!code || r[2] === '') return;
    const run = String(r[0]).trim();
    (graded[run] = graded[run] || []).push(code);
    sig[code] = String(r[2]) + '||' + String(r[3] || '');
    if (isTestRow_(r)) testRows[run] = (testRows[run] || 0) + 1;   // version 26
    if (String(r[6] || '').trim() === CURVE_LABEL) curvedRows[run] = (curvedRows[run] || 0) + 1;
  });
  const sentSig = {};
  const res = ss_().getSheetByName(TAB_RESULTS);
  if (res) res.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) sentSig[String(r[0]).trim()] = String(r[6] || ''); });
  const waitingReview = {};
  try {
    const book = claudeGradesBook_();
    const rv = book ? book.getSheetByName(REVIEW_TAB) : null;
    if (rv) rv.getDataRange().getValues().slice(1).forEach(r => { if (String(r[1]).trim() && String(r[9]).trim() === '') waitingReview[String(r[0]).trim()] = (waitingReview[String(r[0]).trim()] || 0) + 1; });
  } catch (e) { /* no Review tab yet */ }
  const plan = ss_().getSheetByName(TAB_PLAN);
  const toBuild = {};
  if (plan) plan.getDataRange().getValues().slice(1).forEach(r => { if (r[6] === 'Ready to save') toBuild[r[0]] = (toBuild[r[0]] || 0) + 1; });
  const saved = {};
  const canvasTab = ss_().getSheetByName(TAB_CANVAS);
  if (canvasTab) canvasTab.getDataRange().getValues().slice(1).forEach(r => { if (r[0] && r[3] !== '') saved[String(r[0])] = 'saved:' + String(r[3]); });

  const logSh = ss_().getSheetByName(TAB_LOG);
  const logRows = logSh ? logSh.getDataRange().getValues().slice(1) : [];
  const unmatchedCount = {};
  const toName = {}, quickRun = {};   // version 33: scanned tests (matched later; not "flagged")
  key.forEach(r => {
    const kr = String(r[0]);
    if (isQuickRow_(r)) { quickRun[kr] = true; if (quickUnmatched_(r)) toName[kr] = (toName[kr] || 0) + 1; return; }
    if (/^UNMATCHED: /.test(String(r[2]))) unmatchedCount[kr] = (unmatchedCount[kr] || 0) + 1;
  });
  const list = names.map(run => {
    const readyFo = (() => { const it = f.ready.getFoldersByName(run); while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) return x; } return null; })();
    const doneFo = (() => { const it = f.done.getFoldersByName(run); while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) return x; } return null; })();
    const g = graded[run] || [];
    const coded = readyFo ? codedIn_(readyFo) : { students: 0, files: 0, codes: {} };
    const gradedSet = {};
    g.forEach(c => { gradedSet[c] = true; });
    const a = {
      run: run,
      paper: f.inbox.getFoldersByName(run + SCAN_SUFFIX).hasNext(),
      inbox: filesIn_(f.inbox, run),
      scans: filesIn_(f.inbox, run + SCAN_SUFFIX),
      toMatch: unplannedPages_(run).length,
      toBuild: toBuild[run] || 0,
      coded: coded.students,
      extraFiles: coded.files - coded.students,
      toGrade: Object.keys(coded.codes).filter(c => !gradedSet[c]).length,
      onKey: pastAssignments_().indexOf(run) > -1,
      checks: checksFor_(run, logRows, dismissedFor_(run)).filter(c => c.kind === 'missing' || !gradedSet[c.code]).length + (unmatchedCount[run] || 0),
      held: doneFo ? filesIn_(doneFo, HELD_FOLDER) : 0,
      toCheck: doneFo ? filesIn_(doneFo, CHECK_FOLDER) : 0,
      checked: (() => { try { return Object.values(boxRows_(run)).filter(r => r.status === 'checked').length; } catch (e) { return 0; } })(),
      heldNames: 0,
      graded: g.length,
      tests: testRows[run] || 0,
      curved: curvedRows[run] || 0,
      review: waitingReview[run] || 0,
      toSend: g.filter(c => sentSig[c] !== sig[c]).length,
      canvas: saved[run] || '',
      key: (() => { if (!readyFo) return null; const k = keyFiles_(readyFo)[0]; return k ? { name: k.getName(), url: k.getUrl() } : null; })(),
      heldFiles: (() => {
        if (!doneFo) return [];
        const out = [];
        const it = doneFo.getFoldersByName(HELD_FOLDER);
        while (it.hasNext()) { const fo = it.next(); if (fo.isTrashed()) continue; const fi = fo.getFiles(); while (fi.hasNext()) { const x = fi.next(); out.push({ id: x.getId(), name: x.getName(), url: x.getUrl(), canSend: /^S-\d{4}(-\d+)?\.pdf$/i.test(x.getName()) }); } }
        return out;
      })()
    };
    a.toName = toName[run] || 0;   // version 33
    if (a.toMatch || a.scans || quickRun[run]) a.paper = true;
    if (PAPER_TESTS_OFF) {   // version 27: no test features on the cards
      a.paper = false; a.scans = 0; a.toMatch = 0; a.toBuild = 0; a.held = 0; a.heldFiles = []; a.key = null; a.notes = false; a.toName = 0;
      if (a.tests !== undefined) { a.tests = 0; a.curved = 0; }
    }
    a.next = a.inbox || a.scans ? 'clean' : a.toMatch ? 'match' : a.toBuild ? 'clean' : a.toCheck ? 'check' : a.toGrade ? 'rowan'
      : a.review ? 'review' : a.toSend ? 'send' : a.graded ? 'finish' : (a.paper || a.canvas || !a.onKey) ? 'get' : 'old';
    if (a.toName && (a.next === 'send' || a.next === 'finish')) a.next = 'name';   // version 33: match names before sending
    return a;
  });
  let auto = false;
  try { auto = autoRunIsOn_(); } catch (e) { auto = false; }
  return {
    canvas: canvas, canvasBase: props.getProperty('CANVAS_BASE') || '', autoRun: auto,
    looseFiles: hasFiles_(f.inbox),
    links: { sheet: ss_().getUrl(), inbox: f.inbox.getUrl(), ready: f.ready.getUrl(), done: f.done.getUrl(), grades: (claudeGradesBook_() || { getUrl: () => '' }).getUrl() },
    assignments: list
  };
}

/** The Canvas list for the page's pickers (same as the Sheet's dropdown). */
function webCanvasOptions() {
  try { canvasSettings_(); } catch (e) { return { connected: false, options: [] }; }
  return { connected: true, options: canvasPickerOptions_() };
}
function webNameOptions() { return pastAssignments_(); }

/* ---------- the buttons ---------- */

function webPull(value) {
  const t0 = Date.now();
  const out = withWebUi_(0, () => pullSubmissionsFor_(resolveCanvasAssignment_(String(value))));
  timing_('Pull from Canvas', t0, out.extra ? out.extra.run : '', out.extra ? out.extra.pulled + ' student(s)' : '');
  return out;
}
function webSend(value, yesCount) { return withWebUi_(yesCount, () => sendGradesFor_(resolveCanvasAssignment_(String(value)))); }
function webFinish(run, yesCount) {
  run = String(run || '');
  if (pastAssignments_().indexOf(run) < 0) return { ok: false, error: 'That assignment is not on the Key tab.' };
  return withWebUi_(yesCount, () => finishAssignmentFor_(run));
}
function webBringIn() {
  const n = bringInClaudeGrades_();
  return { ok: true, text: n < 0 ? 'There is no Claude Grades Sheet yet.' : n + ' grade(s) added or updated in the Results tab.' };
}
function webScanFolder(value) {
  if (PAPER_TESTS_OFF) return { ok: false, error: 'Paper tests are turned off in this version of the tool.' };
  try {
    value = String(value || '').trim();
    const run = (/^(saved|canvas):/.test(value) || /courses\/\d+\/assignments\/\d+/.test(value)) ? resolveCanvasAssignment_(value).name : resolveAssignmentName_(value);
    if (!run) throw new Error('Choose a test from the list, or type a name.');
    // Version 35: say whether a key is already saved, for Set up a test
    let key = null;
    try { const k = keyFiles_(readyFolderFor_(run))[0]; if (k) key = { name: k.getName(), url: k.getUrl() }; } catch (e) { key = null; }
    return Object.assign({ ok: true, run: run, key: key }, scanFolderMessage_(run));
  }
  catch (e) { return { ok: false, error: e.message }; }
}
function webAutoRun(on) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoProcess').forEach(t => ScriptApp.deleteTrigger(t));
  if (on) ScriptApp.newTrigger('autoProcess').timeBased().everyMinutes(10).create();
  return { ok: true, text: on ? 'Auto-run is on. Every 10 minutes the tool gets new work in the Inbox ready for you to check.' : 'Auto-run is off. Click "Get files ready" when new work comes in.' };
}
function webConnectCanvas(base, token) {
  const m = String(base || '').trim().match(/^(https?:\/\/[^\/\s]+)/i);
  if (!m) return { ok: false, error: 'That does not look like a web address. It should look like https://ktufsd.instructure.com' };
  if (!String(token || '').trim()) return { ok: false, error: 'Paste your Canvas token.' };
  PropertiesService.getDocumentProperties().setProperty('CANVAS_BASE', m[1].toLowerCase());
  PropertiesService.getUserProperties().setProperty('CANVAS_TOKEN', String(token).trim());
  try {
    canvasFetch_('/api/v1/users/self');
    ensureSheet_(TAB_CANVAS, ['Assignment', 'Canvas link', 'Course ID', 'Assignment ID', 'Last pulled']);
    ensureSheet_(TAB_PULLS, ['Assignment', 'Canvas ID', 'Attempt', 'Pulled']);
    return { ok: true, text: 'Connected to Canvas.' };
  } catch (e) {
    PropertiesService.getUserProperties().deleteProperty('CANVAS_TOKEN');
    return { ok: false, error: e.message };
  }
}
function webDisconnectCanvas() {
  PropertiesService.getUserProperties().deleteProperty('CANVAS_TOKEN');
  return { ok: true, text: 'Disconnected. You can also delete the token in Canvas (Account > Settings > Approved Integrations).' };
}
function webUpdateRoster(links) {
  try { return { ok: true, text: updateRoster_(links) }; }
  catch (e) { return { ok: false, error: e.message }; }
}

/**
 * Clean the Inbox (and save matched paper tests), the same as 2. Process the Inbox.
 * Long jobs stop at Google's time limit and say more: true; the page then runs it again.
 * The answer is also kept for 10 minutes under token, in case the page doesn't get it directly.
 */
async function webProcess(token, looseRun) {
  const t0 = Date.now();
  let out;
  try {
    out = await webProcess_(looseRun);
  } catch (e) {
    out = { ok: false, error: (e && e.message) ? e.message : String(e) };
  }
  timing_('Get files ready', t0, '', out.more ? 'more to go' : (out.ok === false ? 'stopped' : 'done'));
  try { CacheService.getUserCache().put('web:' + token, JSON.stringify(out), 600); } catch (e) { /* ignore */ }
  return out;
}
function webResult(token) {
  const v = CacheService.getUserCache().get('web:' + token);
  return v ? JSON.parse(v) : null;
}

async function webProcess_(looseRun) {
  const start = Date.now();
  const f = folders_();
  const roster = readRoster_();
  if (!roster.length) return { ok: false, error: 'The Roster tab is empty. Open Settings > Update roster from Canvas first.' };
  const props = PropertiesService.getDocumentProperties();
  const results = [];
  let run = props.getProperty('ACTIVE_RUN') || (looseRun ? resolveAssignmentName_('typed:' + looseRun) : '');
  if (hasFiles_(f.inbox) || run) {
    if (!run) return { ok: true, needLoose: true, assignments: pastAssignments_() };
    props.setProperty('ACTIVE_RUN', run);
    const r = await processBatch_(run, f.inbox, f, roster, start);
    results.push(r);
    if (r.timedOut) return { ok: true, more: true, text: (r.progress || (r.made + ' file(s) ready so far')) + ' for ' + r.run + '. Still going...' };
    props.deleteProperty('ACTIVE_RUN');
  }
  const subs = assignmentInboxes_(f.inbox);
  for (let i = 0; i < subs.length; i++) {
    const r = await batchFor_(subs[i], f, roster, start);
    results.push(r);
    if (r.timedOut) return { ok: true, more: true, text: (r.progress || (r.made + ' file(s) ready so far')) + ' for ' + r.run + '. Still going...' };
  }
  const built = await buildScanPlans_(f, start);
  if (built.done) results.push({ text: built.text });
  if (built.stopped) return { ok: true, more: true, text: built.text + ' Still going...' };
  if (!results.length) return { ok: true, text: 'Nothing new to get ready. The Inbox is empty.' };
  if (NAME_BOXES) return { ok: true, text: results.map(doneLine_).join('\n\n') };
  const pictures = results.some(r => r.flagged && r.scansRead === undefined && !r.text);
  return { ok: true, text: results.map(doneLine_).join('\n\n') + (pictures ? '\n\nSome files need a quick look (pictures like Canva slides can still show a name). Open Settings > 2 Ready for Claude to skim them before Rowan grades.' : '') };
}

/** The Review or Match window, to show inside the web page. */
function webView(name, run) {
  const html = name === 'review' ? reviewHtml_() : name === 'match' ? matchHtml_(run) : name === 'viewer' ? viewerHtml_(run) : name === 'check' ? checkHtml_(run) : name === 'quick' ? quickHtml_(run) : '';
  if (!html) throw new Error('Unknown page.');
  if (name === 'review') ensureReviewTab_();
  if (name === 'viewer') ensureMarksTab_();
  if (name === 'check') ensureBoxTab_();
  // Inside the app, the window borrows the page's connection to the server, and "close" goes back home
  const shim = '<script>window.google={script:{host:{close:function(){parent.closeView();}}}};' +
    'Object.defineProperty(window.google.script,"run",{get:function(){return parent.google.script.run;}});</scr' + 'ipt>';
  return html.replace('<meta charset="utf-8">', '<meta charset="utf-8">' + shim);
}

/* ---------- version 14: uploads, answer keys and held tests, all from the app ---------- */

const KEY_PREFIX = 'Answer key - ';
const UPLOAD_CHUNK = 4 * 1024 * 1024;   // the page sends files in 4 MB pieces (Google's limit per call)

/** True if a Ready folder already has coded work (an answer key doesn't count). */
function hasWork_(folder) {
  const it = folder.getFiles();
  while (it.hasNext()) if (/^S-\d{4}/i.test(it.next().getName())) return true;
  return folder.getFolders().hasNext();
}

function keyFiles_(folder) {
  const out = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const fl = it.next(); if (!fl.isTrashed() && /answer key/i.test(fl.getName())) out.push(fl); }
  return out;
}

function readyFolderFor_(run) { return folderByName_(folders_().ready, run); }

/* ---------- version 23: notes for Rowan and a blank copy of the test ---------- */
const NOTES_PREFIX = 'Grading notes - ';
const BLANK_PREFIX = 'Blank test - ';
function filesMatching_(folder, re) {
  const out = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const fl = it.next(); if (!fl.isTrashed() && re.test(fl.getName())) out.push(fl); }
  return out;
}
/** The test's notes for Rowan (text) and its blank copy, if any. Through rpc. */
function webGetNotes(run) {
  const fo = readyFolderFor_(String(run || '').trim());
  const n = filesMatching_(fo, /^grading notes/i)[0];
  const b = filesMatching_(fo, /^blank test/i)[0];
  return { text: n ? n.getBlob().getDataAsString('UTF-8') : '', blank: b ? { name: b.getName(), url: b.getUrl() } : null };
}
/** Saves (or clears) the notes for Rowan. Through rpc. */
function webSaveNotes(run, text) {
  run = String(run || '').trim();
  if (!run) return { ok: false, error: 'Which test are these notes for?' };
  const fo = readyFolderFor_(run);
  filesMatching_(fo, /^grading notes/i).forEach(fl => fl.setTrashed(true));
  text = String(text || '').trim();
  if (!text) { log_(run, '-', 'Grading notes removed', 'In the app.'); return { ok: true, text: 'Notes removed.' }; }
  fo.createFile(NOTES_PREFIX + run.replace(/[\/\\]/g, '-') + '.txt', text, MimeType.PLAIN_TEXT);
  log_(run, '-', 'Grading notes saved', 'In the app.');
  return { ok: true, text: 'Notes saved. Rowan reads them before grading, and they win over the key.' };
}

/* Version 34: points for each question, saved as "Points - <test>.txt" (one line per question: "Q3 2"). */
const POINTS_PREFIX = 'Points - ';
function pointsFrom_(text) {
  const out = [];
  String(text || '').split(/\r?\n/).forEach(line => {
    const m = line.match(/^\s*Q(\d+)\s+([0-9]+(?:\.[0-9]+)?)(?:\s+.*)?\s*$/i);   // version 36: a standard may follow
    if (m && Number(m[1]) >= 1 && Number(m[1]) <= 200) out[Number(m[1]) - 1] = Number(m[2]);
  });
  for (let i = 0; i < out.length; i++) if (out[i] === undefined) out[i] = 1;
  return out;
}
/** The test's points table: [points for Q1, Q2, ...] ([] = none saved). Through rpc. */
function webGetPoints(run) {
  const fo = readyFolderFor_(String(run || '').trim());
  const f = filesMatching_(fo, /^points - /i)[0];
  const text = f ? f.getBlob().getDataAsString('UTF-8') : '';
  // version 36: the standards you typed, and Rowan's tags (shown in grey where you typed none)
  const rw = rowanStandards_(String(run || '').trim()), rowan = [];
  Object.keys(rw).forEach(k => { const m = k.match(/^q(\d+)$/); if (m && Number(m[1]) <= 200) rowan[Number(m[1]) - 1] = rw[k].std; });
  for (let i = 0; i < rowan.length; i++) if (rowan[i] === undefined) rowan[i] = '';
  return { ok: true, points: f ? pointsFrom_(text) : [], standards: f ? standardsFrom_(text) : [], rowan: rowan };
}
/** Saves (or, with an empty list, removes) the points table. Through rpc. */
function webSavePoints(run, list, stds) {
  run = String(run || '').trim();
  if (!run) return { ok: false, error: 'Which test are these points for?' };
  const pts = (list || []).map(Number);
  if (pts.length > 200) return { ok: false, error: 'That is more than 200 questions. Check the number of questions.' };
  if (pts.some(x => !(x >= 0) || x > 1000)) return { ok: false, error: 'Each question needs points from 0 to 1000.' };
  const fo = readyFolderFor_(run);
  filesMatching_(fo, /^points - /i).forEach(fl => fl.setTrashed(true));
  if (!pts.length) { log_(run, '-', 'Points removed', 'In the app.'); return { ok: true, text: 'Points removed.' }; }
  const total = pts.reduce((a, b) => a + b, 0);
  const text = 'Points for each question, set by the teacher in the app. These win over points in the key or on the test.\n' +
    'Questions: ' + pts.length + '. Total: ' + total + '.\n\n' + pts.map((x, i) => { const sd = stdList_((stds || [])[i]).join(', '); return 'Q' + (i + 1) + ' ' + x + (sd ? ' ' + sd : ''); }).join('\n') + '\n';
  fo.createFile(Utilities.newBlob(text, 'text/plain', POINTS_PREFIX + run.replace(/[\/\\]/g, '-') + '.txt'));
  log_(run, '-', 'Points saved', pts.length + ' questions, ' + total + ' points.');
  return { ok: true, text: 'Points saved: ' + pts.length + ' questions, ' + total + ' points in all.', total: total };
}

/** Saves typed answers as the test's answer key (replacing any earlier key). */
function webSaveKeyText(run, text) {
  run = String(run || '').trim();
  text = String(text || '').trim();
  if (!run) return { ok: false, error: 'Which test is this key for?' };
  if (!text) return { ok: false, error: 'Type the answers first.' };
  const folder = readyFolderFor_(run);
  keyFiles_(folder).forEach(fl => fl.setTrashed(true));
  folder.createFile(Utilities.newBlob(text, 'text/plain', KEY_PREFIX + run.replace(/[\/\\]/g, '-') + '.txt'));
  log_(run, '-', 'Answer key saved', 'Typed in the app.');
  return { ok: true, text: 'Answer key saved for "' + run + '". Rowan will use it when you say "grade."' };
}

function webRemoveKey(run) {
  keyFiles_(readyFolderFor_(String(run))).forEach(fl => fl.setTrashed(true));
  return { ok: true, text: 'Answer key removed. Rowan will write one from the test and show it to you.' };
}

/**
 * Starts an upload from the page straight into Drive (Google's resumable upload).
 * kind: 'scan' (into "1 Inbox/<test> (scans)") or 'key' (into "2 Ready for Claude/<test>", replacing any earlier key).
 */
function webUploadStart(kind, run, name, mime, size) {
  run = String(run || '').trim();
  if (!run) throw new Error('Which test is this for?');
  if (kind !== 'scan' && kind !== 'key' && kind !== 'blank') throw new Error('Unknown upload.');
  const f = folders_();
  const parent = kind === 'scan' ? folderByName_(f.inbox, run + SCAN_SUFFIX) : folderByName_(f.ready, run);
  const ext = (String(name).match(/\.[A-Za-z0-9]+$/) || [''])[0].toLowerCase();
  const fileName = kind === 'key' ? KEY_PREFIX + run.replace(/[\/\\]/g, '-') + ext
    : kind === 'blank' ? BLANK_PREFIX + run.replace(/[\/\\]/g, '-') + ext
    : String(name || 'scan.pdf').replace(/[\/\\]/g, '-');
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime || 'application/octet-stream', 'X-Upload-Content-Length': String(size) },
    payload: JSON.stringify({ name: fileName, parents: [parent.getId()], mimeType: mime || 'application/octet-stream' })
  });
  const h = resp.getHeaders() || {};
  const url = h['Location'] || h['location'];
  if (resp.getResponseCode() >= 300 || !url) throw new Error('Google Drive would not start the upload (error ' + resp.getResponseCode() + ').');
  const token = Utilities.getUuid();
  CacheService.getUserCache().put('up:' + token, JSON.stringify({ url: url, kind: kind, run: run, parent: parent.getId(), size: Number(size) }), 21600);
  return { token: token, chunk: UPLOAD_CHUNK };
}

/** One 4 MB piece of an upload. Returns { done } (and the file when the last piece is in). */
function webUploadChunk(token, start, b64) {
  const s = JSON.parse(CacheService.getUserCache().get('up:' + token) || 'null');
  if (!s) throw new Error('The upload timed out. Try again.');
  const bytes = Utilities.base64Decode(String(b64));
  const end = Number(start) + bytes.length - 1;
  const resp = UrlFetchApp.fetch(s.url, { method: 'put', payload: bytes, muteHttpExceptions: true,
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + s.size } });
  const code = resp.getResponseCode();
  if (code === 308) return { done: false };
  if (code !== 200 && code !== 201) throw new Error('Google Drive stopped the upload (error ' + code + '). Try again.');
  const id = JSON.parse(resp.getContentText() || '{}').id;
  if (s.kind === 'key') {
    keyFiles_(DriveApp.getFolderById(s.parent)).forEach(fl => { if (fl.getId() !== id) fl.setTrashed(true); });
    log_(s.run, '-', 'Answer key saved', 'Uploaded in the app.');
  }
  if (s.kind === 'blank') {   // version 23: one blank test at a time
    filesMatching_(DriveApp.getFolderById(s.parent), /^blank test/i).forEach(fl => { if (fl.getId() !== id) fl.setTrashed(true); });
    log_(s.run, '-', 'Blank test saved', 'Uploaded in the app.');
  }
  return { done: true, id: id };
}

/** A held test you checked: it has no name, so it goes to "2 Ready for Claude/<test>" for Rowan. */
/* ---------- version 32: Download for Rowan, and the class report ---------- */

/**
 * What goes in Rowan's zip for one assignment: the coded files not graded yet (all of them if every one is
 * graded, for a regrade), and the answer key, grading notes and blank test. Only files in "2 Ready for Claude".
 * Your browser downloads them straight from Drive and zips them. Through rpc.
 */
function webRowanFiles(run) {
  run = String(run || '').trim();
  const f = folders_();
  let readyFo = null;
  const it = f.ready.getFoldersByName(run);
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) { readyFo = x; break; } }
  if (!readyFo) return { ok: false, error: 'There is nothing for "' + run + '" in "2 Ready for Claude" yet.' };
  const graded = {};
  const gs = claudeGradesSheet_();
  if (gs) gs.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]).trim() === run && String(r[1]).trim() && String(r[2]).trim() !== '') graded[String(r[1]).trim().toUpperCase()] = true;
  });
  const coded = codedFiles_(readyFo);
  let pick = coded.filter(x => !graded[x.code]);
  const all = !pick.length;
  if (all) pick = coded;
  if (!pick.length) return { ok: false, error: 'There are no coded files for "' + run + '" in "2 Ready for Claude".' };
  const files = pick.map(x => ({ id: x.id, name: x.name, folder: x.added || '', mime: x.mime, size: x.size }));
  try { ensureStandardsTab_(); } catch (e) { /* Rowan can still grade */ }   // version 36: where Rowan tags each question's standard
  const teacher = filesMatching_(readyFo, /^(answer key|grading notes|blank test|points - )/i)   // version 34: points
    .map(fl => ({ id: fl.getId(), name: fl.getName(), folder: '', mime: fl.getMimeType(), size: fl.getSize(), teacher: true }));
  const codes = {};
  pick.forEach(x => { codes[x.code] = true; });
  return { ok: true, run: run, files: teacher.concat(files), students: Object.keys(codes).length, all: all };
}

/** "Q1 1/1, Q2 0/1, Q3 2/3 (Review)" -> [{ key: 'q1', label: 'Q1', points: 1, possible: 1 }, ...] */
function breakdownParts_(text) {
  const out = [];
  const rx = /\b(Q\d+[a-z]?)\s+([0-9.]+)\s*\/\s*([0-9.]+)/gi;
  let m;
  while ((m = rx.exec(String(text || ''))) !== null) out.push({ key: m[1].toLowerCase(), label: m[1].toUpperCase(), points: Number(m[2]), possible: Number(m[3]) });
  return out;
}

/**
 * The class report for a graded test, from the Claude Grades Sheet (scores, the question-by-question breakdown,
 * Rowan's short note of each wrong answer on the Marks tab) and the Key tab (names, shown only to you). Through rpc.
 * Points follow your Review choices and mark changes, since those update the breakdown.
 */
function webTestReport(run, only) {   // version 37: only = { code: true } to count just those tests (one class)
  run = String(run || '').trim();
  const book = claudeGradesBook_();
  const gs = claudeGradesSheet_();
  if (!book || !gs) return { ok: false, error: 'There is no Claude Grades Sheet yet.' };
  const names = {};
  ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]) === run && String(r[2]).trim() && !/^UNMATCHED: /.test(String(r[2]))) names[String(r[1]).trim().toUpperCase()] = String(r[2]).trim();
  });
  const students = [], qs = {};
  gs.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]).trim() !== run) return;
    const code = String(r[1]).trim().toUpperCase();
    const score = num_(r[2]);
    if (!code || score === null) return;
    if (only && !only[code]) return;
    const curved = String(r[6] || '').trim() === CURVE_LABEL;
    const raw = curved && num_(r[5]) !== null ? num_(r[5]) : score;
    const parts = breakdownParts_(r[4]);
    const total = curveTotal_(r);
    students.push({ code: code, name: names[code] || '', score: score, raw: raw, curved: curved, total: total,
      pct: total ? Math.round(1000 * raw / total) / 10 : null });
    parts.forEach(q => {
      const x = qs[q.key] || (qs[q.key] = { key: q.key, label: q.label, possible: q.possible, earned: 0, worth: 0, n: 0, full: 0, part: 0, none: 0, wrong: {} });
      x.n++; x.earned += q.points; x.worth += q.possible; x.possible = Math.max(x.possible, q.possible);
      if (q.points >= q.possible) x.full++; else if (q.points > 0) x.part++; else x.none++;
    });
  });
  if (!students.length) return { ok: false, error: 'Rowan has no grades for "' + run + '" yet.' };
  // Rowan's short note of each wrong answer (Marks tab, column L), and a fuller question label (column H)
  const mk = book.getSheetByName(MARKS_TAB);
  if (mk) {
    const lastAnswer = {};
    mk.getDataRange().getValues().slice(1).forEach(r => {
      if (String(r[0]).trim() !== run || !String(r[7]).trim()) return;
      const key = qKey_(r[7]);
      const q = qs[key];
      if (!q) return;
      const label = String(r[7]).trim();
      if (label.length > q.label.length) q.label = label;
      const mp = markPoints_(r);
      const ans = String(r[11] || '').trim();
      if (ans && mp.points !== null && mp.possible !== null && mp.points < mp.possible) lastAnswer[String(r[1]).trim().toUpperCase() + '|' + key] = ans;
    });
    Object.keys(lastAnswer).forEach(k => {
      const q = qs[k.split('|')[1]];
      const a = lastAnswer[k], norm = a.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
      const w = q.wrong[norm] || (q.wrong[norm] = { answer: a, count: 0 });
      w.count++;
    });
  }
  let waiting = 0;
  const rv = book.getSheetByName(REVIEW_TAB);
  if (rv) rv.getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]).trim() === run && String(r[1]).trim() && String(r[9]).trim() === '') waiting++; });
  const qnum = k => { const m = k.match(/\d+/); return m ? Number(m[0]) : 0; };
  const questions = Object.keys(qs).map(k => {
    const q = qs[k];
    const wrong = Object.keys(q.wrong).map(x => q.wrong[x]).sort((a, b) => b.count - a.count).slice(0, 3);
    return { key: q.key, label: q.label, possible: q.possible, n: q.n, full: q.full, part: q.part, none: q.none,
      pct: q.worth ? Math.round(1000 * q.earned / q.worth) / 10 : null, wrong: wrong, earned: q.earned, worth: q.worth };
  }).sort((a, b) => qnum(a.key) - qnum(b.key) || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0));
  students.sort((a, b) => (a.pct === null ? 999 : a.pct) - (b.pct === null ? 999 : b.pct) || a.name.localeCompare(b.name));
  const pcts = students.map(x => x.pct).filter(x => x !== null).sort((a, b) => a - b);
  const mid = pcts.length ? (pcts.length % 2 ? pcts[(pcts.length - 1) / 2] : (pcts[pcts.length / 2 - 1] + pcts[pcts.length / 2]) / 2) : null;
  return { ok: true, run: run, students: students, questions: questions, waiting: waiting,
    average: pcts.length ? Math.round(10 * pcts.reduce((s, x) => s + x, 0) / pcts.length) / 10 : null,
    median: mid === null ? null : Math.round(10 * mid) / 10, curved: students.some(x => x.curved),
    answers: questions.some(q => q.wrong.length) };
}

/* ===================== REPORT BY STANDARD (version 36) ===================== */
/*
 * Each test question can carry an NYS science standard (HS-ESS1-4 and so on). Where it comes from:
 *  1. what you typed in the points table ("Points - <test>.txt": "Q4 2 HS-ESS1-4"), which always wins;
 *  2. otherwise Rowan's tag on the "Standards" tab of the Claude Grades Sheet (Assignment | Question | Standard | What it tests).
 * The PDF report is class totals only: no names, no codes. Meeting = 65% and mastery = 85%, the NYS Regents cut points.
 */
const STANDARDS_TAB = 'Standards';
const STANDARDS_HEADERS = ['Assignment', 'Question', 'Standard', 'What it tests'];
const REPORT_MEETS = 65, REPORT_MASTERY = 85;
const ESS_STANDARDS = {
  'HS-ESS1-1': 'The Sun and its energy', 'HS-ESS1-2': 'Big Bang theory', 'HS-ESS1-3': 'Stars make the elements',
  'HS-ESS1-4': 'Orbits and gravity', 'HS-ESS1-5': 'Plate tectonics and crust ages', 'HS-ESS1-6': 'Early history of Earth',
  'HS-ESS1-7': 'Cycles of the Sun, Earth and Moon',
  'HS-ESS2-1': 'Earth’s surface processes', 'HS-ESS2-2': 'Feedbacks in Earth’s systems', 'HS-ESS2-3': 'Convection inside Earth',
  'HS-ESS2-4': 'Energy flow and climate change', 'HS-ESS2-5': 'Water and Earth’s surface', 'HS-ESS2-6': 'Carbon cycle',
  'HS-ESS2-7': 'Earth and life change together', 'HS-ESS2-8': 'Air masses and weather',
  'HS-ESS3-1': 'Resources, hazards and people', 'HS-ESS3-2': 'Using and saving resources', 'HS-ESS3-3': 'Managing resources',
  'HS-ESS3-4': 'Reducing human impact', 'HS-ESS3-5': 'Forecasting climate change', 'HS-ESS3-6': 'Human impact on Earth systems',
  'HS-ETS1-1': 'Global challenges', 'HS-ETS1-2': 'Breaking down problems', 'HS-ETS1-3': 'Weighing solutions',
  'HS-ETS1-4': 'Modeling solutions'
};

/** "hs ess1 4", "HS-ESS1-4" -> "HS-ESS1-4"; anything else is kept as typed (trimmed, at most 40 characters). */
function normStd_(s) {
  const t = String(s || '').trim();
  const m = t.toUpperCase().replace(/[\s_]+/g, '').match(/^HS-?(ESS|ETS|PS|LS)(\d)-?(\d+)$/);
  return m ? 'HS-' + m[1] + m[2] + '-' + m[3] : t.replace(/[\r\n|]+/g, ' ').slice(0, 40);
}
/** "HS-ESS1-4, HS-ESS1-7" -> ['HS-ESS1-4', 'HS-ESS1-7'] */
function stdList_(s) { return String(s || '').split(/[,;]+/).map(normStd_).filter(Boolean); }

/** The standards typed in the points table: [for Q1, Q2, ...] ('' where none). */
function standardsFrom_(text) {
  const out = [];
  String(text || '').split(/\r?\n/).forEach(line => {
    const m = line.match(/^\s*Q(\d+)\s+[0-9]+(?:\.[0-9]+)?(?:\s+(.*?))?\s*$/i);
    if (m && Number(m[1]) >= 1 && Number(m[1]) <= 200) out[Number(m[1]) - 1] = stdList_(m[2]).join(', ');
  });
  for (let i = 0; i < out.length; i++) if (out[i] === undefined) out[i] = '';
  return out;
}

/** Rowan's tags from the Standards tab: { q4: { std: 'HS-ESS1-4', what: 'Kepler's laws' } }. */
function rowanStandards_(run) {
  const out = {};
  const book = claudeGradesBook_();
  const sh = book ? book.getSheetByName(STANDARDS_TAB) : null;
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]).trim() !== run || !String(r[1]).trim() || !String(r[2]).trim()) return;
    out[qKey_(r[1])] = { std: stdList_(r[2]).join(', '), what: String(r[3] || '').trim() };
  });
  return out;
}

/** Makes the Standards tab (after the other tabs, never first) so Rowan can write to it. */
function ensureStandardsTab_() {
  const book = claudeGradesBook_();
  if (!book) return null;
  let sh = book.getSheetByName(STANDARDS_TAB);
  if (!sh) {
    sh = book.insertSheet(STANDARDS_TAB, book.getSheets().length);
    sh.getRange(1, 1, 1, STANDARDS_HEADERS.length).setValues([STANDARDS_HEADERS]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** The standard(s) for every question of a test: { q4: { list: [...], from: 'you' | 'rowan', what } }. */
function testStandards_(run) {
  const out = {};
  const rw = rowanStandards_(run);
  Object.keys(rw).forEach(k => { const l = stdList_(rw[k].std); if (l.length) out[k] = { list: l, from: 'rowan', what: rw[k].what }; });
  let mine = [];
  try {
    const f = filesMatching_(readyFolderFor_(run), /^points - /i)[0];
    if (f) mine = standardsFrom_(f.getBlob().getDataAsString('UTF-8'));
  } catch (e) { mine = []; }
  mine.forEach((s, i) => { const l = stdList_(s); if (l.length) out['q' + (i + 1)] = { list: l, from: 'you', what: (rw['q' + (i + 1)] || {}).what || '' }; });
  return out;
}
/** A question's standards, trying "q4b" and then "q4". */
function stdFor_(stds, key) {
  return stds[key] || stds[String(key).replace(/^(q\d+).*$/, '$1')] || null;
}

/** Everything the report needs, class totals only. */
function reportData_(run, only) {
  const r = webTestReport(run, only);
  if (!r.ok) return r;
  const stds = testStandards_(run);
  const by = {};
  r.questions.forEach(q => {
    const s = stdFor_(stds, q.key);
    q.standards = s ? s.list : [];
    q.what = s ? s.what : '';
    q.stdFrom = s ? s.from : '';
    q.standards.forEach(code => {
      const x = by[code] || (by[code] = { code: code, title: ESS_STANDARDS[code] || '', questions: [], earned: 0, worth: 0 });
      x.questions.push(q.label.split(/\s/)[0]);
      x.earned += q.earned; x.worth += q.worth;
    });
  });
  const band = p => p === null ? '' : p >= REPORT_MASTERY ? 'Mastery' : p >= REPORT_MEETS ? 'Meeting' : 'Reteach';
  const standards = Object.keys(by).sort().map(k => {
    const x = by[k];
    const pct = x.worth ? Math.round(1000 * x.earned / x.worth) / 10 : null;
    return { code: x.code, title: x.title, questions: x.questions, pct: pct, band: band(pct) };
  });
  const pcts = r.students.map(x => x.pct).filter(x => x !== null);
  const bins = [[90, 100], [80, 89], [70, 79], [65, 69], [55, 64], [0, 54]].map(b => ({
    label: b[0] + '-' + b[1] + '%', count: pcts.filter(p => Math.round(p) >= b[0] && Math.round(p) <= b[1]).length }));
  const totals = r.students.map(x => x.total).filter(Boolean);
  return {
    ok: true, run: run, n: r.students.length, average: r.average, median: r.median, curved: r.curved, waiting: r.waiting,
    high: pcts.length ? Math.max.apply(null, pcts) : null, low: pcts.length ? Math.min.apply(null, pcts) : null,
    total: totals.length ? Math.max.apply(null, totals) : null,
    mastery: pcts.filter(p => p >= REPORT_MASTERY).length, meeting: pcts.filter(p => p >= REPORT_MEETS && p < REPORT_MASTERY).length,
    below: pcts.filter(p => p < REPORT_MEETS).length, bins: bins,
    questions: r.questions.map(q => ({ label: q.label, possible: q.possible, pct: q.pct, full: q.full, part: q.part, none: q.none,
      standards: q.standards, wrong: q.wrong.map(w => ({ answer: w.answer, count: w.count })) })),
    standards: standards, tagged: r.questions.filter(q => q.standards.length).length, answers: r.answers
  };
}

/** Plain letters for the PDF's built-in font (it has no curly quotes and no letters outside Western European). */
function pdfSafe_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/[\u2018\u2019\u201B]/g, "'").replace(/[\u201C\u201D\u201F]/g, '"').replace(/[\u2013\u2014\u2212]/g, '-')
    .replace(/\u2026/g, '...').replace(/[\r\n\t]+/g, ' ').replace(/[^\x20-\x7E\xA0-\xFF]/g, '?');
}

/** The report as a PDF (base64). Class totals only. Through rpc. */
/**
 * Version 37: which class (Canvas section) each graded test belongs to. Canvas IDs stay in your account; only
 * section names and counts reach the report. Returns { groups: [{ name, codes: { 'S-1234': true } }], unknown }.
 */
function sectionGroups_(run) {
  const course = courseIdFor_(run);
  if (!course) return { groups: [], unknown: 0 };
  const cache = CacheService.getScriptCache(), ck = 'SECTIONS::' + course;
  let sec = null;
  try { sec = JSON.parse(cache.get(ck) || 'null'); } catch (e) { sec = null; }
  if (!sec) {
    const names = {};
    canvasGetAll_('/api/v1/courses/' + course + '/sections').forEach(x => { names[String(x.id)] = String(x.name || ('Section ' + x.id)); });
    const of = {};
    canvasGetAll_('/api/v1/courses/' + course + '/enrollments?type[]=StudentEnrollment').forEach(e => { if (e && e.user_id && !of[String(e.user_id)]) of[String(e.user_id)] = String(e.course_section_id); });
    sec = { names: names, of: of };
    try { cache.put(ck, JSON.stringify(sec), 600); } catch (e) { /* too big to keep */ }
  }
  const gs = claudeGradesSheet_();
  const graded = {};
  if (gs) gs.getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]).trim() === run && num_(r[2]) !== null) graded[String(r[1]).trim().toUpperCase()] = true; });
  const groups = {};
  let unknown = 0;
  const seen = {};
  ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).forEach(r => {
    const code = String(r[1]).trim().toUpperCase();
    if (String(r[0]) !== run || !graded[code] || seen[code]) return;
    seen[code] = true;
    const sid = sec.of[String(r[3])];
    if (!String(r[3]) || !sid) { unknown++; return; }
    const name = sec.names[sid] || ('Section ' + sid);
    (groups[name] = groups[name] || {})[code] = true;
  });
  return { groups: Object.keys(groups).sort((a, b) => a.localeCompare(b, undefined, { numeric: true })).map(n => ({ name: n, codes: groups[n] })), unknown: unknown };
}

async function webTestReportPdf(run) {
  run = String(run || '').trim();
  const d = reportData_(run);
  if (!d.ok) return d;
  // version 37: a page per class when the test has more than one
  let parts = [], unknown = 0;
  try {
    const g = sectionGroups_(run);
    if (g.groups.length > 1) { parts = g.groups.map(x => ({ name: x.name, d: reportData_(run, x.codes) })).filter(x => x.d.ok); unknown = g.unknown; }
  } catch (e) { parts = []; }
  d.parts = parts; d.unknown = unknown;
  const L = loadPdfLib_();
  const bytes = await buildReportPdf_(L, d, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM d, yyyy'));
  log_(run, '-', 'Report made', 'PDF, class totals only.');
  return { ok: true, name: run.replace(/[\/\\:*?"<>|]/g, '-') + ' report.pdf', b64: Utilities.base64Encode(Array.from(bytes)) };
}

async function buildReportPdf_(L, d, today) {
  const doc = await L.PDFDocument.create();
  doc.setTitle(pdfSafe_(d.run + ' report')); doc.setAuthor(''); doc.setCreator('Student Work Anonymizer'); doc.setProducer('Student Work Anonymizer');
  const F = await doc.embedFont(L.StandardFonts.Helvetica), B = await doc.embedFont(L.StandardFonts.HelveticaBold);
  const C = { ink: L.rgb(0.09, 0.13, 0.18), muted: L.rgb(0.34, 0.39, 0.46), line: L.rgb(0.85, 0.87, 0.91), soft: L.rgb(0.95, 0.96, 0.97),
    navy: L.rgb(0.14, 0.22, 0.36), green: L.rgb(0.04, 0.43, 0.37), amber: L.rgb(0.80, 0.55, 0.05), red: L.rgb(0.71, 0.14, 0.09) };
  const W = 612, H = 792, M = 48;
  let page, y;
  const pages = [];
  const newPage = () => { page = doc.addPage([W, H]); pages.push(page); y = H - M; };
  const room = h => { if (y - h < M + 24) newPage(); };
  const pc = p => p === null || p === undefined ? '-' : Math.round(p) + '%';
  const bandColor = p => p === null ? C.muted : p >= REPORT_MASTERY ? C.green : p >= REPORT_MEETS ? C.amber : C.red;
  const text = (s, x, size, font, color) => page.drawText(pdfSafe_(s), { x: x, y: y, size: size, font: font || F, color: color || C.ink });
  const wrap = (s, width, size, font) => {
    const words = pdfSafe_(s).split(' '), lines = [];
    let cur = '';
    words.forEach(w => {
      const t = cur ? cur + ' ' + w : w;
      if ((font || F).widthOfTextAtSize(t, size) <= width || !cur) cur = t; else { lines.push(cur); cur = w; }
    });
    if (cur) lines.push(cur);
    return lines.length ? lines : [''];
  };
  const para = (s, size, color, font) => { wrap(s, W - 2 * M, size, font).forEach(line => { room(size + 4); text(line, M, size, font, color); y -= size + 4; }); };
  const heading = s => { room(40); y -= 10; text(s, M, 13, B, C.navy); y -= 6; page.drawLine({ start: { x: M, y: y }, end: { x: W - M, y: y }, thickness: 0.8, color: C.line }); y -= 14; };
  const bar = (x, w, pct, color) => {
    page.drawRectangle({ x: x, y: y - 1, width: w, height: 8, color: C.soft });
    if (pct > 0) page.drawRectangle({ x: x, y: y - 1, width: w * Math.min(100, pct) / 100, height: 8, color: color });
  };

  newPage();
  text(d.run, M, 20, B); y -= 22;
  const parts = d.parts || [];
  text((parts.length ? 'All classes together' : 'Class report') + '  |  ' + today + '  |  ' + d.n + ' test' + (d.n === 1 ? '' : 's') + ' graded' + (d.total ? '  |  out of ' + d.total + ' points' : ''), M, 10, F, C.muted); y -= 16;
  const notes = [];
  if (parts.length) notes.push('Each class has its own page after this one (' + parts.map(x => x.name).join(', ') + ').' +
    (d.unknown ? ' ' + d.unknown + ' graded test' + (d.unknown === 1 ? ' is' : 's are') + ' not matched to a student yet, so ' + (d.unknown === 1 ? 'it is' : 'they are') + ' only counted here.' : ''));
  if (d.curved) notes.push('Scores are before the square root curve.');
  if (d.waiting) notes.push(d.waiting + ' answer' + (d.waiting === 1 ? ' is' : 's are') + ' still waiting in Review; Rowan\'s suggested points are counted for now.');
  if (notes.length) para(notes.join(' '), 9.5, C.muted);

  const part = (d, full) => {   // version 37: drawn once for everyone, then once per class
  // ---- score summary ----
  heading('Score summary');
  const tiles = [['Average', pc(d.average)], ['Middle', pc(d.median)], ['High', pc(d.high)], ['Low', pc(d.low)]];
  const tw = (W - 2 * M - 30) / 4;
  room(52);
  tiles.forEach((t, i) => {
    const x = M + i * (tw + 10);
    page.drawRectangle({ x: x, y: y - 30, width: tw, height: 44, color: C.soft });
    page.drawText(t[0], { x: x + 10, y: y + 2, size: 9, font: F, color: C.muted });
    page.drawText(t[1], { x: x + 10, y: y - 20, size: 18, font: B, color: C.ink });
  });
  y -= 52;
  const per = n => d.n ? ' (' + Math.round(100 * n / d.n) + '%)' : '';
  const bands = [['Mastery, 85% and up', d.mastery, C.green], ['Meeting, 65 to 84%', d.meeting, C.amber], ['Below 65%', d.below, C.red]];
  room(20);
  let bx = M;
  bands.forEach(b => {
    page.drawRectangle({ x: bx, y: y - 1, width: 8, height: 8, color: b[2] });
    const s = b[0] + ': ' + b[1] + per(b[1]);
    page.drawText(pdfSafe_(s), { x: bx + 12, y: y, size: 10, font: F, color: C.ink });
    bx += 24 + F.widthOfTextAtSize(pdfSafe_(s), 10);
  });
  y -= 22;
  const most = Math.max(1, ...d.bins.map(b => b.count));
  d.bins.forEach(b => {
    room(15);
    text(b.label, M, 9.5, F, C.muted);
    const low = Number(b.label.split('-')[0]);
    const w = (W - 2 * M - 120) * b.count / most;
    page.drawRectangle({ x: M + 70, y: y - 1, width: Math.max(w, 0.5), height: 9, color: low >= REPORT_MASTERY ? C.green : low >= REPORT_MEETS ? C.amber : C.red });
    text(String(b.count), M + 76 + w, 9.5, B);
    y -= 15;
  });

  // ---- by standard ----
  heading('Results by standard');
  if (!d.standards.length) {
    para('No standards are tagged for this test yet. Rowan tags each question when grading, and you can set them in Answer key and notes (the points table).', 10, C.muted);
  } else {
    if (d.tagged < d.questions.length) para((d.questions.length - d.tagged) + ' question' + (d.questions.length - d.tagged === 1 ? ' has' : 's have') + ' no standard and ' + (d.questions.length - d.tagged === 1 ? 'is' : 'are') + ' left out of this table.', 9, C.muted);
    room(18);
    text('Standard', M, 9, B, C.muted); text('What it covers', M + 72, 9, B, C.muted); text('Questions', M + 262, 9, B, C.muted);
    text('Class', M + 352, 9, B, C.muted); text('Level', M + 456, 9, B, C.muted);
    y -= 14;
    d.standards.forEach(s => {
      const qs = wrap(s.questions.join(', '), 84, 9);
      const what = wrap(s.title || '', 182, 9);
      const h = Math.max(qs.length, what.length) * 11 + 5;
      room(h);
      text(s.code, M, 9.5, B);
      what.forEach((l, i) => page.drawText(l, { x: M + 72, y: y - 11 * i, size: 9, font: F, color: C.ink }));
      qs.forEach((l, i) => page.drawText(l, { x: M + 262, y: y - 11 * i, size: 9, font: F, color: C.ink }));
      bar(M + 352, 62, s.pct || 0, bandColor(s.pct));
      text(pc(s.pct), M + 420, 9.5, B);
      text(s.band, M + 456, 9.5, B, bandColor(s.pct));
      const ly = y - 11 * Math.max(qs.length, what.length) + 7;
      y -= h;
      page.drawLine({ start: { x: M, y: ly }, end: { x: W - M, y: ly }, thickness: 0.4, color: C.line });
    });
  }

  // ---- reteach first ----
  const weakStd = d.standards.filter(s => s.pct !== null && s.pct < REPORT_MEETS).sort((a, b) => a.pct - b.pct).slice(0, 3);
  const weakQ = d.questions.filter(q => q.pct !== null && q.pct < REPORT_MEETS).sort((a, b) => a.pct - b.pct).slice(0, 5);
  heading('Reteach first');
  if (!weakStd.length && !weakQ.length) para('Every standard and every question is at 65% or above.', 10);
  weakStd.forEach(s => para(s.code + (s.title ? ' (' + s.title + ')' : '') + ': ' + pc(s.pct) + ' of the points, on ' + s.questions.join(', ') + '.', 10));
  weakQ.forEach(q => para(q.label + ': ' + pc(q.pct) + ' of the points' + (q.standards.length ? ' (' + q.standards.join(', ') + ')' : '') + '.' +
    (q.wrong.length ? ' Most common wrong answer: "' + q.wrong[0].answer + '" (' + q.wrong[0].count + ').' : ''), 10));

  // ---- question analysis ----
  if (!full) return;
  heading('Question by question');
  if (!d.questions.length) para('Rowan\'s grades for this test have no question-by-question breakdown.', 10, C.muted);
  else {
    room(18);
    const cols = [[M, 'Question'], [M + 104, 'Standard'], [M + 176, 'Pts'], [M + 202, 'Class'], [M + 290, 'Right/part/wrong'], [M + 366, 'Most common wrong answers']];
    cols.forEach(c => text(c[1], c[0], 8.5, B, C.muted));
    y -= 14;
    d.questions.forEach(q => {
      const ql = wrap(q.label, 100, 9);
      const sl = q.standards.length ? q.standards : ['-'];
      const wl = wrap(q.wrong.map(w => '"' + w.answer + '" ' + w.count).join(', '), W - M - (M + 366), 8.5);
      const h = Math.max(ql.length, sl.length, wl.length) * 11 + 5;
      room(h);
      ql.forEach((l, i) => page.drawText(l, { x: M, y: y - 11 * i, size: 9, font: i ? F : B, color: C.ink }));
      sl.forEach((l, i) => page.drawText(pdfSafe_(l), { x: M + 104, y: y - 11 * i, size: 8.5, font: F, color: C.ink }));
      text(String(q.possible || ''), M + 176, 9);
      bar(M + 202, 50, q.pct || 0, bandColor(q.pct));
      text(pc(q.pct), M + 256, 9, B);
      text(q.full + ' / ' + q.part + ' / ' + q.none, M + 290, 9);
      wl.forEach((l, i) => page.drawText(l, { x: M + 366, y: y - 11 * i, size: 8.5, font: F, color: C.muted }));
      const ly = y - 11 * Math.max(ql.length, sl.length, wl.length) + 7;
      y -= h;
      page.drawLine({ start: { x: M, y: ly }, end: { x: W - M, y: ly }, thickness: 0.4, color: C.line });
    });
    if (!d.answers) para('Rowan didn\'t note wrong answers for this test, so that column is empty.', 9, C.muted);
  }
  };
  part(d, true);
  parts.forEach(x => {
    newPage();
    text(x.name, M, 18, B); y -= 20;
    text(d.run + '  |  ' + x.d.n + ' test' + (x.d.n === 1 ? '' : 's') + ' graded', M, 10, F, C.muted); y -= 10;
    part(x.d, false);
  });

  pages.forEach((p, i) => {
    p.drawText(pdfSafe_('Class totals only: no student names or codes. Meeting = 65%, mastery = 85% (the NYS Regents cut points).'), { x: M, y: 26, size: 7.5, font: F, color: C.muted });
    const pg = 'Page ' + (i + 1) + ' of ' + pages.length;
    p.drawText(pg, { x: W - M - F.widthOfTextAtSize(pg, 7.5), y: 26, size: 7.5, font: F, color: C.muted });
  });
  return doc.save();
}

function webReleaseHeld(run, fileId) {
  run = String(run || '');
  const file = DriveApp.getFileById(String(fileId));
  const parents = file.getParents();
  let ok = false;
  while (parents.hasNext()) {
    const p = parents.next();
    if (p.getName() !== HELD_FOLDER) continue;
    const gp = p.getParents();
    while (gp.hasNext()) if (gp.next().getName() === run) ok = true;
  }
  if (!ok || !/^S-\d{4}(-\d+)?\.pdf$/i.test(file.getName())) return { ok: false, error: 'Only a held test named by its code can be sent to Rowan. Grade the others by hand.' };
  const target = readyFolderFor_(run);
  const code = file.getName().match(/^(S-\d{4})/i)[1];
  if (target.getFilesByName(file.getName()).hasNext()) file.setName(nextOutName_(code, '.pdf', target));
  file.moveTo(target);
  log_(run, code, 'Sent to Rowan', 'You checked this held test and moved it to Ready.');
  return { ok: true, text: code + ' is now in "2 Ready for Claude/' + run + '". Say "grade" to Rowan.' };
}

/* ---------- version 15: see the work, marked-up tests, grades and checks, all in the app ---------- */
/*
 * The viewer shows every coded file for an assignment with its grade and feedback (you can change them),
 * Rowan's review items, anything the tool flagged, and for tests Rowan's red-pen marks.
 * Marks live on the "Marks" tab of the Claude Grades Sheet (codes only), written by Rowan:
 * Assignment | Code | Page | X (0 left to 1 right) | Y (0 top to 1 bottom) | Mark (check, x, partial, note, score) | Text | Question | Points | Possible | Changed by Eric
 * Click a question's mark in the viewer to change it (full credit, no credit, or points); the score moves by the difference.
 */

const MARKS_TAB = 'Marks';
const MARKS_HEADERS = ['Assignment', 'Code', 'Page', 'X (0 left, 1 right)', 'Y (0 top, 1 bottom)', 'Mark (check, x, partial, note, score)', 'Text', 'Question', 'Points', 'Possible', 'Changed by Eric', 'Answer (short)'];

function ensureMarksTab_() {
  const book = claudeGradesBook_();
  if (!book) return null;
  let sh = book.getSheetByName(MARKS_TAB);
  if (!sh) {
    sh = book.insertSheet(MARKS_TAB, book.getSheets().length);
    sh.getRange(1, 1, 1, MARKS_HEADERS.length).setValues([MARKS_HEADERS]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  } else if (String(sh.getRange(1, MARKS_HEADERS.length).getValue()).trim() === '') {   // version 32: the new last column
    sh.getRange(1, MARKS_HEADERS.length).setValue(MARKS_HEADERS[MARKS_HEADERS.length - 1]).setFontWeight('bold').setBackground('#e8eef7');
  }
  return sh;
}

/** Coded files in a test's Ready folder and its Added folders: [{ code, id, name, mime, size, added }]. */
function codedFiles_(readyFo) {
  const out = [];
  const add = (fo, added) => {
    const it = fo.getFiles();
    while (it.hasNext()) {
      const fl = it.next();
      const m = fl.getName().match(/^(S-\d{4})(-\d+)?\.(pdf|png|jpe?g)$/i);
      if (m && !fl.isTrashed()) out.push({ code: m[1].toUpperCase(), id: fl.getId(), name: fl.getName(), mime: fl.getMimeType(), size: fl.getSize(), added: added });
    }
  };
  add(readyFo, '');
  const sub = readyFo.getFolders();
  while (sub.hasNext()) { const fo = sub.next(); if (!fo.isTrashed()) add(fo, fo.getName()); }
  out.sort((a, b) => naturalCompare_(a.name, b.name));
  return out;
}

/** Plain-words reason for a flagged file, from the Log note. */
function checkReason_(note) {
  const n = String(note || '');
  if (/picture|Image:/i.test(n)) return 'Made from pictures. Look for names, faces or handwriting.';
  if (/swapped for a plain version/i.test(n)) return 'A page with a name was replaced by a plain text version. Check it still reads right.';
  if (/rebuilt from its text/i.test(n)) return 'Rebuilt from its text, so the layout may look different.';
  if (/already had a file/i.test(n)) return 'A second file from this student (a redo, or an extra file).';
  if (/Could not match/i.test(n)) return 'The tool could not tell whose this is.';
  return n;
}

/** Things to look over for one assignment, from the Log (minus the ones you marked fine): [{ code, file, reason, note, kind }]. */
function checksFor_(run, logRows, dismissed) {
  const out = [];
  logRows.forEach(r => {
    if (String(r[1]) !== run) return;
    const code = String(r[2]), result = String(r[3] || ''), note = String(r[4] || '');
    const cleanNote = note.replace(/^\d+ page\(s\)\.\s*/, '').trim();
    if (!/^S-\d{4}$/.test(code)) return;
    if (result.indexOf('Saved ') === 0 && cleanNote) {
      const file = result.slice(6).trim();
      if (dismissed[code + '|' + file]) return;
      out.push({ code: code, file: file, reason: checkReason_(cleanNote), note: cleanNote, kind: 'look' });
    } else if (result === 'No file made') {
      if (dismissed[code + '|-']) return;
      out.push({ code: code, file: '-', reason: 'No clean file was made, so Rowan can’t grade it. ' + cleanNote, note: cleanNote, kind: 'missing' });
    }
  });
  return out;
}
function dismissedFor_(run) {
  const d = {};
  String(PropertiesService.getDocumentProperties().getProperty('CHK::' + run) || '').split('\n').forEach(x => { if (x) d[x] = true; });
  return d;
}

/** Everything the viewer needs for one assignment. Runs in your school account, shown only to you. */
function viewerData(run) {
  run = String(run || '');
  const f = folders_();
  let readyFo = null;
  const it = f.ready.getFoldersByName(run);
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) { readyFo = x; break; } }
  const files = readyFo ? codedFiles_(readyFo) : [];

  const grades = {};
  const gs = claudeGradesSheet_();
  if (gs) gs.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]).trim() === run && String(r[1]).trim()) grades[String(r[1]).trim()] = { score: String(r[2]), fb: String(r[3] || ''), rubric: String(r[4] || '') };
  });
  const sent = {};
  const res = ss_().getSheetByName(TAB_RESULTS);
  if (res) res.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) sent[String(r[0]).trim()] = { status: String(r[5] || ''), sig: String(r[6] || '') }; });
  Object.keys(grades).forEach(c => {
    const g = grades[c], s = sent[c];
    g.sent = !s || !s.sig ? 'Not sent yet' : (s.sig === g.score + '||' + g.fb ? s.status : 'Changed since it was sent (Send again)');
  });

  const review = {};
  const book = claudeGradesBook_();
  const rv = book ? book.getSheetByName(REVIEW_TAB) : null;
  if (rv) rv.getDataRange().getValues().slice(1).forEach((r, i) => {
    if (String(r[0]).trim() !== run || !String(r[1]).trim()) return;
    (review[String(r[1]).trim()] = review[String(r[1]).trim()] || []).push({ row: i + 2, question: String(r[2]), possible: num_(r[3]), rowan: num_(r[4]), eric: num_(r[9]) });
  });
  const marks = {};
  const mk = book ? book.getSheetByName(MARKS_TAB) : null;
  if (mk) mk.getDataRange().getValues().slice(1).forEach((r, i) => {
    if (String(r[0]).trim() !== run || !String(r[1]).trim()) return;
    (marks[String(r[1]).trim()] = marks[String(r[1]).trim()] || []).push({ row: i + 2, page: num_(r[2]) || 1, x: num_(r[3]), y: num_(r[4]), mark: String(r[5] || 'note').toLowerCase().trim(), text: String(r[6] || ''), question: String(r[7] || ''),
      points: num_(r[8]), possible: num_(r[9]), changed: String(r[10] || '') });
  });

  const logSh = ss_().getSheetByName(TAB_LOG);
  const checks = {};
  checksFor_(run, logSh ? logSh.getDataRange().getValues().slice(1) : [], dismissedFor_(run)).forEach(c => { (checks[c.code] = checks[c.code] || []).push(c); });

  const unmatched = {};
  const names = {};   // version 16: code -> student name, shown only to you in this app
  ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]) !== run) return;
    if (/^UNMATCHED: /.test(String(r[2]))) unmatched[String(r[1])] = String(r[2]).replace(/^UNMATCHED: /, '');
    else if (String(r[2]).trim()) names[String(r[1])] = String(r[2]).trim();
  });
  const students = readRoster_().slice().sort((a, b) => a.raw.localeCompare(b.raw)).map(s => ({ id: s.id, label: s.raw }));
  const paper = f.inbox.getFoldersByName(run + SCAN_SUFFIX).hasNext();
  return { run: run, paper: paper, files: files, grades: grades, review: review, marks: marks, checks: checks, unmatched: unmatched, names: names,
           students: students };
}

/** One coded file for the viewer (only S-#### files in "2 Ready for Claude"). Big files come back as a Drive viewer link instead. */
function viewerFile(fileId) {
  const file = viewerCheck_(fileId);
  const out = { id: file.getId(), mime: file.getMimeType(), name: file.getName(), size: file.getSize() };
  if (file.getSize() <= 15 * 1024 * 1024) out.data = Utilities.base64Encode(file.getBlob().getBytes());
  return out;
}

/** Version 22: one piece of a big coded file (Drive sends only those bytes), for See the work. Through rpc. */
function viewerFileChunk(fileId, start, len) {
  const file = viewerCheck_(fileId);
  start = Math.max(0, Number(start) || 0);
  const end = Math.min(file.getSize(), start + (Number(len) || 4718592)) - 1;
  if (end < start) return '';
  const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + file.getId() + '?alt=media', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), Range: 'bytes=' + start + '-' + end }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 206 && r.getResponseCode() !== 200) throw new Error('Drive would not send the file (error ' + r.getResponseCode() + ').');
  let bytes = r.getContent();
  if (r.getResponseCode() === 200 && bytes.length > end - start + 1) bytes = bytes.slice(start, end + 1);   // Drive ignored the range
  return Utilities.base64Encode(bytes);
}

/**
 * Version 22: covers what you boxed. pages: [{ page: 1-based, jpg: base64 of the whole page with white boxes painted }].
 * Those pages become flat pictures (the name is really gone); the other pages are copied as they were.
 * The coded file is replaced. Its original is still in Processed originals. Through rpc.
 */
async function webCoverFile(run, fileId, pages) {
  run = String(run || '');
  const file = viewerCheck_(fileId);
  const m = file.getName().match(/^(S-\d{4})(-\d+)?\.(pdf|png|jpe?g)$/i);
  if (!pages || !pages.length) return { ok: false, error: 'Draw a box over the name first.' };
  const covered = {};
  pages.forEach(p => { if (p && p.jpg) covered[Number(p.page)] = String(p.jpg); });
  const PDFLib = loadPdfLib_();
  const out = await PDFLib.PDFDocument.create();
  const addJpg = async (b64, W, H) => {
    const img = await out.embedJpg(new Uint8Array(Utilities.base64Decode(b64)));
    if (!W || !H) { const landscape = img.width > img.height; W = landscape ? 792 : 612; H = landscape ? 612 : 792; }
    const s = Math.min(W / img.width, H / img.height);
    out.addPage([W, H]).drawImage(img, { x: (W - img.width * s) / 2, y: (H - img.height * s) / 2, width: img.width * s, height: img.height * s });
  };
  const isPdf = /pdf/i.test(m[3]);
  let total = 1;
  if (isPdf) {
    const src = await PDFLib.PDFDocument.load(new Uint8Array(file.getBlob().getBytes()), { ignoreEncryption: true, updateMetadata: false });
    total = src.getPageCount();
    for (let i = 0; i < total; i++) {
      if (covered[i + 1]) {
        const pg = src.getPage(i);
        const sz = pg.getSize();
        const turned = Math.abs(((pg.getRotation().angle || 0) % 180)) === 90;
        await addJpg(covered[i + 1], turned ? sz.height : sz.width, turned ? sz.width : sz.height);
      } else {
        pdfBarePage_(PDFLib, src.getPage(i).node);   // version 30: nothing the page pointed at comes along
        const [cp] = await out.copyPages(src, [i]);
        out.addPage(cp);
      }
    }
  } else {
    if (!covered[1]) return { ok: false, error: 'Draw a box over the name first.' };
    await addJpg(covered[1], 0, 0);
  }
  out.setTitle('');   /* version 29: no code in the hidden file info */ out.setAuthor(''); out.setSubject(''); out.setKeywords([]);
  out.setCreator('Student Work Anonymizer'); out.setProducer('Student Work Anonymizer');
  pdfTidy_(PDFLib, out);   // version 30: hidden notes, photo info and anything no page uses
  const bytes = await out.save();
  const parent = file.getParents().next();
  const name = isPdf ? file.getName() : nextOutName_(m[1] + (m[2] || ''), '.pdf', parent);
  const nf = parent.createFile(u8ToBlob_(bytes, name));
  try { nf.setDescription(CLEAN_LABEL); } catch (e) { /* ignore */ }
  deleteForever_(file.getId());
  const n = Object.keys(covered).length;
  log_(run, m[1], 'Covered in the app', n + ' page(s) painted over and saved as pictures (' + name + ').');
  return { ok: true, id: nf.getId(), code: m[1], text: 'Covered. ' + n + ' page' + (n === 1 ? '' : 's') + ' saved as a flat picture, so what you boxed is gone for good.' };
}

/** A coded file (S-####) inside "2 Ready for Claude" (or one of its folders), or an error. */
function viewerCheck_(fileId) {
  const file = DriveApp.getFileById(String(fileId));
  if (!/^S-\d{4}(-\d+)?\.(pdf|png|jpe?g)$/i.test(file.getName())) throw new Error('That is not a coded file.');
  const ready = folders_().ready.getId();
  let ok = false;
  const p = file.getParents();
  while (p.hasNext()) {
    const fo = p.next();
    const gp = fo.getParents();
    while (gp.hasNext()) { const g = gp.next(); if (g.getId() === ready) ok = true; else { const g2 = g.getParents(); while (g2.hasNext()) if (g2.next().getId() === ready) ok = true; } }
  }
  if (!ok) throw new Error('That file is not in "2 Ready for Claude".');
  return file;
}

/** Saves a score and feedback you changed in the viewer (into the Claude Grades Sheet, where Send picks it up). */
function webSaveGrade(run, code, score, fb) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const gs = claudeGradesSheet_();
    if (!gs) return { ok: false, error: 'The Claude Grades Sheet could not be found.' };
    const data = gs.getDataRange().getValues();
    const s = String(score).trim();
    const value = s !== '' && !isNaN(Number(s)) ? Number(s) : s;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === run && String(data[i][1]).trim() === code) {
        gs.getRange(i + 1, 3, 1, 2).setValues([[value, String(fb || '')]]);
        // version 26: a score you type yourself takes this student off the curve
        if (String(data[i][6] || '').trim() === CURVE_LABEL && String(value) !== String(data[i][2])) {
          gs.getRange(i + 1, 7).setValue(CURVE_BY_HAND);
          return { ok: true, text: 'Saved. You changed a curved score, so this student is off the curve now (your score stays as you typed it). It goes to Canvas the next time you click Send.' };
        }
        return { ok: true, text: 'Saved. It goes to Canvas the next time you click Send.' };
      }
    }
    gs.appendRow([run, code, value, String(fb || ''), 'Added by you in the app']);
    return { ok: true, text: 'Saved. It goes to Canvas the next time you click Send.' };
  } finally {
    lock.releaseLock();
  }
}

/** First word of a question label, for matching marks and Review rows: "Q4 Explain tides" -> "q4". */
function qKey_(q) { return String(q || '').trim().split(/[ .:)]/)[0].toLowerCase(); }

/** A mark's points and points possible, from its columns (or its text like "1/2"). */
function markPoints_(r) {
  const t = String(r[6] || '').match(/([0-9.]+)\s*\/\s*([0-9.]+)/);
  let possible = num_(r[9]);
  if (possible === null && t) possible = Number(t[2]);
  let points = num_(r[8]);
  const kind = String(r[5] || '').toLowerCase().trim();
  if (points === null) points = kind === 'check' ? possible : kind === 'x' ? 0 : (t ? Number(t[1]) : null);
  return { points: points, possible: possible };
}

/**
 * You changed a question's mark in the viewer: full credit, no credit, or points.
 * The mark changes and the student's score moves by the difference. If the question is also on the
 * Review tab, it counts as your Review decision (so nothing is counted twice).
 */
function webOverrideMark(run, code, row, question, points) {
  const book = claudeGradesBook_();
  const sh = book ? book.getSheetByName(MARKS_TAB) : null;
  if (!sh) return { ok: false, error: 'No marks for this test.' };
  const r = sh.getRange(Number(row), 1, 1, MARKS_HEADERS.length).getValues()[0];
  if (String(r[0]).trim() !== run || String(r[1]).trim() !== code || String(r[7]) !== String(question)) return { ok: false, error: 'The marks changed. Go back home and open See the work again.' };
  const mp = markPoints_(r);
  const p = num_(points);
  if (p === null || p < 0 || (mp.possible !== null && p > mp.possible)) return { ok: false, error: 'Points have to be a number from 0 to ' + (mp.possible === null ? 'the points possible' : mp.possible) + '.' };
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, h:mm a');
  let score = '', fb, rubric;
  // Is this question waiting (or decided) on the Review tab? Then this is the Review decision.
  const rv = book.getSheetByName(REVIEW_TAB);
  let reviewRow = -1;
  if (rv) rv.getDataRange().getValues().forEach((x, i) => { if (i && String(x[0]).trim() === run && String(x[1]).trim() === code && qKey_(x[2]) === qKey_(question)) reviewRow = i + 1; });
  if (reviewRow > 0) {
    const x = rv.getRange(reviewRow, 1, 1, 3).getValues()[0];
    const out = reviewDecide(reviewRow, { assignment: run, code: code, question: String(x[2]) }, p);
    score = out.score; fb = out.fb; rubric = out.rubric;
  } else {
    const before = mp.points === null ? 0 : mp.points;
    const grades = claudeGradesSheet_();
    const data = grades.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === run && String(data[i][1]).trim() === code && num_(data[i][2]) !== null) {
        const moved = applyDelta_(grades, i + 1, data[i], p - before, question, p);   // version 26: feedback, breakdown and curve follow
        score = String(moved.score); fb = moved.fb; rubric = moved.rubric;
        break;
      }
    }
  }
  const possible = mp.possible;
  const kind = possible !== null && p === possible ? 'check' : p === 0 ? 'x' : 'partial';
  sh.getRange(Number(row), 6, 1, 6).setValues([[kind, kind === 'partial' ? p + '/' + possible : '', String(question), p, possible === null ? '' : possible, stamp]]);
  return { ok: true, mark: kind, text: kind === 'partial' ? p + '/' + possible : '', points: p, possible: possible, score: score, changed: stamp, fb: fb, rubric: rubric };
}

/* ---------- version 26: square root curve for tests ---------- */
/*
 * Claude Grades Sheet, grades tab: column F keeps the raw score, column G says "Square root" for a curved row
 * (or "Changed by you" once you typed your own score). Score (column C) is the curved score, which is what
 * Send puts in Canvas. Curved score = total x square root of (raw / total), to one decimal.
 */
const CURVE_LABEL = 'Square root';
const CURVE_BY_HAND = 'Changed by you';
const CURVE_PREFIX_RE = /^\s*(?:Raw\s+[0-9.]+\s*\/\s*[0-9.]+\s*,\s*curved to\s+[0-9.]+\s*\/\s*[0-9.]+\s*\.\s*|[0-9.]+\s*\/\s*[0-9.]+\s*\.\s*)/i;

/** A test row's points possible: the sum of "/n" in the rubric breakdown ("Q1 1/1, Q2 0.5/2"), else the "x/total" at the start of the feedback. */
function curveTotal_(r) {
  const parts = String(r[4] || '').match(/[0-9.]+\s*\/\s*[0-9.]+/g);
  if (parts && /^\s*Q\d+/i.test(String(r[4]))) {
    const t = parts.reduce((s, x) => s + Number(x.split('/')[1]), 0);
    if (t > 0) return Math.round(t * 100) / 100;
  }
  const m = String(r[3] || '').match(/^\s*(?:Raw\s+)?[0-9.]+\s*\/\s*([0-9.]+)/i);
  return m && Number(m[1]) > 0 ? Number(m[1]) : null;
}

/** Is this grades-tab row a test (question-by-question breakdown)? */
function isTestRow_(r) { return /^\s*Q\d+\s+[0-9.]+\s*\/\s*[0-9.]+/i.test(String(r[4] || '')); }

function sqrtCurve_(raw, total) {
  raw = Math.max(0, Math.min(Number(raw) || 0, total));
  return Math.round(total * Math.sqrt(raw / total) * 10) / 10;
}

function curveNum_(n) { return String(Math.round(Number(n) * 100) / 100); }

/** Feedback with "Raw 6.5/16, curved to 10.2/16." in front (replacing "6.5/16." or an older curve line). */
function curveFeedback_(fb, raw, curved, total) {
  const rest = String(fb || '').replace(CURVE_PREFIX_RE, '');
  return 'Raw ' + curveNum_(raw) + '/' + curveNum_(total) + ', curved to ' + curveNum_(curved) + '/' + curveNum_(total) + '.' + (rest ? ' ' + rest : '');
}

/** Feedback back to "6.5/16. ..." */
function uncurveFeedback_(fb, raw, total) {
  const rest = String(fb || '').replace(CURVE_PREFIX_RE, '');
  return curveNum_(raw) + '/' + curveNum_(total) + '.' + (rest ? ' ' + rest : '');
}

/** The breakdown with one question's points changed ("Q10 0.5/1 (Review)" -> "Q10 1/1"). question like "Q10 Arrows..." or "Q10". */
function breakdownSet_(text, question, points) {
  const q = qKey_(question);
  if (!/^q\d+$/.test(q)) return String(text || '');
  const re = new RegExp('(^|,\\s*)(' + q + ')\\s+[0-9.]+\\s*/\\s*([0-9.]+)(?:\\s*\\(Review\\))?', 'i');
  return String(text || '').replace(re, (m, pre, name, poss) => pre + name + ' ' + curveNum_(points) + '/' + poss);
}

/** A question's points in the breakdown, or null. */
function breakdownGet_(text, question) {
  const q = qKey_(question);
  if (!/^q\d+$/.test(q)) return null;
  const m = String(text || '').match(new RegExp('(?:^|,\\s*)' + q + '\\s+([0-9.]+)\\s*/', 'i'));
  return m ? Number(m[1]) : null;
}

/**
 * Moves one grades-tab row's score by delta points (a Review choice or a mark you changed). rowNum is the
 * Sheet row (1-based), r that row's values, question (optional) the question that changed and points its new points.
 * Version 26: the feedback's "6.5/16." and the breakdown move with the score (before, the comment kept the
 * old number). On a curved row the raw score moves and the curved score follows.
 * Returns { score, fb, rubric }.
 */
function applyDelta_(grades, rowNum, r, delta, question, points) {
  let rubric = String(r[4] || '');
  if (question && points !== undefined && points !== null) rubric = breakdownSet_(rubric, question, points);
  const total = isTestRow_(r) ? curveTotal_(r) : null;
  if (String(r[6] || '').trim() === CURVE_LABEL && num_(r[5]) !== null && total) {
    const raw = Math.max(0, Math.round((num_(r[5]) + delta) * 100) / 100);
    const curved = sqrtCurve_(raw, total);
    const fb = curveFeedback_(r[3], raw, curved, total);
    grades.getRange(rowNum, 3, 1, 4).setValues([[curved, fb, rubric, raw]]);
    return { score: curved, fb: fb, rubric: rubric };
  }
  const score = Math.round((num_(r[2]) + delta) * 100) / 100;
  let fb = String(r[3] || '');
  if (total && String(r[6] || '').trim() !== CURVE_BY_HAND && /^\s*[0-9.]+\s*\/\s*[0-9.]+\s*\./.test(fb)) fb = uncurveFeedback_(fb, score, total);
  grades.getRange(rowNum, 3, 1, 3).setValues([[score, fb, rubric]]);
  return { score: score, fb: fb, rubric: rubric };
}

/**
 * The card's "Square root curve" button. on = true curves every graded test row for this assignment;
 * on = false puts the raw scores back. Through rpc.
 */
function webCurveTest(run, on) {
  run = String(run || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const gs = claudeGradesSheet_();
    if (!gs) return { ok: false, error: 'The Claude Grades Sheet could not be found.' };
    const head = gs.getRange(1, 6, 1, 2).getValues()[0];
    if (!String(head[0]).trim() && !String(head[1]).trim()) gs.getRange(1, 6, 1, 2).setValues([['Raw score (before curve)', 'Curve']]);
    const data = gs.getRange(1, 1, gs.getLastRow(), 7).getValues();
    let changed = 0, skipped = 0, byHand = 0, already = 0, low = null, high = null;
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (String(r[0]).trim() !== run || !String(r[1]).trim()) continue;
      const tag = String(r[6] || '').trim();
      if (on) {
        if (tag === CURVE_LABEL) { already++; continue; }
        if (tag === CURVE_BY_HAND) { byHand++; continue; }
        const raw = num_(r[2]), total = curveTotal_(r);
        if (raw === null || !total || !isTestRow_(r)) { skipped++; continue; }
        const curved = sqrtCurve_(raw, total);
        gs.getRange(i + 1, 3, 1, 5).setValues([[curved, curveFeedback_(r[3], raw, curved, total), r[4], raw, CURVE_LABEL]]);
        changed++;
        low = low === null ? curved / total : Math.min(low, curved / total);
        high = high === null ? curved / total : Math.max(high, curved / total);
      } else {
        if (tag !== CURVE_LABEL) { if (tag === CURVE_BY_HAND) byHand++; continue; }
        const raw = num_(r[5]), total = curveTotal_(r);
        if (raw === null || !total) { skipped++; continue; }
        gs.getRange(i + 1, 3, 1, 5).setValues([[raw, uncurveFeedback_(r[3], raw, total), r[4], '', '']]);
        changed++;
      }
    }
    SpreadsheetApp.flush();
    log_(run, '-', on ? 'Square root curve' : 'Curve undone', changed + ' score(s) ' + (on ? 'curved' : 'put back to raw') + ' in the app.');
    const extra = [];
    if (already) extra.push(already + ' were already curved.');
    if (byHand) extra.push(byHand + ' you changed by hand ' + (byHand === 1 ? 'was' : 'were') + ' left as you typed ' + (byHand === 1 ? 'it' : 'them') + '.');
    if (skipped) extra.push(skipped + ' had no question-by-question score, so ' + (skipped === 1 ? 'it was' : 'they were') + ' left alone.');
    let text;
    if (on) {
      text = changed ? 'Curved ' + changed + ' score' + (changed === 1 ? '' : 's') + '. Curved grades now run from ' + Math.round(low * 100) + '% to ' + Math.round(high * 100) + '%. Each student\'s feedback shows the raw score and the curved one. Click Send to put them in Canvas.'
        : 'Nothing new to curve.';
    } else {
      text = changed ? 'Put ' + changed + ' score' + (changed === 1 ? '' : 's') + ' back to the raw score. Canvas never lowers a grade it already has, so if the curved grades were sent, change those in Canvas by hand.'
        : 'Nothing was curved, so nothing changed.';
    }
    return { ok: true, text: text + (extra.length ? ' ' + extra.join(' ') : ''), changed: changed };
  } finally {
    lock.releaseLock();
  }
}

function webDismissCheck(run, code, file) {
  const props = PropertiesService.getDocumentProperties();
  const k = 'CHK::' + run;
  const cur = String(props.getProperty(k) || '');
  props.setProperty(k, cur + (cur ? '\n' : '') + code + '|' + (file || '-'));
  return { ok: true };
}

/**
 * A file the tool couldn't match: you pick the student. The file is renamed to that student's code,
 * and any grade, review or marks Rowan wrote under the old code move with it.
 */
function webLabelUnmatched(run, code, studentId) {
  // Version 33: a scanned test keeps its code; only the Key learns whose it is
  const quickRow = ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1).filter(r => String(r[0]) === String(run) && String(r[1]) === String(code) && isQuickRow_(r))[0];
  if (quickRow) {
    const m = webMatchTests(run, [{ code: code, studentId: studentId }]);
    if (!m.ok) return m;
    if (m.skipped.length) return { ok: false, error: m.skipped[0] };
    return { ok: true, text: 'Matched. The test keeps its code, ' + code + '.' + (m.notes.length ? ' ' + m.notes.join(' ') : '') };
  }
  const roster = readRoster_();
  const s = roster.filter(x => x.id === String(studentId))[0];
  if (!s) return { ok: false, error: 'Pick a student from the list.' };
  const real = ensureCodes_(run, roster)[studentKey_(s)];
  const f = folders_();
  let readyFo = null;
  const it = f.ready.getFoldersByName(run);
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) readyFo = x; }
  if (readyFo) codedFiles_(readyFo).filter(x => x.code === code).forEach(x => {
    const fl = DriveApp.getFileById(x.id);
    const parent = fl.getParents().next();
    fl.setName(nextOutName_(real, x.name.slice(x.name.lastIndexOf('.')), parent));
  });
  const book = claudeGradesBook_();
  if (book) [book.getSheets()[0], book.getSheetByName(REVIEW_TAB), book.getSheetByName(MARKS_TAB)].forEach(sh => {
    if (!sh) return;
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) if (String(data[i][0]).trim() === run && String(data[i][1]).trim() === code) sh.getRange(i + 1, 2).setValue(real);
  });
  deleteRows_(ss_().getSheetByName(TAB_KEY), r => r[0] === run && String(r[1]) === code && /^UNMATCHED: /.test(String(r[2])), 2);
  bumpKey_(run, real, 'renamed', 'Was unmatched file ' + code + ', matched in the app.');
  log_(run, real, 'Matched in the app', 'Was ' + code + '.');
  return { ok: true, text: 'Matched. That file is now ' + real + '.' };
}

/**
 * Version 21: moves one coded file to the student you pick (fixes a wrong or missing match).
 * Its grade, Review and Marks rows go with it when the old code has no other files and the new
 * student has no grade yet. Called from the page through the starter's rpc().
 */
function webMoveFile(run, fileId, studentId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    run = String(run || '');
    const roster = readRoster_();
    const s = roster.filter(x => x.id === String(studentId))[0];
    if (!s) return { ok: false, error: 'Pick a student from the list.' };
    const real = ensureCodes_(run, roster)[studentKey_(s)];
    const f = folders_();
    let readyFo = null;
    const it = f.ready.getFoldersByName(run);
    while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) readyFo = x; }
    if (!readyFo) return { ok: false, error: 'This assignment has no folder in "2 Ready for Claude".' };
    const files = codedFiles_(readyFo);
    const me = files.filter(x => x.id === String(fileId))[0];
    if (!me) return { ok: false, error: 'That file is not in "2 Ready for Claude/' + run + '" any more. Close See the work and open it again.' };
    const from = me.code;
    if (from === real) return { ok: true, text: 'That file already belongs to ' + s.raw + '.' };
    const file = DriveApp.getFileById(me.id);
    const parent = file.getParents().next();
    const newName = nextOutName_(real, me.name.slice(me.name.lastIndexOf('.')), parent);
    file.setName(newName);
    const others = files.filter(x => x.code === from && x.id !== me.id).length;
    let note = '';
    const book = claudeGradesBook_();
    if (others) {
      note = ' ' + from + ' still has other files, so its grade stayed where it was. Check both scores.';
    } else if (book) {
      const gs = book.getSheets()[0];
      const g = gs.getDataRange().getValues();
      const has = c => g.some((r, i) => i && String(r[0]).trim() === run && String(r[1]).trim() === c && String(r[2]) !== '');
      if (has(real) && has(from)) {
        note = ' ' + s.raw + ' already had a grade, so the grade from this file was left under ' + from + '. Check the score.';
      } else {
        [gs, book.getSheetByName(REVIEW_TAB), book.getSheetByName(MARKS_TAB)].forEach(sh => {
          if (!sh) return;
          const data = sh.getDataRange().getValues();
          for (let i = 1; i < data.length; i++) if (String(data[i][0]).trim() === run && String(data[i][1]).trim() === from) sh.getRange(i + 1, 2).setValue(real);
        });
      }
    }
    if (!others) deleteRows_(ss_().getSheetByName(TAB_KEY), r => r[0] === run && String(r[1]) === from && /^UNMATCHED: /.test(String(r[2])), 2);
    bumpKey_(run, real, newName, 'File moved here from ' + from + ' in the app.');
    log_(run, real, 'Moved in the app', 'Was ' + from + '. Now ' + newName + '.');
    return { ok: true, code: real, text: 'Moved. That file now belongs to ' + s.raw + ' (' + real + ').' + note };
  } finally {
    lock.releaseLock();
  }
}

/** The class list for Settings: names, nicknames to hide, and "full name only". */
function webRosterList() {
  const sh = ss_().getSheetByName(TAB_ROSTER);
  return sh.getDataRange().getValues().slice(1).map((r, i) => ({ row: i + 2, name: String(r[0] || ''), id: String(r[1] || ''), nick: String(r[2] || ''), full: /^y/i.test(String(r[3] || '')) }))
    .filter(x => x.name);
}
function webRosterSave(row, id, nick, full) {
  const sh = ss_().getSheetByName(TAB_ROSTER);
  const r = sh.getRange(Number(row), 1, 1, 4).getValues()[0];
  if (String(r[1]) !== String(id)) return { ok: false, error: 'The class list changed. Close Settings and open it again.' };
  sh.getRange(Number(row), 3, 1, 2).setValues([[String(nick || ''), full ? 'Y' : '']]);
  return { ok: true };
}

function viewerHtml_(run) {
  return '<!doctype html><html><head><meta charset="utf-8">' +
    '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Caveat:wght@600;700&display=swap">' +
    pdfHead_(false, run) + '</head>' + VIEWER_PAGE_HTML + '</html>';
}

const VIEWER_PAGE_HTML = `
<body>
<style>
  :root{--fg:#17202e;--muted:#566376;--line:#d8dee8;--soft:#f2f4f8;--blue:#23395d;--blue-soft:#e6ebf5;--green:#0b6e5f;--green-soft:#e0f2ee;--red:#b42318;--amber:#8a5a00;--amber-soft:#fff3d1}
  *{box-sizing:border-box}
  body{margin:0;font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;font-size:14px;color:var(--fg);height:100vh;display:flex;flex-direction:column;background:#fff}
  .top{display:flex;align-items:center;gap:10px;padding:8px 14px;border-bottom:1px solid var(--line);flex-wrap:wrap}
  .top select{font-size:14px;padding:5px}
  .top .who{font-weight:bold;font-size:15px}
  button{font-size:13px;padding:6px 11px;border-radius:7px;border:1px solid var(--line);background:#fff;cursor:pointer;color:var(--fg)}
  button.go{background:var(--blue);border-color:var(--blue);color:#fff;font-weight:bold}
  button:disabled{opacity:.45;cursor:default}
  .grid{flex:1;display:grid;grid-template-columns:220px 1fr 330px;min-height:0}
  .grid>*{min-height:0;overflow:auto}
  .list{border-right:1px solid var(--line);background:var(--soft)}
  .list div{padding:8px 12px;border-bottom:1px solid var(--line);cursor:pointer;display:flex;justify-content:space-between;gap:6px}
  .list div.on{background:var(--blue-soft);font-weight:bold}
  .list .s{color:var(--muted);font-weight:normal}
  .list .dot{color:var(--amber);font-weight:bold}
  .pages{background:#e9edf2;padding:14px}
  .pg{position:relative;margin:0 auto 14px;max-width:860px;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.2)}
  .pg canvas,.pg img{width:100%;display:block}
  .pg .no{position:absolute;left:8px;top:6px;font-size:11px;color:var(--muted);background:rgba(255,255,255,.85);padding:1px 5px;border-radius:3px}
  .coverbar{position:sticky;top:0;z-index:8;margin:0 auto 12px;max-width:860px;background:var(--amber-soft);color:#4a2f00;border:1px solid #f3d9a7;border-radius:10px;padding:10px 12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  .coverbar span{flex:1;min-width:200px}
  .covering .pg{cursor:crosshair;user-select:none}
  .covering .mk{pointer-events:none}
  .cbox{position:absolute;background:rgba(255,255,255,.92);outline:2px solid var(--red);z-index:4}
  .cbox b{position:absolute;right:-11px;top:-11px;width:22px;height:22px;line-height:22px;text-align:center;border-radius:50%;background:var(--red);color:#fff;font-size:14px;cursor:pointer}
  .mk{position:absolute;transform:translate(-50%,-50%);font-family:Caveat,'Comic Sans MS',cursive;color:var(--red);font-weight:700;line-height:1;white-space:nowrap;pointer-events:auto}
  .mk.check,.mk.x{font-size:44px}
  .mk.partial{font-size:34px}
  .mk.note{font-size:26px;transform:translate(0,-50%);white-space:normal;max-width:34%}
  .mk.score{font-size:46px;border:3px solid var(--red);border-radius:50%;padding:6px 14px}
  .mk.wait{color:var(--amber)}
  .mk.click{cursor:pointer;border-radius:8px;padding:0 4px}
  .mk.click:hover{background:rgba(197,34,31,.08);outline:2px dashed rgba(197,34,31,.5)}
  .mk.mine{text-decoration:underline;text-decoration-thickness:2px}
  .pop{position:absolute;z-index:5;background:#fff;border:1px solid var(--line);box-shadow:0 6px 24px rgba(0,0,0,.2);border-radius:10px;padding:10px 12px;width:300px;font-size:13px}
  .pop .r{display:flex;gap:6px;flex-wrap:wrap;margin-top:8px}
  .pop input{width:80px;font-size:14px;padding:5px;border:1px solid var(--line);border-radius:6px}
  .pop .close{position:absolute;right:6px;top:4px;border:0;font-size:18px;padding:0 6px;background:none}
  .pop .pmsg{color:var(--red);margin-top:6px;min-height:14px}
  .side{border-left:1px solid var(--line);padding:14px 16px}
  .side h3{margin:0 0 4px;font-size:18px}
  .side label{display:block;font-weight:bold;font-size:12px;color:var(--muted);text-transform:uppercase;letter-spacing:.04em;margin:14px 0 4px}
  .side input,.side textarea,.side select{width:100%;font-size:14px;padding:7px;border:1px solid var(--line);border-radius:7px;font-family:inherit}
  .side input.score{width:90px;font-size:18px;font-weight:bold}
  .muted{color:var(--muted);font-size:13px}
  .box{border-radius:8px;padding:9px 11px;margin-top:8px;line-height:1.4}
  .box.amber{background:var(--amber-soft);color:#4a2f00}
  .box.soft{background:var(--soft)}
  .box button{margin-top:6px}
  .msg{min-height:18px;margin-top:8px;font-weight:bold;color:var(--green)}
  .msg.err{color:var(--red)}
  .center{padding:50px;text-align:center;color:var(--muted)}
  .files{display:flex;gap:6px;flex-wrap:wrap;margin-top:6px}
  .files button.on{background:var(--blue-soft);border-color:#c6d9fb}
  iframe{width:100%;height:80vh;border:0;background:#fff}
  button{font-family:inherit}
  button:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
</style>
<div class="top">
  <select id="filter" aria-label="Show">
    <option value="all">Everyone</option><option value="flag">Flagged to look over</option><option value="review">Waiting for your review</option><option value="ungraded">Not graded yet</option>
  </select>
  <button id="prev" type="button">&#8592; Previous student</button>
  <span class="who" id="who"></span>
  <button id="next" type="button">Next student &#8594;</button>
  <span class="muted" id="count"></span>
</div>
<div class="grid">
  <div class="list" id="list"></div>
  <div class="pages" id="pages"><div class="center">Loading...</div></div>
  <div class="side" id="side"></div>
</div>
<script>
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function call(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(ok, no){ var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, args); }); }
function errText(e){ return (e && e.message) ? e.message : String(e); }
var D = null, people = [], shown = [], at = 0, fileAt = 0, drawing = 0;

/* Version 21: the data can be loaded again (after a file is moved) without reloading the page */
function loadData(showCode){
  return call('viewerData', RUN).then(function(d){
    D = d;
    var by = {};
    d.files.forEach(function(f){ (by[f.code] = by[f.code] || []).push(f); });
    people = Object.keys(by).map(function(c){ return { code: c, files: by[c] }; });
    Object.keys(d.grades).forEach(function(c){ if (!by[c]) people.push({ code: c, files: [] }); });
    people.sort(function(a, b){ return nameOf(a.code).localeCompare(nameOf(b.code)); });
    $('filter').onchange = function(){ at = 0; build(); };
    if (showCode) { $('filter').value = 'all'; shown = people; var k = people.map(function(p){ return p.code; }).indexOf(showCode); at = k > -1 ? k : 0; fileAt = 0; }
    build();
  }).catch(function(e){ $('pages').innerHTML = ''; $('pages').appendChild(el('div', 'center', errText(e))); });
}
loadData();

/* Version 21: pick a student for a file (a wrong match, or one the tool couldn't match) */
function studentPicker(box, file, label){
  var sel = el('select'); sel.appendChild(el('option', '', 'Pick the student...')); sel.options[0].value = '';
  D.students.forEach(function(st){ var o = el('option', '', st.label); o.value = st.id; sel.appendChild(o); });
  var mb = el('button', 'go', label); mb.type = 'button';
  var msg = el('div', 'msg');
  mb.onclick = function(){
    if (!sel.value) { msg.className = 'msg err'; msg.textContent = 'Pick the student first.'; return; }
    mb.disabled = true; msg.className = 'msg'; msg.textContent = 'Moving...';
    call('rpc', 'webMoveFile', [RUN, file.id, sel.value]).then(function(r){
      if (!r || !r.ok) { mb.disabled = false; msg.className = 'msg err'; msg.textContent = (r && r.error) || 'That did not work. Try again.'; return; }
      FILES = {}; FILE_ORDER = [];
      loadData(r.code).then(function(){ alertMsg(r.text); });
    }).catch(function(e){ mb.disabled = false; msg.className = 'msg err'; msg.textContent = errText(e); });
  };
  var up = el('button', '', 'Student not in the list? Update the class list'); up.type = 'button'; up.style.marginTop = '6px';
  up.onclick = function(){
    up.disabled = true; up.textContent = 'Updating from Canvas...';
    call('webUpdateRoster', '').then(function(r){
      up.textContent = (r && r.ok) ? r.text : ((r && r.error) || 'Could not update.');
      return call('viewerData', RUN).then(function(d){ D.students = d.students; sel.innerHTML = ''; sel.appendChild(el('option', '', 'Pick the student...')); sel.options[0].value = '';
        D.students.forEach(function(st){ var o = el('option', '', st.label); o.value = st.id; sel.appendChild(o); }); });
    }).catch(function(e){ up.textContent = errText(e); });
  };
  box.appendChild(sel); box.appendChild(mb); box.appendChild(el('br')); box.appendChild(up); box.appendChild(msg);
}

function nameOf(c){ var n = D && D.names && D.names[c]; return n || (D && D.unmatched[c] !== undefined ? 'Not matched yet' : c); }
function waiting(c){ return (D.review[c] || []).filter(function(r){ return r.eric === null; }).length; }
function flagged(c){ return (D.checks[c] || []).length || D.unmatched[c] !== undefined; }
function build(){
  var f = $('filter').value;
  shown = people.filter(function(p){ return f === 'all' || (f === 'flag' && flagged(p.code)) || (f === 'review' && waiting(p.code)) || (f === 'ungraded' && !D.grades[p.code]); });
  var l = $('list'); l.innerHTML = '';
  if (!shown.length) { l.appendChild(el('div', 'muted', 'Nobody here.')); $('pages').innerHTML = ''; $('pages').appendChild(el('div', 'center', people.length ? 'Nothing matches this filter.' : 'No coded files yet.')); $('side').innerHTML = ''; $('who').textContent = ''; $('count').textContent = ''; return; }
  if (at >= shown.length) at = shown.length - 1;
  renderList();
  show();
}
function renderList(){
  var l = $('list'); l.innerHTML = '';
  shown.forEach(function(p, i){
    var r = el('div', i === at ? 'on' : '');
    var left = el('span', '', nameOf(p.code)); if (flagged(p.code) || waiting(p.code)) left.appendChild(el('span', 'dot', ' •'));
    r.appendChild(left); r.appendChild(el('span', 's', D.grades[p.code] ? D.grades[p.code].score : '–'));
    r.onclick = function(){ at = i; fileAt = 0; build(); };
    l.appendChild(r);
  });
}

/* Version 17: files are kept once loaded, and the next and previous students load in the background */
var FILES = {}, FILE_ORDER = [];
/* Version 25: files come straight from Drive to this browser (fast); the old way is the backup */
var TOKEN_P = null, TOKEN_AT = 0;
function token(){ if (TOKEN_P && Date.now() - TOKEN_AT < 40 * 60 * 1000) return TOKEN_P; TOKEN_AT = Date.now(); TOKEN_P = call('rpc', 'webDriveToken', []).catch(function(e){ TOKEN_P = null; throw e; }); return TOKEN_P; }
function driveBytes(id){
  return token().then(function(t){ return fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?alt=media', { headers: { Authorization: 'Bearer ' + t } }); })
    .then(function(r){ if (!r.ok) throw new Error('Drive ' + r.status); return r.arrayBuffer(); }).then(function(b){ return new Uint8Array(b); });
}
function mimeOf(id){ var m = 'application/pdf'; (D && D.files || []).forEach(function(f){ if (f.id === id && f.mime) m = f.mime; }); return m; }
function getFile(id){
  if (!FILES[id]) {
    FILES[id] = driveBytes(id).then(function(bytes){ return { id: id, mime: mimeOf(id), bytes: bytes }; }).catch(function(){ return slowFile(id); });
    FILE_ORDER.push(id);
    while (FILE_ORDER.length > 12) { var old = FILE_ORDER.shift(); if (old !== id) delete FILES[old]; }
  }
  return FILES[id];
}
function slowFile(id){
  {
    return call('viewerFile', id).then(function(f){
      if (f.data || !f.size || f.size > 60 * 1024 * 1024) return f;   // version 22: big files come in 4.5 MB pieces
      var CH = 4718592, parts = [], start = 0;
      function next(){
        if (start >= f.size) { f.data = parts.join(''); return f; }
        var s0 = start; start += CH;
        return call('rpc', 'viewerFileChunk', [id, s0, CH]).then(function(b){ parts.push(b); return next(); });
      }
      return next();
    }).catch(function(e){ delete FILES[id]; throw e; });
  }
}
function prefetch(){
  [at + 1, at - 1, at + 2].forEach(function(i){ var q = shown[i]; if (q && q.files[0]) getFile(q.files[0].id).catch(function(){}); });
}
var PAGES = {}, COVER = null;
function show(){
  var p = shown[at];
  PAGES = {}; COVER = null;
  $('who').textContent = nameOf(p.code) + (nameOf(p.code) !== p.code ? '  (' + p.code + ')' : ''); $('count').textContent = (at + 1) + ' of ' + shown.length;
  $('prev').disabled = at === 0; $('next').disabled = at >= shown.length - 1;
  side(p);
  var pages = $('pages'); pages.innerHTML = '';
  var file = p.files[fileAt];
  if (!file) { pages.appendChild(el('div', 'center', 'No coded file for this student (it may have been moved or finished).')); return; }
  pages.appendChild(el('div', 'center', 'Loading the pages...'));
  var mine = ++drawing;
  setTimeout(prefetch, 400);
  getFile(file.id).then(function(f){
    if (mine !== drawing) return;
    pages.innerHTML = '';
    if (!f.data && !f.bytes) { var fr = el('iframe'); fr.src = 'https://drive.google.com/file/d/' + f.id + '/preview'; fr.title = 'Student work'; pages.appendChild(fr); return; }
    if (f.mime.indexOf('image/') === 0) { var pg = el('div', 'pg'); pg.dataset.num = '1'; var im = el('img'); im.src = f.bytes ? URL.createObjectURL(new Blob([f.bytes], { type: f.mime })) : 'data:' + f.mime + ';base64,' + f.data; pg.appendChild(im); pages.appendChild(pg); PAGES[1] = { img: im, pg: pg }; addMarks(pg, p.code, 1); return; }
    var bytes = f.bytes ? f.bytes.slice() : null;   // a copy: pdf.js takes over the one it's given
    if (!bytes) { var raw = atob(f.data); bytes = new Uint8Array(raw.length); for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i); }
    openPdf(bytes).then(function(doc){
      var n = 0;
      function one(){
        if (mine !== drawing || n >= doc.numPages) return;
        n++;
        var num = n;
        return doc.getPage(num).then(function(page){
          var w = Math.max(320, Math.min(860, pages.clientWidth - 28));
          var base = page.getViewport({ scale: 1 });
          var ratio = window.devicePixelRatio || 1;
          var vp = page.getViewport({ scale: (w / base.width) * ratio });
          var pg = el('div', 'pg'); pg.dataset.num = String(num); PAGES[num] = { page: page, pg: pg }; var cv = el('canvas'); cv.width = vp.width; cv.height = vp.height; pg.appendChild(cv);
          pg.appendChild(el('span', 'no', 'page ' + num + ' of ' + doc.numPages));
          pages.appendChild(pg);
          return page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise.then(function(){ addMarks(pg, p.code, num); return one(); });
        });
      }
      return one();
    }).catch(function(){ pages.innerHTML = ''; var fr = el('iframe'); fr.src = 'https://drive.google.com/file/d/' + f.id + '/preview'; pages.appendChild(fr); });
  }).catch(function(e){ if (mine === drawing) { pages.innerHTML = ''; pages.appendChild(el('div', 'center', 'Could not load: ' + errText(e))); } });
}

/* ---------- version 22: cover a name or face ---------- */
function startCover(p){
  var file = p.files[fileAt];
  if (!file || !Object.keys(PAGES).length) { alertMsg('Wait for the pages to finish loading, then try again.', true); return; }
  if (COVER) return;
  COVER = { code: p.code, file: file, boxes: [] };
  var pages = $('pages'); pages.classList.add('covering');
  var bar = el('div', 'coverbar'); bar.id = 'coverbar';
  bar.appendChild(el('span', '', 'Drag a box over each thing to hide (name, face, signature). Click the x on a box to remove it.'));
  var save = el('button', 'go', 'Paint them out and save'); save.type = 'button'; save.onclick = saveCover;
  var cancel = el('button', '', 'Cancel'); cancel.type = 'button'; cancel.onclick = stopCover;
  bar.appendChild(save); bar.appendChild(cancel);
  pages.insertBefore(bar, pages.firstChild);
  pages.onmousedown = function(e){
    if (!COVER || e.button !== 0) return;
    var pg = e.target.closest ? e.target.closest('.pg') : null;
    if (!pg || e.target.tagName === 'B') return;
    e.preventDefault();
    var r = pg.getBoundingClientRect();
    var x0 = (e.clientX - r.left) / r.width, y0 = (e.clientY - r.top) / r.height;
    var box = { num: Number(pg.dataset.num), x: x0, y: y0, w: 0, h: 0 };
    var d = el('div', 'cbox'); pg.appendChild(d);
    function place(){ d.style.left = (box.x * 100) + '%'; d.style.top = (box.y * 100) + '%'; d.style.width = (box.w * 100) + '%'; d.style.height = (box.h * 100) + '%'; }
    function move(ev){
      var x1 = Math.min(1, Math.max(0, (ev.clientX - r.left) / r.width)), y1 = Math.min(1, Math.max(0, (ev.clientY - r.top) / r.height));
      box.x = Math.min(x0, x1); box.y = Math.min(y0, y1); box.w = Math.abs(x1 - x0); box.h = Math.abs(y1 - y0); place();
    }
    function up(){
      document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
      if (box.w < 0.005 || box.h < 0.003) { d.remove(); return; }
      COVER.boxes.push(box);
      var x = el('b', '', '×'); x.title = 'Remove this box';
      x.onmousedown = function(ev){ ev.stopPropagation(); };
      x.onclick = function(ev){ ev.stopPropagation(); COVER.boxes = COVER.boxes.filter(function(b){ return b !== box; }); d.remove(); };
      d.appendChild(x);
    }
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  };
}
function stopCover(){
  COVER = null;
  var pages = $('pages'); pages.classList.remove('covering'); pages.onmousedown = null;
  var bar = $('coverbar'); if (bar) bar.remove();
  Array.prototype.slice.call(pages.querySelectorAll('.cbox')).forEach(function(b){ b.remove(); });
}
/* Draws each boxed page big, paints the boxes white, and sends the pictures to be saved */
function saveCover(){
  if (!COVER || !COVER.boxes.length) { alertMsg('Drag a box over the name first.', true); return; }
  var c = COVER, nums = {};
  c.boxes.forEach(function(b){ (nums[b.num] = nums[b.num] || []).push(b); });
  var bar = $('coverbar'); bar.querySelectorAll('button').forEach(function(b){ b.disabled = true; }); bar.firstChild.textContent = 'Painting them out and saving...';
  var out = [];
  var chain = Promise.resolve();
  Object.keys(nums).forEach(function(k){
    chain = chain.then(function(){
      var P = PAGES[k], cv = document.createElement('canvas');
      var paint = function(){
        var x = cv.getContext('2d'); x.fillStyle = '#fff';
        nums[k].forEach(function(b){ x.fillRect(Math.floor(b.x * cv.width) - 2, Math.floor(b.y * cv.height) - 2, Math.ceil(b.w * cv.width) + 4, Math.ceil(b.h * cv.height) + 4); });
        out.push({ page: Number(k), jpg: cv.toDataURL('image/jpeg', 0.88).split(',')[1] });
      };
      if (P.img) { cv.width = P.img.naturalWidth; cv.height = P.img.naturalHeight; var x0 = cv.getContext('2d'); x0.fillStyle = '#fff'; x0.fillRect(0, 0, cv.width, cv.height); x0.drawImage(P.img, 0, 0); paint(); return; }
      var base = P.page.getViewport({ scale: 1 });
      var vp = P.page.getViewport({ scale: Math.min(3, 1700 / base.width) });
      cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
      var ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
      return P.page.render({ canvasContext: ctx, viewport: vp }).promise.then(paint);
    });
  });
  chain.then(function(){ return call('rpc', 'webCoverFile', [RUN, c.file.id, out]); }).then(function(r){
    if (!r || !r.ok) throw new Error((r && r.error) || 'That did not save.');
    delete FILES[c.file.id];
    return loadData(c.code).then(function(){ alertMsg(r.text); });
  }).catch(function(e){
    if (!$('coverbar')) return;
    bar.querySelectorAll('button').forEach(function(b){ b.disabled = false; });
    bar.firstChild.textContent = 'Not saved: ' + errText(e) + ' Try again.';
  });
}

/* Rowan's red-pen marks. A mark tied to a question you decided in Review shows your points. */
function addMarks(pg, code, num){
  (D.marks[code] || []).filter(function(m){ return m.page === num && m.x !== null && m.y !== null; }).forEach(function(m){
    var kind = ['check', 'x', 'partial', 'note', 'score'].indexOf(m.mark) > -1 ? m.mark : 'note';
    var text = kind === 'check' ? '✓' : kind === 'x' ? '✗' : m.text;
    var cls = 'mk ' + kind;
    if (kind === 'score' && D.grades[code]) { var tot = String(m.text).match(/[/] *([0-9.]+)/); text = D.grades[code].score + (tot ? '/' + tot[1] : ''); }
    if (m.question) {
      var q = String(m.question).trim().split(/[ .:)]/)[0].toLowerCase();
      var r = (D.review[code] || []).filter(function(x){ return String(x.question).trim().split(/[ .:)]/)[0].toLowerCase() === q; })[0];
      if (r) {
        if (r.eric === null) { cls += ' wait'; text = '? / ' + (r.possible === null ? '' : r.possible); }
        else { text = r.eric + ' / ' + r.possible; cls = 'mk partial'; }
      }
    }
    var d = el('div', cls, text);
    d.style.left = (m.x * 100) + '%'; d.style.top = (m.y * 100) + '%';
    if (m.question && kind !== 'note' && kind !== 'score') { d.classList.add('click'); d.title = 'Click to change ' + m.question; d.onclick = function(e){ e.stopPropagation(); override(pg, code, num, m, d); }; }
    if (m.changed && kind !== 'note' && kind !== 'score') d.classList.add('mine');
    if (kind !== 'note' && kind !== 'check' && kind !== 'x' && m.text && text !== m.text) d.title = m.text;
    pg.appendChild(d);
  });
}

/* Change a question's mark: full credit, no credit, or points */
function override(pg, code, num, m, d){
  var old = document.getElementById('pop'); if (old) old.remove();
  var possible = m.possible;
  if (possible === null) { var t = String(m.text).match(/[/] *([0-9.]+)/); if (t) possible = Number(t[1]); }
  var pop = el('div', 'pop'); pop.id = 'pop';
  pop.appendChild(el('b', '', m.question + (possible !== null ? ' (worth ' + possible + ')' : '')));
  var row = el('div', 'r');
  var mk = function(label, v, cls){ var b = el('button', cls || '', label); b.type = 'button'; b.onclick = function(){ save(v); }; row.appendChild(b); };
  if (possible !== null) mk('Right: full credit (' + possible + ')', possible, 'go');
  mk('Wrong: no credit (0)', 0);
  pop.appendChild(row);
  var r2 = el('div', 'r'); var inp = el('input'); inp.type = 'number'; inp.step = '0.5'; inp.min = '0'; if (possible !== null) inp.max = String(possible); inp.placeholder = 'points';
  var sb = el('button', '', 'Give these points'); sb.type = 'button'; sb.onclick = function(){ if (inp.value !== '') save(Number(inp.value)); };
  inp.onkeydown = function(e){ if (e.key === 'Enter') sb.click(); };
  r2.appendChild(inp); r2.appendChild(sb); pop.appendChild(r2);
  var note = el('div', 'pmsg'); pop.appendChild(note);
  var x = el('button', 'close', '×'); x.type = 'button'; x.onclick = function(){ pop.remove(); }; pop.appendChild(x);
  if (m.x > 0.5) pop.style.right = Math.max(2, 100 - m.x * 100 - 4) + '%'; else pop.style.left = Math.max(2, m.x * 100 - 4) + '%';
  pop.style.top = (m.y * 100 + 3) + '%';
  pg.appendChild(pop);
  function save(v){
    note.textContent = 'Saving...';
    call('webOverrideMark', RUN, code, m.row, m.question, v).then(function(r){
      if (!r.ok) { note.textContent = r.error; return; }
      m.mark = r.mark; m.text = r.text; m.points = r.points; m.possible = r.possible; m.changed = r.changed;
      (D.review[code] || []).forEach(function(q){ if (String(q.question).trim().split(/[ .:)]/)[0].toLowerCase() === String(m.question).trim().split(/[ .:)]/)[0].toLowerCase()) q.eric = r.points; });
      if (r.score !== '' && D.grades[code]) { D.grades[code].score = r.score; D.grades[code].sent = 'Changed since it was sent (Send again)'; }
      if (D.grades[code] && typeof r.fb === 'string') { D.grades[code].fb = r.fb; D.grades[code].rubric = r.rubric || D.grades[code].rubric; }   // version 26
      pop.remove();
      Array.prototype.slice.call(pg.querySelectorAll('.mk')).forEach(function(x){ x.remove(); });
      addMarks(pg, code, num);
      renderList(); side(shown[at]);
      var left = (D.review[code] || []).filter(function(q){ return q.eric === null; }).map(function(q){ return String(q.question).trim().split(/[ .:)]/)[0]; });   // version 26
      alertMsg(m.question + ' changed. ' + code + ' is now ' + (D.grades[code] ? D.grades[code].score : '') + '.' + (left.length ? ' Still waiting on this test: ' + left.join(', ') + ' (the amber ? mark).' : ''));
    }).catch(function(e){ note.textContent = errText(e); });
  }
}

function side(p){
  var s = $('side'); s.innerHTML = '';
  var g = D.grades[p.code];
  s.appendChild(el('h3', '', nameOf(p.code)));
  if (nameOf(p.code) !== p.code) s.appendChild(el('div', 'muted', p.code));
  if (p.files.length > 1) {
    s.appendChild(el('div', 'muted', p.files.length + ' files from this student:'));
    var fl = el('div', 'files');
    p.files.forEach(function(f, i){ var b = el('button', i === fileAt ? 'on' : '', f.name + (f.added ? ' (late)' : '')); b.type = 'button'; b.onclick = function(){ fileAt = i; show(); }; fl.appendChild(b); });
    s.appendChild(fl);
  }
  (D.checks[p.code] || []).forEach(function(c){
    var b = el('div', 'box amber', c.reason);
    if (c.kind === 'look') { var ok = el('button', '', 'Looks fine'); ok.type = 'button'; ok.onclick = function(){ call('webDismissCheck', RUN, c.code, c.file).then(function(){ D.checks[p.code] = D.checks[p.code].filter(function(x){ return x !== c; }); build(); }); }; b.appendChild(el('br')); b.appendChild(ok); }
    s.appendChild(b);
  });
  if (D.unmatched[p.code] !== undefined && p.files[fileAt]) {
    var u = el('div', 'box amber', 'The tool could not tell whose this is (file: ' + D.unmatched[p.code] + '). Who is it? ');
    studentPicker(u, p.files[fileAt], 'Match');
    s.appendChild(u);
  } else if (p.files[fileAt]) {
    var w = el('details'); w.style.marginTop = '10px';
    w.appendChild(el('summary', 'muted', 'Wrong student? Move this file'));
    var wb = el('div', 'box soft'); studentPicker(wb, p.files[fileAt], 'Move it'); w.appendChild(wb);
    s.appendChild(w);
  }
  if (p.files[fileAt]) {   // version 22
    var cvb = el('button', '', 'Cover a name or face'); cvb.type = 'button'; cvb.style.marginTop = '10px';
    cvb.title = 'Drag a box over anything the tool missed; it gets painted out for good';
    cvb.onclick = function(){ startCover(p); };
    s.appendChild(cvb);
  }
  s.appendChild(el('label', '', 'Score'));
  var sc = el('input', 'score'); sc.value = g ? g.score : ''; sc.placeholder = '–'; s.appendChild(sc);
  s.appendChild(el('label', '', 'Feedback (goes to the student)'));
  var fb = el('textarea'); fb.rows = 5; fb.value = g ? g.fb : ''; s.appendChild(fb);
  var save = el('button', 'go', 'Save changes'); save.type = 'button'; save.style.marginTop = '8px'; save.disabled = true;
  sc.oninput = fb.oninput = function(){ save.disabled = (sc.value === (g ? g.score : '') && fb.value === (g ? g.fb : '')); };
  var msg = el('div', 'msg'); msg.id = 'msg';
  save.onclick = function(){
    save.disabled = true; msg.className = 'msg'; msg.textContent = 'Saving...';
    call('webSaveGrade', RUN, p.code, sc.value, fb.value).then(function(r){
      if (!r.ok) { msg.className = 'msg err'; msg.textContent = r.error; return; }
      D.grades[p.code] = { score: sc.value, fb: fb.value, rubric: g ? g.rubric : '', sent: 'Changed since it was sent (Send again)' };
      g = D.grades[p.code];
      msg.textContent = r.text; renderList();
      if (sentLine) sentLine.textContent = 'Canvas: ' + g.sent;
    }).catch(function(e){ msg.className = 'msg err'; msg.textContent = errText(e); });
  };
  s.appendChild(save); s.appendChild(msg);
  var sentLine = el('div', 'muted', g ? 'Canvas: ' + (g.sent || 'Not sent yet') : ''); s.appendChild(sentLine);
  if (!g) s.appendChild(el('div', 'muted', 'Rowan hasn’t graded this one yet.'));
  if (g && g.rubric) { s.appendChild(el('label', '', 'Breakdown')); s.appendChild(el('div', 'box soft', g.rubric)); }
  var rv = D.review[p.code] || [];
  if (rv.length) {
    s.appendChild(el('label', '', 'Rowan wasn’t sure about'));
    rv.forEach(function(r){ s.appendChild(el('div', 'box ' + (r.eric === null ? 'amber' : 'soft'), r.question + ': ' + (r.eric === null ? 'waiting for you (Rowan suggests ' + r.rowan + ' of ' + r.possible + ')' : 'you gave ' + r.eric + ' of ' + r.possible))); });
    if (rv.some(function(r){ return r.eric === null; })) { var go = el('button', '', 'Decide these in Review'); go.type = 'button'; go.style.marginTop = '8px'; go.onclick = function(){ if (parent && parent.openView) parent.openView('review', 'Review what Rowan was not sure about'); }; s.appendChild(go); }
  }
}
function alertMsg(t, bad){ var m = $('msg'); if (m) { m.className = 'msg' + (bad ? ' err' : ''); m.textContent = t; } }

$('prev').onclick = function(){ if (at > 0) { at--; fileAt = 0; build(); } };
$('next').onclick = function(){ if (at < shown.length - 1) { at++; fileAt = 0; build(); } };
document.addEventListener('keydown', function(e){
  if (e.target && /INPUT|TEXTAREA|SELECT/.test(e.target.tagName)) return;
  if (e.key === 'ArrowRight') $('next').click();
  if (e.key === 'ArrowLeft') $('prev').click();
});
</script>
</body>`;

function webHomeHtml_() { return WEB_HOME_HTML; }

const WEB_HOME_HTML = `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Student Work Anonymizer</title>
<style>
  :root{
    --ink:#17202e;--navy:#23395d;--navy-deep:#182a47;--muted:#566376;--line:#d8dee8;--bg:#eef1f6;--card:#fff;--soft:#f2f4f8;
    --teal:#0b6e5f;--teal-soft:#e0f2ee;--signal:#f4b400;--amber:#8a5a00;--amber-soft:#fff3d1;--red:#b42318;--red-soft:#fde8e6;
    /* the names the older windows on this page still use */
    --fg:var(--ink);--blue:var(--navy);--blue-soft:#e6ebf5;--green:var(--teal);--green-soft:var(--teal-soft);
    --font:ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;
    --mono:ui-monospace,"Roboto Mono","SF Mono",Menlo,Consolas,monospace;
  }
  *{box-sizing:border-box}
  html{-webkit-text-size-adjust:100%}
  body{margin:0;font-family:var(--font);font-size:15px;line-height:1.45;color:var(--ink);background:var(--bg)}
  h1,h2,h3,p{margin:0}
  button{font:inherit;color:var(--ink);background:#fff;border:1px solid var(--line);border-radius:8px;padding:8px 14px;cursor:pointer;line-height:1.25}
  button:hover{border-color:#b8c2d1}
  button:focus-visible,a:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible,summary:focus-visible,[role=button]:focus-visible{outline:2px solid var(--navy);outline-offset:2px}
  button.go{background:var(--navy);border-color:var(--navy);color:#fff;font-weight:600}
  button.go:hover{background:var(--navy-deep);border-color:var(--navy-deep)}
  button.small{font-size:13px;padding:6px 10px}
  button.danger{color:var(--red)}
  button.link{border:0;background:none;padding:4px 2px;color:var(--navy);font-weight:600;text-decoration:underline;text-decoration-color:#b8c2d1;text-underline-offset:3px}
  button.link:hover{text-decoration-color:var(--navy)}
  button.link.danger{color:var(--red)}
  button:disabled{opacity:.5;cursor:default}

  /* ---- top bar ---- */
  .bar{background:#fff;border-bottom:1px solid var(--line);position:sticky;top:0;z-index:5}
  .bar .in{max-width:1040px;margin:0 auto;padding:10px 20px;display:flex;align-items:center;gap:14px;flex-wrap:wrap}
  .brand{display:flex;align-items:center;gap:11px;margin-right:auto}
  .mark{display:grid;gap:3px;width:26px}
  .mark i{display:block;height:4px;border-radius:2px;background:#c3ccda}
  .mark i:nth-child(2){height:7px;background:var(--ink);width:78%}
  .mark i:nth-child(3){width:56%}
  .brand h1{font-size:17px;letter-spacing:-.01em}
  .brand .ver{display:block;font-size:12px;color:var(--muted)}
  .pill{display:inline-flex;align-items:center;gap:7px;font-size:13px;padding:6px 11px;border-radius:20px;background:#fff}
  .pill::before{content:"";width:8px;height:8px;border-radius:50%;background:#aab4c3}
  .pill.on::before{background:var(--teal)}
  .pill.off::before{background:var(--signal)}

  main{max-width:1040px;margin:0 auto;padding:22px 20px 70px}
  section{margin-bottom:30px}
  h2{font-size:15px;font-weight:700;margin-bottom:10px}

  /* ---- Up next: the one loud thing on the page ---- */
  .next{background:var(--navy);color:#fff;border-radius:14px;padding:18px 20px 16px}
  .nextHead{display:flex;align-items:baseline;gap:12px;margin-bottom:6px}
  .nextHead h2{font-size:20px;letter-spacing:-.01em;margin:0;margin-right:auto}
  .stamp{font-size:12.5px;color:#b9c6dc}
  .todo{display:flex;align-items:center;gap:14px;padding:11px 0;border-top:1px solid rgba(255,255,255,.16)}
  .todo:first-child{border-top:0}
  .todo .what{flex:1;min-width:0}
  .todo .what b{display:block;font-size:16px;font-weight:600}
  .todo .what span{font-size:13px;color:#c9d4e6}
  .todo button{background:var(--signal);border-color:var(--signal);color:#201600;font-weight:700;white-space:nowrap}
  .todo button:hover{background:#ffc61a;border-color:#ffc61a}
  .todo.later .what b{font-weight:500}
  .todo .tag{font-size:12.5px;color:#c9d4e6;border:1px solid rgba(255,255,255,.3);border-radius:20px;padding:4px 10px;white-space:nowrap}
  .clear{padding:10px 0 4px;font-size:16px}
  .clear span{color:#c9d4e6;font-size:13.5px;display:block}
  .starts{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px;padding-top:14px;border-top:1px solid rgba(255,255,255,.16)}
  .starts button{background:transparent;color:#fff;border-color:rgba(255,255,255,.45)}
  .starts button:hover{border-color:#fff;background:rgba(255,255,255,.08)}
  .next button:focus-visible{outline-color:#fff}

  .banner{background:var(--amber-soft);border:1px solid #f0d58a;color:#4a2f00;border-radius:10px;padding:10px 14px;margin-bottom:16px;display:flex;gap:12px;align-items:center;flex-wrap:wrap}
  .banner span{flex:1;min-width:220px}

  /* ---- assignment cards ---- */
  .card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px 14px;margin-bottom:12px}
  .card .top{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
  .card .name{font-size:17px;font-weight:700;letter-spacing:-.01em;margin-right:auto}
  .chip{font-size:12.5px;padding:3px 10px;border-radius:20px;background:var(--soft);color:var(--muted);white-space:nowrap}
  .chip.you{background:var(--amber-soft);color:var(--amber)}
  .chip.done{background:var(--teal-soft);color:var(--teal)}
  .chip.paper{background:#ecebfb;color:#4b3fb5}
  .track{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));row-gap:12px;margin:16px 0 14px}
  .step{position:relative;padding:22px 10px 0 0;font-size:12.5px;color:var(--muted);min-height:58px}
  .step::before{content:"";position:absolute;top:6px;left:0;right:0;height:2px;background:var(--line)}
  .step:last-child::before{display:none}
  .step::after{content:"";position:absolute;top:0;left:0;width:14px;height:14px;border-radius:50%;background:#fff;border:2px solid #b8c2d1}
  .step b{display:block;font-size:13px;color:var(--ink);font-weight:600}
  .step.done::before{background:var(--teal)}
  .step.done::after{background:var(--teal);border-color:var(--teal)}
  .step.now::after{background:var(--signal);border-color:var(--signal);box-shadow:0 0 0 4px var(--amber-soft)}
  .step.now{color:var(--amber)}
  .step.click{cursor:pointer;border-radius:6px}
  .step.click:hover b{text-decoration:underline}
  .actions{display:flex;gap:6px 14px;flex-wrap:wrap;align-items:center}
  .actions .spacer{flex:1}
  .facts{color:var(--muted);font-size:13.5px}
  .wait{background:var(--soft);color:var(--ink);border-radius:8px;padding:8px 12px;font-size:13.5px}
  .empty{color:var(--muted);padding:34px 20px;text-align:center;background:#fff;border-radius:12px;border:1px dashed #b8c2d1}
  details.older{margin-top:16px}
  details.older summary{cursor:pointer;color:var(--muted);font-size:14px;padding:6px 0}
  details.older .card{background:#f8f9fb}

  /* ---- dialogs ---- */
  .modal{position:fixed;inset:0;background:rgba(15,23,42,.5);display:flex;align-items:center;justify-content:center;z-index:20;padding:16px}
  .modal[hidden]{display:none}
  .dialog{background:#fff;border-radius:14px;width:560px;max-width:100%;max-height:90vh;overflow:auto;padding:22px 24px;box-shadow:0 18px 50px rgba(15,23,42,.28)}
  .dialog.wide{width:860px}
  .pgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(205px,1fr));gap:6px;margin-top:8px}
  .dialog .pcell input.pstd{width:110px;font-size:13px}
  .pcell{display:flex!important;align-items:center;gap:6px;margin:0!important;font-weight:600;font-size:13px}
  .dialog .pcell input{width:58px;padding:5px 6px}
  .ptot{margin-left:auto}
  .qrow{display:grid;grid-template-columns:1fr 290px;gap:14px;align-items:center;padding:10px 0;border-top:1px solid var(--line)}
  .qpic img{width:100%;display:block;border:1px solid var(--line);background:var(--soft);min-height:36px}
  .qpic span{color:var(--muted);font-size:13px}
  .qside select{margin-top:4px}
  .qcode{color:var(--muted);font-size:12.5px}
  .qnote{font-size:12.5px;color:var(--teal);margin-top:3px;min-height:16px}
  .qnote.bad{color:var(--red);font-weight:600}
  .dialog h3{font-size:18px;margin-bottom:12px;letter-spacing:-.01em}
  .dialog p{margin:0 0 10px;line-height:1.5;white-space:pre-wrap}
  .dialog label{display:block;font-weight:600;margin:12px 0 4px;font-size:13.5px}
  .dialog select,.dialog input,.dialog textarea{width:100%;font:inherit;font-size:14.5px;padding:8px 10px;border:1px solid #b8c2d1;border-radius:8px;background:#fff;color:var(--ink)}
  .dialog input[type=checkbox]{width:auto}
  .dialog .row{display:flex;gap:8px;justify-content:flex-end;margin-top:18px;flex-wrap:wrap}
  .dialog .err{color:var(--red);font-weight:600;min-height:18px;margin-top:8px;font-size:13.5px}
  .dialog a{color:var(--navy);font-weight:600}
  .dialog hr{border:0;border-top:1px solid var(--line);margin:16px 0}
  .dialog .hint{color:var(--muted);font-size:13px}
  .spin{display:inline-block;width:16px;height:16px;border:3px solid var(--blue-soft);border-top-color:var(--navy);border-radius:50%;animation:s 1s linear infinite;vertical-align:-3px;margin-right:8px}
  @keyframes s{to{transform:rotate(360deg)}}
  @media (prefers-reduced-motion:reduce){.spin{animation-duration:3s}}

  /* ---- settings ---- */
  .set{display:grid;grid-template-columns:170px 1fr;gap:22px;min-height:380px}
  .set nav{display:flex;flex-direction:column;gap:2px;border-right:1px solid var(--line);padding-right:12px}
  .set nav button{border:0;text-align:left;padding:8px 10px;border-radius:8px;background:none}
  .set nav button:hover{background:var(--soft)}
  .set nav button.on{background:var(--blue-soft);font-weight:700;color:var(--navy)}
  .set .pane h4{margin:0 0 6px;font-size:16px}
  .set .pane > p.hint{margin-bottom:12px}
  .hc{display:grid;grid-template-columns:76px 1fr auto;gap:4px 12px;align-items:start;padding:11px 0;border-top:1px solid var(--line)}
  .hc:first-of-type{border-top:0}
  .hc .st{font-size:12.5px;font-weight:700;border-radius:20px;padding:3px 0;text-align:center}
  .hc .st.good{background:var(--teal-soft);color:var(--teal)}
  .hc .st.warn{background:var(--amber-soft);color:var(--amber)}
  .hc .st.bad{background:var(--red-soft);color:var(--red)}
  .hc .st.note{background:var(--soft);color:var(--muted)}
  .hc b{display:block}
  .hc span.t{color:var(--muted);font-size:13.5px;white-space:pre-wrap}
  @media (max-width:640px){.set{grid-template-columns:1fr}.set nav{flex-direction:row;flex-wrap:wrap;border-right:0;border-bottom:1px solid var(--line);padding:0 0 10px}.track{grid-template-columns:repeat(3,minmax(0,1fr))}.step:nth-child(3)::before{display:none}.todo{flex-wrap:wrap}}

  /* ---- little messages ---- */
  #toasts{position:fixed;left:20px;bottom:20px;z-index:40;display:grid;gap:8px;max-width:min(420px,calc(100vw - 40px))}
  .toast{background:var(--ink);color:#fff;border-radius:10px;padding:10px 14px;font-size:14px;box-shadow:0 8px 24px rgba(15,23,42,.3)}
  .toast.bad{background:var(--red)}

  .view{position:fixed;inset:0;background:#fff;z-index:15;display:flex;flex-direction:column}
  .view[hidden]{display:none}
  .view .vbar{display:flex;align-items:center;gap:12px;padding:8px 14px;border-bottom:1px solid var(--line)}
  .view iframe{flex:1;border:0;width:100%}
</style></head>
<body>
<header class="bar"><div class="in">
  <div class="brand">
    <span class="mark" aria-hidden="true"><i></i><i></i><i></i></span>
    <div><h1>Student Work Anonymizer</h1><span class="ver" id="ver"></span></div>
  </div>
  <button class="pill" id="canvasChip" type="button">Canvas</button>
  <button class="pill" id="autoChip" type="button">Auto-run</button>
  <button class="small" id="refresh" type="button">Refresh</button>
  <button class="small" id="settingsBtn" type="button">Settings</button>
</div></header>
<main>
  <div id="update"></div>
  <section class="next" aria-labelledby="nextH">
    <div class="nextHead"><h2 id="nextH">Up next</h2><span class="stamp" id="stamp"></span></div>
    <div id="next"><div class="clear"><span class="spin"></span>Checking your folders...</div></div>
    <div class="starts">
      <button id="tPull" type="button">Get projects from Canvas</button>
      <button id="tClean" type="button" title="Turns new work in the Inbox into coded files for you to check for names. Auto-run does this every 10 minutes.">Get files ready</button>
      <button id="tSetup" type="button" title="Add a test's answer key, blank copy, points and notes before you scan anything.">Set up a test</button>
      <button id="tPaper" type="button">Upload a class scan</button>
    </div>
  </section>
  <section aria-labelledby="listH">
    <h2 id="listH">Assignments</h2>
    <div id="list"><div class="empty"><span class="spin"></span>Loading...</div></div>
    <details class="older" id="older" hidden><summary id="olderSum"></summary><div id="oldList"></div></details>
  </section>
</main>

<div id="toasts" aria-live="polite"></div>
<div class="modal" id="modal" hidden><div class="dialog" id="dialog" role="dialog" aria-modal="true"></div></div>
<div class="view" id="view" hidden><div class="vbar"><button id="viewBack" type="button">&#8592; Back to home</button><b id="viewTitle"></b></div><iframe id="frame" title="Window"></iframe></div>

<script>
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }
function call(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(ok, no){ var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, args); }); }
function rpc(name, args){ return call('rpc', name, args || []); }
function errText(e){ return (e && e.message) ? e.message : String(e); }
function plural(count, word, many){ return count + ' ' + (count === 1 ? word : (many || word + 's')); }
var ST = null;
var CACHED = /*CACHED_STATUS*/null;   // what the page showed last time, so it opens right away
var STAMP = '';

/* ---------- dialogs and little messages ---------- */
var DLG_BUSY = false;   // a job is running: Esc and clicking outside don't close it
function openDialog(title, wide){
  var d = $('dialog'); d.innerHTML = ''; d.className = 'dialog' + (wide ? ' wide' : ''); d.style.width = '';
  d.appendChild(el('h3', '', title)); d.setAttribute('aria-label', title);
  $('modal').hidden = false; DLG_BUSY = false;
  return d;
}
function closeDialog(){ $('modal').hidden = true; DLG_BUSY = false; }
function buttons(d, list){ var r = el('div', 'row'); list.forEach(function(b){ var x = el('button', b.cls || '', b.label); x.type = 'button'; x.onclick = b.fn; r.appendChild(x); }); d.appendChild(r); var go = r.querySelector('.go'); if (go) { try { go.focus(); } catch (e) {} } return r; }
function busy(title, text){ var d = openDialog(title); DLG_BUSY = true; var p = el('p'); var s = el('span', 'spin'); p.appendChild(s); p.appendChild(document.createTextNode(text || 'Working...')); d.appendChild(p); return p; }
function showResult(title, r, links){
  var d = openDialog(title);
  if (r && r.ok === false) { var e = el('p'); e.style.color = 'var(--red)'; e.textContent = r.error; d.appendChild(e); }
  else { d.appendChild(el('p', '', (r && (r.text || r.message)) || 'Done.')); }
  (links || (r && r.links) || []).forEach(function(l){ var p = el('p'); var a = el('a', '', l.label); a.href = l.url; a.target = '_blank'; p.appendChild(a); d.appendChild(p); });
  buttons(d, [{ label: 'OK', cls: 'go', fn: function(){ closeDialog(); refresh(); } }]);
}
function fail(title){ return function(e){ showResult(title, { ok: false, error: errText(e) }); }; }
function toast(text, bad){
  var t = el('div', 'toast' + (bad ? ' bad' : ''), text); $('toasts').appendChild(t);
  setTimeout(function(){ t.remove(); }, bad ? 9000 : 4500);
}
document.addEventListener('keydown', function(e){
  if (e.key !== 'Escape') return;
  if (!$('modal').hidden) { if (!DLG_BUSY) closeDialog(); return; }
});
$('modal').addEventListener('mousedown', function(e){ if (e.target === $('modal') && !DLG_BUSY) closeDialog(); });

/* A dropdown of assignments: the Canvas list, or names already used */
function pickAssignment(title, intro, okLabel, useCanvas, done){
  var d = busy(title, 'Getting your assignments...');
  var load = useCanvas ? call('webCanvasOptions') : Promise.resolve({ connected: false, options: [] });
  load.then(function(c){
    return (c.connected ? Promise.resolve([]) : call('webNameOptions')).then(function(names){
      var d2 = openDialog(title);
      d2.appendChild(el('p', '', c.connected ? intro : intro + (useCanvas ? ' (Canvas is not connected, so pick a name or type a new one.)' : '')));
      var sel = el('select'); sel.appendChild(el('option', '', 'Choose an assignment...')); sel.options[0].value = '';
      if (c.connected) {
        var groups = {};
        c.options.forEach(function(o){ if (!groups[o.group]) { groups[o.group] = el('optgroup'); groups[o.group].label = o.group; sel.appendChild(groups[o.group]); } var op = el('option', '', o.label); op.value = o.value; groups[o.group].appendChild(op); });
      } else {
        names.forEach(function(n){ var op = el('option', '', n); op.value = 'name:' + n; sel.appendChild(op); });
      }
      d2.appendChild(sel);
      d2.appendChild(el('label', '', c.connected ? 'Not in the list? Paste the assignment link from Canvas:' : 'Or type a new name:'));
      var other = el('input'); other.type = 'text'; d2.appendChild(other);
      var err = el('div', 'err'); d2.appendChild(err);
      buttons(d2, [{ label: 'Cancel', fn: closeDialog }, { label: okLabel, cls: 'go', fn: function(){
        var v = other.value.trim() ? 'typed:' + other.value.trim() : sel.value;
        if (!v) { err.textContent = 'Choose an assignment first.'; return; }
        done(v);
      } }]);
    });
  }).catch(fail(title));
}

/* Runs a job that may ask "Are you sure?" once or twice */
function confirmable(title, fn, arg, yes){
  busy(title, 'Working...');
  call(fn, arg, yes || 0).then(function(r){
    if (r && r.ok && r.confirm) {
      var d = openDialog(r.confirm.title || title);
      d.appendChild(el('p', '', r.confirm.text));
      // "No": whatever already happened before this question is shown (for example "finished" before "also delete older files?")
      buttons(d, [{ label: 'No', fn: function(){ if (r.text) showResult(title, r); else { closeDialog(); refresh(); } } }, { label: 'Yes', cls: 'go', fn: function(){ confirmable(title, fn, arg, (yes || 0) + 1); } }]);
      return;
    }
    showResult(title, r);
  }).catch(fail(title));
}

/* ---------- the buttons ---------- */
function pull(value){
  /* Version 29: when new work came in, go straight on to getting it ready, then offer Check names */
  var go = function(v){ busy('Get projects from Canvas', 'Pulling from Canvas. This can take a few minutes...'); call('webPull', v).then(function(r){
    if (r && r.ok && r.extra && r.extra.pulled > 0 && !r.extra.more) return clean('', 0, { pulled: r });
    showResult('Get projects from Canvas', r);
  }).catch(fail('Get projects from Canvas')); };
  if (value) return go(value);
  if (ST && !ST.canvas) return settings('Connect to Canvas first, then pull.');
  pickAssignment('Get projects from Canvas', 'Which assignment do you want to pull?', 'Pull submissions', true, go);
}
function paper(){
  pickAssignment('Upload a class scan', 'Which test or quiz? Pick it from Canvas so the grades can go back to the right assignment.', 'Next', true, function(v){
    busy('Upload a class scan');
    call('webScanFolder', v).then(function(r){ if (r && r.ok) uploadScan(r.run); else showResult('Upload a class scan', r); }).catch(fail('Upload a class scan'));
  });
}
/* Version 35: set a test up before anything is scanned: key, blank test, points, notes */
function setupTest(){
  pickAssignment('Set up a test', 'Which test or quiz? Pick it from Canvas so the grades can go back to the right assignment.', 'Next', true, function(v){
    busy('Set up a test');
    call('webScanFolder', v).then(function(r){ if (r && r.ok) keyDialog({ run: r.run, key: r.key || null }, true); else showResult('Set up a test', r); }).catch(fail('Set up a test'));
  });
}
function clean(looseRun, rounds, after){
  rounds = rounds || 0;
  var token = String(Date.now()) + Math.random().toString(36).slice(2);
  var scanRun = after && after.scan;   /* version 32 */
  busy(scanRun ? 'Read the class scan' : after ? 'Get projects from Canvas' : 'Get files ready', rounds ? 'Still working (Google makes the tool take breaks on big batches)...'
    : scanRun ? 'Reading each page and the names on them. A class set takes a few minutes...'
    : after ? 'Pulled. Now getting the files ready for you to check for names. This can take a few minutes...' : 'Getting the files ready for you to check for names. This can take a few minutes...');
  var handle = function(r){
    if (!r || r.ok === undefined) return poll(token, 0).then(handle);
    if (r.needLoose) {
      var d = openDialog('Which assignment are these files for?');
      d.appendChild(el('p', '', 'There are files sitting loose in the Inbox. Pick the assignment they belong to (late work goes with the earlier one), or type a new name.'));
      var sel = el('select'); sel.appendChild(el('option', '', 'Choose...')); sel.options[0].value = '';
      (r.assignments || []).forEach(function(n){ var o = el('option', '', n); o.value = n; sel.appendChild(o); });
      d.appendChild(sel); d.appendChild(el('label', '', 'Or a new name:')); var t = el('input'); d.appendChild(t);
      var err = el('div', 'err'); d.appendChild(err);
      buttons(d, [{ label: 'Cancel', fn: closeDialog }, { label: 'Get them ready', cls: 'go', fn: function(){ var v = t.value.trim() || sel.value; if (!v) { err.textContent = 'Choose an assignment first.'; return; } clean(v); } }]);
      return;
    }
    if (r.more && rounds < 15) return clean(looseRun, rounds + 1, after);
    if (scanRun) return scansReady(scanRun, r);
    if (after) return pulledAndReady(after.pulled, r);
    showResult('Get files ready', r);
  };
  call('webProcess', token, looseRun || '').then(handle).catch(function(e){ poll(token, 0).then(function(r){ if (r) handle(r); else fail('Get files ready')(e); }); });
}
/* Version 32: after the class scan is read, a button straight into Match names */
function scansReady(run, r){
  var d = openDialog('Read the class scan');
  if (r && r.ok === false) { var e = el('p'); e.style.color = 'var(--red)'; e.textContent = r.error; d.appendChild(e); buttons(d, [{ label: 'OK', cls: 'go', fn: function(){ closeDialog(); refresh(); } }]); return; }
  d.appendChild(el('p', '', (r && r.text) || 'The pages are read.'));
  buttons(d, [{ label: 'Later', fn: function(){ closeDialog(); refresh(); } },
    { label: 'Match names now', cls: 'go', fn: function(){ closeDialog(); openView('match', 'Match names: ' + run, run); } }]);
}
/* Version 29: one result for Pull and getting ready, with a button straight into Check names */
function pulledAndReady(pulled, r){
  var d = openDialog('Get projects from Canvas');
  d.appendChild(el('p', '', (pulled && pulled.text) || 'Pulled.'));
  if (r && r.ok === false) { var e = el('p'); e.style.color = 'var(--red)'; e.textContent = r.error; d.appendChild(e); }
  else d.appendChild(el('p', '', (r && r.text) || 'Ready.'));
  var run = pulled && pulled.extra && pulled.extra.run;
  var list = [{ label: 'Later', fn: function(){ closeDialog(); refresh(); } }];
  if (run && r && r.ok !== false) list.push({ label: 'Check names now', cls: 'go', fn: function(){ closeDialog(); openView('check', 'Check names: ' + run, run); } });
  else list[0] = { label: 'OK', cls: 'go', fn: function(){ closeDialog(); refresh(); } };
  buttons(d, list);
}
function poll(token, n){
  return new Promise(function(res){ setTimeout(res, 3000); }).then(function(){ return call('webResult', token); }).then(function(r){ if (r || n >= 120) return r || { ok: false, error: 'Google stopped this run before it finished (each run can only take 6 minutes). Click Get files ready again to keep going. A file that stops Google 3 times is set aside for you, so the rest still get cleaned.' }; return poll(token, n + 1); });
}
function send(a){
  var go = function(v){ confirmable('Send grades to Canvas', 'webSend', v, 0); };
  if (ST && !ST.canvas) return settings('Connect to Canvas first, then send.');
  if (a && a.canvas) return go(a.canvas);
  pickAssignment('Send grades to Canvas', 'Which Canvas assignment are the grades for' + (a ? ' (' + a.run + ')' : '') + '?', 'Next', true, go);
}
function finish(a){ confirmable('Finish ' + a.run, 'webFinish', a.run, 0); }
function bringIn(){ busy('Bring in Rowan’s grades'); call('webBringIn').then(function(r){ showResult('Bring in Rowan’s grades', r); }).catch(fail('Bring in')); }

/* ---------- uploads (version 14) ---------- */
function toB64(u8){ var s = '', step = 32768; for (var i = 0; i < u8.length; i += step) s += String.fromCharCode.apply(null, u8.subarray(i, i + step)); return btoa(s); }
function uploadFile(kind, run, file, progress){
  return call('webUploadStart', kind, run, file.name, file.type || '', file.size).then(function(st){
    var at = 0;
    function next(){
      if (at >= file.size && file.size > 0) return Promise.resolve();
      return file.slice(at, Math.min(file.size, at + st.chunk)).arrayBuffer().then(function(buf){
        var u8 = new Uint8Array(buf), start = at;
        return call('webUploadChunk', st.token, start, toB64(u8)).then(function(r){
          at = start + u8.length; progress(at);
          if (r && r.done) return;
          return next();
        });
      });
    }
    return next();
  });
}
function bar(d){ var b = el('div'); b.style.cssText = 'height:10px;background:var(--soft);border-radius:5px;overflow:hidden;margin:10px 0'; var i = el('i'); i.style.cssText = 'display:block;height:100%;width:0;background:var(--green);transition:width .2s'; b.appendChild(i); d.appendChild(b); return i; }

var ESS_LIST = /*ESS_LIST*/{};
/* Version 34: the points table. Type how many questions, then what each is worth. Saved as "Points - <test>.txt". */
function pointsFields(d, run){
  d.appendChild(el('label', '', 'Points for each question (optional: without it, Rowan uses the points on the key or the test, else 1 each)'));
  var top = el('div'); top.style.cssText = 'display:flex;gap:8px;align-items:center;flex-wrap:wrap';
  var nq = el('input'); nq.type = 'number'; nq.min = '0'; nq.max = '200'; nq.placeholder = '0'; nq.style.width = '80px'; nq.setAttribute('aria-label', 'How many questions');
  var all = el('input'); all.type = 'number'; all.min = '0'; all.step = '0.5'; all.value = '1'; all.style.width = '70px'; all.setAttribute('aria-label', 'Points for every question');
  var setAll = el('button', '', 'Set all'); setAll.type = 'button';
  var tot = el('b', 'ptot');
  top.appendChild(el('span', '', 'Questions:')); top.appendChild(nq);
  top.appendChild(el('span', '', 'Set every question to')); top.appendChild(all); top.appendChild(setAll); top.appendChild(tot);
  d.appendChild(top);
  var grid = el('div', 'pgrid'); d.appendChild(grid);
  var vals = [], stds = [], rowan = [], loaded = '';
  /* version 36: a standard box for each question, with the NYS Earth and Space codes to pick from */
  if (!document.getElementById('essList')) {
    var dl = el('datalist'); dl.id = 'essList';
    Object.keys(ESS_LIST).forEach(function(k){ var o = el('option'); o.value = k; o.label = ESS_LIST[k]; dl.appendChild(o); });
    document.body.appendChild(dl);
  }
  var hint = el('p', 'hint', 'Standard: type or pick one (HS-ESS1-4), or two with a comma. Grey ones are Rowan’s tags; what you type wins.'); hint.style.margin = '6px 0 0'; hint.hidden = true;
  d.appendChild(hint);
  function draw(){
    var n = Math.max(0, Math.min(200, parseInt(nq.value, 10) || 0));
    while (vals.length < n) vals.push(1);
    vals.length = n;
    while (stds.length < n) stds.push('');
    stds.length = n;
    grid.innerHTML = ''; hint.hidden = !n;
    vals.forEach(function(v, i){
      var c = el('label', 'pcell'); c.appendChild(el('span', '', 'Q' + (i + 1)));
      var x = el('input'); x.type = 'number'; x.min = '0'; x.step = '0.5'; x.value = String(v); x.setAttribute('aria-label', 'Points for question ' + (i + 1));
      x.oninput = function(){ vals[i] = x.value === '' ? NaN : Number(x.value); total(); };
      var sx = el('input', 'pstd'); sx.type = 'text'; sx.setAttribute('list', 'essList'); sx.value = stds[i] || ''; sx.placeholder = rowan[i] || 'Standard'; sx.setAttribute('aria-label', 'Standard for question ' + (i + 1));
      sx.oninput = function(){ stds[i] = sx.value.trim(); };
      c.appendChild(x); c.appendChild(sx); grid.appendChild(c);
    });
    total();
  }
  function total(){
    if (!vals.length) { tot.textContent = ''; return; }
    var bad = vals.some(function(v){ return !(v >= 0); });
    tot.textContent = bad ? 'Fill in every box' : '= ' + vals.reduce(function(a, b){ return a + b; }, 0) + ' points in all';
    tot.style.color = bad ? 'var(--red)' : '';
  }
  nq.oninput = draw;
  setAll.onclick = function(){ var v = Number(all.value); if (!(v >= 0)) return; vals = vals.map(function(){ return v; }); draw(); };
  function state(){ return JSON.stringify([vals, stds.map(function(x){ return String(x || '').trim(); })]); }
  rpc('webGetPoints', [run]).then(function(r){
    if (!r) return;
    rowan = r.rowan || [];
    if (nq.value) return draw();
    if (r.points && r.points.length) { vals = r.points.slice(); stds = (r.standards || []).slice(); nq.value = String(vals.length); }
    else if (rowan.length) nq.value = String(rowan.length);
    draw();
    loaded = (r.points && r.points.length) ? state() : '';
  }).catch(function(){});
  return {
    /* saves the table if it changed; returns a few words for the summary, or '' */
    save: function(onStep){
      var now = state();
      if (now === loaded || (!vals.length && !loaded)) return Promise.resolve('');
      if (vals.some(function(v){ return !(v >= 0); })) return Promise.reject(new Error('Fill in the points for every question (0 is fine).'));
      onStep && onStep('Saving the points...');
      return rpc('webSavePoints', [run, vals, stds]).then(function(r){ if (!r || !r.ok) throw new Error((r && r.error) || 'Points not saved.'); loaded = now; return vals.length ? 'points saved (' + r.total + ' in all)' : 'points removed'; });
    }
  };
}

/* Upload the class scan (and, if you like, the answer key) for a paper test */
/* Version 23: notes for Rowan and a blank copy of the test, used by both windows */
var NL = String.fromCharCode(10);
function notesFields(d, run){
  var pf = pointsFields(d, run);   /* version 34 */
  d.appendChild(el('label', '', 'Blank test (optional): helps Rowan see how many parts each question has'));
  var bf = el('input'); bf.type = 'file'; bf.accept = '.pdf,.doc,.docx,image/*'; d.appendChild(bf);
  var saved = el('p', ''); saved.style.cssText = 'margin:4px 0 0;color:var(--muted);font-size:13px'; d.appendChild(saved);
  d.appendChild(el('label', '', 'Notes for Rowan: how you want it graded (these win over the key)'));
  var nt = el('textarea'); nt.rows = 5;
  nt.placeholder = ['Grade leniently.', 'Q4 has two parts, 1 point each.', 'Q6: if part a is wrong but b uses it right, b gets full credit.', 'Q9: accept either answer.'].join(NL);
  d.appendChild(nt);
  var loaded = '';
  call('rpc', 'webGetNotes', [run]).then(function(r){
    if (!r) return;
    loaded = r.text || ''; if (!nt.value) nt.value = loaded;
    if (r.blank) { saved.textContent = 'Saved: '; var l = el('a', '', r.blank.name); l.href = r.blank.url; l.target = '_blank'; saved.appendChild(l); saved.appendChild(document.createTextNode(' (a new one replaces it)')); }
  }).catch(function(){});
  return {
    blankFile: function(){ return bf.files[0] || null; },
    /* uploads the blank (if picked) and saves the notes (if changed); returns what was done */
    save: function(onStep){
      var done = [], chain = Promise.resolve();
      if (bf.files[0]) chain = chain.then(function(){ onStep && onStep('Uploading the blank test...'); return uploadFile('blank', run, bf.files[0], function(){}).then(function(){ done.push('blank test saved'); }); });
      chain = chain.then(function(){ return pf.save(onStep).then(function(t){ if (t) done.push(t); }); });
      if (nt.value.trim() !== loaded.trim()) chain = chain.then(function(){ onStep && onStep('Saving your notes...'); return call('rpc', 'webSaveNotes', [run, nt.value]).then(function(r){ if (!r || !r.ok) throw new Error((r && r.error) || 'Notes not saved.'); done.push(nt.value.trim() ? 'notes saved' : 'notes removed'); }); });
      return chain.then(function(){ return done; });
    }
  };
}

/* Version 33: upload the class scan. A PDF scan has its names covered right here in your browser (the Cover the
   names window); phone pictures go the old way (uploaded, then Match names). */
var QUICK = null;
function isPdfFile(x){ return /[.]pdf$/i.test(x.name) || x.type === 'application/pdf'; }
function uploadScan(run){
  var d = openDialog('Paper test: ' + run);
  d.appendChild(el('p', '', 'Pick the scan of the whole class (one PDF is best). Your browser covers the names before anything is saved to Drive.'));
  var f = el('input'); f.type = 'file'; f.multiple = true; f.accept = '.pdf,image/*'; d.appendChild(f);
  d.appendChild(el('label', '', 'Answer key (optional: skip it if you already added one when you set up the test)'));
  var kf = el('input'); kf.type = 'file'; kf.accept = '.pdf,.doc,.docx,.txt,image/*'; d.appendChild(kf);
  d.appendChild(el('p', '', 'or type it:')).style.cssText = 'margin:8px 0 4px;color:var(--muted)';
  var kt = el('textarea'); kt.rows = 4; kt.placeholder = '1 B\\n2 C\\n3 The Moon’s gravity pulls the ocean (2 points)'; d.appendChild(kt);
  var nf = notesFields(d, run);
  var err = el('div', 'err'); d.appendChild(err);
  var fill = bar(d); fill.parentNode.style.display = 'none';
  var row = buttons(d, [{ label: 'Cancel', fn: closeDialog }, { label: 'Next: cover the names', cls: 'go', fn: function(){
    var files = Array.prototype.slice.call(f.files || []);
    if (!files.length) { err.textContent = 'Pick the scan file first.'; return; }
    var pdfs = files.every(isPdfFile);
    row.querySelectorAll('button').forEach(function(b){ b.disabled = true; });
    DLG_BUSY = true; err.style.color = 'var(--muted)';
    var chain = Promise.resolve();
    if (kf.files[0]) chain = chain.then(function(){ err.textContent = 'Uploading the answer key...'; fill.parentNode.style.display = 'block'; return uploadFile('key', run, kf.files[0], function(n){ fill.style.width = (100 * n / kf.files[0].size) + '%'; }); });
    else if (kt.value.trim()) chain = chain.then(function(){ return call('webSaveKeyText', run, kt.value); });
    chain = chain.then(function(){ return nf.save(function(t){ err.textContent = t; }); });
    chain.then(function(){
      if (pdfs) {
        QUICK = { run: run, files: files, blank: nf.blankFile() };
        closeDialog(); openView('quick', 'Cover the names: ' + run, run);
      } else uploadScansOld(run, files);
    }).catch(function(e){ DLG_BUSY = false; err.style.color = ''; err.textContent = 'Upload stopped: ' + errText(e); row.querySelectorAll('button').forEach(function(b){ b.disabled = false; }); });
  } }]);
}
/* Pictures, or a scan that doesn't split evenly: upload it to the private scan folder, read it, then Match names */
function uploadScansOld(run, files){
  var d = openDialog('Upload the class scan: ' + run); DLG_BUSY = true;
  var p = el('p', '', 'Uploading...'); d.appendChild(p);
  var fill = bar(d);
  var total = files.reduce(function(n, x){ return n + x.size; }, 0), doneBytes = 0, chain = Promise.resolve();
  files.forEach(function(x, i){ chain = chain.then(function(){ p.textContent = 'Uploading ' + x.name + ' (' + (i + 1) + ' of ' + files.length + ')...'; var base = doneBytes; return uploadFile('scan', run, x, function(n){ fill.style.width = (100 * (base + n) / total) + '%'; }).then(function(){ doneBytes = base + x.size; }); }); });
  chain.then(function(){ clean('', 0, { scan: run }); }).catch(function(e){ showResult('Upload the class scan', { ok: false, error: 'Upload stopped: ' + errText(e) }); });
}
/* Called by the Cover the names window */
function quickToOld(run){ closeView(); clean('', 0, { scan: run }); }
function quickAfter(run, what){
  closeView();
  if (what === 'zip') rowanZip({ run: run });
  else if (what === 'names') nameGrid({ run: run });
}

/* Version 33: Match names for scanned tests. The name strips come from your private folder and show only here. */
function nameGrid(a){
  busy('Match names: ' + a.run, 'Getting the name strips from your private folder...');
  rpc('webNameCrops', [a.run]).then(function(r){
    if (!r || !r.ok) return showResult('Match names', r);
    var d = openDialog('Match names: ' + a.run, true);
    if (!r.tests.length) { d.appendChild(el('p', '', 'This test has no scanned tests to match.')); buttons(d, [{ label: 'OK', cls: 'go', fn: closeDialog }]); return; }
    var known = {};
    r.students.forEach(function(s){ known[s.id] = s; });
    var rows = r.tests.map(function(t){ var g = (!t.student && t.guess && known[t.guess] && !known[t.guess].other) ? t.guess : ''; return { t: t, pick: t.student || g, guessed: !!g }; });
    var gc = {};   /* a guess shared by two tests, or a student already matched, is no guess */
    rows.forEach(function(x){ if (x.guessed) gc[x.pick] = (gc[x.pick] || 0) + 1; });
    rows.forEach(function(x){ if (x.guessed && (gc[x.pick] > 1 || rows.some(function(y){ return y.t.student === x.pick; }))) { x.pick = ''; x.guessed = false; } });
    var need = rows.filter(function(x){ return !x.t.student && !x.guessed; });
    var guessed = rows.filter(function(x){ return x.guessed; });
    var done = rows.filter(function(x){ return x.t.student; });
    var intro = [];
    if (need.length) intro.push(plural(need.length, 'test') + ' need' + (need.length === 1 ? 's' : '') + ' you: pick the student.');
    if (guessed.length) intro.push(plural(guessed.length, 'test') + ' filled in from the name the tool read. Glance at those too.');
    if (!need.length && !guessed.length) intro.push('Every test is matched. Change one if it’s wrong.');
    intro.push('Each grade stays with its test, so this works before or after Rowan grades. You can save some now and do the rest later.');
    d.appendChild(el('p', '', intro.join(' ')));
    var all = [];
    function section(title, list){
      if (!list.length) return;
      var h = el('h4', '', title); h.style.cssText = 'margin:16px 0 4px;font-size:14px'; d.appendChild(h);
      list.forEach(function(x){
        var row = el('div', 'qrow');
        var pic = el('div', 'qpic'); var img = el('img'); img.alt = 'Name strip of test ' + x.t.n; pic.appendChild(img);
        if (!x.t.crop) pic.appendChild(el('span', '', 'No picture of the name for this one. Open See the work to tell who it is.'));
        else driveFile({ id: x.t.crop, name: x.t.code + '.jpg', mime: 'image/jpeg' }).then(function(f){ img.src = URL.createObjectURL(new Blob([f.data], { type: 'image/jpeg' })); }).catch(function(){ pic.appendChild(el('span', '', 'Could not load the picture.')); });
        var side = el('div', 'qside');
        side.appendChild(el('b', '', 'Test ' + x.t.n)); side.appendChild(el('span', 'qcode', ' ' + x.t.code));
        var sel = el('select'); var o0 = el('option', '', 'Pick the student...'); o0.value = ''; sel.appendChild(o0);
        r.students.forEach(function(s){ var o = el('option', '', s.label + (s.other ? '  (has other work here)' : '')); o.value = s.id; sel.appendChild(o); });
        sel.value = x.pick || '';
        var note = el('div', 'qnote', x.guessed ? 'Filled in from the name the tool read.' : '');
        side.appendChild(sel); side.appendChild(note);
        sel.onchange = function(){ x.pick = sel.value; x.guessed = false; note.textContent = ''; check(); };
        row.appendChild(pic); row.appendChild(side); d.appendChild(row);
        all.push({ x: x, sel: sel, note: note });
      });
    }
    section('Needs you', need);
    section('Filled in from the name the tool read', guessed);
    section('Already matched', done);
    var err = el('div', 'err'); d.appendChild(err);
    var btns = buttons(d, [{ label: 'Close', fn: closeDialog }, { label: 'Save', cls: 'go', fn: saveIt }]);
    var go = btns.querySelector('.go');
    function picks(){ return all.filter(function(y){ return y.sel.value && y.sel.value !== (y.x.t.student || ''); }).map(function(y){ return { code: y.x.t.code, studentId: y.sel.value }; }); }
    function check(){
      var used = {}, dup = 0;
      all.forEach(function(y){ if (y.sel.value) used[y.sel.value] = (used[y.sel.value] || 0) + 1; });
      all.forEach(function(y){ if (y.sel.value && used[y.sel.value] > 1) { dup++; y.note.textContent = 'This student is picked for more than one test.'; y.note.className = 'qnote bad'; } else { y.note.className = 'qnote'; if (y.note.textContent.indexOf('more than one') > -1) y.note.textContent = ''; } });
      var n = picks().length, open = all.filter(function(y){ return !y.sel.value; }).length;
      go.disabled = dup > 0 || !n;
      go.textContent = n ? 'Save ' + plural(n, 'match', 'matches') : 'Save';
      err.textContent = dup ? 'One student is picked twice.' : '';
      err.style.color = dup ? '' : 'var(--muted)';
      if (!dup && open) err.textContent = plural(open, 'test') + ' still without a student.';
    }
    function saveIt(){
      var p = picks(); if (!p.length) return;
      go.disabled = true; err.style.color = 'var(--muted)'; err.textContent = 'Saving...';
      rpc('webMatchTests', [a.run, p]).then(function(res){
        if (!res || !res.ok) { go.disabled = false; err.style.color = ''; err.textContent = (res && res.error) || 'Not saved.'; return; }
        var lines = ['Matched ' + plural(res.matched, 'test') + '.' + (res.left ? ' ' + plural(res.left, 'test') + ' still to match.' : ' Every test is matched.')];
        (res.skipped || []).concat(res.notes || []).forEach(function(t){ lines.push(t); });
        showResult('Match names', { ok: true, text: lines.join(NL + NL) });
      }).catch(function(e){ go.disabled = false; err.style.color = ''; err.textContent = errText(e); });
    }
    check();
  }).catch(fail('Match names'));
}

/* See, add, replace or remove a test's answer key */
/* Version 26: square root curve */
function curveDialog(a){
  var d = openDialog('Square root curve: ' + a.run);
  if (a.curved) {
    d.appendChild(el('p', '', a.curved + ' score' + (a.curved === 1 ? ' is' : 's are') + ' curved. Each student’s feedback shows the raw score and the curved one.'));
    d.appendChild(el('p', '', 'Undo puts the raw scores back. Canvas never lowers a grade it already has, so if the curved grades were sent, change those in Canvas by hand.'));
    var list = [{ label: 'Cancel', fn: closeDialog }];
    if (a.curved < a.tests) list.push({ label: 'Curve the rest', fn: function(){ runCurve(a, true); } });
    list.push({ label: 'Undo the curve', cls: 'danger', fn: function(){ runCurve(a, false); } });
    buttons(d, list);
    return;
  }
  d.appendChild(el('p', '', 'Each score becomes the total times the square root of (score ÷ total). Low scores go up the most, nobody goes down, the order stays the same, and only a perfect score is 100%.'));
  var t = el('p'); t.style.color = 'var(--muted)';
  t.textContent = 'Out of 16: 4 becomes 8 (25% to 50%), 6.5 becomes 10.2 (41% to 64%), 12 becomes 13.9 (75% to 87%), 16 stays 16.';
  d.appendChild(t);
  d.appendChild(el('p', '', 'The feedback shows both, like “Raw 6.5/16, curved to 10.2/16.” Review choices and mark changes still work after the curve: they change the raw score and the curve follows. You can undo it any time before you send.'));
  buttons(d, [{ label: 'Cancel', fn: closeDialog }, { label: 'Curve ' + a.tests + ' score' + (a.tests === 1 ? '' : 's'), cls: 'go', fn: function(){ runCurve(a, true); } }]);
}
function runCurve(a, on){
  busy('Square root curve', on ? 'Curving...' : 'Putting the raw scores back...');
  call('rpc', 'webCurveTest', [a.run, on]).then(function(r){ showResult('Square root curve', r); }).catch(fail('Square root curve'));
}
function keyDialog(a, setup){
  var d = openDialog((setup ? 'Set up the test: ' : 'Answer key and notes: ') + a.run);
  if (setup) d.appendChild(el('p', '', 'Add what you have now: the answer key, a blank copy of the test, the points for each question and your notes. All of it is optional and you can change it later from the test’s card. After you scan the class, click Upload the class scan on the card.'));
  if (a.key) {
    var p = el('p'); p.appendChild(document.createTextNode('Saved: ')); var l = el('a', '', a.key.name); l.href = a.key.url; l.target = '_blank'; p.appendChild(l); d.appendChild(p);
    d.appendChild(el('p', '', 'Adding a new one below replaces it.')).style.color = 'var(--muted)';
  } else {
    d.appendChild(el('p', '', 'No key yet. Without one, Rowan writes a key from the test and shows it to you to check. Set the points for each question in the table below.'));
  }
  d.appendChild(el('label', '', 'Upload a file (PDF, Word, Google Doc saved as PDF, or a photo)'));
  var kf = el('input'); kf.type = 'file'; kf.accept = '.pdf,.doc,.docx,.txt,image/*'; d.appendChild(kf);
  d.appendChild(el('label', '', 'or type the answers'));
  var kt = el('textarea'); kt.rows = 6; kt.placeholder = '1 B\\n2 C\\n3 The Moon’s gravity pulls the ocean (2 points)'; d.appendChild(kt);
  d.appendChild(el('hr'));
  var nf = notesFields(d, a.run);
  var err = el('div', 'err'); d.appendChild(err);
  var list = [{ label: 'Cancel', fn: function(){ closeDialog(); if (setup) refresh(); } }];
  if (a.key) list.unshift({ label: 'Remove key', cls: 'danger', fn: function(){ call('webRemoveKey', a.run).then(function(r){ showResult('Answer key', r); }).catch(fail('Answer key')); } });
  list.push({ label: setup ? 'Save the test' : 'Save', cls: 'go', fn: function(){
    err.style.color = 'var(--muted)';
    var done = [], chain = Promise.resolve();
    if (kf.files[0]) chain = chain.then(function(){ err.textContent = 'Uploading the key...'; return uploadFile('key', a.run, kf.files[0], function(){}).then(function(){ done.push('answer key saved'); }); });
    else if (kt.value.trim()) chain = chain.then(function(){ return call('webSaveKeyText', a.run, kt.value).then(function(r){ if (!r || !r.ok) throw new Error((r && r.error) || 'Key not saved.'); done.push('answer key saved'); }); });
    chain.then(function(){ return nf.save(function(t){ err.textContent = t; }); }).then(function(more){
      done = done.concat(more || []);
      if (setup) {
        refresh();   /* version 38: show the new card even if this box is closed another way */
        var said = done.length ? done.join(', ') : 'nothing added yet';
        return showResult('Set up a test', { ok: true, text: '"' + a.run + '" is set up (' + said + '). It has its own card now.' + NL + NL + 'Next: after you scan the class, click Upload the class scan on that card.' });
      }
      if (!done.length) { err.style.color = ''; err.textContent = 'Nothing changed. Pick a file, type the answers, set points, or write notes first.'; return; }
      var t = done.join(', '); showResult('Answer key and notes', { ok: true, text: t.charAt(0).toUpperCase() + t.slice(1) + ' for "' + a.run + '". Rowan reads all of it when you say "grade."' });
    }).catch(function(e){ err.style.color = ''; err.textContent = errText(e); });
  } });
  buttons(d, list);
}

/* ---------- version 32: Download for Rowan ---------- */
function isTest(a){ return !!(a.paper || a.key || a.notes || a.tests); }
/* A zip with no squeezing (PDFs and pictures are already squeezed), made right here in your browser */
var CRC_T = null;
function crc32(u8){
  if (!CRC_T) { CRC_T = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); CRC_T[n] = c >>> 0; } }
  var crc = 0xFFFFFFFF;
  for (var i = 0; i < u8.length; i++) crc = CRC_T[(crc ^ u8[i]) & 255] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}
function zipStore(entries){
  var enc = new TextEncoder(), parts = [], central = [], offset = 0, now = new Date();
  var tm = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF;
  var dt = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
  entries.forEach(function(e){
    var nm = enc.encode(e.name), crc = crc32(e.data), sz = e.data.length;
    var h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
    h.setUint16(10, tm, true); h.setUint16(12, dt, true); h.setUint32(14, crc, true); h.setUint32(18, sz, true); h.setUint32(22, sz, true);
    h.setUint16(26, nm.length, true); h.setUint16(28, 0, true);
    parts.push(h.buffer, nm, e.data);
    var c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
    c.setUint16(12, tm, true); c.setUint16(14, dt, true); c.setUint32(16, crc, true); c.setUint32(20, sz, true); c.setUint32(24, sz, true);
    c.setUint16(28, nm.length, true); c.setUint32(42, offset, true);
    central.push(c.buffer, nm);
    offset += 30 + nm.length + sz;
  });
  var cd = central.reduce(function(n, x){ return n + x.byteLength; }, 0);
  var end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
  end.setUint32(12, cd, true); end.setUint32(16, offset, true);
  return new Blob(parts.concat(central, [end.buffer]), { type: 'application/zip' });
}
function safeName(t){ return String(t).split('').map(function(ch){ return ('/:*?"<>|'.indexOf(ch) > -1 || ch.charCodeAt(0) === 92 || ch.charCodeAt(0) < 32) ? '-' : ch; }).join('').trim() || 'Assignment'; }
var DTOKEN = null, DTOKEN_AT = 0;
function driveToken(){ if (DTOKEN && Date.now() - DTOKEN_AT < 40 * 60 * 1000) return DTOKEN; DTOKEN_AT = Date.now(); DTOKEN = rpc('webDriveToken').catch(function(e){ DTOKEN = null; throw e; }); return DTOKEN; }
/* One file's bytes, straight from Drive. A Google Doc (a typed key) comes as a PDF. */
function driveFile(f){
  var google = String(f.mime || '').indexOf('application/vnd.google-apps.') === 0;
  var url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(f.id) + (google ? '/export?mimeType=application%2Fpdf' : '?alt=media');
  return driveToken().then(function(t){ return fetch(url, { headers: { Authorization: 'Bearer ' + t } }); })
    .then(function(r){ if (!r.ok) throw new Error('Drive said ' + r.status + ' for ' + f.name); return r.arrayBuffer(); })
    .then(function(b){ return { data: new Uint8Array(b), name: google && !/[.]pdf$/i.test(f.name) ? f.name + '.pdf' : f.name }; });
}
var ZIP_MAX = 25 * 1024 * 1024;   /* each zip stays under the chat's upload limit */
function rowanZip(a){
  var line = busy('Download for Rowan', 'Finding the coded files...');
  var text = line.lastChild;
  rpc('webRowanFiles', [a.run]).then(function(r){
    if (!r || !r.ok) return showResult('Download for Rowan', r);
    var got = [], i = 0;
    function next(){
      if (i >= r.files.length) return Promise.resolve();
      var f = r.files[i++];
      text.textContent = 'Downloading ' + i + ' of ' + r.files.length + ' from your Drive...';
      return driveFile(f).then(function(x){ got.push({ name: safeName(r.run) + '/' + (f.folder ? safeName(f.folder) + '/' : '') + x.name, data: x.data, teacher: !!f.teacher }); }).then(next);
    }
    return next().then(function(){
      text.textContent = 'Making the zip...';
      var teacher = got.filter(function(x){ return x.teacher; }), work = got.filter(function(x){ return !x.teacher; });
      var base = teacher.reduce(function(n, x){ return n + x.data.length; }, 0), groups = [[]], size = base;
      work.forEach(function(x){
        if (groups[groups.length - 1].length && size + x.data.length > ZIP_MAX) { groups.push([]); size = base; }
        groups[groups.length - 1].push(x); size += x.data.length;
      });
      var zips = groups.map(function(g, k){
        var blob = zipStore(teacher.concat(g));
        var name = safeName(r.run) + ' for Rowan' + (groups.length > 1 ? ' part ' + (k + 1) + ' of ' + groups.length : '') + '.zip';
        return { blob: blob, name: name, url: URL.createObjectURL(blob) };
      });
      zips.forEach(function(z){ var l = el('a'); l.href = z.url; l.download = z.name; l.style.display = 'none'; document.body.appendChild(l); l.click(); setTimeout(function(){ l.remove(); }, 2000); });
      var d = openDialog('Download for Rowan');
      var mb = function(n){ return n < 1048576 ? Math.max(1, Math.round(n / 1024)) + ' KB' : (Math.round(n / 104857.6) / 10) + ' MB'; };
      d.appendChild(el('p', '', 'Saved to your Downloads folder: ' + plural(r.students, 'test') + (r.all ? ' (all of them: everything is already graded, so this is for a regrade)' : ' to grade') + (teacher.length ? ', with your ' + teacher.map(function(x){ return /answer key/i.test(x.name) ? 'answer key' : /grading notes/i.test(x.name) ? 'notes' : 'blank test'; }).join(', ') : '') + '.'));
      zips.forEach(function(z){ var p = el('p'); var l = el('a', '', z.name); l.href = z.url; l.download = z.name; p.appendChild(l); p.appendChild(document.createTextNode(' (' + mb(z.blob.size) + ')')); d.appendChild(p); });
      d.appendChild(el('p', 'hint', 'Not in your Downloads? Click the name above.'));
      d.appendChild(el('p', '', 'Next: in your Rowan chat, click +, choose Upload from computer, pick ' + (zips.length > 1 ? 'both zips' : 'the zip') + ', and say “grade.” Only codes are in it, no names.'));
      buttons(d, [{ label: 'OK', cls: 'go', fn: function(){ closeDialog(); refresh(); } }]);
    });
  }).catch(fail('Download for Rowan'));
}

/* ---------- version 32: the class report for a graded test ---------- */
function testReport(a){
  busy('Class report: ' + a.run, 'Adding it up...');
  rpc('webTestReport', [a.run]).then(function(r){
    if (!r || !r.ok) return showResult('Class report', r);
    var d = openDialog('Class report: ' + a.run, true);
    var pc = function(x){ return x === null || x === undefined ? '?' : (Math.round(x) + '%'); };
    d.appendChild(el('p', '', plural(r.students.length, 'student') + '. Average ' + pc(r.average) + ', middle score ' + pc(r.median) + (r.curved ? ' (before the curve)' : '') + '.'
      + (r.waiting ? ' ' + plural(r.waiting, 'answer') + (r.waiting === 1 ? ' is' : ' are') + ' still waiting in Review. Until you decide, ' + (r.waiting === 1 ? 'it counts' : 'they count') + ' Rowan’s suggested points.' : '')));
    var low = r.questions.filter(function(q){ return q.pct !== null && q.pct < 70; }).slice().sort(function(x, y){ return x.pct - y.pct; }).slice(0, 3);
    if (low.length) {
      d.appendChild(el('h4', '', 'Reteach first')).style.margin = '14px 0 6px';
      low.forEach(function(q){
        var p = el('p'); p.style.margin = '4px 0';
        p.appendChild(el('b', '', q.label + ': ' + pc(q.pct) + ' of the points.'));
        if (q.wrong.length) p.appendChild(document.createTextNode(' Most common wrong answer: “' + q.wrong[0].answer + '” (' + plural(q.wrong[0].count, 'student') + ').'));
        d.appendChild(p);
      });
    } else if (r.questions.length) d.appendChild(el('p', '', 'Every question got 70% of its points or more.'));
    if (r.questions.length) {
      d.appendChild(el('h4', '', 'Every question')).style.margin = '16px 0 6px';
      var t = el('div'); t.style.cssText = 'display:grid;grid-template-columns:minmax(120px,1.3fr) 2fr 130px minmax(140px,2fr);gap:6px 12px;align-items:center;font-size:13px';
      ['Question', 'Points earned', 'Right / part / wrong', 'Common wrong answers'].forEach(function(h){ t.appendChild(el('b', '', h)); });
      r.questions.forEach(function(q){
        t.appendChild(el('span', '', q.label + (q.possible ? ' (' + q.possible + ' pt' + (q.possible === 1 ? '' : 's') + ')' : '')));
        var bar = el('div'); bar.style.cssText = 'display:flex;align-items:center;gap:8px';
        var track = el('div'); track.style.cssText = 'flex:1;height:10px;background:var(--soft);border-radius:5px;overflow:hidden';
        var fillq = el('i'); fillq.style.cssText = 'display:block;height:100%;width:' + Math.max(0, Math.min(100, q.pct || 0)) + '%;background:' + ((q.pct || 0) < 70 ? 'var(--red)' : 'var(--green)');
        track.appendChild(fillq); bar.appendChild(track); bar.appendChild(el('span', '', pc(q.pct))); t.appendChild(bar);
        t.appendChild(el('span', '', q.full + ' / ' + q.part + ' / ' + q.none));
        t.appendChild(el('span', '', q.wrong.length ? q.wrong.map(function(w){ return '“' + w.answer + '” ' + w.count; }).join(', ') : '')).style.color = 'var(--muted)';
      });
      d.appendChild(t);
      if (!r.answers) d.appendChild(el('p', 'hint', 'Rowan didn’t note the wrong answers for this test (tests graded before version 32), so that column is empty.')).style.marginTop = '8px';
    } else d.appendChild(el('p', 'hint', 'Rowan’s grades for this test have no question-by-question breakdown, so only the scores are shown.'));
    d.appendChild(el('h4', '', 'Lowest scores first')).style.margin = '16px 0 6px';
    var s = el('div'); s.style.cssText = 'display:grid;grid-template-columns:1fr 110px 70px;gap:4px 12px;font-size:13px;max-height:260px;overflow:auto';
    r.students.forEach(function(x){
      var under = x.pct !== null && x.pct < 65;
      var nm = el('span', '', x.name || x.code); if (under) nm.style.cssText = 'color:var(--red);font-weight:600';
      s.appendChild(nm);
      s.appendChild(el('span', '', (x.curved ? x.raw : x.score) + (x.total ? ' / ' + x.total : '') + (x.curved ? ' (curved ' + x.score + ')' : '')));
      s.appendChild(el('span', '', pc(x.pct)));
    });
    d.appendChild(s);
    d.appendChild(el('p', 'hint', 'Red: under 65%. Names show only here, in your account. Rowan never sees them.')).style.marginTop = '8px';
    buttons(d, [{ label: 'Close', fn: function(){ closeDialog(); } }, { label: 'Download PDF report', cls: 'go', fn: function(){ reportPdf(a); } }]);
  }).catch(fail('Class report'));
}

/* Version 36: the PDF report (class totals by standard; no names or codes in it) */
function reportPdf(a){
  busy('PDF report: ' + a.run, 'Making the report...');
  rpc('webTestReportPdf', [a.run]).then(function(r){
    if (!r || !r.ok) return showResult('PDF report', r);
    var raw = atob(r.b64), u8 = new Uint8Array(raw.length);
    for (var i = 0; i < raw.length; i++) u8[i] = raw.charCodeAt(i);
    var url = URL.createObjectURL(new Blob([u8], { type: 'application/pdf' }));
    var l = el('a'); l.href = url; l.download = r.name; l.style.display = 'none'; document.body.appendChild(l); l.click(); setTimeout(function(){ l.remove(); }, 2000);
    var d = openDialog('PDF report: ' + a.run);
    d.appendChild(el('p', '', 'Saved to your Downloads folder. It has class totals only: no names or codes, so it’s fine to share with your department.'));
    var p = el('p'); var x = el('a', '', r.name); x.href = url; x.download = r.name; p.appendChild(x); d.appendChild(p);
    d.appendChild(el('p', 'hint', 'Not in your Downloads? Click the name above.'));
    buttons(d, [{ label: 'OK', cls: 'go', fn: closeDialog }]);
  }).catch(fail('PDF report'));
}

/* Tests held back because a name may still be on them */
function heldBox(a){
  var box = el('div'); box.style.cssText = 'margin-top:10px;background:var(--amber-soft);border-radius:8px;padding:10px 12px';
  box.appendChild(el('div', '', a.heldFiles.length + ' test' + (a.heldFiles.length === 1 ? ' was' : 's were') + ' held back (a name may still be on it). Open each one. No name: send it to Rowan. A name: grade it by hand.')).style.cssText = 'margin-bottom:6px;color:#4a2f00';
  a.heldFiles.forEach(function(h){
    var r = el('div'); r.style.cssText = 'display:flex;gap:10px;align-items:center;margin-top:6px;flex-wrap:wrap';
    r.appendChild(el('b', '', h.name));
    var o = el('a', '', 'Open'); o.href = h.url; o.target = '_blank'; o.style.color = 'var(--blue)'; r.appendChild(o);
    if (h.canSend) { var s = el('button', 'small', 'No name on it: send to Rowan'); s.type = 'button'; s.onclick = function(){ busy('Send to Rowan'); call('webReleaseHeld', a.run, h.id).then(function(x){ showResult('Send to Rowan', x); }).catch(fail('Send to Rowan')); }; r.appendChild(s); }
    else r.appendChild(el('span', '', '(not matched to a student: grade by hand)')).style.color = 'var(--muted)';
    box.appendChild(r);
  });
  return box;
}

/* ---------- Review and Match, inside this page ---------- */
function openView(name, title, run){
  $('viewTitle').textContent = title; $('view').hidden = false;
  var fr = $('frame'); fr.srcdoc = '<p style="font-family:Arial;padding:30px;color:#5f6b7a">Loading...</p>';
  call('webView', name, run || '').then(function(html){ fr.srcdoc = html; }).catch(function(e){ fr.srcdoc = '<p style="font-family:Arial;padding:30px;color:#b3261e">' + errText(e).replace(/</g, '&lt;') + '</p>'; });
}
function closeView(){
  /* version 33: don't lose a class halfway through Cover the names */
  try { var w = $('frame').contentWindow; if (w && w.S && w.S.busy && !confirm('The names are still being covered. Leave anyway? Tests not saved yet would need to be done again.')) return; } catch (e) {}
  $('view').hidden = true; $('frame').srcdoc = ''; refresh();
}
$('viewBack').onclick = closeView;


/* ---------- settings ---------- */
var SET_TABS = [['canvas', 'Canvas'], ['classes', 'Your classes'], ['roster', 'Class list'], ['auto', 'Auto-run'], ['privacy', 'Privacy check'], ['folders', 'Folders'], ['about', 'About']];
function settings(note, tab){
  var d = openDialog('Settings', true);
  if (note) { var nt = el('p'); nt.style.color = 'var(--amber)'; nt.style.fontWeight = '600'; nt.textContent = note; d.appendChild(nt); }
  var wrap = el('div', 'set'), nav = el('nav'), pane = el('div', 'pane');
  wrap.appendChild(nav); wrap.appendChild(pane); d.appendChild(wrap);
  var tabs = {};
  function show(k){
    Object.keys(tabs).forEach(function(x){ tabs[x].className = x === k ? 'on' : ''; });
    pane.innerHTML = '';
    ({ canvas: paneCanvas, classes: paneClasses, roster: paneRoster, auto: paneAuto, privacy: panePrivacy, folders: paneFolders, about: paneAbout })[k](pane);
  }
  SET_TABS.forEach(function(t){ var b = el('button', '', t[1]); b.type = 'button'; b.onclick = function(){ show(t[0]); }; nav.appendChild(b); tabs[t[0]] = b; });
  buttons(d, [{ label: 'Close', fn: function(){ closeDialog(); refresh(); } }]);
  show(tab || 'canvas');
}
function head(pane, title, hint){ pane.appendChild(el('h4', '', title)); if (hint) pane.appendChild(el('p', 'hint', hint)); }
function rowLeft(pane, list){ var r = buttons(pane, list); r.style.justifyContent = 'flex-start'; r.style.marginTop = '12px'; return r; }

function paneCanvas(p){
  head(p, 'Canvas', ST && ST.canvas ? 'Connected to ' + ST.canvasBase + '.' : 'Not connected. Connect to pull work and send grades without downloading anything.');
  p.appendChild(el('label', '', 'Canvas web address'));
  var base = el('input'); base.value = (ST && ST.canvasBase) || 'https://ktufsd.instructure.com'; p.appendChild(base);
  p.appendChild(el('label', '', 'Canvas access token'));
  var tok = el('input'); tok.type = 'password'; tok.autocomplete = 'off'; tok.placeholder = 'In Canvas: Account > Settings > + New Access Token'; p.appendChild(tok);
  var msg = el('div', 'err'); p.appendChild(msg);
  rowLeft(p, [
    { label: 'Connect', cls: 'go', fn: function(){ msg.style.color = ''; msg.textContent = 'Checking...'; call('webConnectCanvas', base.value, tok.value).then(function(r){ tok.value = ''; msg.style.color = r.ok ? 'var(--green)' : ''; msg.textContent = r.ok ? r.text : r.error; refresh(); }).catch(function(e){ msg.textContent = errText(e); }); } },
    { label: 'Disconnect', cls: 'danger', fn: function(){ call('webDisconnectCanvas').then(function(r){ msg.style.color = 'var(--green)'; msg.textContent = r.text; refresh(); }).catch(function(e){ msg.textContent = errText(e); }); } }]);
  p.appendChild(el('p', 'hint', 'The token is saved only in your own Google account. Give it an end date (the last day of school) when you make it, and never paste it anywhere else, including chats with Rowan.')).style.marginTop = '14px';
}

function paneClasses(p){
  head(p, 'Your classes', 'Tick the classes you teach. Only these show in the assignment lists, and Update class list adds their students.');
  var cbox = el('div'); cbox.style.cssText = 'border:1px solid var(--line);border-radius:8px;padding:6px 12px;max-height:240px;overflow:auto';
  cbox.appendChild(el('div', 'hint', 'Loading your Canvas classes...'));
  p.appendChild(cbox);
  var cmsg = el('div', 'err'); p.appendChild(cmsg);
  var cchecks = [];
  rpc('webCourseList').then(function(r){
    cbox.innerHTML = '';
    if (!r || !r.ok) { cbox.appendChild(el('div', 'hint', (r && r.error) || 'Could not load your classes.')); return; }
    if (!r.courses.length) { cbox.appendChild(el('div', 'hint', 'Canvas shows no classes where you are a teacher.')); return; }
    r.courses.forEach(function(c){
      var lab = el('label'); lab.style.cssText = 'display:flex;gap:8px;align-items:center;font-weight:normal;margin:7px 0';
      var cb = el('input'); cb.type = 'checkbox'; cb.checked = c.shown; cb.value = c.id;
      lab.appendChild(cb);
      lab.appendChild(document.createTextNode(c.name + (c.term ? ' (' + c.term + ')' : '') + (c.students !== null ? ', ' + c.students + ' students' : '')));
      cbox.appendChild(lab); cchecks.push(cb);
    });
    if (!r.chosen) { cmsg.style.color = 'var(--amber)'; cmsg.textContent = 'All your Canvas classes show right now. Untick the ones that aren’t yours, then Save classes.'; }
  }).catch(function(e){ cbox.innerHTML = ''; cbox.appendChild(el('div', 'hint', errText(e))); });
  rowLeft(p, [{ label: 'Save classes', cls: 'go', fn: function(){
    var ids = cchecks.filter(function(x){ return x.checked; }).map(function(x){ return x.value; });
    if (!cchecks.length) return;
    if (!ids.length) { cmsg.style.color = ''; cmsg.textContent = 'Tick at least one class.'; return; }
    cmsg.style.color = ''; cmsg.textContent = 'Saving...';
    rpc('webSaveCourses', [ids]).then(function(r){ cmsg.style.color = 'var(--green)'; cmsg.textContent = r.text; }).catch(function(e){ cmsg.textContent = errText(e); });
  } }]);
}

function paneRoster(p){
  head(p, 'Class list', 'The names the tool looks for when it suggests boxes. Add nicknames a student goes by (commas between several). Tick "full name only" when a first or last name is also a common word (Moon, Star, Will, Hope). Changes save on their own.');
  var top = el('div'); top.style.cssText = 'display:flex;gap:8px;align-items:center;flex-wrap:wrap';
  var q = el('input'); q.placeholder = 'Search the class list'; q.style.flex = '1'; top.appendChild(q);
  var up = el('button', 'small', 'Update from Canvas'); up.type = 'button'; top.appendChild(up);
  p.appendChild(top);
  var rm = el('div', 'err'); p.appendChild(rm);
  var t = el('div'); t.style.cssText = 'margin-top:6px;max-height:44vh;overflow:auto;border:1px solid var(--line);border-radius:8px';
  t.appendChild(el('div', 'hint', 'Loading...')).style.padding = '10px';
  p.appendChild(t);
  var rows = [];
  function load(){
    call('webRosterList').then(function(list){
      t.innerHTML = ''; rows = [];
      if (!list.length) { t.appendChild(el('div', 'hint', 'No students yet. Click Update from Canvas.')).style.padding = '10px'; return; }
      list.forEach(function(s){
        var r = el('div'); r.style.cssText = 'display:grid;grid-template-columns:1fr 1fr 130px;gap:8px;align-items:center;padding:6px 10px;border-bottom:1px solid var(--line)';
        r.appendChild(el('span', '', s.name));
        var nk = el('input'); nk.value = s.nick; nk.placeholder = 'nicknames'; nk.setAttribute('aria-label', 'Nicknames for ' + s.name); r.appendChild(nk);
        var l = el('label'); l.style.cssText = 'font-weight:normal;margin:0;font-size:13px;display:flex;gap:6px;align-items:center'; var c = el('input'); c.type = 'checkbox'; c.checked = s.full; l.appendChild(c); l.appendChild(document.createTextNode('full name only')); r.appendChild(l);
        var saveRow = function(){ call('webRosterSave', s.row, s.id, nk.value, c.checked).then(function(x){ r.style.background = x.ok ? 'var(--green-soft)' : 'var(--red-soft)'; if (!x.ok) toast(x.error, true); setTimeout(function(){ r.style.background = ''; }, 900); }).catch(function(e){ toast(errText(e), true); }); };
        nk.onchange = saveRow; c.onchange = saveRow;
        t.appendChild(r); rows.push({ r: r, name: s.name.toLowerCase() });
      });
    }).catch(function(e){ t.innerHTML = ''; t.appendChild(el('div', 'hint', errText(e))).style.padding = '10px'; });
  }
  q.oninput = function(){ var v = q.value.toLowerCase(); rows.forEach(function(x){ x.r.style.display = x.name.indexOf(v) > -1 ? '' : 'none'; }); };
  up.onclick = function(){ rm.style.color = 'var(--muted)'; rm.textContent = 'Updating from Canvas...'; call('webUpdateRoster', '').then(function(r){ rm.style.color = r.ok ? 'var(--green)' : ''; rm.textContent = r.ok ? r.text : r.error; load(); }).catch(function(e){ rm.style.color = ''; rm.textContent = errText(e); }); };
  load();
}

function paneAuto(p){
  head(p, 'Auto-run', 'Every 10 minutes the tool turns new work waiting in the Inbox folders into coded files for you to check. Nothing goes to Rowan until you check names and commit.');
  var lab = el('label'); lab.style.cssText = 'display:flex;gap:8px;align-items:center;font-weight:600';
  var cb = el('input'); cb.type = 'checkbox'; cb.checked = !!(ST && ST.autoRun);
  lab.appendChild(cb); lab.appendChild(document.createTextNode('Auto-run is on'));
  p.appendChild(lab);
  var am = el('div', 'err'); am.style.color = 'var(--green)'; p.appendChild(am);
  cb.onchange = function(){ am.textContent = 'Saving...'; call('webAutoRun', cb.checked).then(function(r){ am.textContent = r.text; refresh(); }).catch(function(e){ am.style.color = ''; am.textContent = errText(e); }); };
}

/* Version 30: who can open what, and whether everything the tool needs is in place */
function panePrivacy(p){
  head(p, 'Privacy check', 'Looks at who can open each folder, your Canvas connection, and anything left over that should not be. Names never leave this page.');
  var box = el('div'); p.appendChild(box);
  function run(){
    box.innerHTML = ''; var w = el('p'); w.appendChild(el('span', 'spin')); w.appendChild(document.createTextNode('Checking. This takes a few seconds...')); box.appendChild(w);
    rpc('webHealth').then(function(r){
      box.innerHTML = '';
      if (!r || !r.ok) { box.appendChild(el('p', 'err', (r && r.error) || 'The check did not run.')); return; }
      var word = { good: 'Good', warn: 'Look', bad: 'Fix', note: 'Note' };
      r.checks.forEach(function(c){
        var row = el('div', 'hc');
        row.appendChild(el('span', 'st ' + c.state, word[c.state] || 'Note'));
        var mid = el('div'); mid.appendChild(el('b', '', c.title)); var tx = el('span', 't', c.text); mid.appendChild(tx); row.appendChild(mid);
        var act = el('div');
        if (c.fix === 'clearTemp') { var b1 = el('button', 'small', 'Delete them'); b1.type = 'button'; b1.onclick = function(){ b1.disabled = true; rpc('webHealthFix', ['clearTemp']).then(function(x){ toast((x && (x.text || x.error)) || 'Done.', x && x.ok === false); run(); }).catch(function(e){ toast(errText(e), true); b1.disabled = false; }); }; act.appendChild(b1); }
        if (c.fix === 'reclean') { var b2 = el('button', 'small go', 'Re-clean them'); b2.type = 'button'; b2.onclick = function(){ reclean(b2, tx, run); }; act.appendChild(b2); }
        if (c.fix === 'canvas') { var b3 = el('button', 'small', 'Open Canvas settings'); b3.type = 'button'; b3.onclick = function(){ settings('', 'canvas'); }; act.appendChild(b3); }
        if (c.url) { var a = el('a', '', 'Open'); a.href = c.url; a.target = '_blank'; act.appendChild(a); }
        row.appendChild(act); box.appendChild(row);
      });
      rowLeft(box, [{ label: 'Check again', fn: run }]);
    }).catch(function(e){ box.innerHTML = ''; box.appendChild(el('p', 'err', errText(e))); rowLeft(box, [{ label: 'Try again', fn: run }]); });
  }
  run();
}
/* Rewrites coded files saved by older versions the version 30 way, a few at a time until none are left */
function reclean(btn, line, after){
  btn.disabled = true; var total = 0, skipped = 0;
  (function step(){
    line.textContent = total ? total + ' re-cleaned so far. Still working...' : 'Working. Keep this page open...';
    rpc('webReclean').then(function(r){
      if (!r || !r.ok) { line.textContent = (r && r.error) || 'Re-clean stopped.'; btn.disabled = false; return; }
      total += r.done || 0; skipped += r.skipped || 0;
      if (r.left && (r.done || r.skipped)) return step();
      toast(plural(total, 'file') + ' re-cleaned.' + (skipped ? ' ' + skipped + ' could not be and were left as they are.' : ''));
      after();
    }).catch(function(e){ line.textContent = errText(e); btn.disabled = false; });
  })();
}

function paneFolders(p){
  head(p, 'Folders', 'Where everything lives in your school Google Drive. You rarely need these.');
  if (!ST) { p.appendChild(el('p', 'hint', 'Not loaded yet.')); return; }
  [['1 Inbox', ST.links.inbox, 'New work waiting to be turned into coded files.'],
   ['2 Ready for Claude', ST.links.ready, 'Checked, coded files. The only folder Rowan reads.'],
   ['3 Processed originals (private)', ST.links.done, 'Originals and files waiting for Check names. They have names.'],
   ['Claude Grades Sheet', ST.links.grades, 'Rowan’s scores and feedback, by code.'],
   ['The Anonymizer Sheet', ST.links.sheet, 'The class list, the key from codes to names, and the log.']].forEach(function(x){
    if (!x[1]) return;
    var r = el('div'); r.style.cssText = 'padding:9px 0;border-top:1px solid var(--line)';
    var a = el('a', '', x[0]); a.href = x[1]; a.target = '_blank'; r.appendChild(a);
    r.appendChild(el('div', 'hint', x[2])); p.appendChild(r);
  });
}

function paneAbout(p){
  head(p, 'About', 'Student Work Anonymizer' + (ST && ST.version ? ', version ' + ST.version : '') + '. It runs in your school Google account, and only you can open it.');
  var line = el('p', 'hint', 'Checking for updates...'); p.appendChild(line);
  call('webUpdateInfo').then(function(u){
    if (u && u.ready) { line.textContent = 'Version ' + u.latest + ' is ready. ' + (u.notes || ''); rowLeft(p, [{ label: 'Install version ' + u.latest, cls: 'go', fn: installUpdate }]); }
    else if (u && u.error) line.textContent = u.error;
    else line.textContent = 'You have the newest version.';
    p.appendChild(el('p', 'hint', 'If an update ever looks wrong: open the Anonymizer Sheet and click Anonymizer > Undo the last update.')).style.marginTop = '14px';
  }).catch(function(e){ line.textContent = errText(e); });
}
function rosterDialog(){ settings('', 'roster'); }

/* ---------- the page ---------- */
var STEP_NAMES = [['get', 'Get the work'], ['clean', 'Check names'], ['rowan', 'Rowan grades'], ['review', 'Your review'], ['send', 'Send to Canvas'], ['finish', 'Finish']];
function stepState(a){
  var s = {};
  if (a.next === 'old') return s;
  var hasWork = a.coded > 0 || a.graded > 0 || a.inbox || a.scans || a.toMatch || a.toBuild || a.toCheck;
  s.get = hasWork ? 'done' : 'now';
  s.clean = (a.inbox || a.scans || a.toMatch || a.toBuild || a.toCheck) ? 'now' : (a.coded || a.graded ? 'done' : '');
  s.rowan = a.next === 'rowan' ? 'now' : (a.graded && a.graded >= a.coded ? 'done' : '');
  s.review = a.review ? (a.next === 'review' ? 'now' : '') : (a.graded ? 'done' : '');
  s.send = a.toSend ? (a.next === 'send' ? 'now' : '') : (a.graded ? 'done' : '');
  s.finish = a.next === 'finish' ? 'now' : '';
  // nothing after the step you're on shows as done yet
  var seen = false;
  STEP_NAMES.forEach(function(x){ if (seen && s[x[0]] === 'done') s[x[0]] = ''; if (s[x[0]] === 'now') seen = true; });
  return s;
}
function stepText(k, a){
  if (k === 'get') return a.next === 'old' ? 'nothing left' : a.coded ? plural(a.coded, 'student') + (a.extraFiles ? ' (+' + plural(a.extraFiles, 'extra file') + ')' : '') : (a.paper ? 'scan it' : (a.inbox || a.toCheck ? 'pulled' : 'pull it'));
  if (k === 'clean' && a.toCheck && !a.inbox) return (a.checked ? a.checked + ' of ' + a.toCheck + ' checked' : a.toCheck + ' to check') + (a.heldNames ? ', ' + a.heldNames + ' held' : '');
  if (k === 'clean') return a.toMatch ? a.toMatch + ' pages to match' : (a.inbox || a.scans) ? plural(a.inbox || a.scans, 'file') + ' to get ready' : a.toBuild ? 'saving' : (a.held ? a.held + ' held' : '');
  if (k === 'rowan') return a.toGrade ? a.toGrade + ' to grade' : (a.graded ? a.graded + ' graded' : '');
  if (k === 'review') return a.review ? a.review + ' waiting' : '';
  if (k === 'send') return a.toSend ? a.toSend + ' to send' : (a.graded ? 'all sent' : '');
  return '';
}
var CHIP = { name: ['Needs you', 'you'], clean: ['New files', ''], check: ['Needs you', 'you'], match: ['Needs you', 'you'], rowan: ['Waiting for Rowan', ''], review: ['Needs you', 'you'], send: ['Ready to send', 'you'], finish: ['All sent', 'done'], get: ['Not started', ''], old: ['Old run', ''] };
function checkNames(a){ openView('check', 'Check names: ' + a.run, a.run); }
function review(){ openView('review', 'Review what Rowan was not sure about'); }
function seeWork(a){ openView('viewer', a.run, a.run); }

/* What needs you, most urgent first: [{ title, sub, label, fn }] (no label = waiting on someone else) */
function nextItems(){
  var out = [];
  if (ST.looseFiles) out.push({ title: 'Files are sitting loose in the Inbox', sub: 'Say which assignment they belong to', label: 'Get files ready', fn: function(){ clean(); } });
  ST.assignments.forEach(function(a){
    if (a.next === 'old') return;
    if (a.inbox || a.scans || a.toBuild) out.push({ title: plural(a.inbox || a.scans || a.toBuild, 'new file') + ' to get ready', sub: a.run, label: 'Get files ready', fn: function(){ clean(); } });
    if (a.toMatch) out.push({ title: a.toMatch + ' scanned pages to match to students', sub: a.run, label: 'Match names', fn: function(){ openView('match', 'Match names: ' + a.run, a.run); } });
    if (a.toCheck) {
      var left = a.toCheck - a.checked - (a.heldNames || 0);
      var title = left > 0 ? plural(left, 'file') + ' to check for names' : a.checked ? a.checked + ' checked and ready to commit' : plural(a.heldNames, 'file') + ' held back';
      var sub = a.run + (left > 0 && a.checked ? ', ' + a.checked + ' of ' + a.toCheck + ' checked' : '') + (a.heldNames && (left > 0 || a.checked) ? ', ' + a.heldNames + ' held back because a name still shows' : (a.heldNames ? ': a name still shows' : ''));
      out.push({ title: title, sub: sub, label: left > 0 ? 'Check names' : a.checked ? 'Commit them' : 'Fix the boxes', fn: function(){ checkNames(a); } });
    }
    if (a.review) out.push({ title: plural(a.review, 'answer') + ' Rowan was not sure about', sub: a.run, label: 'Review', fn: review });
    if (a.toName) out.push({ title: plural(a.toName, 'test') + ' to match to students', sub: a.run + '. Any time before you send grades; Rowan can grade first.', label: 'Match names', fn: function(){ nameGrid(a); } });   // version 33
    if (a.toSend && a.next === 'send') out.push({ title: plural(a.toSend, 'grade') + ' to send to Canvas', sub: a.run, label: 'Send to Canvas', fn: function(){ send(a); } });
    if (a.checks) out.push({ title: plural(a.checks, 'file') + ' flagged to look over', sub: a.run, label: 'See the work', fn: function(){ seeWork(a); } });
    if (a.toGrade && a.next === 'rowan' && isTest(a)) out.push({ title: plural(a.toGrade, 'test') + ' ready for Rowan', sub: a.run + '. Download the zip, drag it into your Rowan chat and say “grade.”', label: 'Download for Rowan', fn: function(){ rowanZip(a); } });
    else if (a.toGrade && a.next === 'rowan') out.push({ title: 'Waiting for Rowan: ' + a.toGrade + ' to grade', sub: a.run + '. Open your Rowan chat and say “grade.”', wait: true });
  });
  return out;
}
function renderNext(){
  var box = $('next'); box.innerHTML = '';
  var items = nextItems();
  if (!items.length) {
    var c = el('div', 'clear', 'Nothing needs you right now.');
    c.appendChild(el('span', '', ST.assignments.length ? 'New work shows up here when it comes in.' : 'Start by getting an assignment’s projects from Canvas.'));
    box.appendChild(c); return;
  }
  items.sort(function(a, b){ return (a.wait ? 1 : 0) - (b.wait ? 1 : 0); });
  items.forEach(function(it){
    var r = el('div', 'todo' + (it.wait ? ' later' : ''));
    var w = el('div', 'what'); w.appendChild(el('b', '', it.title)); w.appendChild(el('span', '', it.sub)); r.appendChild(w);
    if (it.label) { var b = el('button', '', it.label); b.type = 'button'; b.onclick = it.fn; r.appendChild(b); }
    else r.appendChild(el('span', 'tag', 'Not you yet'));
    box.appendChild(r);
  });
}
function cardFor(a){
  var c = el('div', 'card');
  var top = el('div', 'top'); top.appendChild(el('span', 'name', a.run));
  if (a.paper) top.appendChild(el('span', 'chip paper', 'Paper test'));
  var chip = (a.next === 'rowan' && isTest(a)) ? ['Needs you', 'you'] : (CHIP[a.next] || ['', '']);   /* version 32: the download is yours to do */
  top.appendChild(el('span', 'chip' + (chip[1] ? ' ' + chip[1] : ''), chip[0]));   /* version 33: this line had been swallowed by the comment above */
  c.appendChild(top);
  var st = stepState(a), tr = el('div', 'track');
  STEP_NAMES.forEach(function(s){
    var d = el('div', 'step' + (st[s[0]] ? ' ' + st[s[0]] : '')); d.appendChild(el('b', '', s[1])); d.appendChild(document.createTextNode(stepText(s[0], a) || ' ')); tr.appendChild(d);
    if (s[0] === 'send' && (a.graded || a.toSend)) { d.className += ' click'; d.title = a.toSend ? 'Send to Canvas' : 'Send to Canvas again (only what Canvas is missing)'; d.setAttribute('role', 'button'); d.tabIndex = 0; d.onclick = function(){ send(a); }; d.onkeydown = function(e){ if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); send(a); } }; }
  });
  c.appendChild(tr);
  var act = el('div', 'actions');
  var main = null;
  if (a.next === 'clean') main = ['Get files ready', function(){ clean(); }];
  else if (a.next === 'check') main = ['Check names (' + (a.checked ? a.checked + ' of ' : '') + a.toCheck + (a.checked ? ' checked' : '') + ')', function(){ checkNames(a); }];
  else if (a.next === 'match') main = ['Match names (' + a.toMatch + ' pages)', function(){ openView('match', 'Match names: ' + a.run, a.run); }];
  else if (a.next === 'rowan' && isTest(a)) { main = ['Download for Rowan', function(){ rowanZip(a); }]; act.appendChild(el('span', 'wait', 'Then drag the zip into your Rowan chat and say “grade.”')); }
  else if (a.next === 'rowan') act.appendChild(el('span', 'wait', 'Waiting for Rowan. Open your Rowan chat and say “grade.”'));
  else if (a.next === 'review') main = ['Review ' + plural(a.review, 'answer'), review];
  else if (a.next === 'send') main = ['Send ' + plural(a.toSend, 'grade') + ' to Canvas', function(){ send(a); }];
  else if (a.next === 'name') { main = ['Match names (' + a.toName + ')', function(){ nameGrid(a); }]; act.appendChild(el('span', 'wait', 'Match each test to a student, then send the grades.')); }
  else if (a.next === 'get') main = a.paper ? ['Upload the class scan', function(){ uploadScan(a.run); }] : ['Get projects from Canvas', function(){ pull(a.canvas); }];
  if (a.next === 'finish') act.appendChild(el('span', 'facts', 'All sent. Finish it once no more late work is coming.'));
  if (a.next === 'old') act.appendChild(el('span', 'facts', 'Nothing for this one is left in the folders and Rowan has no grades under this name. Finish clears its leftover codes.'));
  if (main) { var m = el('button', 'go', main[0]); m.type = 'button'; m.onclick = main[1]; act.appendChild(m); }
  var extra = [];
  if (a.toCheck && a.next !== 'check') extra.push(['Check names (' + a.toCheck + ')', function(){ checkNames(a); }]);
  if (a.coded || a.graded) extra.push(['See the work', function(){ seeWork(a); }]);
  if (a.checks) extra.push(['Look over ' + a.checks + ' flagged', function(){ seeWork(a); }]);
  if (a.paper) extra.push([(a.key || a.notes) ? 'Answer key and notes ✓' : 'Add answer key and notes', function(){ keyDialog(a); }]);
  if (a.toName && a.next !== 'name') extra.push(['Match names (' + a.toName + ')', function(){ nameGrid(a); }]);   // version 33
  if (a.paper && a.next !== 'get') extra.push(['Upload more scans', function(){ uploadScan(a.run); }]);
  if (a.tests) extra.push(['Class report', function(){ testReport(a); }]);   // version 32
  if (a.tests) extra.push(['PDF report', function(){ reportPdf(a); }]);   // version 36
  if (a.tests) extra.push([a.curved ? 'Square root curve ✓' : 'Square root curve', function(){ curveDialog(a); }]);
  if (a.coded && (a.next !== 'rowan' || !isTest(a))) extra.push([a.toGrade ? 'Download for Rowan (' + a.toGrade + ')' : 'Download for Rowan', function(){ rowanZip(a); }]);
  if (a.canvas && !a.paper && a.next !== 'get') extra.push(['Get late work', function(){ pull(a.canvas); }]);
  if (a.review && a.next !== 'review') extra.push(['Review (' + a.review + ')', review]);
  if ((a.toSend || a.graded) && a.next !== 'send') extra.push([a.toSend ? 'Send to Canvas' : 'Send to Canvas again', function(){ send(a); }]);
  extra.forEach(function(x){ var b2 = el('button', 'link', x[0]); b2.type = 'button'; b2.onclick = x[1]; act.appendChild(b2); });
  if (a.graded || a.next === 'old') { act.appendChild(el('span', 'spacer')); var fb = el('button', 'link danger', a.next === 'old' ? 'Finish (clear it out)' : 'Finish (delete its files)'); fb.type = 'button'; fb.onclick = function(){ finish(a); }; act.appendChild(fb); }
  c.appendChild(act);
  if (a.heldFiles && a.heldFiles.length) c.appendChild(heldBox(a));
  return c;
}
function render(){
  $('ver').textContent = ST && ST.version ? 'Version ' + ST.version : '';
  $('canvasChip').textContent = ST.canvas ? 'Canvas connected' : 'Canvas not connected';
  $('canvasChip').className = 'pill ' + (ST.canvas ? 'on' : 'off');
  $('autoChip').textContent = 'Auto-run ' + (ST.autoRun ? 'on' : 'off');
  $('autoChip').className = 'pill ' + (ST.autoRun ? 'on' : '');
  $('stamp').textContent = STAMP;
  renderNext();
  var list = $('list'); list.innerHTML = '';
  var live = ST.assignments.filter(function(a){ return a.next !== 'old'; }), old = ST.assignments.filter(function(a){ return a.next === 'old'; });
  if (!live.length) list.appendChild(el('div', 'empty', ST.assignments.length ? 'No assignments in progress.' : 'No assignments yet. Click “Get projects from Canvas” above to bring in the first one.'));
  live.forEach(function(a){ list.appendChild(cardFor(a)); });
  $('older').hidden = !old.length;
  $('olderSum').textContent = plural(old.length, 'older run') + ' with nothing left to do';
  var ol = $('oldList'); ol.innerHTML = '';
  old.forEach(function(a){ ol.appendChild(cardFor(a)); });
}
function clock(){ var d = new Date(), h = d.getHours(), m = d.getMinutes(); return ((h % 12) || 12) + ':' + (m < 10 ? '0' : '') + m + (h < 12 ? ' am' : ' pm'); }
function refresh(){
  $('refresh').textContent = 'Checking...'; $('refresh').disabled = true;
  return call('webStatus').then(function(s){ ST = s; STAMP = 'Updated ' + clock(); render(); })
    .catch(function(e){
      if (!ST) { $('next').innerHTML = ''; $('next').appendChild(el('div', 'clear', 'Could not load.')); $('list').innerHTML = ''; $('list').appendChild(el('div', 'empty', errText(e))); }
      else { STAMP = 'Could not refresh. Showing what was here before.'; $('stamp').textContent = STAMP; toast('Could not refresh: ' + errText(e), true); }
    })
    .then(function(){ $('refresh').textContent = 'Refresh'; $('refresh').disabled = false; });
}

/* ---------- updates ---------- */
function installUpdate(){
  busy('Install the update', 'Installing. This takes about 10 seconds...');
  call('webInstallUpdate').then(function(r){
    var d = openDialog('Install the update');
    if (r.ok) { d.appendChild(el('p', '', r.text)); buttons(d, [{ label: 'Reload now', cls: 'go', fn: function(){ try { window.top.location.reload(); } catch (e) { location.reload(); } } }]); }
    else { var p = el('p', '', r.error); p.style.color = 'var(--red)'; d.appendChild(p); buttons(d, [{ label: 'OK', cls: 'go', fn: closeDialog }]); }
  }).catch(fail('Install the update'));
}
function checkUpdate(){
  call('webUpdateInfo').then(function(u){
    var box = $('update'); box.innerHTML = '';
    if (!u || !u.ready) return;
    var b = el('div', 'banner');
    b.appendChild(el('span', '', 'Update ready from Rowan (version ' + u.latest + '). ' + (u.notes || '')));
    var x = el('button', 'small go', 'Install'); x.type = 'button'; x.onclick = installUpdate;
    b.appendChild(x); box.appendChild(b);
  }).catch(function(){});
}
$('tPull').onclick = function(){ pull(); };
$('tPaper').onclick = paper;
$('tSetup').onclick = setupTest;   /* version 35 */
/* version 32: the Paper test tile is back (version 27 hid it) */
$('tClean').onclick = function(){ clean(); };
$('refresh').onclick = refresh;
$('settingsBtn').onclick = function(){ settings(); };
$('canvasChip').onclick = function(){ settings('', 'canvas'); };
$('autoChip').onclick = function(){ settings('', 'auto'); };
if (CACHED) { ST = CACHED; STAMP = 'Showing what was here last time. Checking now...'; render(); }
refresh().then(checkUpdate);
</script>
</body></html>
`;

/* Version 19: checking for updates, Install and Undo are in the starter (Code.gs). */

/* ============================== CLEANUP =========================== */

/** Permanently deletes one assignment's files and rows once you are done with it (including late work). */
function finishAssignment() {
  showNamePicker_('finish', 'Finish an assignment',
    'Which assignment is finished? (Grades are in Canvas and no more late work is coming.) You will be asked to confirm before anything is deleted.', false);
}

function finishAssignmentFor_(run) {
  const ui = ui_();
  if (!run) return;
  const sure = ui.alert('Finish "' + run + '"?',
    'This PERMANENTLY deletes, for this assignment only:\n' +
    '- the original files (with names) and the coded PDFs\n' +
    '- for a paper test: the scans and its pages\n' +
    '- its rows on the Key, Results, Log and Canvas Pulls tabs, and in Claude\'s grades Sheet (including Review)\n\n' +
    'Make sure the grades are in Canvas first. This cannot be undone.', ui.ButtonSet.YES_NO);
  if (sure !== ui.Button.YES) return;
  const t0 = Date.now();

  const f = folders_();
  const codes = {};
  ss_().getSheetByName(TAB_KEY).getDataRange().getValues().slice(1)
    .forEach(r => { if (r[0] === run) codes[String(r[1])] = true; });

  [f.done, f.ready, f.inbox].forEach(parent => {
    const it = parent.getFoldersByName(run);
    while (it.hasNext()) deleteForever_(it.next().getId());
  });
  const scans = f.inbox.getFoldersByName(run + SCAN_SUFFIX);   // version 10: paper test scans
  while (scans.hasNext()) deleteForever_(scans.next().getId());
  emptyFolder_(f.temp);

  deleteRows_(ss_().getSheetByName(TAB_RESULTS), r => codes[String(r[0]).trim()], 2);
  deleteRows_(ss_().getSheetByName(TAB_LOG), r => r[1] === run, 2);
  deleteRows_(ss_().getSheetByName(TAB_PULLS), r => r[0] === run, 2);
  deleteRows_(ss_().getSheetByName(TAB_KEY), r => r[0] === run, 2);
  const cg = claudeGradesSheet_();
  if (cg) deleteRows_(cg, r => codes[String(r[1]).trim()] || r[0] === run, 2);
  const book = claudeGradesBook_();
  const rv = book ? book.getSheetByName(REVIEW_TAB) : null;
  if (rv) deleteRows_(rv, r => codes[String(r[1]).trim()] || r[0] === run, 2);
  deleteRows_(ss_().getSheetByName(TAB_SCANS), r => r[0] === run, 2);
  deleteRows_(ss_().getSheetByName(TAB_PLAN), r => r[0] === run, 2);
  deleteRows_(ss_().getSheetByName(TAB_BOXES), r => r[0] === run, 2);   // version 28
  resultsFormulas_();   // version 29: deleting row 2 of Results took its name formulas with it
  const props = PropertiesService.getDocumentProperties();
  ['SOUT::', 'CHKF::', 'CHK::', 'OUT::', 'MADE::', 'FLAG::'].forEach(k => { try { props.deleteProperty(k + run); } catch (e) { /* ignore */ } });   // version 29: codes only, but no reason to keep them
  timing_('Finish', t0, run, '');

  // Originals left loose by versions 1 to 4 (before they were kept per assignment)
  const loose = [];
  const it = f.done.getFiles();
  while (it.hasNext()) loose.push(it.next().getId());
  let extra = '';
  if (loose.length && ui.alert('Older originals',
      loose.length + ' original file(s) from before version 5 are loose in "3 Processed originals." They have names in them. Delete them too?',
      ui.ButtonSet.YES_NO) === ui.Button.YES) {
    loose.forEach(deleteForever_);
    extra = ' Also deleted ' + loose.length + ' older original(s).';
  }
  ui.alert('"' + run + '" is finished. Its files and rows are deleted.' + extra +
    '\n\nAlso delete any copies you downloaded to your computer (submissions.zip, Grades csv files).');
}

function deleteForever_(id) {
  try { Drive.Files.remove ? Drive.Files.remove(id) : Drive.Files.delete(id); }
  catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) { try { DriveApp.getFolderById(id).setTrashed(true); } catch (e3) { /* ignore */ } } }
}

function emptyFolder_(folder) {
  const it = folder.getFiles();
  while (it.hasNext()) deleteForever_(it.next().getId());
}

function deleteRows_(sh, test, firstRow) {
  if (!sh) return;
  const data = sh.getDataRange().getValues();
  const rows = [];
  for (let i = firstRow - 1; i < data.length; i++) if (test(data[i])) rows.push(i + 1);
  deleteRowNumbers_(sh, rows);
}

/**
 * Version 29: deletes these sheet rows (1-based) in blocks of rows next to each other, bottom block first,
 * instead of one row at a time. If Google won't delete a block (it can't delete every row that isn't frozen),
 * that block is emptied instead.
 */
function deleteRowNumbers_(sh, rows) {
  if (!sh || !rows || !rows.length) return;
  const sorted = rows.map(Number).filter(n => n >= 1).sort((a, b) => b - a);
  const blocks = [];
  sorted.forEach(n => {
    const last = blocks[blocks.length - 1];
    if (last && n === last.start - 1) { last.start = n; last.count++; }
    else if (!last || n < last.start) blocks.push({ start: n, count: 1 });
  });
  blocks.forEach(b => {
    try { sh.deleteRows(b.start, b.count); }
    catch (e) { try { sh.getRange(b.start, 1, b.count, sh.getMaxColumns()).clearContent(); } catch (e2) { /* ignore */ } }
  });
}

/** Version 29: puts the Results tab's name lookups back in D2 and E2 if a delete took them. */
function resultsFormulas_() {
  try {
    const res = ss_().getSheetByName(TAB_RESULTS);
    if (!res) return;
    const f = res.getRange('D2:E2').getFormulas()[0];
    if (!f[0]) res.getRange('D2').setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,Key!B:D,2,FALSE),"code not found")))');
    if (!f[1]) res.getRange('E2').setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,Key!B:D,3,FALSE),"")))');
  } catch (e) { /* ignore */ }
}

/* ========================= FILE HANDLING ========================== */

async function processFile_(file, ctx) {
  let target = file;
  let mime = file.getMimeType();
  const name = file.getName();

  if (mime === 'application/vnd.google-apps.shortcut') {
    target = DriveApp.getFileById(file.getTargetId());
    mime = target.getMimeType();
  }

  let owner = '';
  try { owner = target.getOwner() ? target.getOwner().getEmail().toLowerCase() : ''; } catch (e) { owner = ''; }

  const student = matchStudent_(name, ctx.roster, owner) ||
                  (target !== file ? matchStudent_(target.getName(), ctx.roster, owner) : null);
  const code = student ? ctx.codeMap[studentKey_(student)] : unmatchedCode_(ctx.run, name);
  const notes = student ? [] : ['Could not match this file to a student. Original file: ' + name];

  const ext = (extOf_(name) || extOf_(target.getName())).toLowerCase();
  let outName = null;

  if (mime === MimeType.GOOGLE_DOCS) {
    outName = copyScrubExport_(target, 'doc', code, ctx);
  } else if (mime === MimeType.GOOGLE_SLIDES) {
    outName = copyScrubExport_(target, 'slides', code, ctx);
  } else if (mime === MimeType.GOOGLE_SHEETS) {
    outName = copyScrubExport_(target, 'sheet', code, ctx);
  } else if (mime.indexOf('application/vnd.google-apps') === 0) {
    notes.push('Google file type not supported (' + mime.replace('application/vnd.google-apps.', '') + '). Check it yourself.');
  } else if (['gdoc', 'gslides', 'gsheet'].indexOf(ext) > -1) {
    // Google Drive for desktop shortcut files: a small text file pointing at the real Google file
    const r = handleGoogleShortcut_(target, code, ctx);
    outName = r.outName;
    if (r.note) notes.push(r.note);
  } else if (['key', 'pages', 'numbers'].indexOf(ext) > -1) {
    notes.push('Apple ' + ext + ' file. Google cannot open these. Ask the student for a PDF (File > Export To > PDF).');
  } else if (DOC_EXT.indexOf(ext) > -1) {
    outName = importScrubExport_(target, MimeType.GOOGLE_DOCS, 'doc', code, ctx);
  } else if (SLIDE_EXT.indexOf(ext) > -1) {
    outName = importScrubExport_(target, MimeType.GOOGLE_SLIDES, 'slides', code, ctx);
  } else if (SHEET_EXT.indexOf(ext) > -1) {
    outName = importScrubExport_(target, MimeType.GOOGLE_SHEETS, 'sheet', code, ctx);
  } else if (ext === 'pdf' && ctx.boxMode) {   // version 28: kept exactly as turned in; you box the names in Check names
    outName = nextOutName_(code, '.pdf', ctx.outFolder);
    ctx.outFolder.createFile(target.getBlob().setName(outName));
  } else if (ext === 'pdf' && ctx.lastTry) {   // version 20: too slow page by page twice; one-step rebuild
    outName = importScrubExport_(target, MimeType.GOOGLE_DOCS, 'doc', code, ctx);
    notes.push('This PDF was too slow to check page by page, so it was rebuilt from its text in one step. Layout or pictures may look different; check it by eye.');
  } else if (ext === 'pdf') {
    const r = await handlePdf_(target, code, ctx);
    outName = r.outName;
    if (r.note) notes.push(r.note);
  } else if (ext === 'html' || ext === 'htm') {
    const r = handleHtml_(target, code, ctx);
    outName = r.outName;
    if (r.note) notes.push(r.note);
  } else if (IMG_EXT.indexOf(ext) > -1) {
    try {
      const png = target.getBlob().getAs('image/png');   // re-encoding drops photo metadata (EXIF/GPS)
      outName = nextOutName_(code, '.png', ctx.outFolder);
      ctx.outFolder.createFile(png.setName(outName));
      notes.push('Image: check it by eye for names, faces or handwriting.');
    } catch (e) {
      notes.push('Image could not be copied (' + ext + '). Check the original yourself.');
    }
  } else if (ext === 'zip') {
    notes.push('A zip inside the zip. Unzip it and drop those files into the Inbox.');
  } else {
    notes.push('Not processed (' + (ext || mime) + '). Video, Apple Pages/Keynote and similar files need a manual check.');
  }

  return { code: code, outName: outName, note: notes.join(' ') };
}

function googleFileById_(id, code, ctx) {
  try {
    const gf = DriveApp.getFileById(id);
    const m = gf.getMimeType();
    const kind = m === MimeType.GOOGLE_SLIDES ? 'slides' : m === MimeType.GOOGLE_SHEETS ? 'sheet' : m === MimeType.GOOGLE_DOCS ? 'doc' : null;
    if (kind) return { outName: copyScrubExport_(gf, kind, code, ctx), note: '' };
    return { outName: null, note: 'Link to a Google file type it cannot clean. Check it yourself.' };
  } catch (e) {
    return { outName: null, note: 'Google file you do not have access to. Open it from Canvas, use File > Download > PDF, rename the PDF to the student\'s name, and drop it in the Inbox.' };
  }
}

function handleGoogleShortcut_(file, code, ctx) {
  const text = file.getBlob().getDataAsString();
  let id = '';
  try {
    const j = JSON.parse(text);
    id = j.doc_id || String(j.resource_id || '').split(':').pop() || '';
    if (!id && j.url) { const m = String(j.url).match(/\/d\/([a-zA-Z0-9_-]{20,})/); if (m) id = m[1]; }
  } catch (e) {
    const m = text.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || text.match(/"doc_id"\s*:\s*"([a-zA-Z0-9_-]{20,})"/);
    if (m) id = m[1];
  }
  if (!id) return { outName: null, note: 'Google shortcut file with no link inside. Open the work from Canvas, download it as a PDF, rename it to the student\'s name, and drop it in the Inbox.' };
  return googleFileById_(id, code, ctx);
}

function handleHtml_(file, code, ctx) {
  const html = file.getBlob().getDataAsString();
  const g = html.match(/https:\/\/(?:docs|drive)\.google\.com\/[^"'\s<>]*?\/d\/([a-zA-Z0-9_-]{20,})/);
  if (g) return googleFileById_(g[1], code, ctx);
  const isLinkOnly = /http-equiv=["']?refresh/i.test(html) ||
    (html.replace(/<[^>]+>/g, ' ').trim().length < 400 && /https?:\/\//i.test(html));
  if (isLinkOnly) {
    const url = (html.match(/https?:\/\/[^"'\s<>]+/) || [''])[0];
    return { outName: null, note: 'Link submission, not a file (' + url.split('?')[0] + '). Open it and export a PDF into the Inbox if you want it graded.' };
  }
  // Canvas text-entry submission
  return { outName: importScrubExport_(file, MimeType.GOOGLE_DOCS, 'doc', code, ctx), note: '' };
}

function copyScrubExport_(googleFile, kind, code, ctx) {
  const tmp = googleFile.makeCopy('tmp_' + Utilities.getUuid(), ctx.temp);
  return scrubAndExport_(tmp.getId(), kind, code, ctx);
}

function importScrubExport_(file, targetMime, kind, code, ctx) {
  let blob = file.getBlob();
  const ext = extOf_(file.getName()).toLowerCase();
  if (MIME_BY_EXT[ext]) blob = blob.setContentType(MIME_BY_EXT[ext]);
  const tmpId = importAs_(blob, targetMime, ctx.temp.getId(), ext === 'pdf');
  return scrubAndExport_(tmpId, kind, code, ctx);
}

function scrubAndExport_(tmpId, kind, code, ctx) {
  try {
    if (ctx.boxMode) { /* version 28: converted only; you box the names in Check names */ }
    else if (kind === 'doc') scrubDocument_(tmpId, ctx.rules);
    else if (kind === 'slides') scrubSlides_(tmpId, ctx.rules);
    else if (kind === 'sheet') scrubSheet_(tmpId, ctx.rules);
    const outName = nextOutName_(code, '.pdf', ctx.outFolder);
    const tmp = DriveApp.getFileById(tmpId);
    tmp.setName(outName.replace(/\.pdf$/, ''));
    ctx.outFolder.createFile(tmp.getAs(MimeType.PDF).setName(outName));
    return outName;
  } finally {
    deleteForever_(tmpId);   // version 29: it has names in it, so it doesn't wait 30 days in the Trash
  }
}

function importAs_(blob, targetMime, folderId, isPdf) {
  const title = 'tmp_' + Utilities.getUuid();
  if (Drive.Files.create) {   // Drive API v3 (current default)
    return Drive.Files.create({ name: title, mimeType: targetMime, parents: [folderId] }, blob).id;
  }
  return Drive.Files.insert(  // Drive API v2
    { title: title, mimeType: targetMime, parents: [{ id: folderId }] }, blob,
    { convert: true, ocr: !!isPdf }).id;
}

/* ========================= PDFs, PAGE BY PAGE ===================== */
/*
 * A PDF keeps its original look. Each page is checked for a student's name
 * (or email or Canvas ID). Pages without one are copied exactly as the student
 * made them. Only a page WITH a name is swapped for a plain version of that page
 * with the code in the name's place. The new PDF has no hidden title, author,
 * comments or annotations from the original.
 */

function loadPdfLib_() {
  if (typeof globalThis.PDFLib !== 'undefined') return globalThis.PDFLib;
  if (typeof globalThis.setTimeout === 'undefined') {
    globalThis.setTimeout = function (fn) { fn(); return 0; };
    globalThis.clearTimeout = function () {};
  }
  // Version 30: the add-on is run only if it is byte for byte the file this tool was tested with, and it is
  // remembered for 6 hours so most runs don't download it again.
  const cache = CacheService.getScriptCache();
  let code = null;
  try {
    const n = Number(cache.get('pdflib:n'));
    if (n > 0) {
      const keys = [];
      for (let i = 0; i < n; i++) keys.push('pdflib:' + i);
      const got = cache.getAll(keys);
      if (keys.every(k => typeof got[k] === 'string')) code = keys.map(k => got[k]).join('');
    }
  } catch (e) { code = null; }
  const hex = bytes => bytes.map(b => ((b & 255) < 16 ? '0' : '') + (b & 255).toString(16)).join('');
  const matches = text => hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)) === PDFLIB_SHA256;
  if (code && !matches(code)) code = null;
  if (!code) {
    code = UrlFetchApp.fetch(PDFLIB_URL).getContentText('UTF-8');
    if (!matches(code)) throw new Error('The PDF add-on that downloaded is not the file this tool expects, so it was not used. Nothing was changed. Tell Rowan.');
    try {
      const put = {};
      let n = 0;
      for (let i = 0; i < code.length; i += 30000) put['pdflib:' + (n++)] = code.slice(i, i + 30000);
      put['pdflib:n'] = String(n);
      cache.putAll(put, 21600);
    } catch (e) { /* fine without the cache */ }
  }
  (0, eval)(code);
  if (typeof globalThis.PDFLib === 'undefined') throw new Error('the PDF add-on did not load');
  return globalThis.PDFLib;
}

function u8ToBlob_(u8, name) {
  const arr = new Array(u8.length);
  for (let i = 0; i < u8.length; i++) { const b = u8[i]; arr[i] = b > 127 ? b - 256 : b; }
  return Utilities.newBlob(arr, 'application/pdf', name);
}

/** Google reads a PDF's words (Google Docs conversion). Returns the temp doc id and its text. */
function ocrPdf_(u8, ctx) {
  const id = importAs_(u8ToBlob_(u8, 'tmp.pdf'), MimeType.GOOGLE_DOCS, ctx.temp.getId(), true);
  let text = '';
  try { text = DocumentApp.openById(id).getBody().getText(); } catch (e) { text = ''; }
  return { id: id, text: text };
}

function trashQuietly_(id) {
  if (id) deleteForever_(id);   // version 29: temporary copies are deleted for good, not left in the Trash
}

/** True if the text holds any student's name, email or Canvas ID (also catches near-misspellings). */
function hasIdentifier_(text, ctx) {
  if (!text) return false;
  for (let i = 0; i < ctx.rules.length; i++) if (ctx.rules[i].js.test(text)) return true;
  return fuzzyHit_(text, ctx.fuzzy);
}

function buildFuzzy_(roster) {
  const singles = {}, pairs = {};
  roster.forEach(s => {
    const firstMain = letters_(s.first.split(/\s+/)[0]);
    const last = letters_(s.last);
    if (firstMain && last) pairs[firstMain + last] = true;
    if (!s.fullOnly) {
      if (firstMain.length >= 5) singles[firstMain] = true;
      if (last.length >= 5) singles[last] = true;
    }
    s.extras.forEach(x => { const l = letters_(x); if (l.length >= 5) singles[l] = true; });
  });
  return { singles: Object.keys(singles), pairs: Object.keys(pairs) };
}

/** Catches a name that Google's reading got one letter wrong (Smlth for Smith). */
function fuzzyHit_(text, fz) {
  if (!fz) return false;
  const toks = String(text).split(/[^A-Za-zÀ-ɏ'’-]+/).map(letters_).filter(t => t.length >= 2);
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    for (let k = 0; k < fz.singles.length && t.length >= 4; k++) {
      const s = fz.singles[k];
      if (t[0] === s[0] && Math.abs(t.length - s.length) <= 1 && editDistance_(t, s, 1) <= 1) return true;
    }
    if (i + 1 < toks.length) {
      const p = t + toks[i + 1];
      for (let k = 0; k < fz.pairs.length; k++) {
        const s = fz.pairs[k];
        if (p[0] === s[0] && Math.abs(p.length - s.length) <= 2 && editDistance_(p, s, 2) <= 2) return true;
      }
    }
  }
  return false;
}

function editDistance_(a, b, max) {
  let prev = [];
  for (let j = 0; j <= b.length; j++) prev[j] = j;
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    let best = i;
    for (let j = 1; j <= b.length; j++) {
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (cur[j] < best) best = cur[j];
    }
    if (best > max) return max + 1;
    prev = cur;
  }
  return prev[b.length];
}

/** A plain, name-free version of one page: Google's reading of it, names swapped for codes, saved as PDF. */
function plainPageFromDoc_(docId, ctx, size) {
  if (size) {
    try {   // same shape as the original page (a landscape slide stays landscape)
      const d = DocumentApp.openById(docId);
      d.getBody().setPageWidth(size.width).setPageHeight(size.height)
        .setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);
      d.saveAndClose();
    } catch (e) { /* keep Google's default page */ }
  }
  scrubDocument_(docId, ctx.rules);
  return new Uint8Array(DriveApp.getFileById(docId).getAs(MimeType.PDF).getBytes());
}

/**
 * Builds the clean PDF. Returns { bytes, total, kept, swapped }.
 * hooks (used for testing outside Google): { ocr(u8) -> {id, text}, plain(id) -> u8, done(id) }
 */
async function redactPdf_(PDFLib, srcBytes, ctx, hooks) {
  const src = await PDFLib.PDFDocument.load(srcBytes, { ignoreEncryption: false, updateMetadata: false });
  const total = src.getPageCount();
  const out = await PDFLib.PDFDocument.create();
  const timeUp = () => ctx.start && Date.now() - ctx.start > HARD_STOP_MS;

  // Every page is read on its own. (Reading the whole PDF at once can skip pages on long files.)
  let kept = 0, swapped = 0;
  for (let i = 0; i < total; i++) {
    if (timeUp()) throw new Error(OUT_OF_TIME);
    const one = await PDFLib.PDFDocument.create();
    const [single] = await one.copyPages(src, [i]);
    one.addPage(single);
    const pageDoc = hooks.ocr(await one.save());
    const needsSwap = hasIdentifier_(pageDoc.text, ctx);
    if (!needsSwap) {
      hooks.done(pageDoc.id);
      pdfBarePage_(PDFLib, src.getPage(i).node);   // version 30: taken off BEFORE the copy, so nothing they point at comes along
      const [p] = await out.copyPages(src, [i]);
      out.addPage(p);
      kept++;
      continue;
    }
    // Swap this page for a plain version, sized like the original page
    const size = src.getPage(i).getSize();
    const plainBytes = await hooks.plain(pageDoc.id, size);
    hooks.done(pageDoc.id);
    const plain = await PDFLib.PDFDocument.load(plainBytes);
    const embedded = await out.embedPdf(plain, plain.getPageIndices());
    embedded.forEach(ep => {
      const pg = out.addPage([size.width, size.height]);
      const s = Math.min(size.width / ep.width, size.height / ep.height);
      pg.drawPage(ep, { x: (size.width - ep.width * s) / 2, y: (size.height - ep.height * s) / 2, xScale: s, yScale: s });
    });
    swapped++;
  }
  out.setTitle(ctx.codeForTitle || 'Student work');
  out.setAuthor('');
  out.setSubject('');
  out.setKeywords([]);
  out.setCreator('Student Work Anonymizer');
  out.setProducer('Student Work Anonymizer');
  pdfTidy_(PDFLib, out);
  return { bytes: await out.save(), total: total, kept: kept, swapped: swapped };
}

async function handlePdf_(file, code, ctx) {
  let result;
  try {
    const PDFLib = loadPdfLib_();
    const hooks = {
      ocr: u8 => ocrPdf_(u8, ctx),
      plain: (id, size) => plainPageFromDoc_(id, ctx, size),
      done: id => trashQuietly_(id)
    };
    ctx.codeForTitle = code;
    result = await redactPdf_(PDFLib, new Uint8Array(file.getBlob().getBytes()), ctx, hooks);
  } catch (e) {
    if (e && e.message === OUT_OF_TIME) throw e;
    // Locked, damaged or unusual PDF: fall back to rebuilding it from its text (version 2 behavior)
    const outName = importScrubExport_(file, MimeType.GOOGLE_DOCS, 'doc', code, ctx);
    return { outName: outName, note: 'This PDF could not be handled page by page (' + e.message + '), so it was rebuilt from its text. Layout or pictures may look different.' };
  }
  const outName = nextOutName_(code, '.pdf', ctx.outFolder);
  ctx.outFolder.createFile(u8ToBlob_(result.bytes, outName));
  let note = '';
  if (result.swapped) {
    note = result.swapped + ' of ' + result.total + ' page(s) had a name and were swapped for a plain version with the code. The other pages are exactly as turned in.';
  }
  return { outName: outName, note: note };
}

/* =========================== SCRUBBING ============================ */

function scrubDocument_(docId, rules) {
  const doc = DocumentApp.openById(docId);
  const parts = [];
  let tabs = [];
  try { tabs = allTabs_(doc.getTabs()); } catch (e) { tabs = []; }
  if (tabs.length) {
    tabs.forEach(t => {
      try {
        const dt = t.asDocumentTab();
        parts.push(dt.getBody(), dt.getHeader(), dt.getFooter());
        dt.getFootnotes().forEach(fn => parts.push(fn.getFootnoteContents()));
      } catch (e) { /* not a document tab */ }
    });
  } else {
    parts.push(doc.getBody(), doc.getHeader(), doc.getFooter());
    doc.getFootnotes().forEach(fn => parts.push(fn.getFootnoteContents()));
  }
  parts.forEach(p => {
    if (!p) return;
    let text = p.getText();
    rules.forEach(r => {
      if (r.js.test(text)) {
        p.replaceText(r.re2, r.replacement);
        text = p.getText();
      }
    });
  });
  doc.saveAndClose();
}

function allTabs_(tabs) {
  let out = [];
  tabs.forEach(t => { out.push(t); out = out.concat(allTabs_(t.getChildTabs())); });
  return out;
}

function scrubSlides_(presId, rules) {
  const pres = SlidesApp.openById(presId);
  const ranges = [];
  const visit = el => {
    const t = el.getPageElementType();
    if (t === SlidesApp.PageElementType.SHAPE) {
      ranges.push(el.asShape().getText());
    } else if (t === SlidesApp.PageElementType.TABLE) {
      const tb = el.asTable();
      for (let r = 0; r < tb.getNumRows(); r++) {
        for (let c = 0; c < tb.getNumColumns(); c++) {
          try { ranges.push(tb.getCell(r, c).getText()); } catch (e) { /* merged cell */ }
        }
      }
    } else if (t === SlidesApp.PageElementType.GROUP) {
      el.asGroup().getChildren().forEach(visit);
    }
  };
  pres.getSlides().forEach(s => {
    s.getPageElements().forEach(visit);
    try { ranges.push(s.getNotesPage().getSpeakerNotesShape().getText()); } catch (e) { /* no notes */ }
  });
  ranges.forEach(tr => {
    let text;
    try { text = tr.asString(); } catch (e) { return; }
    rules.forEach(r => {
      if (!r.js.test(text)) return;
      const hits = tr.find(r.re2);
      for (let i = hits.length - 1; i >= 0; i--) hits[i].setText(r.replacement);
      text = tr.asString();
    });
  });
  pres.saveAndClose();
}

function scrubSheet_(ssId, rules) {
  const ss = SpreadsheetApp.openById(ssId);
  rules.forEach(r => {
    ss.createTextFinder(r.re2).useRegularExpression(true).matchCase(true).replaceAllWith(r.replacement);
  });
  SpreadsheetApp.flush();
}

/**
 * One rule for emails, then one rule per student covering every form of
 * their name plus their Canvas ID. Each student's mentions become [S-1234].
 * Patterns are case-insensitive and match whole words only.
 */
function buildRules_(roster, codeMap) {
  const rules = [{
    js: /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i,
    re2: '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}',
    replacement: '[email removed]'
  }];
  roster.forEach(s => {
    const code = codeMap[studentKey_(s)];
    const vars = variantsFor_(s).sort((a, b) => b.length - a.length);
    const re2Parts = vars.map(v => wordWrap_(v, ciPattern_(v)));
    const jsParts = vars.map(v => wordWrap_(v, escapeRe_(v).replace(/\s+/g, '\\s+')));
    if (s.id && s.id.length >= 4) {
      re2Parts.push('\\b' + s.id + '\\b');
      jsParts.push('\\b' + s.id + '\\b');
    }
    if (!re2Parts.length) return;
    rules.push({
      js: new RegExp('(?:' + jsParts.join('|') + ')', 'i'),
      re2: '(?:' + re2Parts.join('|') + ')',
      replacement: '[' + code + ']'
    });
  });
  return rules;
}

function variantsFor_(s) {
  const v = {};
  const add = x => { x = String(x || '').trim(); if (x.length >= 2) v[x] = true; };
  const firstMain = s.first.split(/\s+/)[0];
  if (s.first && s.last) {
    add(s.first + ' ' + s.last);
    add(firstMain + ' ' + s.last);
    add(s.last + ', ' + s.first);
    add(s.last + ', ' + firstMain);
    add(s.last + ' ' + firstMain);
  }
  if (!s.fullOnly) {
    add(s.first);
    add(firstMain);
    add(s.last);
    s.last.split(/[\s-]+/).forEach(p => { if (p.length > 2) add(p); });
  }
  s.extras.forEach(add);
  return Object.keys(v);
}

function ciPattern_(str) {
  return str.split('').map(ch => {
    if (/\s/.test(ch)) return '\\s+';
    const lo = ch.toLowerCase(), up = ch.toUpperCase();
    if (lo !== up) return '[' + lo + up + ']';
    return escapeRe_(ch);
  }).join('').replace(/(\\s\+)+/g, '\\s+');
}

function wordWrap_(raw, pattern) {
  return (/^\w/.test(raw) ? '\\b' : '') + pattern + (/\w$/.test(raw) ? '\\b' : '');
}

function escapeRe_(s) {
  return s.replace(/[.*+?^${}()|[\]\\\/-]/g, '\\$&');
}

/* ======================= ROSTER & MATCHING ======================== */

function readRoster_() {
  const sh = ss_().getSheetByName(TAB_ROSTER);
  if (!sh) throw new Error('Run Anonymizer > Set up first.');
  const vals = sh.getDataRange().getValues().slice(1);
  const out = [];
  vals.forEach(row => {
    const raw = String(row[0] || '').trim();
    const id = String(row[1] || '').trim().replace(/\.0+$/, '');
    if (!raw || /points possible|test student|student,\s*test/i.test(raw)) return;
    let first, last;
    if (raw.indexOf(',') > -1) {
      last = raw.split(',')[0].trim();
      first = raw.split(',').slice(1).join(',').trim();
    } else {
      const p = raw.split(/\s+/);
      first = p[0];
      last = p.slice(1).join(' ');
    }
    out.push({
      raw: raw, first: first, last: last, id: id,
      extras: String(row[2] || '').split(',').map(x => x.trim()).filter(Boolean),
      fullOnly: /^y/i.test(String(row[3] || '')),
      email: String(row[4] || '').trim().toLowerCase(),
      key: letters_(last + first),
      keyFL: letters_(first + last)
    });
  });
  return out;
}

/** Canvas names downloads like "smithjohn_LATE_123456_7890123_Project.docx". */
function matchStudent_(fileName, roster, ownerEmail) {
  const tokens = fileName.split('_');
  for (let i = 0; i < tokens.length; i++) {
    if (/^\d+$/.test(tokens[i])) {
      const byId = roster.filter(r => r.id === tokens[i]);
      if (byId.length === 1) return byId[0];
    }
  }
  const k = letters_(tokens[0]);
  const byKey = roster.filter(r => r.key === k);
  if (byKey.length === 1) return byKey[0];

  if (ownerEmail) {
    const byEmail = roster.filter(r => r.email && r.email === ownerEmail);
    if (byEmail.length === 1) return byEmail[0];
  }
  const flat = letters_(fileName);
  const loose = roster.filter(r => (r.key.length > 4 && flat.indexOf(r.key) > -1) ||
                                   (r.keyFL.length > 4 && flat.indexOf(r.keyFL) > -1));
  return loose.length === 1 ? loose[0] : null;
}

function letters_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z]/g, '');
}

function studentKey_(s) {
  return s.id ? 'id:' + s.id : 'name:' + s.raw;
}

/* ============================ KEY TAB ============================= */

function ensureCodes_(run, roster) {
  const sh = ss_().getSheetByName(TAB_KEY);
  const data = sh.getDataRange().getValues().slice(1);
  const used = {};
  const map = {};
  data.forEach(r => {
    used[String(r[1])] = true;
    if (r[0] === run) map[r[3] !== '' ? 'id:' + String(r[3]) : 'name:' + r[2]] = String(r[1]);
  });
  const rows = [];
  roster.forEach(s => {
    const k = studentKey_(s);
    if (map[k]) return;
    const code = newCode_(used);
    map[k] = code;
    rows.push([run, code, s.raw, s.id, 0, '']);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
  return map;
}

/** Assignment names already on the Key tab, newest first. */
function pastAssignments_() {
  const sh = ss_().getSheetByName(TAB_KEY);
  const seen = {}, out = [];
  sh.getDataRange().getValues().slice(1).reverse().forEach(r => {
    const a = String(r[0] || '').trim();
    if (a && !seen[a]) { seen[a] = true; out.push(a); }
  });
  return out;
}

/** Finds a folder by name inside a parent, or makes it (if the old one was trashed). */
function folderByName_(parent, name) {
  const it = parent.getFoldersByName(name);
  while (it.hasNext()) { const fo = it.next(); if (!fo.isTrashed()) return fo; }
  return parent.createFolder(name);
}

function unmatchedCode_(run, fileName) {
  const sh = ss_().getSheetByName(TAB_KEY);
  const used = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { used[String(r[1])] = true; });
  const code = newCode_(used);
  sh.appendRow([run, code, 'UNMATCHED: ' + fileName, '', 0, '']);
  return code;
}

function newCode_(used) {
  let code;
  do { code = 'S-' + (1000 + Math.floor(Math.random() * 9000)); } while (used[code]);
  used[code] = true;
  return code;
}

/** Adds one to the student's file count. Returns how many files they had BEFORE this one. */
function bumpKey_(run, code, outName, note) {
  const sh = ss_().getSheetByName(TAB_KEY);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === run && String(data[i][1]) === code) {
      const before = Number(data[i][4]) || 0;
      if (outName) sh.getRange(i + 1, 5).setValue(before + 1);
      if (note) sh.getRange(i + 1, 6).setValue((data[i][5] ? data[i][5] + ' | ' : '') + note);
      return before;
    }
  }
  return 0;
}

/** Version 20: counts tries per file (saved before the work starts, so a run Google stops still counts). */
const MAX_TRIES = 3;
function bumpTries_(id) {
  const p = PropertiesService.getDocumentProperties();
  const n = (Number(p.getProperty('TRY::' + id)) || 0) + 1;
  p.setProperty('TRY::' + id, String(n));
  return n;
}
function undoTry_(id) {
  const p = PropertiesService.getDocumentProperties();
  const n = (Number(p.getProperty('TRY::' + id)) || 0) - 1;
  if (n > 0) p.setProperty('TRY::' + id, String(n)); else p.deleteProperty('TRY::' + id);
}
function clearTries_(id) { try { PropertiesService.getDocumentProperties().deleteProperty('TRY::' + id); } catch (e) { /* ignore */ } }
const TOO_SLOW = 'This file stopped Google\'s 6-minute limit ' + MAX_TRIES + ' times (too big or too slow to clean), so it was set aside in Processed originals and NOT sent to Rowan. ' +
  'To grade it: open it, save or print it as a smaller PDF (or take the name off), and drop that in the Inbox. Original: ';

/** Note added when a student already had work saved for this assignment (a redo, or a second file). */
const ALREADY_HAD = 'This student already had a file for this assignment, so this may be a redo or an extra file.';

/* ============================ HELPERS ============================= */

/**
 * Unzips every zip in the Inbox, including a student's zip inside the Canvas zip.
 * Files from a student's zip keep the student's Canvas name tag
 * (smithjohn_123456_7890_1.png) so they still match that student.
 */
function unzipAll_(inbox, done) {
  const errors = [];
  const failed = {};
  for (let pass = 0; pass < 3; pass++) {
    const zips = [];
    const it = inbox.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      if ((f.getMimeType() === MimeType.ZIP || /\.zip$/i.test(f.getName())) && !failed[f.getId()]) zips.push(f);
    }
    if (!zips.length) break;
    zips.forEach(z => {
      try {
        const zipName = z.getName();
        const tag = canvasTag_(zipName) || (zipName.replace(/\.zip$/i, '') + '__');
        const blob = z.getBlob().setContentType('application/zip');
        Utilities.unzip(blob).forEach(b => {
          const full = String(b.getName() || '');
          const base = full.split('/').pop();
          if (!base || base.charAt(0) === '.' || /__MACOSX/.test(full)) return;
          const ext = extOf_(base).toLowerCase();
          if (MIME_BY_EXT[ext]) b.setContentType(MIME_BY_EXT[ext]);
          // A file that already carries a Canvas tag (from the class zip) keeps its name
          const name = canvasTag_(base) ? base : tag + base;
          inbox.createFile(b.setName(name));
        });
        z.moveTo(done);
      } catch (e) {
        failed[z.getId()] = true;
        errors.push(z.getName() + ': ' + e.message);
      }
    });
  }
  return errors;
}

/** The "smithjohn_LATE_123456_7890123_" part Canvas puts at the start of file names. */
function canvasTag_(name) {
  const m = String(name).match(/^([a-z]+_(?:late_)?\d+_(?:\d+_)?)/i);
  return m ? m[1] : '';
}

/** Groups loose pictures that came from the same place: "Deck__3.png" -> "Deck", "slide 3.png" -> "slide". */
function groupStem_(name) {
  const stem = String(name).replace(/\.[^.]+$/, '');
  if (stem.indexOf('__') > -1) return stem.slice(0, stem.lastIndexOf('__'));
  return stem.replace(/[\s_\-()]*\d+[)\s]*$/, '');
}

function naturalCompare_(a, b) {
  const ax = String(a).toLowerCase().match(/\d+|\D+/g) || [];
  const bx = String(b).toLowerCase().match(/\d+|\D+/g) || [];
  for (let i = 0; i < Math.min(ax.length, bx.length); i++) {
    const x = ax[i], y = bx[i];
    if (x === y) continue;
    const nx = /^\d/.test(x), ny = /^\d/.test(y);
    if (nx && ny) return Number(x) - Number(y);
    return x < y ? -1 : 1;
  }
  return ax.length - bx.length;
}

/** Puts a student's pictures on slides in order (1, 2, 3 ... 10) and saves them as one PDF. */
function combineImages_(files, code, ctx) {
  files = files.slice().sort((a, b) => naturalCompare_(a.getName(), b.getName()));
  const pres = SlidesApp.create('tmp_' + Utilities.getUuid());
  const presFile = DriveApp.getFileById(pres.getId());
  try { presFile.moveTo(ctx.temp); } catch (e) { /* stays in My Drive until trashed */ }
  const skipped = [];
  try {
    const W = pres.getPageWidth(), H = pres.getPageHeight();
    const first = pres.getSlides()[0];
    first.getPageElements().forEach(el => el.remove());
    let used = 0;
    files.forEach(f => {
      let blob;
      try { blob = f.getBlob().getAs('image/png'); } catch (e) { blob = f.getBlob(); }
      try {
        const slide = used === 0 ? first : pres.appendSlide(SlidesApp.PredefinedLayout.BLANK);
        const img = slide.insertImage(blob);
        const s = Math.min(W / img.getWidth(), H / img.getHeight());
        img.setWidth(img.getWidth() * s).setHeight(img.getHeight() * s);
        img.setLeft((W - img.getWidth()) / 2).setTop((H - img.getHeight()) / 2);
        used++;
      } catch (e) {
        skipped.push(f.getName());
      }
    });
    if (!used) throw new Error('none of the pictures could be opened');
    pres.saveAndClose();
    const outName = nextOutName_(code, '.pdf', ctx.outFolder);
    ctx.outFolder.createFile(presFile.getAs(MimeType.PDF).setName(outName));
    return { outName: outName, skipped: skipped };
  } finally {
    deleteForever_(presFile.getId());   // version 29: it has the student's pictures in it, so no 30 days in the Trash
  }
}

function nextOutName_(code, ext, folder) {
  let name = code + ext, n = 2;
  while (folder.getFilesByName(name).hasNext()) name = code + '-' + (n++) + ext;
  return name;
}

function extOf_(name) {
  const m = String(name || '').match(/\.([A-Za-z0-9]+)$/);
  return m ? m[1] : '';
}

let FOLDERS = null;   // version 29: opened once per run, not every time they are needed
const FOLDER_LABELS = {   // version 31: what each folder is called in Drive, for messages
  INBOX: '"1 Inbox - drop the Canvas zip here"',
  READY: '"2 Ready for Claude"',
  DONE: '"3 Processed originals (PRIVATE)"',
  TEMP: '"_temp" (inside "3 Processed originals")'
};
/**
 * Version 31: opens the four folders and says exactly which one is the problem.
 * The _temp folder is only scratch space (copies made while cleaning, deleted after each run),
 * so if it is missing or in the Trash a new one is made inside "3 Processed originals" and used from then on.
 * Before, any one folder that couldn't be opened gave "Folders not found. Run Set up first." on every button.
 */
function folders_() {
  if (FOLDERS) return FOLDERS;
  const props = PropertiesService.getDocumentProperties();
  const p = props.getProperties();
  if (!p.INBOX && !p.READY && !p.DONE) {
    throw new Error('This Sheet doesn\'t know where its folders are. If this is the Sheet you always use, run Anonymizer > Set up. ' +
      'If it is a copy, open the original Anonymizer Sheet instead (a copy doesn\'t carry the folder links).');
  }
  const open = key => {
    if (!p[key]) return { err: 'no link to it is saved in this Sheet' };
    try {
      const folder = DriveApp.getFolderById(p[key]);
      let trashed = false;
      try { trashed = folder.isTrashed(); } catch (e) { /* treat as fine */ }
      return { folder: folder, trashed: trashed };
    } catch (e) { return { err: (e && e.message) ? e.message : String(e) }; }
  };
  const got = { INBOX: open('INBOX'), READY: open('READY'), DONE: open('DONE'), TEMP: open('TEMP') };

  if ((got.TEMP.err || got.TEMP.trashed) && got.DONE.folder && !got.DONE.trashed) {
    try {
      let t = null;
      const it = got.DONE.folder.getFoldersByName('_temp');
      while (!t && it.hasNext()) { const c = it.next(); if (!c.isTrashed()) t = c; }
      if (!t) t = got.DONE.folder.createFolder('_temp');
      props.setProperty('TEMP', t.getId());
      try { log_('', '', 'Folder', 'The _temp folder was missing, so a new one was made inside "3 Processed originals".'); } catch (e) { /* log is optional */ }
      got.TEMP = { folder: t, trashed: false };
    } catch (e) { got.TEMP = { err: 'it was missing and a new one could not be made (' + ((e && e.message) ? e.message : String(e)) + ')' }; }
  }

  const problems = [];
  ['INBOX', 'READY', 'DONE', 'TEMP'].forEach(key => {
    const g = got[key];
    if (g.trashed) problems.push('The folder ' + FOLDER_LABELS[key] + ' is in the Trash. In Drive, click Trash on the left, right-click it and choose Restore.');
    else if (g.err && key === 'TEMP' && (got.DONE.err || got.DONE.trashed)) { /* made again once "3 Processed originals" is back */ }
    else if (g.err) problems.push('The tool can\'t open the folder ' + FOLDER_LABELS[key] + ' (' + g.err + '). It may have been deleted for good, or moved somewhere your account can\'t reach.');
  });
  if (problems.length) {
    throw new Error(problems.join('\n') + '\nNothing was changed. Don\'t run Set up: tell Rowan this message.');
  }
  FOLDERS = { inbox: got.INBOX.folder, ready: got.READY.folder, done: got.DONE.folder, temp: got.TEMP.folder };
  return FOLDERS;
}

function ensureSheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, headers.length);
  }
  return sh;
}

function log_(run, code, result, note) {
  ss_().getSheetByName(TAB_LOG).appendRow([new Date(), run, code, result, note]);
}

/** Version 29: several Log rows in one write. rows: [[time, run, code, result, note], ...] */
function logMany_(rows) {
  if (!rows || !rows.length) return;
  const sh = ss_().getSheetByName(TAB_LOG);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
}

/**
 * Version 29: how long a button took, on a hidden "Timing" tab (time, what, seconds, assignment, a short note).
 * Codes and counts only, never names. Keeps the newest 2,000 or so rows. Never stops the job it measures.
 */
const TAB_TIMING = 'Timing';
function timing_(action, t0, run, note) {
  try {
    const row = [Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), String(action),
      Math.round((Date.now() - t0) / 100) / 10, String(run || ''), String(note || '')];
    // One request that doesn't need the Sheet opened; the old way if the tab isn't there yet (or that fails)
    let done = false;
    try {
      const r = UrlFetchApp.fetch('https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(mySheetId_()) +
        '/values/' + encodeURIComponent(TAB_TIMING + '!A1') + ':append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, payload: JSON.stringify({ values: [row] }) });
      done = r.getResponseCode() === 200;
    } catch (e) { done = false; }
    if (!done || Math.random() < 0.02) {
      const ss = ss_();
      let sh = ss.getSheetByName(TAB_TIMING);
      if (!sh) {
        sh = ensureSheet_(TAB_TIMING, ['Time', 'What', 'Seconds', 'Assignment', 'Note']);
        try { sh.hideSheet(); } catch (e) { /* ignore */ }
      }
      if (!done) sh.appendRow(row);
      if (sh.getLastRow() > 3000) sh.deleteRows(2, 1000);   // keeps the newest 2,000 or so
    }
  } catch (e) { /* timing is never worth stopping a job for */ }
}

/* ===================== CLEAN PDF PAGES (version 30) ===================== */
/*
 * Until version 29 a page with no box was copied "as it is" and then its links and comments were unhooked.
 * Unhooked is not gone: the copy had already pulled in everything the page pointed at (a comment's author
 * name, a link's address, and, through a link to another page, that other page's words), and all of it was
 * still stored in the saved file where no reader shows it. Version 30 fixes the order and adds a sweep:
 *   1. pdfBarePage_: BEFORE a page is copied, everything is taken off it except what draws it.
 *   2. pdfStripMeta_: hidden notes programs leave on pictures and pages are removed.
 *   3. pdfImageJobs_ / pdfStripJpeg_: a photo's hidden info (where and when it was taken, the camera owner's
 *      name) is cut out of the photo. The picture itself is not touched.
 *   4. pdfUnusedXObjects_: a picture the file carries along but this page never draws is dropped (browser only,
 *      where the page can be drawn again to prove it still looks the same).
 *   5. pdfPrune_: anything left in the file that no page uses is deleted.
 *   6. pdfHiddenText_: what is left besides the pages' own words, for one last search for class-list names.
 * The same functions run in two places: here (Cover a name, Re-clean) and in the Check names page, which gets
 * their text from pdfSharedJs_(), so there is one copy of the logic. They only use pdf-lib (L).
 */

/** What a page needs to be drawn. Everything else on a page (links, comments, form fields, thumbnails, notes) is dropped. */
const PDF_PAGE_KEEP = ['Type', 'Parent', 'Resources', 'Contents', 'MediaBox', 'CropBox', 'BleedBox', 'TrimBox', 'ArtBox', 'Rotate', 'UserUnit', 'Group'];

/** Call on the SOURCE page before copying it, so nothing it pointed at comes along. Returns how many things were dropped. */
function pdfBarePage_(L, pageNode) {
  let n = 0;
  pageNode.keys().forEach(function (k) {
    if (PDF_PAGE_KEEP.indexOf(k.decodeText()) < 0) { pageNode.delete(k); n++; }
  });
  return n;
}

/** Removes hidden notes (XMP, program-private data, attached files) from everything in the new file. */
function pdfStripMeta_(L, out) {
  const drop = ['Metadata', 'PieceInfo', 'LastModified', 'AF', 'OPI'].map(function (k) { return L.PDFName.of(k); });
  let n = 0;
  const walk = function (o, depth) {
    if (!o || depth > 40) return;
    if (o instanceof L.PDFStream) o = o.dict;
    if (o instanceof L.PDFDict) {
      drop.forEach(function (k) { if (o.has(k)) { o.delete(k); n++; } });
      o.values().forEach(function (v) { if (!(v instanceof L.PDFRef)) walk(v, depth + 1); });
    } else if (o instanceof L.PDFArray) {
      o.asArray().forEach(function (v) { if (!(v instanceof L.PDFRef)) walk(v, depth + 1); });
    }
  };
  out.context.enumerateIndirectObjects().forEach(function (pair) { walk(pair[1], 0); });
  return n;
}

/**
 * A JPEG photo without its hidden info: EXIF (place, time, camera, owner), XMP, IPTC captions and comments.
 * Kept: the picture data, its size tables, its color profile and Adobe's color marker (needed to show it right).
 * Returns the new bytes, or null when there is nothing to remove or the file isn't laid out the usual way
 * (then it is left exactly as it was).
 */
function pdfStripJpeg_(u8) {
  if (!u8 || u8.length < 4 || u8[0] !== 0xFF || u8[1] !== 0xD8) return null;
  const parts = [u8.subarray(0, 2)];
  let i = 2, dropped = 0, scan = false;
  while (i + 4 <= u8.length) {
    if (u8[i] !== 0xFF) return null;
    const m = u8[i + 1];
    if (m === 0xFF) { i++; continue; }                 // padding
    if (m === 0xDA) { scan = true; break; }            // the picture starts here: the rest is copied as it is
    if (m === 0x00 || m === 0x01 || (m >= 0xD0 && m <= 0xD9)) return null;   // not expected before the picture
    const len = (u8[i + 2] << 8) | u8[i + 3];
    if (len < 2 || i + 2 + len > u8.length) return null;
    const seg = u8.subarray(i, i + 2 + len);
    let drop = false;
    if (m === 0xFE) drop = true;                                         // a comment
    else if (m >= 0xE1 && m <= 0xEF && m !== 0xEE) {                     // extra info, except Adobe's color marker
      drop = true;
      if (m === 0xE2 && len >= 14) {                                     // a color profile is kept
        let tag = '';
        for (let k = 4; k < 15; k++) tag += String.fromCharCode(seg[k]);
        if (tag === 'ICC_PROFILE') drop = false;
      }
    }
    if (drop) dropped += seg.length; else parts.push(seg);
    i += 2 + len;
  }
  if (!scan || !dropped) return null;
  parts.push(u8.subarray(i));
  let total = 0;
  parts.forEach(function (p) { total += p.length; });
  const outBytes = new Uint8Array(total);
  let at = 0;
  parts.forEach(function (p) { outBytes.set(p, at); at += p.length; });
  return outBytes;
}

/** Every JPEG photo in the new file that has hidden info: [{ ref, stream, clean }]. Nothing is changed yet. */
function pdfImageJobs_(L, out) {
  const jobs = [];
  const IMAGE = L.PDFName.of('Image'), DCT = L.PDFName.of('DCTDecode');
  out.context.enumerateIndirectObjects().forEach(function (pair) {
    const obj = pair[1];
    if (!(obj instanceof L.PDFRawStream)) return;
    if (obj.dict.get(L.PDFName.of('Subtype')) !== IMAGE) return;
    let filter = obj.dict.get(L.PDFName.of('Filter'));
    if (filter instanceof L.PDFRef) filter = out.context.lookup(filter);
    if (filter instanceof L.PDFArray) filter = filter.size() === 1 ? filter.get(0) : null;
    if (filter !== DCT) return;
    let clean = null;
    try { clean = pdfStripJpeg_(obj.contents); } catch (e) { clean = null; }
    if (clean) jobs.push({ ref: pair[0], stream: obj, clean: clean });
  });
  return jobs;
}

/** Puts one cleaned photo in place of the original. */
function pdfApplyImage_(L, out, job) {
  out.context.assign(job.ref, L.PDFRawStream.of(job.stream.dict, job.clean));
}

/** Deletes everything in the new file that no page (or the file info) uses. Returns how many things were deleted. */
function pdfPrune_(L, out) {
  const ctx = out.context, seen = {}, stack = [];
  ['Root', 'Info'].forEach(function (k) { if (ctx.trailerInfo[k]) stack.push(ctx.trailerInfo[k]); });
  while (stack.length) {
    const o = stack.pop();
    if (o instanceof L.PDFRef) {
      if (seen[o.tag]) continue;
      seen[o.tag] = true;
      const t = ctx.lookup(o);
      if (t) stack.push(t);
    } else if (o instanceof L.PDFStream) {
      stack.push(o.dict);
    } else if (o instanceof L.PDFDict) {
      o.values().forEach(function (v) { stack.push(v); });
    } else if (o instanceof L.PDFArray) {
      o.asArray().forEach(function (v) { stack.push(v); });
    }
  }
  let n = 0;
  ctx.enumerateIndirectObjects().forEach(function (pair) {
    if (!seen[pair[0].tag]) { ctx.delete(pair[0]); n++; }
  });
  return n;
}

/** A PDF name the way it is written inside a page's drawing instructions ("Im1"). */
function pdfNameText_(name) {
  return String(name.asString()).slice(1).replace(/#([0-9A-Fa-f]{2})/g, function (m, h) { return String.fromCharCode(parseInt(h, 16)); });
}

/**
 * Pictures a page carries but never draws (some programs give every page the whole file's pictures, so the
 * photo on a title slide you boxed would ride along with page 2). pageNodes = the copied pages in the new file.
 * Reads each page's drawing instructions for the pictures it uses, and takes the others off its list.
 * When the instructions can't be read, that page's lists are left alone.
 * Returns { removed, pages: [index into pageNodes of each page whose list changed] } so the caller can draw
 * those pages again and check they still look the same.
 */
function pdfUnusedXObjects_(L, out, pageNodes) {
  const ctx = out.context;
  const N = function (s) { return L.PDFName.of(s); };
  const used = new Map(), unsafe = new Set(), owners = new Map();
  const look = function (o) { return o instanceof L.PDFRef ? ctx.lookup(o) : o; };
  const text = function (stream) {
    let bytes;
    if (stream instanceof L.PDFRawStream) bytes = L.decodePDFRawStream(stream).decode();
    else if (stream && typeof stream.getContents === 'function') bytes = stream.getContents();
    else throw new Error('unknown stream');
    let s = '';
    for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
    return s;
  };
  const DO = /\/([^\s()<>\[\]{}\/%]*)\s+Do(?![^\s()<>\[\]{}\/%])/g;
  const scan = function (content, resources, pageAt, seenForms, depth) {
    const xo = resources ? look(resources.get(N('XObject'))) : null;
    if (xo instanceof L.PDFDict) {
      if (!used.has(xo)) used.set(xo, new Set());
      if (!owners.has(xo)) owners.set(xo, new Set());
      owners.get(xo).add(pageAt);
    }
    let m;
    DO.lastIndex = 0;
    const names = [];
    while ((m = DO.exec(content))) names.push(m[1].replace(/#([0-9A-Fa-f]{2})/g, function (q, h) { return String.fromCharCode(parseInt(h, 16)); }));
    names.forEach(function (name) {
      if (!(xo instanceof L.PDFDict)) return;
      used.get(xo).add(name);
      let target = null, ref = null;
      xo.entries().forEach(function (e) { if (pdfNameText_(e[0]) === name) { ref = e[1]; target = look(e[1]); } });
      if (!(target instanceof L.PDFStream) || target.dict.get(N('Subtype')) !== N('Form')) return;
      const key = ref instanceof L.PDFRef ? ref.tag : null;
      if (key) { if (seenForms[key]) return; seenForms[key] = true; }
      if (depth > 12) throw new Error('too deep');
      const own = look(target.dict.get(N('Resources')));
      scan(text(target), own instanceof L.PDFDict ? own : resources, pageAt, seenForms, depth + 1);
    });
  };
  pageNodes.forEach(function (node, at) {
    const before = [];
    used.forEach(function (v, k) { before.push(k); });
    try {
      const res = look(node.get(N('Resources')));
      if (!(res instanceof L.PDFDict)) return;
      let contents = look(node.get(N('Contents')));
      const streams = contents instanceof L.PDFArray ? contents.asArray().map(look) : (contents ? [contents] : []);
      let all = '';
      streams.forEach(function (s) { all += text(s) + '\n'; });
      scan(all, res, at, {}, 0);
    } catch (e) {
      // can't read this page's instructions: leave every list it touched (and its own) exactly as it is
      const res = look(node.get(N('Resources')));
      const xo = res instanceof L.PDFDict ? look(res.get(N('XObject'))) : null;
      if (xo) unsafe.add(xo);
      used.forEach(function (v, k) { if (before.indexOf(k) < 0) unsafe.add(k); });
      owners.forEach(function (set, k) { if (set.has(at)) unsafe.add(k); });
    }
  });
  let removed = 0;
  const pages = {};
  used.forEach(function (names, xo) {
    if (unsafe.has(xo)) return;
    xo.keys().forEach(function (k) {
      if (names.has(pdfNameText_(k))) return;
      xo.delete(k);
      removed++;
      (owners.get(xo) || new Set()).forEach(function (at) { pages[at] = true; });
    });
  });
  return { removed: removed, pages: Object.keys(pages).map(Number) };
}

/** Every piece of text stored in the new file outside the pages' own drawing instructions (labels, notes, file info). */
function pdfHiddenText_(L, out) {
  const found = [];
  const walk = function (o, depth) {
    if (!o || depth > 40) return;
    if (o instanceof L.PDFString || o instanceof L.PDFHexString) {
      let t = '';
      try { t = o.decodeText(); } catch (e) { try { t = o.asString(); } catch (e2) { t = ''; } }
      if (t) found.push(t);
    } else if (o instanceof L.PDFStream) {
      walk(o.dict, depth + 1);
    } else if (o instanceof L.PDFDict) {
      o.values().forEach(function (v) { if (!(v instanceof L.PDFRef)) walk(v, depth + 1); });
    } else if (o instanceof L.PDFArray) {
      o.asArray().forEach(function (v) { if (!(v instanceof L.PDFRef)) walk(v, depth + 1); });
    }
  };
  out.context.enumerateIndirectObjects().forEach(function (pair) { walk(pair[1], 0); });
  return found;
}

/** The hidden file info every file the tool saves gets: no title, author or subject. */
function pdfBlankInfo_(out) {
  out.setTitle(''); out.setAuthor(''); out.setSubject(''); out.setKeywords([]);
  out.setCreator('Student Work Anonymizer'); out.setProducer('Student Work Anonymizer');
  return out;
}

/**
 * The sweep, for code that runs here in Google (it can't draw a page to compare, so it skips step 4):
 * hidden notes, photo info, then anything no page uses. Returns counts for the Log.
 */
function pdfTidy_(L, out) {
  const meta = pdfStripMeta_(L, out);
  const jobs = pdfImageJobs_(L, out);
  jobs.forEach(function (j) { pdfApplyImage_(L, out, j); });
  const pruned = pdfPrune_(L, out);
  return { meta: meta, photos: jobs.length, pruned: pruned };
}

/** The text of the functions above, for the Check names page (so the browser and the server run the same code). */
function pdfSharedJs_() {
  return 'var PDF_PAGE_KEEP = ' + JSON.stringify(PDF_PAGE_KEEP) + ';\n' +
    [pdfBarePage_, pdfStripMeta_, pdfStripJpeg_, pdfImageJobs_, pdfApplyImage_, pdfPrune_, pdfNameText_, pdfUnusedXObjects_, pdfHiddenText_, pdfBlankInfo_]
      .map(function (f) { return f.toString(); }).join('\n');
}

/* ===================== SAFER LOADING AND CANVAS PATIENCE (version 30) ===================== */

/** A value written into a page's script. Like JSON.stringify, but a "<" can never close the script early. */
function jsLit_(v) {
  return JSON.stringify(v).replace(/</g, '\\u003c')
    .split(String.fromCharCode(8232)).join('\\u2028').split(String.fromCharCode(8233)).join('\\u2029');
}

/*
 * The two outside add-ons (pdf.js draws pages, pdf-lib writes PDFs) come from cdnjs, pinned to one version.
 * Version 30 also pins their exact contents: the browser refuses a file that isn't byte for byte the one this
 * tool was tested with (the integrity= fingerprints below; checked against the npm packages and cdnjs's own
 * copy on 2026-11-12). These pages hold your Drive key and show student work, so a changed file must not run.
 */
const PDFJS_SRI = 'sha512-q+4liFwdPC/bNdhUpZx6aXDx/h77yEQtn4I1slHydcbZK34nLaR3cAeYSJshoxIOq3mjEf7xJE8YWIUHMn+oCQ==';
const PDFJS_WORKER_SHA256 = 'feabdf309770ed24bba31a5467836cdc8cf639c705af27d52b585b041bb8527b';
const PDFLIB_SRI = 'sha512-z8IYLHO8bTgFqj+yrPyIJnzBDf7DDhWwiEsk4sY+Oe6J2M+WQequeGS7qioI5vT6rXgVRb4K1UVQC5ER7MKzKQ==';
const PDFLIB_SHA256 = '0f9a5cad07941f0826586c94e089d89b918c46e5c17cf2d5a3c6f666e3bc694f';
const CLEAN_LABEL = 'Cleaned by Student Work Anonymizer, version 30 or later';
const CLEAN_LABEL_RE = /^Cleaned by Student Work Anonymizer/;

/*
 * Runs in every page that draws PDFs. openPdf(bytes) is the one way a PDF is opened:
 *  - isEvalSupported: false. pdf.js 3.11 can be tricked by a specially made PDF into running code in the page
 *    (CVE-2024-4367, fixed in pdf.js 4.2.67). Student files are exactly that kind of outside input, and this
 *    switch is the fix its makers give for older versions.
 *  - the second half of pdf.js (its "worker") is downloaded, fingerprinted and only then used. If it can't be
 *    downloaded this way it is loaded the old way; if it downloads but is NOT the expected file, nothing opens.
 */
const PDF_OPEN_JS = [
  'var PDF_READY = (function(){',
  '  if (!window.pdfjsLib) return Promise.reject(new Error("The PDF reader did not load (or was not the file this tool expects). Check your connection and reload the page. If it keeps happening, tell Rowan."));',
  '  var plain = function(){ pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER; };',
  '  if (!(window.crypto && crypto.subtle && window.fetch)) { plain(); return Promise.resolve(); }',
  '  return fetch(PDFJS_WORKER).then(function(r){ if (!r.ok) throw new Error("net"); return r.arrayBuffer(); }).then(function(buf){',
  '    return crypto.subtle.digest("SHA-256", buf).then(function(d){',
  '      var hex = Array.prototype.map.call(new Uint8Array(d), function(b){ return (b < 16 ? "0" : "") + b.toString(16); }).join("");',
  '      if (hex !== PDFJS_WORKER_SHA256) { var e = new Error("The PDF reader that downloaded is not the file this tool expects, so it was not used. Tell Rowan."); e.blocked = true; throw e; }',
  '      pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([buf], { type: "text/javascript" }));',
  '    });',
  '  }).catch(function(e){ if (e && e.blocked) throw e; plain(); });',
  '})();',
  'PDF_READY.catch(function(){});',
  'function openPdf(data){ return PDF_READY.then(function(){ return pdfjsLib.getDocument({ data: data, isEvalSupported: false }).promise; }); }'
].join('\n');

/** The <head> part every PDF page shares. withPdfLib: also load pdf-lib and the shared cleaning functions. run: sets RUN. */
function pdfHead_(withPdfLib, run) {
  const tag = function (url, sri) { return '<script src="' + url + '" integrity="' + sri + '" crossorigin="anonymous"></scr' + 'ipt>'; };
  return tag(PDFJS_URL, PDFJS_SRI) + (withPdfLib ? tag(PDFLIB_URL, PDFLIB_SRI) : '') +
    '<script>var PDFJS_WORKER=' + jsLit_(PDFJS_WORKER_URL) + ';var PDFJS_WORKER_SHA256=' + jsLit_(PDFJS_WORKER_SHA256) + ';var CLEAN_LABEL=' + jsLit_(CLEAN_LABEL) + ';' +
    (run === undefined ? '' : 'var RUN=' + jsLit_(String(run)) + ';') + '\n' + PDF_OPEN_JS + '\n' + (withPdfLib ? pdfSharedJs_() + '\n' : '') + '</scr' + 'ipt>';
}

/** True when Canvas answered "slow down" (429, or the older 403 "Rate Limit Exceeded"). */
function throttled_(resp) {
  const c = resp.getResponseCode();
  if (c === 429) return true;
  if (c !== 403) return false;
  try { return /rate limit exceeded/i.test(String(resp.getContentText()).slice(0, 400)); } catch (e) { return false; }
}

/**
 * A fetch that waits and tries again (1.5, 4, then 9 seconds) when Canvas says "slow down", and, for requests
 * that only read (retryServerErrors), when Canvas has a passing server error. A request that changes something
 * is only repeated on "slow down", which means Canvas did not act on it, so nothing can be sent twice.
 */
function patientFetch_(url, opts, retryServerErrors, waitFirst) {
  const waits = [1500, 4000, 9000];
  let resp = null;
  for (let k = 0; k <= waits.length; k++) {
    if (k > 0) Utilities.sleep(waits[k - 1]);
    else if (waitFirst) Utilities.sleep(waits[0]);
    resp = UrlFetchApp.fetch(url, opts);
    const c = resp.getResponseCode();
    if (!(throttled_(resp) || (retryServerErrors && c >= 500 && c <= 504))) return resp;
  }
  return resp;
}

/* ===================== PRIVACY CHECK AND RE-CLEAN (version 30) ===================== */

/** Who besides the owner can open a file or folder: { others: [email], open: '' or how the link is shared }. */
function shareInfo_(item) {
  let owner = '';
  try { const o = item.getOwner(); owner = o ? String(o.getEmail() || '').toLowerCase() : ''; } catch (e) { owner = ''; }
  const others = {};
  const addAll = function (get) {
    try {
      get().forEach(function (u) {
        const e = String(u.getEmail() || '').toLowerCase();
        if (!e) others['someone whose address Google hides'] = true;
        else if (e !== owner) others[e] = true;
      });
    } catch (e) { /* not allowed to list: leave it out */ }
  };
  addAll(function () { return item.getEditors(); });
  addAll(function () { return item.getViewers(); });
  let access = '';
  try { access = String(item.getSharingAccess()); } catch (e) { access = ''; }
  return { others: Object.keys(others), open: access && access !== 'PRIVATE' ? access : '' };
}

function shareWords_(open) {
  if (/DOMAIN/.test(open)) return 'anyone in the district' + (/LINK/.test(open) ? ' with the link' : '');
  if (/ANYONE/.test(open)) return 'anyone' + (/LINK/.test(open) ? ' with the link' : ' on the internet');
  return 'more people than it should';
}

/** Every coded PDF in "2 Ready for Claude": [{ id, name, run, state }], state = 'clean' | 'old' | 'failed'. */
function readyCoded_() {
  const ready = folders_().ready.getId();
  const l1 = driveKids_([ready]).filter(function (x) { return x.folder; });
  const runOf = {};
  l1.forEach(function (x) { runOf[x.id] = x.name; });
  const l2 = l1.length ? driveKids_(l1.map(function (x) { return x.id; })) : [];
  const subs = l2.filter(function (x) { return x.folder; });
  subs.forEach(function (x) { runOf[x.id] = runOf[x.parents[0]] || ''; });
  const l3 = subs.length ? driveKids_(subs.map(function (x) { return x.id; })) : [];
  return l2.concat(l3).filter(function (x) { return !x.folder && /^S-\d{4}(-\d+)?\.pdf$/i.test(x.name); }).map(function (x) {
    const d = String(x.desc || '');
    return { id: x.id, name: x.name, run: runOf[x.parents[0]] || '', state: CLEAN_LABEL_RE.test(d) ? 'clean' : /^Not re-cleaned/.test(d) ? 'failed' : 'old' };
  });
}

/** Settings > Privacy check. Runs in your school account; the addresses it lists show only to you. Through rpc. */
function webHealth() {
  const t0 = Date.now();
  const checks = [];
  const add = function (state, title, text, fix, url) { checks.push({ state: state, title: title, text: text, fix: fix || '', url: url || '' }); };
  let f = null;
  try { f = folders_(); } catch (e) { add('bad', 'Folders', e.message); }

  if (f) {
    const priv = function (title, item, url) {
      try {
        const s = shareInfo_(item);
        if (s.open) add('bad', title, 'Shared with ' + shareWords_(s.open) + '. It holds student names, so only you should be able to open it. Open it, click Share, and set General access to Restricted.', '', url);
        else if (s.others.length) add('bad', title, 'Shared with: ' + s.others.join(', ') + '.\nIt holds student names, so only you should have it. Open it, click Share, and remove them.', '', url);
        else add('good', title, 'Only you can open it.');
      } catch (e) { add('warn', title, 'Could not check who it is shared with (' + e.message + ').', '', url); }
    };
    try { const sheet = DriveApp.getFileById(mySheetId_()); priv('The Anonymizer Sheet (class list and key)', sheet, sheet.getUrl()); } catch (e) { add('warn', 'The Anonymizer Sheet', 'Could not check it (' + e.message + ').'); }
    priv('1 Inbox', f.inbox, f.inbox.getUrl());
    priv('3 Processed originals (has names)', f.done, f.done.getUrl());
    try {
      const s = shareInfo_(f.ready);
      if (s.open) add('bad', '2 Ready for Claude (codes only)', 'Shared with ' + shareWords_(s.open) + '. Only you and the one account Rowan reads coded files with should open it. Open it, click Share, and set General access to Restricted.', '', f.ready.getUrl());
      else if (s.others.length) add(s.others.length > 1 ? 'warn' : 'note', '2 Ready for Claude (codes only)', 'Shared with: ' + s.others.join(', ') + '.\nThat should only be the account Rowan reads coded files with.' + (s.others.length > 1 ? ' More than one address is listed: remove any you don\'t know.' : ''), '', f.ready.getUrl());
      else add('good', '2 Ready for Claude (codes only)', 'Only you can open it.');
    } catch (e) { add('warn', '2 Ready for Claude (codes only)', 'Could not check who it is shared with (' + e.message + ').'); }

    // temporary copies (they have names) left behind by a run Google stopped
    try {
      let n = 0;
      const it = f.temp.getFiles();
      while (it.hasNext()) { it.next(); n++; }
      if (n) add('warn', 'Temporary copies', n + ' temporary cop' + (n === 1 ? 'y is' : 'ies are') + ' left from a run Google stopped part way. They have names in them and nothing needs them.', 'clearTemp');
      else add('good', 'Temporary copies', 'None left behind.');
    } catch (e) { /* the temp folder is checked by Folders above */ }

    // coded files saved the old way
    try {
      const coded = readyCoded_();
      const old = coded.filter(function (x) { return x.state === 'old'; }).length;
      const failed = coded.filter(function (x) { return x.state === 'failed'; }).length;
      if (old) add('warn', 'Coded files saved before version 30', old + ' of ' + coded.length + ' coded file' + (coded.length === 1 ? '' : 's') + ' in "2 Ready for Claude" were saved the old way. A page you didn\'t box could still carry things no reader shows: a comment\'s author, a link, a photo\'s place and time, or the words of a page it linked to. Re-clean rewrites them the new way. They look exactly the same afterwards.', 'reclean');
      else if (coded.length) add('good', 'Coded files', (failed ? (coded.length - failed) + ' of ' + coded.length : 'All ' + coded.length) + ' coded file' + (coded.length === 1 ? ' is' : 's are') + ' cleaned the version 30 way.' + (failed ? ' ' + failed + ' could not be re-cleaned and ' + (failed === 1 ? 'was' : 'were') + ' left as ' + (failed === 1 ? 'it is' : 'they are') + ' (the Log tab says why); Finish deletes them with the assignment.' : ''));
      else add('good', 'Coded files', 'None in "2 Ready for Claude" right now.');
    } catch (e) { add('warn', 'Coded files', 'Could not look through "2 Ready for Claude" (' + e.message + ').'); }
  }

  // Canvas
  let connected = false;
  try { canvasSettings_(); connected = true; } catch (e) { connected = false; }
  if (!connected) add('note', 'Canvas', 'Not connected. Pull and Send need it; everything else works without it.', 'canvas');
  else {
    try { canvasFetch_('/api/v1/users/self'); add('good', 'Canvas', 'Connected, and your token works.'); }
    catch (e) { add('bad', 'Canvas', e.message, 'canvas'); }
  }

  // the pieces the tool needs
  if (typeof Drive === 'undefined' || !Drive.Files) add('bad', 'Drive service', 'The Drive API service is not turned on in Apps Script (Services > Drive API > Add).');
  try { loadPdfLib_(); add('good', 'PDF add-on', 'Downloaded and matches the file this tool was tested with.'); }
  catch (e) { add('bad', 'PDF add-on', e.message); }
  let auto = false;
  try { auto = autoRunIsOn_(); } catch (e) { auto = false; }
  add(auto ? 'good' : 'note', 'Auto-run', auto ? 'On. New work in the Inbox is made ready every 10 minutes.' : 'Off. Click "Get files ready" when new work comes in.');
  timing_('Privacy check', t0, '', checks.filter(function (c) { return c.state === 'bad'; }).length + ' to fix');
  return { ok: true, version: APP_VERSION, checks: checks };
}

/** Privacy check buttons. Through rpc. */
function webHealthFix(what) {
  if (what === 'clearTemp') {
    emptyFolder_(folders_().temp);
    return { ok: true, text: 'Temporary copies deleted for good.' };
  }
  return { ok: false, error: 'Unknown fix.' };
}

/** One coded file rewritten the version 30 way. Returns what was removed. Throws a plain reason if it can't be. */
async function recleanOne_(PDFLib, x) {
  const file = viewerCheck_(x.id);
  if (!/\.pdf$/i.test(file.getName())) throw new Error('not a PDF');
  if (file.getSize() > 30 * 1024 * 1024) throw new Error('too big to rewrite here');
  const src = await PDFLib.PDFDocument.load(new Uint8Array(file.getBlob().getBytes()), { ignoreEncryption: true, updateMetadata: false });
  if (src.isEncrypted) throw new Error('the file is locked');
  const total = src.getPageCount();
  const idx = [];
  for (let i = 0; i < total; i++) {
    const node = src.getPage(i).node;
    // a page with typed-in comments or form answers would lose them here, so the whole file is left alone
    const annots = node.Annots();
    if (annots) {
      for (let k = 0; k < annots.size(); k++) {
        const a = annots.lookup(k);
        const sub = a instanceof PDFLib.PDFDict ? a.get(PDFLib.PDFName.of('Subtype')) : null;
        if (sub !== PDFLib.PDFName.of('Link') && sub !== PDFLib.PDFName.of('Popup')) throw new Error('page ' + (i + 1) + ' has typed-in comments or form answers that a rewrite would drop');
      }
    }
    idx.push(i);
  }
  idx.forEach(function (i) { pdfBarePage_(PDFLib, src.getPage(i).node); });
  const out = await PDFLib.PDFDocument.create();
  (await out.copyPages(src, idx)).forEach(function (p) { out.addPage(p); });
  pdfBlankInfo_(out);
  const tidy = pdfTidy_(PDFLib, out);
  const bytes = await out.save();
  const back = await PDFLib.PDFDocument.load(bytes, { updateMetadata: false });
  if (back.getPageCount() !== total) throw new Error('the rewrite did not keep every page');
  const parent = file.getParents().next();
  const nf = parent.createFile(u8ToBlob_(bytes, file.getName()));
  try { nf.setDescription(CLEAN_LABEL); } catch (e) { /* the file is still clean; it will just be offered again */ }
  deleteForever_(file.getId());
  return tidy;
}

/**
 * Privacy check > Re-clean: rewrites coded files saved before version 30, a few at a time (Google's time limit).
 * Returns { ok, done, skipped, left }; the page calls again while left > 0. Through rpc.
 */
async function webReclean() {
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return { ok: false, error: 'Re-clean is already running. Wait a minute and try again.' };
  try {
    const todo = readyCoded_().filter(function (x) { return x.state === 'old'; });
    if (!todo.length) return { ok: true, done: 0, skipped: 0, left: 0 };
    const PDFLib = loadPdfLib_();
    let done = 0, skipped = 0, at = 0;
    const logs = [];
    for (; at < todo.length; at++) {
      if (Date.now() - t0 > 3.5 * 60 * 1000) break;
      const x = todo[at];
      const code = (x.name.match(/^(S-\d{4})/i) || ['', '-'])[1].toUpperCase();
      try {
        const t = await recleanOne_(PDFLib, x);
        done++;
        logs.push([new Date(), x.run, code, 'Re-cleaned ' + x.name, 'Rewritten the version 30 way. Removed: ' + t.pruned + ' leftover item(s), hidden info from ' + t.photos + ' photo(s), ' + t.meta + ' hidden note(s).']);
      } catch (e) {
        skipped++;
        const why = (e && e.message) ? e.message : String(e);
        try { DriveApp.getFileById(x.id).setDescription('Not re-cleaned: ' + why); } catch (e2) { /* ignore */ }
        logs.push([new Date(), x.run, code, 'Not re-cleaned ' + x.name, 'Left as it is: ' + why + '.']);
      }
    }
    logMany_(logs);
    timing_('Re-clean', t0, '', done + ' done, ' + skipped + ' skipped');
    return { ok: true, done: done, skipped: skipped, left: todo.length - at };
  } finally {
    lock.releaseLock();
  }
}

/* END OF ANONYMIZER CODE */
