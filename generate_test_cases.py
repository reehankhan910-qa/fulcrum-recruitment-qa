from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).with_name('Fulcrum-User-Account-Test-Cases.xlsx')
cases=[]
counters=defaultdict(int)
codes={
'Authentication & Session':'AUTH','Header & Global Navigation':'NAV','Home':'HOME','Main Dashboard':'DASH',
'Header Profile':'PROF','Change Password':'PWD','Edit Profile - Basic Information':'EPB',
'Edit Profile - Qualification':'EPQ','Edit Profile - Documents':'EPD','Edit Profile - Experience':'EPE',
'Edit Profile - Appraisals':'EPA','Edit Profile - Assets':'EPAS','Attendance Management':'ATT',
'Recruitment - Vacancy Interview':'REC','ESS - Apply Leaves':'LEAVE','ESS - Request Approvals':'APPR',
'ESS - Add Expenses':'EXP','ESS - Advance Salary Request':'ADV','ESS - Clearances':'CLR',
'ESS - Loans Request':'LOAN','ESS - Employee Notes':'NOTE','ESS - Pay Slips':'PAY',
'ESS - Employee Goals':'GOAL','ESS - Attendance History':'AHIST','ESS - Attendance Update Request':'AUPD',
'ESS - Employee Goals Progress':'GPROG','ESS - Employee Performance':'PERF','ESS - Employee Goal Requests':'GREQ',
'ESS - Employee Announcement':'ANN','Trainings - My Training':'TRAIN','Common Grid Behaviour':'GRID',
'Security, Usability & Compatibility':'NFR'}

def add(module, feature, scenario, steps, expected, priority='Medium', typ='Functional', pre=None):
    counters[module]+=1
    cid=f"TC-{codes[module]}-{counters[module]:03d}"
    if pre is None:
        pre='User is logged in with an authorized employee account.' if not module.startswith('Authentication') else 'User is on the login page and has valid test-account details.'
    cases.append([cid,module,feature,scenario,pre,steps,expected,priority,typ,'Not Executed','',''])

def many(module, rows):
    for r in rows:
        add(module,*r)

# Authentication
many('Authentication & Session',[
('Login','Login with valid username and password','1. Open login page.\n2. Enter valid username and password.\n3. Click Login.','Dashboard/Home opens for the correct employee; profile name/code are displayed.','Critical','Functional'),
('Login','Login with invalid password','Enter valid username and an incorrect password, then click Login.','Login is rejected with a clear error; user remains on login page and no session is created.','High','Negative'),
('Login','Login with invalid username','Enter a non-existent username and any password, then click Login.','Login is rejected with a generic invalid-credentials message.','High','Negative'),
('Login','Login with blank username','Leave username blank, enter password, click Login.','Required-field validation is shown and login is not submitted.','High','Validation'),
('Login','Login with blank password','Enter username, leave password blank, click Login.','Required-field validation is shown and login is not submitted.','High','Validation'),
('Login','Password masking','Type in the password field and inspect the display.','Password characters are masked and are not visible in plain text.','High','Security'),
('Remember Me','Remember Me keeps the user signed in','Select Remember Me, log in, close and reopen the browser, then open the site.','User remains signed in according to the configured session policy.','Medium','Functional'),
('Remember Me','Without Remember Me session behaviour','Log in without Remember Me, close the browser/session as applicable, then reopen the site.','Session behaviour matches the configured timeout policy and protected pages require login when expired.','Medium','Security'),
('Forced Reset','First/default-password login redirects to Reset Password','Log in with an account that requires a password change.','Reset Password page opens with New Password and Confirm Password; dashboard is not accessible until reset is completed.','High','Functional'),
('Forced Reset','Retry after forced-reset redirect','Return to Login and sign in again with the same account.','Behaviour is consistent and documented; user either reaches dashboard only if policy allows or is returned to Reset Password.','High','Regression'),
('Logout','Logout from header/profile menu','Click Logout and confirm if prompted.','Session ends, login page opens, and browser Back does not restore protected pages.','Critical','Security'),
('Direct URL','Open a protected URL while logged out','Log out, paste a dashboard/ESS URL directly, and press Enter.','User is redirected to login or shown an unauthorized message; no employee data is exposed.','Critical','Security'),
('Session','Expired session handling','Leave the account idle until session expiry, then perform an action.','User is asked to log in again without losing entered data unnecessarily or seeing a server error.','High','Security'),
('Login','SQL/script injection text in login fields','Enter harmless injection-style text in username/password and submit.','Input is safely rejected/escaped; no authentication bypass, script execution, or server error occurs.','High','Security'),
])

# Header/global
many('Header & Global Navigation',[
('Sidebar','Expand and collapse sidebar','Click the menubar toggle repeatedly.','Sidebar expands/collapses smoothly; icons, labels, and page content remain usable.','Medium','UI'),
('Sidebar','Open each top-level menu','Open Attendance Management, Recruitment, Employee Self Service, Dashboard, and Trainings one by one.','Each menu shows its correct submenu and a working back option.','Critical','Navigation'),
('Sidebar','Return from submenu','Open a submenu and click the back arrow.','Top-level menu list is displayed again without losing the session.','Medium','Navigation'),
('Logo','Logo/Home navigation','Click the HCMMAX logo from an inner page.','Home page opens and the correct profile summary is shown.','Medium','Navigation'),
('Global Search','Open and close global search','Click Search, inspect the input/microphone/close controls, then close it.','Search panel opens and closes correctly; focus is placed appropriately.','Medium','UI'),
('Global Search','Search with a valid keyword','Enter a known menu/employee keyword and submit search.','Relevant results are shown and selecting a result opens the correct page.','Medium','Functional'),
('Global Search','Search with no matching keyword','Search for a random string.','A clear no-results message is shown without an error page.','Low','Negative'),
('Global Search','Microphone search permission flow','Click the microphone icon and deny/allow browser permission in separate runs.','Voice input starts when allowed; a clear message is shown when permission is denied/unsupported.','Low','Functional'),
('More Options','Open Show More Options panel','Click the grid icon.','Panel shows Notifications, Inbox, Chat, Manuals, Letters, Customize Theme Color, BackgroundTasks, Edit Profile, Change Password, and Logout.','High','Navigation'),
('Badges','Notification and inbox badge counts','Compare header/panel badges with the notification/inbox contents.','Badge counts match unread items and update after items are read.','Medium','Functional'),
('Notifications','Open notifications','Open Notifications and select an announcement/request notification.','Correct notification detail/page opens; read status and badge count update.','High','Functional'),
('Inbox','Open inbox messages','Open Inbox and select a message.','Message detail opens correctly and unread count updates.','Medium','Functional'),
('Chat','Search contacts in chat','Open Chat and search for an existing and a non-existing contact.','Matching contacts are filtered; no-match state is clear.','Medium','Functional'),
('Chat','Send a chat message','Select a test contact, enter a message within 250 characters, and click Send.','Message is sent once, appears in the conversation, and the counter resets.','High','Functional'),
('Chat','Chat character limit','Enter more than 250 characters.','Input is limited or validation is shown; an over-limit message cannot be sent.','Medium','Validation'),
('Chat','Send blank chat message','Leave the message blank and click Send.','Blank message is not sent and required validation/focus feedback is shown.','Medium','Validation'),
('Theme','Change theme colour','Open Customize Theme Color and select several colours including Default.','Theme updates consistently across header, sidebar, buttons, and grids and persists after reload if intended.','Low','UI'),
('Background Tasks','View background tasks','Open BackgroundTasks when no tasks and when a task exists.','Empty state shows “No data”; existing tasks show correct status/progress/result.','Medium','Functional'),
('Manuals','Open Manuals with current role','Click Manuals.','Authorized users see manuals; unauthorized users see a clear 401 page and the menu visibility matches role permissions.','High','Authorization'),
('Letters','Open Letters with current role','Click Letters.','Authorized users see letters; unauthorized users see a clear 401 page and the menu visibility matches role permissions.','High','Authorization'),
('Toasts','Login notification toasts','Log in and observe announcement/request notification toasts.','Toast counts match unread notifications, dismiss correctly, and do not block page actions.','Low','UI'),
('Footer','Footer copyright/external link','Inspect and click the footer link.','Correct company text is shown and the external link opens safely in the expected tab.','Low','UI'),
])

# Home
many('Home',[
('Profile Summary','Verify home profile summary','Open Home and compare name, designation, department, email, phone, and employee code with profile data.','All displayed values match the logged-in employee record.','High','Functional'),
('Dashboards Tab','View dashboard listing','Open Dashboards tab.','Dashboard Listing shows Main Dashboard with a working View action.','Medium','Navigation'),
('Dashboards Tab','Open Main Dashboard from Home','Click View on Main Dashboard.','Main Dashboard opens without error.','High','Navigation'),
('Reports Tab','View reports listing','Open Reports tab.','Reports Listing shows Main Dashboard Report and Employee Attendance cards.','Medium','Navigation'),
('Reports Tab','Open each report from Home','Click View on each report card.','Each report opens the correct page/data for the logged-in user.','High','Functional'),
('Tabs','Switch Home tabs repeatedly','Alternate between Dashboards and Reports.','Correct content is shown each time without stale data or layout breakage.','Low','UI'),
])

# Dashboard
many('Main Dashboard',[
('Profile Card','Verify dashboard profile card','Compare profile card and Edit Profile link with employee profile.','Correct employee details are displayed and Edit Profile opens the profile page.','High','Functional'),
('Check In','Check in when attendance is not marked','On a working day before check-in, click Check In once and wait.','Success feedback is shown, check-in time/status is recorded, and the state persists after reload.','Critical','Functional'),
('Check In','Check In silent-failure regression','Click Check In and observe network/UI response; reload dashboard.','The click must not silently do nothing; either attendance is marked or a clear actionable error is displayed.','Critical','Regression'),
('Check In','Prevent duplicate check-in','After successful check-in, reload and inspect the attendance card.','Duplicate check-in is prevented and the original check-in time remains unchanged.','High','Functional'),
('Check In','Check-out flow if available','After check-in and the required interval/policy, perform check-out.','Check-out time and working hours are recorded and persist after reload.','High','Functional'),
('Leave Summary','Verify leave totals','Compare Total, Used, Balance, Total Half Days, and Consumed values with approved leave records.','All leave summary values calculate correctly.','High','Functional'),
('Month Attendance','Change attendance month','Select each month from January to December.','Donut chart, percentage, legend, dates, and hours update for the selected month.','High','Functional'),
('Month Attendance','Verify attendance legend calculations','Compare Present, Absent, Weekend, Holiday, Leaves, and RemainingMonthDays with attendance history.','Legend counts and percentage match source attendance data.','High','Functional'),
('Calculate Hours','Calculate hours for a valid date range','Select valid Start/End Dates and click Calculate Hours.','Working/short/extra hours are calculated correctly and displayed clearly.','Medium','Functional'),
('Calculate Hours','Invalid date range','Select End Date earlier than Start Date and calculate.','Validation prevents calculation and explains the date-range error.','Medium','Validation'),
('Add Leaves','Open Add Leaves from dashboard','Click Add Leaves.','Leave request form/page opens with correct employee context.','Medium','Navigation'),
('Generate Payslip','Generate payslip from dashboard','Click Generate Payslip for an available period.','Correct payslip is generated/downloaded or a clear unavailable-period message is shown.','High','Functional'),
('Expenses Summary','Verify claimed expense totals','Compare Pending and Approved expense amounts with expense requests.','Dashboard totals match expense records by status.','Medium','Functional'),
('Announcements','View dashboard announcements','Inspect announcement titles/dates and unread count.','Latest announcements and unread count are correct; selecting one opens its detail.','Medium','Functional'),
('Notes','Dashboard notes empty/populated state','Open dashboard with no notes and with existing notes.','“No data” is shown when empty; existing notes display correctly when present.','Low','Functional'),
('My Goals','Dashboard goals empty/populated state','Open dashboard with no goals and with assigned goals.','“No data” is shown when empty; assigned goals and progress display correctly when present.','Medium','Functional'),
('Refresh','Dashboard data refresh after related update','Update a related record, return to dashboard, and reload.','Dashboard cards reflect the latest data without stale values.','Medium','Functional'),
])

# Header profile + password
many('Header Profile',[
('View Profile','Open header Profile page','Open Profile from the header/profile menu.','Name, Username, Email Address, Password, profile-image upload, preview, Remove, and Update are displayed.','High','Functional'),
('Username','Username is read-only','Try to edit Username.','Username cannot be changed from this page.','High','Validation'),
('Required Fields','Save with blank Name','Clear Name and click Update.','Required validation is shown and profile is not saved.','High','Validation'),
('Required Fields','Save with blank Email Address','Clear Email Address and click Update.','Required validation is shown and profile is not saved.','High','Validation'),
('Email','Save with invalid email format','Enter an invalid email format and click Update.','Email-format validation is shown and profile is not saved.','High','Validation'),
('Email','Save with duplicate email','Enter an email already used by another employee and click Update.','Duplicate-email error is shown only for a genuinely duplicate email; unchanged own email does not trigger it.','Critical','Regression'),
('Profile Image','Upload valid JPG/PNG/GIF/JPEG image','Upload each allowed image type and click Update.','Image preview updates, success message appears, and image persists after reload.','High','Functional'),
('Profile Image','Upload unsupported file type','Upload a PDF/TXT/EXE renamed or original file.','Unsupported file is rejected with a clear allowed-extension message.','High','Negative'),
('Profile Image','Upload oversized/corrupt image','Upload an oversized and a corrupt image in separate runs.','Each file is rejected safely with a clear size/format error and the old image remains.','Medium','Negative'),
('Profile Image','Remove profile image','Click Remove and update/reload as required by the flow.','Image is removed or reset to default and the change persists.','Medium','Functional'),
('Profile Image','Broken profile-image preview regression','Open Profile when an image exists and after updating it.','A valid image preview is displayed; no broken-image icon appears.','Medium','Regression'),
('Update','Update name/email successfully','Change Name and Email to valid unique values, click Update, and reload.','Success message is shown and new values persist across profile/dashboard.','High','Functional'),
])
many('Change Password',[
('Required Fields','Submit with all fields blank','Leave Current, New, and Confirm Password blank and click Submit.','Required validation is shown for each mandatory field.','High','Validation'),
('Current Password','Submit with incorrect current password','Enter wrong current password and matching new passwords.','Password is not changed and a clear incorrect-current-password error is shown.','Critical','Negative'),
('New Password','New and confirm passwords do not match','Enter correct current password and different new/confirm values.','Mismatch validation is shown and password is not changed.','High','Validation'),
('New Password','Weak new password','Enter a password below the policy requirements.','Password-policy validation explains the required length/complexity.','High','Validation'),
('New Password','Reuse current password as new password','Enter the current password as the new password.','System follows policy: reuse is rejected if prohibited, with a clear message.','Medium','Validation'),
('Change Password','Change password successfully','Enter correct current password and a valid matching new password, then submit.','Success message is shown; old password no longer works and new password logs in.','Critical','Functional'),
('Password Fields','Password masking on change-password page','Type in all three password fields.','All password values remain masked.','High','Security'),
])

# Edit profile basic
many('Edit Profile - Basic Information',[
('Tabs','Verify all Edit Profile tabs','Open Edit Profile and inspect Basic Information, Qualification, Documents, Experience, Appraisals, and Assets tabs.','All tabs are visible, selectable, and load the correct section.','High','Navigation'),
('Profile Photo','Upload dummy PNG profile photo','Upload a valid PNG, click Save, and reload.','“Profile Updated Successfully” is shown and the dummy image persists in profile and ID card.','High','Functional'),
('Profile Photo','Upload unsupported profile photo','Upload an unsupported file type and save.','File is rejected with allowed-extension guidance; previous photo remains.','High','Negative'),
('Profile Photo','Remove profile photo','Click Remove, save if required, and reload.','Photo is removed/reset consistently in profile and ID card.','Medium','Functional'),
('Name','Update first and last name','Change First Name and Last Name to valid values, save, and reload.','Success message appears and updated names persist.','High','Functional'),
('Name','Blank or invalid name values','Try blank, numeric-only, and very long names.','Validation follows business rules and invalid values are not saved.','Medium','Validation'),
('Fulcrum Code','Fulcrum Code cannot be edited','Try to modify Fulcrum Code.','Field remains disabled/read-only and employee code is unchanged.','High','Validation'),
('ID Card','Verify ID-card front details','Compare name, designation, code, department, email, and joining date with employee record.','ID-card front shows correct, current employee details.','Medium','Functional'),
('ID Card','Verify ID-card back details','Compare CNIC, contact, and address with profile data while masking sensitive values in evidence.','ID-card back shows correct details without exposing data to unauthorized users.','High','Security'),
('ID Card','Download ID card','Click Download.','ID card downloads in the expected format with correct front/back details and readable layout.','Medium','Functional'),
('About','Save About with valid data','Enter valid DOB, CNIC, email, religion, address, mobile, and gender; save and reload.','Success message appears and all values persist.','High','Functional'),
('About','Required About fields','Clear Date Of Birth, CNIC, and Email one at a time and save.','Required validation is shown for the cleared field and invalid data is not saved.','High','Validation'),
('About','Invalid/future date of birth','Enter a future DOB and an unrealistic past DOB.','Date validation rejects invalid DOB values with a clear message.','Medium','Validation'),
('About','CNIC format and uniqueness','Enter short, alphabetic, duplicate, and correctly formatted CNIC values.','Only a valid unique CNIC is accepted; format/duplicate errors are clear.','High','Validation'),
('About','Email duplicate regression','Save About without changing the employee’s own email.','Save succeeds; “Email Address already exist in our records” is not shown for the unchanged own email.','Critical','Regression'),
('About','Change mobile number to 123456','Set Mobile No to 123456, save, reload, and inspect ID card.','If policy allows dummy/short numbers, success is shown and 123456 persists; otherwise a clear mobile-format validation is shown consistently.','High','Functional'),
('About','Mobile number boundary values','Try blank, alphabetic, very short, very long, and valid Pakistani mobile formats.','Only values allowed by the mobile policy are saved; errors explain the expected format.','Medium','Validation'),
('About','Religion dropdown options','Open Religion dropdown and select each available option in separate saves.','Options include Islam, Christianity, Hinduism, Buddhism, Judaism, and Other; selected value persists.','Low','Functional'),
('About','Gender selection','Select Male and Female in separate saves and reload.','Selected gender persists and only one option is selected at a time.','Low','Functional'),
('Emergency Contact','Save emergency contact','Enter Relative Name and Emergency Number, save, and reload.','Success message appears and emergency-contact values persist.','Medium','Functional'),
('Emergency Contact','Invalid emergency number','Enter alphabetic/very short emergency number and save.','Validation prevents invalid emergency number from being saved.','Medium','Validation'),
('Position','Change city','Select a different city, save, and reload.','Success message appears and selected city persists.','Medium','Functional'),
('Position','Department and Designation are read-only','Try to edit Department and Designation.','Both fields remain disabled/read-only for the employee role.','High','Authorization'),
('Status','Joining Date is read-only','Try to edit Joining Date and save.','Joining Date cannot be changed by the employee.','High','Authorization'),
('Payroll Status','Salary is read-only and masked appropriately','Inspect Salary field and try to edit it.','Salary cannot be edited by the employee and is visible only to the authorized account.','Critical','Security'),
('Save Feedback','Profile save success/error feedback','Perform one valid save and one invalid save.','Valid save shows success; invalid save shows a specific error and does not partially update data.','High','Functional'),
])

# Profile sub-grids
def profile_grid(module, columns, add=True):
    rows=[
    ('Grid Display',f'Verify {module.split(" - ")[-1]} grid columns',f'Open the tab and inspect columns: {columns}.','All expected columns and existing records are displayed correctly.','High','Functional'),
    ('Search','Search grid records','Search using an existing value and a non-existing value.','Matching records are filtered; no-match state is clear and search can be cleared.','Medium','Functional'),
    ('Filter','Filter grid by column values','Apply text/select/date filters individually and in combination.','Only matching records remain and clearing filters restores the full list.','Medium','Functional'),
    ('Sort','Sort grid columns','Sort sortable columns ascending and descending.','Records reorder correctly without data loss.','Low','Functional'),
    ('Export','Export grid data','Click Export all data.','Export downloads with correct columns/records and no unauthorized data.','Medium','Functional'),
    ('Column Chooser','Show/hide grid columns','Use Column Chooser to hide and restore columns.','Grid layout updates correctly and data remains intact.','Low','UI'),
    ]
    if add:
        rows += [
        ('Add','Open Add form/dialog','Click Add/Add a row and inspect fields, then cancel.','Correct form opens; cancelling creates no record.','High','Functional'),
        ('Add','Add a valid record','Complete all required fields with valid test data and save.','Record is created, success feedback appears, and it is visible after reload.','High','Functional'),
        ('Add','Required-field validation','Submit the Add form with required fields blank.','Validation identifies missing fields and no record is created.','High','Validation'),
        ('Edit','Edit an existing record','Modify a permitted field, save, and reload.','Updated value persists and audit timestamps update where shown.','High','Functional'),
        ('Delete','Delete a test record','Delete a disposable test record and confirm; also test cancelling deletion.','Cancel keeps the record; confirmed delete removes it and it does not reappear after reload.','High','Functional'),
        ]
    many(module,rows)

profile_grid('Edit Profile - Qualification','Title, Level, Majors, Location, Institute, Result Type, CGPA/Percentage, Status, Document, From, To, Created/Updated DateTime, Action')
many('Edit Profile - Qualification',[
('Dates','Qualification From/To date validation','Enter To date earlier than From date and save.','Date-range validation prevents saving.','Medium','Validation'),
('Result','CGPA/Percentage boundary validation','Enter negative, zero, maximum, and above-maximum result values.','Only values within the allowed range for the selected Result Type are accepted.','Medium','Validation'),
('Document','Upload/download qualification document','Upload a valid document, save, then download it.','Document uploads, is linked to the record, and downloads correctly.','Medium','Functional'),
])
profile_grid('Edit Profile - Documents','Title, Documents, Type, IsVerified, Created/Updated DateTime, Action')
many('Edit Profile - Documents',[
('Upload','Upload unsupported/oversized document','Try unsupported and oversized files.','Files are rejected with clear type/size messages and no broken record is created.','High','Negative'),
('Verification','Verified status cannot be self-approved','Inspect IsVerified after adding/editing a document as employee.','Employee cannot mark own document verified unless explicitly authorized.','Critical','Authorization'),
('Download','Download uploaded document','Download an existing document.','Correct file downloads and opens without corruption.','Medium','Functional'),
])
profile_grid('Edit Profile - Experience','Company Name, Company Url, Job Title, From Date, To Date, Created/Updated DateTime, Action')
many('Edit Profile - Experience',[
('Dates','Experience date-range validation','Enter To Date earlier than From Date and a future From Date.','Invalid date ranges are rejected with clear validation.','Medium','Validation'),
('Company URL','Company URL format validation','Enter invalid and valid company URLs.','Invalid URL is rejected or normalized safely; valid URL persists.','Low','Validation'),
])
profile_grid('Edit Profile - Appraisals','Appraisal Duration, Before Salary, After Salary, Increment %, Amount Of Increment, Created DateTime',add=False)
many('Edit Profile - Appraisals',[
('Authorization','Appraisals are read-only for employee','Inspect the grid for Add/Edit/Delete actions.','No unauthorized create/edit/delete actions are available to the employee.','Critical','Authorization'),
('Calculation','Verify appraisal increment calculations','Compare Before Salary, After Salary, Increment %, and Amount Of Increment.','Increment amount and percentage calculate correctly.','High','Functional'),
('Privacy','Appraisal salary privacy','Open appraisals as the employee and attempt direct access as another user.','Only the authorized employee/HR roles can view salary appraisal data.','Critical','Security'),
])
profile_grid('Edit Profile - Assets','Item Code, Item, AssignDate, ReturnDate',add=False)
many('Edit Profile - Assets',[
('Authorization','Assets are read-only for employee','Inspect the grid for Add/Edit/Delete actions.','No unauthorized asset modification actions are available.','High','Authorization'),
('Asset Dates','Verify assigned/returned asset dates','Compare AssignDate and ReturnDate with asset records.','Dates are correct; unreturned assets have an appropriate blank/active state.','Medium','Functional'),
])

# Attendance report and recruitment
many('Attendance Management',[
('Navigation','Open Employee Attendance report','Go to Attendance Management > Employee Attendance.','Report opens with Month, Year, Employee Code filters and Download Pdf.','High','Navigation'),
('Filters','Filter by month and year','Select a month/year with known attendance and apply the filter.','Only attendance for the selected period is displayed.','High','Functional'),
('Filters','Filter by employee code','Select/enter the logged-in employee code and another code if permitted.','Results respect role permissions and show only authorized employee data.','Critical','Authorization'),
('Table','Verify attendance report columns','Inspect Employee Name, Code, Location, Date, Day, In/Out Time, Working Hours, Status, Leave Type, Reason, and Is Attendance Update.','All columns display correct values for known attendance records.','High','Functional'),
('Calculations','Verify working-hours calculation','Compare In Time, Out Time, breaks/policy, and Working Hours.','Working hours calculate according to attendance policy.','High','Functional'),
('Status','Verify Present/Absent/Leave statuses','Review records for present, absent, weekend, holiday, and leave days.','Each date has the correct status, leave type, and reason where applicable.','High','Functional'),
('Download','Download attendance PDF','Apply filters and click Download Pdf.','PDF downloads with the same filtered data, readable formatting, and correct employee/period.','Medium','Functional'),
('Empty State','Report with no records','Select a period/employee with no attendance records.','Clear empty state is shown and PDF export handles no data gracefully.','Medium','Negative'),
('Authorization','Attendance report data isolation','Attempt to view another employee’s report without permission.','Access is denied or data is restricted to the logged-in employee.','Critical','Security'),
])
many('Recruitment - Vacancy Interview',[
('Navigation','Open Vacancy Interview','Go to Recruitment > Vacancy Interview.','Page opens with Add action and candidate interview grid.','Medium','Navigation'),
('Heading','Verify page heading spelling','Inspect the page heading.','Heading is spelled “Vacancy Interview” correctly.','Low','UI'),
('Grid','Verify interview grid columns','Inspect Candidate Name, Mobile No, Email, Vacancy, Interview Date, Status, and Action.','Columns and records display correctly; candidate contact data is visible only to authorized roles.','High','Functional'),
('Search/Filter','Search/filter interviews','Filter by candidate, vacancy, date, and status.','Only matching interviews are shown and filters can be cleared.','Medium','Functional'),
('View','View interview details','Click the view action for a test interview.','Correct candidate/vacancy/interview details open without allowing unauthorized edits.','Medium','Functional'),
('Add','Open Add interview form','Click Add and inspect required fields, then cancel.','Correct form opens and cancelling creates no interview.','Medium','Functional'),
('Add','Create interview with valid data','Complete required fields with test candidate data and save.','Interview is created with correct status and appears in the grid.','High','Functional'),
('Validation','Create interview with missing/invalid data','Submit blank required fields and invalid email/mobile/date values.','Validation prevents invalid interview creation.','High','Validation'),
('Privacy','Candidate contact-data protection','Attempt access with an unauthorized role/direct URL.','Candidate mobile/email data is not exposed to unauthorized users.','Critical','Security'),
])

# ESS leaves
many('ESS - Apply Leaves',[
('Grid','Verify leave grid columns and statuses','Open Apply Leaves and inspect Leave Type, Start/End Date, Apply For, Which Half, Reason, Documents, Status, Created DateTime, and Action.','Leave records, types, half/full-day values, documents, and Approved/Rejected statuses display correctly.','High','Functional'),
('Add','Open Leave Request Details dialog','Click Add and inspect Leave Type, Start/End Date, Apply For, Which Half, Reason, Documents, Status, and Created DateTime.','Dialog opens with correct fields; Cancel closes without creating a request.','High','Functional'),
('Add','Apply for full-day leave','Select leave type, valid future dates, Full Day, enter reason, save, and reload.','Leave request is created with correct dates/status and appears in grid/approvals.','Critical','Functional'),
('Add','Apply for first-half leave','Select Half Day and First Half for a valid date and save.','Half-day leave is created with correct Which Half value and balance impact.','High','Functional'),
('Add','Apply for second-half leave','Select Half Day and Second Half if available and save.','Second-half leave is created correctly or the unavailable option is clearly not offered.','High','Functional'),
('Validation','Required leave fields','Submit with each required field blank.','Validation identifies missing Leave Type, dates, Apply For, and Which Half where applicable.','High','Validation'),
('Validation','End Date before Start Date','Select End Date earlier than Start Date and save.','Date-range validation prevents submission.','High','Validation'),
('Validation','Past-date leave application','Apply for leave in the past.','System follows policy and either rejects it or routes it as a regularization request with clear feedback.','Medium','Validation'),
('Validation','Overlapping leave request','Apply for dates overlapping an existing pending/approved leave.','Overlap is prevented or clearly warned according to policy.','High','Negative'),
('Validation','Leave exceeding available balance','Apply for more days than the available balance.','Request is rejected/warned according to leave policy and balance is not overdrawn silently.','High','Negative'),
('Documents','Upload leave document','Attach a valid document, save, and download it from the grid.','Document uploads, links to the request, and downloads correctly.','Medium','Functional'),
('Documents','Upload unsupported/oversized leave document','Attach unsupported and oversized files.','Files are rejected with clear type/size messages.','Medium','Negative'),
('Edit','Edit pending leave request','Edit a pending request’s dates/reason and save.','Updated request persists and approval view reflects the change.','High','Functional'),
('Edit','Edit approved/rejected leave request','Try to edit finalized leave records.','Editing is blocked or requires a new request according to policy.','High','Authorization'),
('Delete','Delete pending leave request','Delete a disposable pending request; test Cancel and Confirm.','Cancel keeps it; Confirm removes/cancels it and balance/approvals update.','High','Functional'),
('Delete','Delete approved leave request','Try to delete an approved leave.','Deletion is blocked or follows cancellation policy with audit history.','High','Authorization'),
('Balance','Leave balance updates after approval/rejection','Record balance, approve/reject a test leave through an authorized approver, then recheck dashboard/grid.','Balance and status update correctly for approval and rejection.','Critical','Functional'),
])

# Approvals
many('ESS - Request Approvals',[
('Page','Open Request Approvals','Go to Employee Self Service > Request Approvals.','Approval requests are grouped by employee with request type, dates, status, and actions.','High','Functional'),
('Heading','Verify approvals heading','Inspect the page heading.','Heading is meaningful, such as “Request Approvals,” not “Dummy.”','Medium','UI'),
('Search','Search approvals by employee name','Search for an existing and non-existing employee.','Matching request groups filter correctly; no-match state is clear.','Medium','Functional'),
('View','View approval request details','Click view on a leave/separation request.','Correct request details open without changing its status.','High','Functional'),
('Approve','Approve a pending request','Approve a disposable pending request and reload.','Status becomes Approved, requester is notified, and related balance/records update.','Critical','Functional'),
('Reject','Reject a pending request','Reject a disposable pending request, entering a reason if required.','Status becomes Rejected, reason is recorded, and requester is notified.','Critical','Functional'),
('Approve All','Approve All checkbox behaviour','Select Approve All with multiple pending requests and confirm/cancel.','Only eligible pending requests are selected/approved; cancel makes no changes.','High','Functional'),
('Authorization','Self-approval prevention','Attempt to approve own request where policy prohibits it.','Self-approval is blocked with a clear authorization message.','Critical','Authorization'),
('Authorization','Approvals data isolation','Open approvals as a non-approver/direct URL.','Only requests the user is authorized to approve are visible/actionable.','Critical','Security'),
('Status','Finalized request actions','Inspect Approved/Rejected requests.','Approve/Reject actions are disabled/hidden for finalized requests.','High','Functional'),
('Spelling','Request type spelling','Inspect request type labels, including Separation.','Labels are spelled correctly, including “Separation.”','Low','UI'),
])

# Expenses
many('ESS - Add Expenses',[
('Grid','Verify expense grid columns','Inspect Code, Amount, Expense Type, Expense Date, Description, Status, Created/Updated DateTime, and Action.','Expense records and statuses display correctly.','High','Functional'),
('Add','Open Expense Request Details','Click Add and inspect Category, Type, Date, Amount, Upload Files, Expense Submit, Reason, Save, and Back.','Correct add page opens; Back returns without creating a record.','High','Functional'),
('Add','Create valid expense claim','Select category/type, valid date/amount, reason, attach receipt, save, and reload.','Expense is created with correct amount/status and appears in grid/dashboard totals.','Critical','Functional'),
('Add','Create advance expense request','Select Expense Type Advance and save valid data.','Advance request is created and distinguished from a claim.','High','Functional'),
('Validation','Required expense fields','Submit with Category, Type, Date, or Amount blank.','Required validation is shown and no expense is created.','High','Validation'),
('Validation','Amount boundary values','Try zero, negative, decimal, and very large amounts.','Only valid positive amounts within policy limits are accepted.','High','Validation'),
('Validation','Future expense date','Enter a future expense date.','Date validation follows policy and explains any restriction.','Medium','Validation'),
('Category','Expense category options/spelling','Open Expense Category dropdown.','Options are meaningful and correctly spelled; no duplicate/misspelled option such as “ravel” appears.','Medium','UI'),
('Upload','Upload expense receipt','Attach valid receipt files and save/download them.','Files upload, link to the expense, and download correctly.','Medium','Functional'),
('Upload','Unsupported/oversized receipt','Attach unsupported and oversized files.','Files are rejected with clear type/size messages.','Medium','Negative'),
('Submit Flag','Expense Submit checkbox behaviour','Save with Expense Submit checked and unchecked in separate test records.','Draft/submitted status follows the checkbox meaning and is clearly displayed.','Medium','Functional'),
('Edit/Delete','Edit/delete pending expense','Edit then delete a disposable pending expense.','Edit persists; delete removes/cancels it after confirmation.','High','Functional'),
('Authorization','Edit/delete approved expense','Try to modify an approved expense.','Modification is blocked or requires reversal according to policy.','High','Authorization'),
])

# Advance salary
many('ESS - Advance Salary Request',[
('Grid','Verify advance salary grid','Inspect Advance Salary Type, Amount, Salary In, Salary For, Documents, Created DateTime, and Action.','Advance requests display with correct values/documents.','High','Functional'),
('Add','Open Advance Salary Request dialog','Click Add and inspect Type, Amount, Salary In, Salary For, Reason, Documents, and Created DateTime; cancel.','Correct dialog opens and Cancel creates no request.','High','Functional'),
('Add','Create valid advance salary request','Complete required fields with valid amount/period/reason/document and save.','Request is created and appears in grid/approvals with correct status.','Critical','Functional'),
('Validation','Required advance fields','Submit with Type, Amount, Salary In, or Salary For blank.','Required validation prevents submission.','High','Validation'),
('Validation','Advance amount boundaries','Try zero, negative, decimal, and above-policy amounts.','Only valid amounts within eligibility limits are accepted.','High','Validation'),
('Validation','Salary period validation','Select invalid/past/duplicate Salary In and Salary For combinations.','Invalid or duplicate advance periods are rejected/warned according to policy.','High','Validation'),
('Documents','Upload/download supporting document','Attach a valid document, save, and download it.','Document is linked to the request and downloads correctly.','Medium','Functional'),
('Documents','Unsupported/oversized document','Attach invalid files.','Files are rejected with clear messages.','Medium','Negative'),
('Edit/Delete','Edit/delete pending advance request','Edit then delete a disposable pending request.','Edit persists; confirmed delete removes/cancels it.','High','Functional'),
('Authorization','Modify approved advance request','Try to edit/delete an approved request.','Modification is blocked or follows reversal policy.','High','Authorization'),
])

# Clearances
many('ESS - Clearances',[
('Grid','Verify clearances grid','Inspect Month, Year, No Dues, Status, Clearance Date, Created/Updated DateTime, and Action.','Clearance records and statuses display correctly.','High','Functional'),
('Add','Add clearance record','Click Add a row, complete the available fields, save, and reload.','Clearance record is created with correct month/year/status/date.','High','Functional'),
('Validation','Clearance required fields','Submit blank/invalid Month, Year, No Dues, Status, or Clearance Date values.','Validation prevents invalid clearance records.','High','Validation'),
('Validation','Duplicate clearance period','Create another clearance for the same month/year.','Duplicate is prevented or clearly warned according to policy.','Medium','Negative'),
('Edit/Delete','Edit/delete clearance test record','Edit then delete a disposable clearance record.','Edit persists; confirmed delete removes it.','Medium','Functional'),
('Authorization','Clearance approval/status permissions','Try to change No Dues/Status as a normal employee.','Only authorized roles can approve or finalize clearance status.','Critical','Authorization'),
('Search/Filter','Search/filter clearances','Filter by month, year, and status.','Only matching clearance records are shown.','Medium','Functional'),
])

# Loans
many('ESS - Loans Request',[
('Grid','Verify loans grid','Inspect Loan Type, Requested Amount, Interest Amount, Total Amount, Status, Created/Updated DateTime, and Action.','Loan requests and amounts/statuses display correctly.','High','Functional'),
('Add','Open Loan Request Details','Click Add and inspect Loan Setting, Yearly/Monthly Duration, Type of Loan, Requested/Interest/Total Amount, Reason, Upload Files, Save, and Back.','Correct add page opens; Back creates no request.','High','Functional'),
('Add','Create valid loan request','Select loan setting/type/duration, enter valid amounts/reason/files, save, and reload.','Loan request is created and appears in grid/approvals.','Critical','Functional'),
('Validation','Required loan fields','Submit with Loan Setting, durations, or amounts blank.','Required validation prevents submission.','High','Validation'),
('Duration','Yearly and monthly duration boundaries','Try 0, maximum, and combined durations such as 1 year + 12 months.','Duration validation/calculation follows loan policy without impossible combinations.','High','Validation'),
('Loan Type','Loan type options/spelling','Open Type of Loan dropdown.','Options include correctly spelled Personal, Home Finance, Car, and Educational loans as applicable.','Low','UI'),
('Calculation','Verify interest and total amount','Enter requested amount/interest and compare Total Amount.','Total equals requested amount plus interest, or is calculated by the configured loan setting.','Critical','Functional'),
('Validation','Loan amount boundaries','Try zero, negative, decimal, and above-eligibility amounts.','Only valid eligible amounts are accepted.','High','Validation'),
('Upload','Upload/download loan documents','Attach valid files, save, and download them.','Files are linked to the loan request and download correctly.','Medium','Functional'),
('Upload','Unsupported/oversized loan documents','Attach invalid files.','Files are rejected with clear messages.','Medium','Negative'),
('Edit/Delete','Edit/delete pending loan','Edit then delete a disposable pending loan request.','Edit persists; confirmed delete removes/cancels it.','High','Functional'),
('Authorization','Modify approved loan','Try to edit/delete an approved loan.','Modification is blocked or requires authorized reversal.','High','Authorization'),
])

# Notes and payslips
many('ESS - Employee Notes',[
('Grid','Verify notes grid/empty state','Inspect Date, Content, Documents, Created DateTime, and Action when empty and populated.','Empty state is clear; existing notes display correctly.','Medium','Functional'),
('Add','Open Employee Notes dialog','Click Add and inspect Date, Content, Documents, Created DateTime; cancel.','Correct dialog opens and Cancel creates no note.','Medium','Functional'),
('Add','Create note with content/document','Enter date/content, attach a valid document, save, and reload.','Note is created and document downloads correctly.','High','Functional'),
('Validation','Note date required','Submit without Date.','Required validation prevents saving.','High','Validation'),
('Validation','Long/special-character note content','Enter long text, line breaks, and harmless special characters.','Content saves/displays safely without layout breakage or script execution.','Medium','Security'),
('Edit/Delete','Edit/delete test note','Edit then delete a disposable note.','Edit persists; confirmed delete removes it.','Medium','Functional'),
('Privacy','Notes visibility','Check whether notes are private or visible to manager/HR according to policy.','Visibility matches policy and unauthorized users cannot access notes/documents.','High','Security'),
])
many('ESS - Pay Slips',[
('Grid','Verify pay slips grid','Inspect Year, Month, Salary, Generated Date, and Action.','Available pay slips display for the correct employee/periods.','High','Functional'),
('Filter','Filter pay slips by year/month','Apply year/month filters.','Only matching pay slips are shown and filters can be cleared.','Medium','Functional'),
('View/Download','View/download a pay slip','Use the available action for a generated pay slip.','Correct pay slip opens/downloads with employee, period, earnings, deductions, and net salary.','Critical','Functional'),
('Calculation','Verify pay slip salary calculation','Compare earnings, deductions, and net Salary.','Net salary calculates correctly and matches payroll records.','Critical','Functional'),
('Empty State','No pay slip for selected period','Filter to a period with no generated pay slip.','Clear empty state is shown without an error.','Medium','Negative'),
('Privacy','Pay slip data isolation','Attempt direct access to another employee’s pay slip.','Access is denied; salary data is not exposed.','Critical','Security'),
('Authorization','No employee pay-slip creation','Inspect page actions as employee.','Employee cannot create/edit/delete pay slips unless explicitly authorized.','High','Authorization'),
])

# Goals, attendance history/update, progress, performance, requests, announcements, training
many('ESS - Employee Goals',[
('Grid','Verify goals grid/empty state','Inspect Title, Frequency Duration, Weightage, StartDate, EndDate, Description, Status, and Action.','Assigned goals display correctly; empty state is clear when none exist.','High','Functional'),
('Filter','Filter goals by status/date','Apply status/date/text filters.','Only matching goals are shown.','Medium','Functional'),
('View','View goal details','Open an assigned goal if a view action is available.','Goal title, duration, weightage, dates, description, and status are correct.','Medium','Functional'),
('Authorization','Employee goal creation permissions','Inspect for Add/Edit/Delete actions.','Actions match employee permissions; unauthorized goal changes are blocked.','High','Authorization'),
('Weightage','Verify total goal weightage','Sum Weightage for active goals in a period.','Total weightage follows policy, normally 100% for the period.','High','Functional'),
('Dates','Goal date/status consistency','Compare StartDate, EndDate, and Status with current date.','Status accurately reflects upcoming/active/completed goals.','Medium','Functional'),
])
many('ESS - Attendance History',[
('Grid','Verify attendance history columns','Inspect Date, In Time, Out Time, Working Hours, Status, and Created DateTime.','Attendance history displays correct daily records.','High','Functional'),
('Filter','Filter attendance by date/status','Apply date/status filters for known records.','Only matching attendance records are shown.','High','Functional'),
('Calculation','Verify working hours','Compare In/Out times and Working Hours for normal, half-day, and overtime records.','Working hours calculate according to policy.','High','Functional'),
('Status','Verify attendance statuses','Review Present, Absent, Leave, Holiday, Weekend, and Half Day records.','Each date shows the correct status.','High','Functional'),
('Consistency','History matches dashboard/report','Compare a selected month across Attendance History, Dashboard, and Employee Attendance report.','Counts, dates, times, and statuses are consistent across pages.','Critical','Functional'),
('Empty State','No attendance in filtered period','Filter to a period with no records.','Clear empty state is shown.','Medium','Negative'),
('Authorization','Attendance history isolation','Attempt to access another employee’s history.','Only authorized attendance data is visible.','Critical','Security'),
])
many('ESS - Attendance Update Request',[
('Grid','Verify attendance update grid','Inspect Date, InTime, OutTime, Reason, Documents, Created DateTime, and Action.','Update requests display correctly.','High','Functional'),
('Add','Open Attendance Update Request dialog','Click Add and inspect Date, InTime, OutTime, Reason, Documents, Created DateTime; cancel.','Correct dialog opens and Cancel creates no request.','High','Functional'),
('Add','Create valid attendance update request','Select a past working date, valid In/Out times, reason/document, save, and reload.','Request is created and appears in grid/approvals.','Critical','Functional'),
('Validation','Attendance update date required','Submit without Date.','Required validation prevents submission.','High','Validation'),
('Validation','OutTime earlier than InTime','Enter OutTime before InTime and save.','Time-range validation prevents submission.','High','Validation'),
('Validation','Future attendance update date','Request an update for a future date.','Future-date request is rejected or handled according to policy with clear feedback.','Medium','Validation'),
('Validation','Duplicate attendance update request','Submit another request for the same date/time.','Duplicate pending request is prevented or warned.','Medium','Negative'),
('Documents','Upload/download supporting document','Attach valid evidence, save, and download it.','Document links to the request and downloads correctly.','Medium','Functional'),
('Edit/Delete','Edit/delete pending update request','Edit then delete a disposable pending request.','Edit persists; confirmed delete removes/cancels it.','High','Functional'),
('Approval Effect','Approved update changes attendance','Approve a test request through an authorized approver and recheck history/dashboard/report.','Attendance time/status/hours update consistently everywhere.','Critical','Functional'),
('Rejection Effect','Rejected update does not change attendance','Reject a test request and recheck attendance.','Original attendance remains unchanged and rejection status/reason is visible.','High','Functional'),
])
many('ESS - Employee Goals Progress',[
('Grid','Verify goals progress grid/empty state','Inspect Employee Goal, Title, Weightage, StartDate, EndDate, Status, Created/Updated DateTime, and Action.','Progress records display correctly; empty state is clear.','High','Functional'),
('Add','Add goal progress record','Click Add a row, complete available fields, save, and reload.','Progress record is created and linked to the correct goal.','High','Functional'),
('Validation','Progress required fields','Submit blank required progress fields.','Validation prevents saving.','High','Validation'),
('Validation','Progress weightage/date boundaries','Enter invalid weightage and EndDate before StartDate.','Invalid weightage/date values are rejected.','Medium','Validation'),
('Edit/Delete','Edit/delete progress test record','Edit then delete a disposable progress record.','Edit persists; confirmed delete removes it.','Medium','Functional'),
('Consistency','Progress reflects on goals/dashboard','Update progress and recheck Employee Goals and Dashboard My Goals.','Progress/status values are consistent across pages.','High','Functional'),
('Authorization','Progress update permissions','Try to update another employee’s goal progress.','Unauthorized progress changes are blocked.','Critical','Authorization'),
])
many('ESS - Employee Performance',[
('Grid','Verify performance grid columns','Inspect Employee Name, Department, Designation, Location, Total Working Days, Present, Absent, Late, Leave, Half Day, Early Out, Total/Short/Extra Hours, Attendance %, and Performance Rating.','Performance data displays with correct columns/values.','High','Functional'),
('Filter','Filter performance records','Filter by employee/department/designation/location where available.','Only matching authorized records are shown.','Medium','Functional'),
('Calculation','Verify attendance percentage','Recalculate Attendance % from present/working-day values according to policy.','Displayed percentage is correct and rounded consistently.','High','Functional'),
('Calculation','Verify total/short/extra hours','Compare attendance history with Total, Short, and Extra Hours.','Hour totals calculate correctly.','High','Functional'),
('Counts','Verify present/absent/late/leave counts','Compare counts with attendance history for the same period.','All attendance category counts match source data.','High','Functional'),
('Rating','Performance rating consistency','Compare rating with configured performance criteria.','Rating matches the employee’s metrics and rating scale.','Medium','Functional'),
('Authorization','Performance data isolation','Attempt to view other employees’ performance without permission.','Only authorized performance data is visible.','Critical','Security'),
('Empty State','No performance data','Filter to a period/employee with no data.','Clear empty state is shown.','Medium','Negative'),
])
many('ESS - Employee Goal Requests',[
('Grid','Verify goal requests grid/empty state','Inspect Title, Frequency Duration, Weightage, StartDate, EndDate, Description, Status, Created DateTime, and Action.','Goal requests display correctly; empty state is clear.','High','Functional'),
('Add','Open Goal Request dialog','Click Add and inspect Title, Frequency Duration, Weightage, StartDate, EndDate, Description, Status, Created DateTime; cancel.','Correct dialog opens and Cancel creates no request.','High','Functional'),
('Add','Create valid goal request','Enter title, frequency, weightage, valid dates/description, save, and reload.','Goal request is created with correct status and appears in grid/approvals.','Critical','Functional'),
('Validation','Required goal request fields','Submit with Title, Frequency Duration, Weightage, StartDate, or EndDate blank.','Required validation prevents submission.','High','Validation'),
('Validation','Goal request date range','Enter EndDate before StartDate.','Date-range validation prevents submission.','High','Validation'),
('Validation','Weightage boundaries','Enter zero, negative, decimal, and above-100 weightage.','Only weightage values allowed by policy are accepted.','High','Validation'),
('Edit/Delete','Edit/delete pending goal request','Edit then delete a disposable pending request.','Edit persists; confirmed delete removes/cancels it.','High','Functional'),
('Approval Effect','Approved goal request creates goal','Approve a test goal request and check Employee Goals.','Approved request becomes an assigned goal with matching details.','Critical','Functional'),
('Rejection Effect','Rejected goal request does not create goal','Reject a test request and check Employee Goals.','No goal is created and rejection status is visible.','High','Functional'),
])
many('ESS - Employee Announcement',[
('Grid','Verify announcements grid','Inspect Title, Category, Content, ExpiryDate, Status, Created DateTime, and Action.','Announcements display with correct category/content/expiry/status.','High','Functional'),
('Filter','Filter announcements','Filter by title/category/status/expiry date.','Only matching announcements are shown.','Medium','Functional'),
('View','View announcement content','Open a long announcement.','Full content is readable without truncation/layout breakage.','Medium','Functional'),
('Expiry','Expired announcement behaviour','Review an announcement past ExpiryDate.','Expired announcements are hidden or clearly marked expired according to policy.','Medium','Functional'),
('Consistency','Announcement count consistency','Compare announcements page, dashboard list, unread count, and notification badge.','Counts and latest announcements are consistent.','High','Functional'),
('Authorization','Announcement creation permissions','Inspect Add/Edit/Delete actions as employee.','Only authorized roles can create/edit/delete announcements.','High','Authorization'),
('Empty State','No announcements','Filter to a category/period with no announcements.','Clear empty state is shown.','Low','Negative'),
])
many('Trainings - My Training',[
('Grid','Verify My Training grid/empty state','Inspect Title, TrainerType, TrainerName, FromDate, ToDate, Status, and Action.','Assigned trainings display correctly; empty state is clear.','High','Functional'),
('Filter','Filter trainings','Filter by title, trainer, date, and status.','Only matching trainings are shown.','Medium','Functional'),
('View','View training details','Open an assigned training if view action is available.','Title, trainer, dates, status, and related details are correct.','Medium','Functional'),
('Dates','Training date/status consistency','Compare FromDate, ToDate, and Status with current date.','Status accurately reflects upcoming/ongoing/completed training.','Medium','Functional'),
('Authorization','Training assignment permissions','Inspect Add/Edit/Delete actions as employee.','Employee cannot create/edit/delete trainings unless authorized.','High','Authorization'),
('Empty State','No assigned training','Open My Training for a user with no assignments.','Clear empty state is shown without errors.','Low','Negative'),
])

# Common grid and NFR
many('Common Grid Behaviour',[
('Search','Grid search exact/partial/no-match','On a representative grid, search exact, partial, and non-existing values.','Exact/partial matches filter correctly; no-match state is clear; clearing restores records.','High','Functional'),
('Filters','Combined grid filters','Apply multiple column filters together, then clear them.','Results satisfy all filters; clearing restores the full authorized list.','High','Functional'),
('Filter Operators','And/filter operator behaviour','Use the And/filter-operator control where available with multiple conditions.','Operator logic produces correct results and selected conditions are understandable.','Medium','Functional'),
('Sorting','Sort ascending/descending','Sort text, date, and numeric columns both ways.','Sort order is correct for each data type and stable after reload if intended.','Medium','Functional'),
('Grouping','Drag column header to group','Drag a column header into the grouping area and remove grouping.','Records group by the selected column with correct counts; ungrouping restores the grid.','Medium','Functional'),
('Column Chooser','Column chooser persistence','Hide/show columns, reload, and reset if available.','Visibility changes apply correctly and persistence matches expected behaviour.','Low','UI'),
('Export','Export all data respects filters/permissions','Apply a filter, export, and compare file contents.','Export contains only filtered, authorized records with correct columns/formatting.','High','Functional'),
('Pagination/Scroll','Large grid pagination or scrolling','Open a grid with many records and navigate/scroll through all pages.','All records are reachable without duplication, omission, or severe lag.','Medium','Functional'),
('Row Actions','Row action icons/tooltips','Hover/inspect view/edit/delete/download icons on representative rows.','Icons have clear tooltips/labels and trigger the correct action.','Medium','Usability'),
('Empty Grid','Empty grid message','Open/filter a grid with no records.','A clear “No data”/empty message is shown instead of a blank unexplained grid.','Medium','Usability'),
('Loading','Grid loading state','Reload a large grid on a throttled connection.','Loading indicator appears and controls do not submit duplicate actions.','Low','Usability'),
('Date Filters','Grid date filter boundaries','Filter using start/end boundary dates.','Boundary-date records are included/excluded according to the stated filter logic.','Medium','Functional'),
])
many('Security, Usability & Compatibility',[
('Authorization','Direct URL access by role','Open every menu URL directly as employee and as an unauthorized role.','Each page enforces role permissions consistently with menu visibility.','Critical','Security'),
('Data Isolation','Employee data isolation','Change record IDs/employee codes in URLs/requests where safely testable.','User cannot view or modify another employee’s private data.','Critical','Security'),
('Input Security','XSS-safe text inputs','Enter harmless script-style text in profile/note/reason fields and view saved output.','Text is encoded/sanitized; no script executes.','Critical','Security'),
('File Upload','Malicious/renamed file upload','Upload renamed executable/script and double-extension files to upload fields.','Dangerous files are rejected and cannot be executed/downloaded as active content.','Critical','Security'),
('Session','Back button after logout','Log out and use browser Back/reload on protected pages.','Protected data is not shown from cache/session after logout.','Critical','Security'),
('Responsive','Mobile layout','Open dashboard, menus, grids, dialogs, and forms on a small mobile viewport.','Navigation and actions remain usable without overlapping text or inaccessible buttons.','High','Compatibility'),
('Responsive','Tablet/desktop layout','Open key pages on tablet and desktop widths.','Layout adapts correctly; grids/forms remain readable and aligned.','Medium','Compatibility'),
('Browser','Cross-browser smoke test','Run login/dashboard/ESS smoke tests in Chrome, Edge, Firefox, and Safari where available.','Core flows work consistently across supported browsers.','High','Compatibility'),
('Accessibility','Keyboard navigation','Navigate menus, dialogs, forms, and grids using keyboard only.','Focus order is logical, focus is visible, and all actions are keyboard reachable.','Medium','Accessibility'),
('Accessibility','Labels and error association','Inspect form labels, required markers, and validation messages with assistive technology.','Fields/errors are programmatically associated and understandable.','Medium','Accessibility'),
('Performance','Key page load performance','Measure login, dashboard, profile, and large ESS grids on a typical connection.','Pages load within agreed performance thresholds without timeouts.','Medium','Performance'),
('Error Handling','Server/network error feedback','Simulate a failed save/load in a test environment.','User sees a clear retryable error; no partial/corrupt record is created.','High','Negative'),
('Concurrency','Duplicate submit prevention','Double-click Save/Submit on representative forms.','Only one record/request is created and duplicate submissions are prevented.','High','Functional'),
('Audit','Created/updated timestamps','Create/edit test records and inspect Created/Updated DateTime.','Timestamps use the correct timezone and update only when records change.','Medium','Functional'),
('Localization','Date/time/number formats','Inspect dates, times, currency/amounts, and percentages across modules.','Formats are consistent with locale and unambiguous.','Low','Usability'),
('Spelling','Menu and label spelling review','Review all menu names, headings, dropdown options, and statuses.','Labels are correctly spelled and consistently capitalized.','Low','UI'),
])

inventory=[
['Header','Toggle menubar / HCMMAX logo','/','Accessible','Expand/collapse sidebar; logo opens Home.'],
['Header','Global Search','Header panel','Accessible','Search input, microphone, close.'],
['Header','Notifications','Header panel','Visible; not opened during exploration','Badge 26; opening may mark read.'],
['Header','Inbox','Header panel','Visible; not opened during exploration','Badge 3; opening may mark read.'],
['Header','Chat','Header drawer','Accessible','Contact search, presence, message input 0/250, Send.'],
['Header','Manuals','/OrganizationManuals/Documentformat','401 Unauthorized','Menu visible but page unauthorized for this account.'],
['Header','Letters','/employeeletters','401 Unauthorized','Menu visible but page unauthorized for this account.'],
['Header','Customize Theme Color','Header panel','Accessible','Multiple colour swatches; not changed.'],
['Header','BackgroundTasks','/BackgroundTasks','Accessible','No data empty state.'],
['Header','Edit Profile','/dashboard/employeeprofile','Accessible','Basic, Qualification, Documents, Experience, Appraisals, Assets.'],
['Header','Profile','/dashboard/profile','Accessible','Name, username, email, password, image upload/remove/update.'],
['Header','Change Password','/dashboard/changepassword','Accessible','Current/New/Confirm password.'],
['Header','Logout','/dashboard/logout','Visible; not clicked','Ends session.'],
['Home','Dashboards tab','/home','Accessible','Dashboard Listing > Main Dashboard.'],
['Home','Reports tab','/home','Accessible','Main Dashboard Report; Employee Attendance.'],
['Dashboard','Main Dashboard','/dashboard','Accessible','Profile, Check In, leaves, attendance chart, expenses, announcements, notes, goals.'],
['Attendance Management','Employee Attendance','/attendancereport/employeereport','Accessible','Month/year/employee filters; Download Pdf.'],
['Recruitment','Vacancy Interview','/vacancyapplicationinterview','Accessible','Add/view candidate interviews.'],
['Employee Self Service','Apply Leaves','/employeeleaves','Accessible','Leave grid and Leave Request Details dialog.'],
['Employee Self Service','Request Approvals','/approvals','Accessible','Search, Approve All, view/approve/reject.'],
['Employee Self Service','Add Expenses','/employeeexpenses','Accessible','Expense grid and add page.'],
['Employee Self Service','Advance Salary Request','/employeeadvancesalaries','Accessible','Advance request grid/dialog.'],
['Employee Self Service','Clearances','/employeeclearances','Accessible','Clearance grid with Add a row.'],
['Employee Self Service','Loans Request','/employeeloans','Accessible','Loan grid and add page.'],
['Employee Self Service','Employee Notes','/employeenotes','Accessible','Notes grid/dialog.'],
['Employee Self Service','Pay Slips','/employeepayslips','Accessible','Year/month/salary/generated date.'],
['Employee Self Service','Employee Goals','/goals','Accessible','Assigned goals grid.'],
['Employee Self Service','Attendance History','/employeeattendances','Accessible','Daily in/out/hours/status.'],
['Employee Self Service','Attendance Update Request','/employeeAttendanceRequests','Accessible','Update request grid/dialog.'],
['Employee Self Service','Employee Goals Progress','/employeegoalprogress','Accessible','Progress grid with Add a row.'],
['Employee Self Service','Employee Performance','/employeeperformance','Accessible','Attendance/performance metrics.'],
['Employee Self Service','Employee Goal Requests','/employeegoalrequests','Accessible','Goal request grid/dialog.'],
['Employee Self Service','Employee Announcement','/employeeannouncementcontents','Accessible','Announcement grid.'],
['Trainings','My Training','/mytrainings','Accessible','Assigned training grid.'],
]

defects=[
['DEF-01','Attendance Check In silently does nothing','Critical','Click Check In on dashboard; wait; reload.','Attendance marked with time/status or clear error.','Button remains Check In; no message/time; attendance not marked.','Reproduced in two runs.'],
['DEF-02','Profile Save duplicate-email error for unchanged email','High','Edit mobile/image and Save without changing own email.','Profile updates successfully.','“Email Address already exist in our records”; changes did not persist.','Later retest passed after email appeared modified with +77.'],
['DEF-03','Manuals menu visible but unauthorized','Medium','Click Manuals.','Manuals open or menu hidden for unauthorized role.','Redirects to 401 Unauthorized Access.','Menu/permission mismatch.'],
['DEF-04','Letters menu visible but unauthorized','Medium','Click Letters.','Letters open or menu hidden for unauthorized role.','Redirects to 401 Unauthorized Access.','Menu/permission mismatch.'],
['DEF-05','Approvals heading says “Dummy”','Medium','Open Request Approvals.','Heading should be Request Approvals.','Heading displays Dummy.','UI/content defect.'],
['DEF-06','Vacancy heading misspelled','Low','Open Vacancy Interview.','Heading: Vacancy Interview.','Heading: Vacancy Interveiw.','Spelling defect.'],
['DEF-07','Expense category misspelled','Low','Open Add Expenses category dropdown.','Correct category labels.','Option “ravel” appears.','Likely duplicate/misspelling of Travel.'],
['DEF-08','Loan type misspelled','Low','Open Loans Request type dropdown.','Personal Loan.','Personel Loan.','Spelling defect.'],
['DEF-09','Approval request type misspelled','Low','Open Request Approvals.','Separation.','Seperation.','Spelling defect.'],
['DEF-10','Broken profile-image preview','Medium','Open /dashboard/profile.','Valid profile image preview.','Broken-image icon observed.','Verify after image update and cache refresh.'],
['DEF-11','Forced reset then retry login inconsistency','High','Login with default/reset-required account; return to login and retry.','Consistent forced-reset or dashboard access according to policy.','First login redirected to Reset Password; retry opened dashboard without reset.','Security/policy consistency issue.'],
]

wb=Workbook()
ws=wb.active; ws.title='Summary'
navy='123C69'; teal='0E7C7B'; light='EAF2F8'; gold='C9A24D'; white='FFFFFF'
thin=Side(style='thin',color='D9E2EC'); border=Border(left=thin,right=thin,top=thin,bottom=thin)
def style_header(sheet,row,cols,fill=navy):
    for c in range(1,cols+1):
        cell=sheet.cell(row=row,column=c); cell.font=Font(name='Calibri',bold=True,color=white); cell.fill=PatternFill('solid',fgColor=fill); cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); cell.border=border

ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.orientation='portrait'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1
ws.merge_cells('A1:F1'); c=ws['A1']; c.value='Fulcrum Pakistan Drives — User Account Test Cases'; c.font=Font(name='Calibri',size=18,bold=True,color=navy); c.alignment=Alignment(vertical='center'); ws.row_dimensions[1].height=32
summary=[
('Application','HCMMAX — https://fulcrum.pakistandrives.com/'),
('Account explored','Employee user account F-Fulcrum-493'),
('Exploration date','16 December 2026 (Asia/Karachi)'),
('Exploration type','Read-only menu/page exploration; add/edit dialogs inspected and cancelled. Earlier attendance/profile actions were tested separately.'),
('Total test cases',len(cases)),
('Menus/pages inventoried',len(inventory)),
('Known defects/observations',len(defects)),
('How to use','Filter by Module/Menu, Priority, Type, or Status. Record Actual Result and update Status during execution. Use disposable test data for create/edit/delete/approval cases.'),
('Important gaps','Notifications/Inbox were not opened to avoid marking items read. Manuals/Letters returned 401. Logout was not clicked during exploration. Admin/HR-only functions outside this employee account are out of scope.'),
]
r=3
for k,v in summary:
    ws.cell(row=r,column=1,value=k).font=Font(name='Calibri',bold=True,color=navy)
    ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6)
    cell=ws.cell(row=r,column=2,value=v); cell.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=30 if len(str(v))>90 else 20
    r+=1
r+=1; ws.cell(row=r,column=1,value='Coverage by module').font=Font(name='Calibri',size=14,bold=True,color=navy); r+=1
start=r; ws.cell(row=r,column=1,value='Module/Menu'); ws.cell(row=r,column=2,value='Test cases'); style_header(ws,r,2,teal); r+=1
for module,count in Counter(c[1] for c in cases).items():
    ws.cell(row=r,column=1,value=module); ws.cell(row=r,column=2,value=count); r+=1
ws.column_dimensions['A'].width=38
for col in 'BCDEF': ws.column_dimensions[col].width=18
ws.sheet_properties.pageSetUpPr.fitToPage=True

# Test cases sheet
tc=wb.create_sheet('Test Cases')
headers=['Test Case ID','Module/Menu','Feature','Test Scenario','Preconditions','Test Steps','Expected Result','Priority','Type','Status','Actual Result','Remarks']
tc.append(headers); style_header(tc,1,len(headers)); tc.row_dimensions[1].height=34
for row in cases: tc.append(row)
widths=[16,30,24,42,34,52,52,12,16,16,30,28]
for i,w in enumerate(widths,1): tc.column_dimensions[get_column_letter(i)].width=w
tc.freeze_panes='A2'; tc.auto_filter.ref=f'A1:L{len(cases)+1}'
tc.sheet_properties.pageSetUpPr.fitToPage=True; tc.page_setup.orientation='landscape'; tc.page_setup.paperSize=tc.PAPERSIZE_A3; tc.page_setup.fitToWidth=1; tc.page_setup.fitToHeight=0
tc.print_title_rows='1:1'
for row in tc.iter_rows(min_row=2,max_row=len(cases)+1,max_col=12):
    tc.row_dimensions[row[0].row].height=58
    for cell in row:
        cell.font=Font(name='Calibri',size=10); cell.alignment=Alignment(vertical='top',wrap_text=True); cell.border=border
    pri=row[7].value
    fills={'Critical':'FCE8E9','High':'FFF1D6','Medium':'EAF2F8','Low':'EEF7EE'}
    row[7].fill=PatternFill('solid',fgColor=fills.get(pri,'FFFFFF')); row[7].alignment=Alignment(horizontal='center',vertical='top',wrap_text=True)
    row[0].font=Font(name='Calibri',size=10,bold=True,color=navy)
dv=DataValidation(type='list',formula1='"Not Executed,Pass,Fail,Blocked,Skipped"',allow_blank=True); tc.add_data_validation(dv); dv.add(f'J2:J{len(cases)+1}')

# Inventory
inv=wb.create_sheet('Menu Inventory')
inv.append(['Area','Menu/Page','URL/Location','Access Observed','Notes']); style_header(inv,1,5,teal); inv.row_dimensions[1].height=30
for row in inventory: inv.append(row)
for i,w in enumerate([28,38,44,34,72],1): inv.column_dimensions[get_column_letter(i)].width=w
inv.freeze_panes='A2'; inv.auto_filter.ref=f'A1:E{len(inventory)+1}'
inv.sheet_properties.pageSetUpPr.fitToPage=True; inv.page_setup.orientation='landscape'; inv.page_setup.fitToWidth=1; inv.page_setup.fitToHeight=0
for row in inv.iter_rows(min_row=2,max_row=len(inventory)+1,max_col=5):
    inv.row_dimensions[row[0].row].height=36
    for cell in row: cell.font=Font(name='Calibri',size=10); cell.alignment=Alignment(vertical='top',wrap_text=True); cell.border=border

# Defects
df=wb.create_sheet('Known Defects')
df.append(['Defect ID','Title','Severity','Steps to Reproduce','Expected Result','Actual Result','Notes']); style_header(df,1,7,'8B2635'); df.row_dimensions[1].height=32
for row in defects: df.append(row)
for i,w in enumerate([14,42,14,52,44,52,42],1): df.column_dimensions[get_column_letter(i)].width=w
df.freeze_panes='A2'; df.auto_filter.ref=f'A1:G{len(defects)+1}'
df.sheet_properties.pageSetUpPr.fitToPage=True; df.page_setup.orientation='landscape'; df.page_setup.paperSize=df.PAPERSIZE_A3; df.page_setup.fitToWidth=1; df.page_setup.fitToHeight=0
for row in df.iter_rows(min_row=2,max_row=len(defects)+1,max_col=7):
    df.row_dimensions[row[0].row].height=58
    for cell in row: cell.font=Font(name='Calibri',size=10); cell.alignment=Alignment(vertical='top',wrap_text=True); cell.border=border

for sheet in wb.worksheets:
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
wb.active=wb['Summary']
wb.save(OUT)
print(f'Created {OUT} with {len(cases)} test cases, {len(inventory)} inventory rows, {len(defects)} defects')
print(Counter(c[1] for c in cases))
