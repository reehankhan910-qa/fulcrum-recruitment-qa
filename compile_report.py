import json
from collections import Counter, defaultdict
from pathlib import Path
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

base = Path('/home/hatch/workspace/fulcrum-test-cases')
src = base / 'Fulcrum-User-Account-Test-Cases.xlsx'
out_xlsx = base / 'Fulcrum-Test-Execution-Report.xlsx'
results = json.loads((base / 'execution-results.json').read_text(encoding='utf-8'))
wb = load_workbook(src)
ws = wb['Test Cases']
headers = [c.value for c in ws[1]]
idx = {h: i+1 for i, h in enumerate(headers)}
rows = []
status_fill = {
    'Pass': PatternFill('solid', fgColor='C6EFCE'),
    'Fail': PatternFill('solid', fgColor='FFC7CE'),
    'Blocked': PatternFill('solid', fgColor='FFEB9C'),
    'Skipped': PatternFill('solid', fgColor='D9D9D9'),
}
status_font = {
    'Pass': Font(color='006100', bold=True),
    'Fail': Font(color='9C0006', bold=True),
    'Blocked': Font(color='9C5700', bold=True),
    'Skipped': Font(color='404040', bold=True),
}
for row in range(2, ws.max_row + 1):
    tc_id = ws.cell(row, idx['Test Case ID']).value
    if not tc_id:
        continue
    res = results[tc_id]
    ws.cell(row, idx['Status']).value = res['status']
    ws.cell(row, idx['Status']).fill = status_fill[res['status']]
    ws.cell(row, idx['Status']).font = status_font[res['status']]
    ws.cell(row, idx['Status']).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row, idx['Actual Result']).value = res['actual']
    ws.cell(row, idx['Actual Result']).alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(row, idx['Remarks']).value = 'Executed 16 Dec 2026 (Asia/Karachi).' if res['status'] != 'Blocked' else 'Blocked during execution 16 Dec 2026; see Actual Result for prerequisite/safety reason.'
    ws.cell(row, idx['Remarks']).alignment = Alignment(wrap_text=True, vertical='top')
    rows.append({
        'id': tc_id,
        'module': ws.cell(row, idx['Module/Menu']).value,
        'feature': ws.cell(row, idx['Feature']).value,
        'scenario': ws.cell(row, idx['Test Scenario']).value,
        'priority': ws.cell(row, idx['Priority']).value,
        'type': ws.cell(row, idx['Type']).value,
        'status': res['status'],
        'actual': res['actual'],
    })
ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
ws.freeze_panes = 'A2'

total = len(rows)
counts = Counter(r['status'] for r in rows)
executed = counts['Pass'] + counts['Fail']
pass_rate_executed = counts['Pass'] / executed * 100 if executed else 0
pass_rate_total = counts['Pass'] / total * 100

module_stats = defaultdict(Counter)
for r in rows:
    module_stats[r['module']][r['status']] += 1
    module_stats[r['module']]['Total'] += 1
priority_fail = Counter(r['priority'] for r in rows if r['status'] == 'Fail')
priority_blocked = Counter(r['priority'] for r in rows if r['status'] == 'Blocked')

# Execution Summary sheet
if 'Execution Summary' in wb.sheetnames:
    del wb['Execution Summary']
es = wb.create_sheet('Execution Summary', 1)
thin = Side(style='thin', color='B7C9D6')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
title_font = Font(name='Calibri', size=16, bold=True, color='FFFFFF')
head_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
head_fill = PatternFill('solid', fgColor='0E7C7B')
title_fill = PatternFill('solid', fgColor='123B4F')
es.merge_cells('A1:G1')
c = es['A1']; c.value = 'Fulcrum User Account — Test Execution Summary'; c.font = title_font; c.fill = title_fill; c.alignment = Alignment(horizontal='left', vertical='center')
es.row_dimensions[1].height = 28
info = [
    ('Application', 'https://fulcrum.pakistandrives.com/'),
    ('Account', 'F-Fulcrum-493 (employee role)'),
    ('Execution date', '16 December 2026 (Asia/Karachi)'),
    ('Total test cases', total),
    ('Pass', counts['Pass']),
    ('Fail', counts['Fail']),
    ('Blocked', counts['Blocked']),
    ('Skipped', counts.get('Skipped', 0)),
    ('Pass rate (Pass+Fail only)', f'{pass_rate_executed:.1f}%'),
    ('Pass rate (all cases)', f'{pass_rate_total:.1f}%'),
    ('Recommendation', 'Not ready for release without fixing critical attendance, approval-scope confirmation, approval, validation, and file-upload defects; retest blocked areas with required master data and approver/admin accounts.'),
]
r0 = 3
for i, (k, v) in enumerate(info):
    es.cell(r0+i, 1).value = k
    es.cell(r0+i, 1).font = Font(bold=True)
    es.merge_cells(start_row=r0+i, start_column=2, end_row=r0+i, end_column=7)
    cell = es.cell(r0+i, 2); cell.value = v; cell.alignment = Alignment(wrap_text=True, vertical='top')
    es.row_dimensions[r0+i].height = 30 if k == 'Recommendation' else 18
start = r0 + len(info) + 2
es.cell(start, 1).value = 'Module-wise results'
es.cell(start, 1).font = Font(size=13, bold=True, color='123B4F')
headers2 = ['Module/Menu', 'Total', 'Pass', 'Fail', 'Blocked', 'Skipped', 'Pass % of executed']
for j, h in enumerate(headers2, 1):
    cell = es.cell(start+1, j); cell.value = h; cell.font = head_font; cell.fill = head_fill; cell.border = border; cell.alignment = Alignment(horizontal='center', wrap_text=True)
row = start + 2
for module in sorted(module_stats):
    s = module_stats[module]
    vals = [module, s['Total'], s['Pass'], s['Fail'], s['Blocked'], s['Skipped'], f"{(s['Pass']/(s['Pass']+s['Fail'])*100 if s['Pass']+s['Fail'] else 0):.0f}%"]
    for j, v in enumerate(vals, 1):
        cell = es.cell(row, j); cell.value = v; cell.border = border; cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='left' if j == 1 else 'center')
    row += 1
widths = [46, 10, 10, 10, 12, 10, 18]
for i, w in enumerate(widths, 1):
    es.column_dimensions[get_column_letter(i)].width = w
es.sheet_properties.pageSetUpPr.fitToPage = True
es.page_setup.orientation = 'landscape'; es.page_setup.fitToWidth = 1; es.page_setup.fitToHeight = 0
es.print_title_rows = '1:1'

# Append consolidated defects to Known Defects
kd = wb['Known Defects']
existing_titles = {str(kd.cell(r, 2).value).strip().lower() for r in range(2, kd.max_row+1) if kd.cell(r, 2).value}
defects = [
    ('DEF-012','Grid Search does not filter across modules','High','Search exact/no-match terms in Qualification, Documents, Experience, Leaves, Expenses, Advance, Loan, Notes, Attendance, Announcements, Approvals.','Only matching rows or No data.','Rows remain visible; column filters often work but global grid Search does not.','Cross-module defect; see TC-GRID-001 and module search cases.'),
    ('DEF-013','Header Profile update blank dialog/non-persistence','High','Change name/email/image on /dashboard/profile and Update; reload.','Success message and persisted values.','Blank dialog; original values return after reload.','Edit Profile photo save works, header Profile does not.'),
    ('DEF-014','Weak validation accepts invalid business data','High','Enter short CNIC, invalid mobile, CGPA/weightage 999, reversed dates, negative amounts, future expense, invalid URL.','Clear validation and no save.','Several invalid values save or silently convert/revert with success.','Affects profile, qualification, experience, expenses, advance, loan, goal requests, attendance update.'),
    ('DEF-015','Unsupported/oversized uploads accepted','High','Upload TXT or ~9 MB PNG as document/receipt/attachment.','Reject with type/size message.','Accepted/saved in Documents, Leaves, Expenses, Advance, Attendance Update; Loan form attaches without message.','Security and storage risk.'),
    ('DEF-016','Attendance report employee selector empty','Critical','Open Employee Attendance, select employee, Fetch Report.','Own employee selectable and report/PDF generated.','Employee required but selector shows No data, including own code.','Blocks report table, statuses, hours, PDF.'),
    ('DEF-017','Vacancy Interview/Clearances/Performance/Training empty shells','High','Open each menu as employee.','Columns, records or clear empty state and permitted actions.','Search/No data with missing Add/columns in several modules.','Blocks CRUD/workflow verification.'),
    ('DEF-018','Goal Category master data empty','High','Open Employee Goals > Add.','Category options available.','Required Category dropdown has no options; goal creation blocked.','Also blocks Goals Progress.'),
    ('DEF-019','Goal Request auto-approval/self-approval','Critical','Create TEST Goal Request.','Pending until approver acts.','Immediately Approved; no edit/delete; assigned goal created.','Approval workflow bypass.'),
    ('DEF-020','Request Approvals assigned scope not verifiable','Critical (unconfirmed)','Open Request Approvals as approver F-Fulcrum-493 and inspect scope indicators.','Only requests assigned to the logged-in approver are visible/actionable, with clear scope.','Other employees requests are visible, but page has no Approver field or assigned-to-me indicator; user confirmed 493 is an approver, so scope must be confirmed before calling this a data-isolation failure.','TC-NFR-002 corrected Fail -> Blocked on 16 Dec 2026; evidence masked.'),
    ('DEF-021','Finalized records expose edit/delete controls','High','Inspect Approved/Rejected expenses, advances, rejected leaves.','Finalized records locked per policy.','Edit/remove controls remain visible on several finalized records.','Controls inspected only; real records not modified.'),
    ('DEF-022','Dashboard counts/widgets stale or inconsistent','Medium','Create TEST note/goal; compare dashboard, inbox, toasts.','Counts/widgets update consistently.','Unread announcements 0 vs inbox/toast 2; Notes/My Goals stale.','See TC-DASH-014, TC-DASH-017, TC-ANN-005.'),
    ('DEF-023','Back after logout shows cached protected page','High','Logout, press Back, then reload.','Login/Unauthorized without protected data.','Cached Advance Salary page redisplayed; reload then Unauthorized.','Session/cache control issue.'),
    ('DEF-024','Silent failures and blank dialogs','High','Check In; invalid profile/file saves; delete TEST note.','Clear success/error feedback.','No message, blank dialog, or success despite no persistence.','Affects trust and auditability.'),
    ('DEF-025','Date/timezone and format inconsistency','Medium','Create note; inspect grids/timestamps/amounts.','Consistent PKT dates and formats.','Note date shifts back one day; mixed date/number formats; 1.005 parsed as 1,005.00.','See TC-NFR-014/015.'),
    ('DEF-026','Accessibility labels/focus weak','Medium','Keyboard-tab through pages; inspect icon links/errors.','Visible focus, labels, associated errors.','Focus indicator unclear; icon links unlabeled; blank/generic errors.','See TC-NFR-009/010.'),
]
next_id = kd.max_row + 1
for d in defects:
    if d[1].lower() in existing_titles:
        continue
    for j, v in enumerate(d, 1):
        cell = kd.cell(next_id, j); cell.value = v; cell.alignment = Alignment(wrap_text=True, vertical='top')
    kd.row_dimensions[next_id].height = 54
    next_id += 1
kd.auto_filter.ref = f"A1:G{kd.max_row}"; kd.freeze_panes = 'A2'

# Summary sheet note at top area append below existing content
summ = wb['Summary']
append_row = summ.max_row + 2
summ.cell(append_row, 1).value = 'Execution completed 16 Dec 2026'
summ.cell(append_row, 1).font = Font(size=13, bold=True, color='123B4F')
for i, text in enumerate([
    f"Total {total}: Pass {counts['Pass']}, Fail {counts['Fail']}, Blocked {counts['Blocked']}, Skipped {counts.get('Skipped',0)}.",
    f"Pass rate among Pass+Fail: {pass_rate_executed:.1f}%. See Execution Summary sheet and PDF test report.",
    'Remaining TEST records: Approved “TEST Goal Request - please ignore” and an XSS TEST note with document, because delete did not persist/no delete control.',
]):
    summ.merge_cells(start_row=append_row+1+i, start_column=1, end_row=append_row+1+i, end_column=6)
    c = summ.cell(append_row+1+i, 1); c.value = text; c.alignment = Alignment(wrap_text=True, vertical='top')
    summ.row_dimensions[append_row+1+i].height = 28

wb.active = wb['Execution Summary']
wb.save(out_xlsx)

summary = {
    'total': total, 'counts': dict(counts), 'executed_pass_fail': executed,
    'pass_rate_executed': round(pass_rate_executed, 1), 'pass_rate_total': round(pass_rate_total, 1),
    'priority_fail': dict(priority_fail), 'priority_blocked': dict(priority_blocked),
    'modules': {m: dict(module_stats[m]) for m in sorted(module_stats)},
}
(base / 'execution-summary.json').write_text(json.dumps(summary, indent=2), encoding='utf-8')
print(json.dumps(summary, indent=2))
print('saved', out_xlsx)
