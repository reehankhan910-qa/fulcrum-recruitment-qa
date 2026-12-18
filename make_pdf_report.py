import json
from pathlib import Path
from collections import Counter
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak, KeepTogether
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

base = Path('/home/hatch/workspace/fulcrum-test-cases')
summary = json.loads((base/'execution-summary.json').read_text())
wb = load_workbook(base/'Fulcrum-Test-Execution-Report.xlsx', read_only=True)
ws = wb['Test Cases']
rows=[]
for r in ws.iter_rows(min_row=2, values_only=True):
    if r[0]: rows.append(r)
# columns: ID, Module, Feature, Scenario, Pre, Steps, Expected, Priority, Type, Status, Actual, Remarks
critical_high_fails=[r for r in rows if r[9]=='Fail' and r[7] in ('Critical','High')]
blocked=[r for r in rows if r[9]=='Blocked']

# Chart
chart=base/'results-chart.png'
labels=['Pass','Fail','Blocked']; vals=[summary['counts'].get(x,0) for x in labels]; cols=['#2E9E62','#D64545','#E8A33D']
fig,ax=plt.subplots(figsize=(6.2,3.4))
bars=ax.bar(labels,vals,color=cols,width=0.55)
ax.set_ylabel('Test cases'); ax.set_title('Fulcrum execution results (353 cases)'); ax.set_ylim(0,max(vals)*1.18)
for b,v in zip(bars,vals): ax.text(b.get_x()+b.get_width()/2,v+4,str(v),ha='center',fontweight='bold')
ax.spines[['top','right']].set_visible(False); plt.tight_layout(); plt.savefig(chart,dpi=200); plt.close()

out=base/'Fulcrum-Test-Report.pdf'
styles=getSampleStyleSheet()
styles.add(ParagraphStyle(name='CoverTitle',parent=styles['Title'],fontSize=26,leading=31,textColor=colors.HexColor('#123B4F'),alignment=TA_LEFT,spaceAfter=8))
styles.add(ParagraphStyle(name='Sub',parent=styles['Normal'],fontSize=12,leading=17,textColor=colors.HexColor('#405765')))
styles.add(ParagraphStyle(name='H',parent=styles['Heading1'],fontSize=16,leading=20,textColor=colors.HexColor('#123B4F'),spaceBefore=14,spaceAfter=7,keepWithNext=True))
styles.add(ParagraphStyle(name='H2',parent=styles['Heading2'],fontSize=12.5,leading=16,textColor=colors.HexColor('#0E7C7B'),spaceBefore=10,spaceAfter=5,keepWithNext=True))
styles.add(ParagraphStyle(name='Body2',parent=styles['Normal'],fontSize=10,leading=14.5,spaceAfter=6))
styles.add(ParagraphStyle(name='Small',parent=styles['Normal'],fontSize=8.3,leading=10.5))
styles.add(ParagraphStyle(name='Cell',parent=styles['Normal'],fontSize=8.2,leading=10.2))
styles.add(ParagraphStyle(name='CellH',parent=styles['Normal'],fontSize=8.4,leading=10.5,textColor=colors.white,fontName='Helvetica-Bold',alignment=TA_CENTER))

def P(text,style='Body2'): return Paragraph(str(text),styles[style])
def header_footer(canvas,doc):
    canvas.saveState(); canvas.setFillColor(colors.HexColor('#123B4F')); canvas.rect(0,A4[1]-14*mm,A4[0],14*mm,fill=1,stroke=0)
    canvas.setFillColor(colors.white); canvas.setFont('Helvetica-Bold',10); canvas.drawString(15*mm,A4[1]-9*mm,'Fulcrum User Account — Test Report')
    canvas.setFont('Helvetica',8); canvas.drawRightString(A4[0]-15*mm,A4[1]-9*mm,'16 Dec 2026 • Asia/Karachi')
    canvas.setFillColor(colors.HexColor('#607080')); canvas.drawString(15*mm,11*mm,'Account F-Fulcrum-493 • Personal/financial values masked in evidence')
    canvas.drawRightString(A4[0]-15*mm,11*mm,f'Page {doc.page}'); canvas.restoreState()

def styled_table(data,col_widths,header=True,repeat=1):
    t=Table(data,colWidths=col_widths,repeatRows=repeat if header else 0)
    style=[('GRID',(0,0),(-1,-1),0.4,colors.HexColor('#B7C9D6')),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),5),('RIGHTPADDING',(0,0),(-1,-1),5),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)]
    if header: style += [('BACKGROUND',(0,0),(-1,0),colors.HexColor('#0E7C7B')),('TEXTCOLOR',(0,0),(-1,0),colors.white)]
    t.setStyle(TableStyle(style)); return t

story=[]
story.append(Spacer(1,10*mm)); story.append(P('Fulcrum User Account<br/>Test Execution Report','CoverTitle'))
story.append(P('Application: https://fulcrum.pakistandrives.com/<br/>Account: F-Fulcrum-493 (employee role)<br/>Execution date: 16 December 2026 (Asia/Karachi)<br/>Scope: 353 test cases across authentication, navigation, dashboard, profile, attendance, recruitment, Employee Self Service, trainings, common grids, and security/usability/compatibility.','Sub'))
story.append(Spacer(1,7*mm)); story.append(Image(str(chart),width=145*mm,height=79*mm))
kpi=[[P('<b>Total</b>','CellH'),P('<b>Pass</b>','CellH'),P('<b>Fail</b>','CellH'),P('<b>Blocked</b>','CellH'),P('<b>Skipped</b>','CellH'),P('<b>Pass rate*</b>','CellH')],
[P('353','Cell'),P('186','Cell'),P('83','Cell'),P('84','Cell'),P('0','Cell'),P('69.1%','Cell')]]
story.append(styled_table(kpi,[25*mm,25*mm,25*mm,28*mm,25*mm,32*mm]))
story.append(P('*Pass rate calculated on Pass+Fail cases only (269). Pass rate across all 353 cases is 52.7%. Blocked cases were attempted or assessed but could not be completed safely or because prerequisites/master data were missing.','Small'))
story.append(P('Release recommendation','H'))
story.append(P('<b>Not ready for release</b> without fixing and retesting critical/high issues. The most serious findings are silent Check In failure, attendance report employee selector empty, Request Approvals assigned scope not being verifiable for approver F-Fulcrum-493, Goal Request auto-approval/self-approval, weak validation and file-upload controls, finalized-record edit/delete exposure, and Back-after-logout cached protected page.','Body2'))
story.append(P('Scope and method','H'))
story.append(P('Every menu available to the employee account was explored first, then 353 cases were executed one by one in batches. Disposable TEST records were used for create/edit/delete checks and cleaned up where the application allowed deletion. Real requests were not approved/rejected, real finalized records were not edited/deleted, candidate/employee contact and salary values were masked, and the password was not changed. Cases needing an approver/admin account, missing master data, assigned goals/trainings/appraisals/assets, another browser/viewport, or unsafe real-record action were marked Blocked with the reason in the workbook.','Body2'))
story.append(P('Key outcomes by area','H'))
bullets=[
'<b>Authentication/navigation:</b> valid/invalid login, logout, global search, theme, notifications/inbox mostly worked; Manuals/Letters are visible but return 401; forced-reset behaviour was inconsistent; chat contact search did not filter.',
'<b>Dashboard/attendance:</b> leave/expense summaries and payslip generation worked, but Check In silently does nothing and today’s attendance is absent; Calculate Hours accepts reversed dates; announcement counts are inconsistent.',
'<b>Profile:</b> Edit Profile photo/mobile 123456/ID card worked; header Profile update shows blank dialog and does not persist; invalid CNIC/mobile/email/file handling and Religion/City/Gender controls are defective.',
'<b>ESS workflows:</b> leave, expense, advance, attendance-update and note CRUD largely worked for pending TEST records, but validation/file-upload controls are weak and finalized records expose edit/delete controls.',
'<b>Blocked modules:</b> Attendance report, Vacancy Interview, Clearances, Employee Goals/Progress, Performance and My Training lack selectable data, columns, Add controls, master data, or assigned records for this account.',
'<b>Grid/NFR:</b> column filters, grouping, tooltips and empty states partly work; global grid Search, some sorting/date filters, export-filter behaviour, accessibility, error feedback, timestamps/formats and spelling need fixes.',
]
for b in bullets: story.append(P('• '+b,'Body2'))
story.append(P('Module-wise results','H'))
data=[[P('<b>Module/Menu</b>','CellH'),P('<b>Total</b>','CellH'),P('<b>Pass</b>','CellH'),P('<b>Fail</b>','CellH'),P('<b>Blocked</b>','CellH')]]
for module,s in summary['modules'].items():
    data.append([P(module,'Cell'),P(s.get('Total',0),'Cell'),P(s.get('Pass',0),'Cell'),P(s.get('Fail',0),'Cell'),P(s.get('Blocked',0),'Cell')])
story.append(styled_table(data,[88*mm,20*mm,20*mm,20*mm,24*mm]))
story.append(P('Priority view','H'))
story.append(P(f"Failed cases by priority: Critical {summary['priority_fail'].get('Critical',0)}, High {summary['priority_fail'].get('High',0)}, Medium {summary['priority_fail'].get('Medium',0)}, Low {summary['priority_fail'].get('Low',0)}. Blocked cases by priority: Critical {summary['priority_blocked'].get('Critical',0)}, High {summary['priority_blocked'].get('High',0)}, Medium {summary['priority_blocked'].get('Medium',0)}, Low {summary['priority_blocked'].get('Low',0)}. Critical/High blocked cases should be retested first once prerequisites are available.",'Body2'))
story.append(PageBreak())
story.append(P('Critical and High priority failures','H'))
story.append(P('The workbook contains the full Actual Result evidence for every case. The table below lists Critical/High priority failures for triage.','Body2'))
data=[[P('<b>ID</b>','CellH'),P('<b>Priority</b>','CellH'),P('<b>Scenario</b>','CellH'),P('<b>Actual result</b>','CellH')]]
for r in critical_high_fails:
    data.append([P(r[0],'Cell'),P(r[7],'Cell'),P(f"<b>{r[1]}</b><br/>{r[3]}",'Cell'),P(r[10],'Cell')])
story.append(styled_table(data,[27*mm,18*mm,52*mm,75*mm]))
story.append(PageBreak())
story.append(P('Blocked coverage and retest prerequisites','H'))
story.append(P('84 cases are Blocked. Main prerequisite groups are: approver/admin or second employee account for approval, rejection, data-isolation and cross-user checks; Goal Category and other master data; assigned goals, trainings, appraisals, assets, performance and clearance records; selectable employee in Attendance report; Add/columns in Vacancy Interview and Clearances; payroll periods beyond the single available period; mobile/tablet viewport and additional browsers; agreed performance threshold; and safe disposable records for duplicate-submit, Approve All, password-change and clearance creation.','Body2'))
# Blocked by module table
bm=Counter(r[1] for r in blocked)
data=[[P('<b>Module with blocked cases</b>','CellH'),P('<b>Blocked</b>','CellH')]]
for module,n in bm.most_common(): data.append([P(module,'Cell'),P(n,'Cell')])
story.append(styled_table(data,[132*mm,30*mm]))
story.append(P('Cleanup and remaining TEST records','H'))
story.append(P('Most TEST records were deleted and verified absent, including TEST leaves, expenses, advance, attendance-update request, qualification/document/experience records, and assigned TEST goal. Two records remain because the application provides no working delete path: <b>Approved “TEST Goal Request - please ignore”</b> and an <b>XSS TEST note with document</b> whose delete was confirmed but did not persist. The account ends signed in; mobile remains dummy 123456 and Edit Profile shows the dummy profile image from the earlier authorized profile test. Password was not changed.','Body2'))
story.append(P('Recommended fix and retest order','H'))
recs=[
'Fix Check In, attendance history/report employee selection, Manned Hours and dashboard attendance consistency; retest attendance end-to-end.',
'Fix authorization/data isolation: Request Approvals visibility, Manuals/Letters menu permissions, finalized-record locking, Goal Request approval workflow, and Back-after-logout cache behaviour.',
'Add server-side validation for dates, amounts, CNIC/mobile/email, CGPA/weightage/duration, URLs and duplicate/active rules; make error messages clear and field-specific.',
'Enforce file type/size/content validation for every upload and verify download content/permissions.',
'Repair global grid Search, sorting/date filters, export-filter behaviour, column-chooser persistence and dashboard count/widget refresh.',
'Provide missing master/seed data and role accounts, then retest all 84 Blocked cases, starting with Critical/High.',
'Correct spelling/terminology, date/timezone/number formats, accessibility labels/focus and responsive/cross-browser behaviour.',
]
for i,rec in enumerate(recs,1): story.append(P(f'{i}. {rec}','Body2'))
story.append(P('Deliverables','H'))
story.append(P('1. <b>Fulcrum-Test-Execution-Report.xlsx</b> — all 353 cases with Status, Actual Result and Remarks; Execution Summary, Menu Inventory and Known Defects sheets.<br/>2. <b>Fulcrum-Test-Report.pdf</b> — this summary report.','Body2'))

doc=SimpleDocTemplate(str(out),pagesize=A4,leftMargin=15*mm,rightMargin=15*mm,topMargin=19*mm,bottomMargin=15*mm,title='Fulcrum User Account Test Report',author='Muse')
doc.build(story,onFirstPage=header_footer,onLaterPages=header_footer)
print('saved',out,'critical_high_fails',len(critical_high_fails),'blocked',len(blocked))
