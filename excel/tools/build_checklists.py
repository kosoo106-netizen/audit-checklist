# -*- coding: utf-8 -*-
"""Build 4 audit checklist workbooks (TEM, LCP, LIP, SIM Checker), (checklist only)."""
import math, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.pagebreak import Break

OUT = sys.argv[1] if __name__ == "__main__" else None
LOGO = sys.argv[2] if __name__ == "__main__" else None

FONT = "Times New Roman"
KFONT = "맑은 고딕"
BEIGE = PatternFill("solid", fgColor="EEECE1")
INPUT = PatternFill("solid", fgColor="FFF2CC")
AUTO = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="000000")
med = Side(style="medium", color="000000")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
TOPLEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)


def f(size=10, bold=False, name=FONT, **kw):
    return Font(name=name, size=size, bold=bold, **kw)


def box(ws, rng, value=None, font=None, fill=None, align=LEFT, border=True):
    """Merge range, write anchor, style every cell."""
    cells = ws[rng]
    if not isinstance(cells, tuple):
        cells = ((cells,),)
    elif not isinstance(cells[0], tuple):
        cells = (cells,)
    if ":" in rng and rng.split(":")[0] != rng.split(":")[1]:
        ws.merge_cells(rng)
    first = cells[0][0]
    if value is not None:
        first.value = value
    for row in cells:
        for c in row:
            if border:
                c.border = B
            if fill:
                c.fill = fill
            if font:
                c.font = font
            c.alignment = align
    return first


def lines(text, width):
    if not text:
        return 1
    n = 0
    for part in str(text).split("\n"):
        n += max(1, math.ceil(len(part) / width))
    return n


def page_setup(ws, header, footer_left, rev, landscape=False):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = 0.75
    ws.page_margins.bottom = 0.75
    if header:
        ws.oddHeader.center.text = header
        ws.oddHeader.center.font = "Times New Roman,Bold"
        ws.oddHeader.center.size = 12
    ws.oddFooter.left.text = footer_left
    ws.oddFooter.left.size = 8
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.size = 8
    ws.oddFooter.right.text = rev
    ws.oddFooter.right.size = 8


CL_FOOT = "Date of Issue: 30 DEC 2025  /  Date of Revision: 20 JUN 2026"
QAR_FOOT = "Date of Issue: 05 FEB 2018  /  Date of Revision: 20 JUN 2026"

# ---------------------------------------------------------------- data
LCP = dict(
    code="OQ-YY-03-XX", title="LINE CHECKER AUDIT CHECKLIST", area="Line Checker (LCP)",
    fields=[("DATE", "AUDITOR"), ("FLT NO.", "AUDITEE\n(LCP)")], auditee="AUDITEE\n(LCP)",
    sections=[
        ("Preparation", [
            ("1.1", "Review examinee's record for history and progress", "FCTTG 8.3", ""),
            ("1.2", "Discuss essential and necessary (useful) items with examinee", "LCPM 4.4", ""),
            ("1.3", "Preflight briefing time properly allocated (for each item)", "FOM 6.1.12", "ISM FLT 3.11.23"),
            ("1.4", "LCP and examinee briefing time properly (-60mins)", "FOM 2.1.17.2", "ISM FLT 3.11.23"),
            ("1.5", "Request examinee's feedback in a relaxed setting", "FOTM 1.2.4.4\nFCTTG 1.2.7.4", "ISM FLT 3.11.23"),
            ("1.6", "Total briefing time was reasonable", "LCPM 4.5.2\nLCPM 7.2.3", "ISM FLT 3.11.23"),
        ]),
        ("Conduct of Evaluating(during flight)", [
            ("2.1", "Allows examinee to make operational decision without interference", "FCTTG 8.2.1", "ISM FLT 1.3.8"),
            ("2.2", "Corrects errors at an appropriate time and in constructive way", "FCTTG 8.2.1", ""),
            ("2.3", "Refrain from unnecessary intervention unless safety in an issue", "LCPM Chap.6", "ISM FLT 2.1.2"),
            ("2.4", "Communicates in a calm but positive manner", "LCPM 2.1.4", ""),
            ("2.5", "PF and PM roles clearly stated for evaluation", "FOM 2.1.6", "ISM FLT 3.11.18"),
            ("2.6", "Establish professional cockpit atmosphere", "FOM 2.2.2", ""),
            ("2.7", "Evaluates in planning and decision making (if necessary)", "FOM 3.6.1", ""),
            ("2.8", "Cockpit preparation, flow patterns and checklist usage", "FOM 2.1.5.2", ""),
        ]),
        ("Management(General)", [
            ("3.1", "Ensures examinee gets adequate exposure to PF/PM duties", "LCPM 4.2.2", "ISM FLT 3.11.28"),
            ("3.2", "Evaluating proper and practical allocation of duties", "LCPM 4.2.3.4", ""),
            ("3.3", "Conducts evaluating with calm and positive attitude", "LCPM 2.1.4", ""),
            ("3.4", "Evaluating Risk Management", "LCPM 4.5 CHART", ""),
            ("3.5", "Evaluating Energy Management", "LCPM 4.5 CHART", ""),
        ]),
        ("Operational Knowledge (LCP)", [
            ("4.1", "Evaluates based on the policy and SOP as set out in the FOM/POM", "LCPM 4.5 CHART", "ISM FLT 1.7.1\nISM FLT 2.1.20"),
            ("4.2", "Evaluates based on new or revised policy and procedure", "LCPM 4.5 CHART", ""),
            ("4.3", "Evaluating of limitations, performance, PQS procedures, etc.", "LCPM 4.5 CHART", ""),
            ("4.4", "Evaluating of general aviation rules", "LCPM 4.5 CHART", ""),
        ]),
        ("Debriefing", [
            ("5.1", "Comments are appropriate and respectful", "LCPM 2.1.4", ""),
            ("5.2", "Examinee understanding of unsatisfactory items is verified", "FCTTG 9.4.2.7", ""),
            ("5.3", "Debriefing and evaluations are fair and objective", "FCTTG 9.4.2.7", ""),
            ("5.4", "Encourages examinee to ask question", "FCTTG 1.2.7.3", "ISM FLT 2.1.27"),
            ("5.5", "Allocate proper time for deficiencies correction", "LCPM 6.3", ""),
            ("5.6", "Emphasize important items", "LCPM 2.10", ""),
            ("5.7", "Confirms examinee's agreement with results", "LCPM 7.2.3", "ISM FLT 2.1.27"),
            ("5.8", "Others (Auditor's option)", "", "ISM FLT 2.1.27"),
        ]),
        ("Language", [
            ("6.1", "Ability to Communicate with foreign crews", "LCPM 7.2.3", "ISM FLT 1.7.2"),
            ("6.2", "Comprehends English language manuals", "", "ISM FLT 1.7.2"),
            ("6.3", "Others (Auditor's option)", "", ""),
        ]),
    ],
    spi=True,
)

LIP = dict(
    code="OQ-YY-04-XX", title="LINE INSTRUCTOR AUDIT CHECKLIST", area="Line Instructor (LIP)",
    fields=[("DATE", "AUDITOR"), ("FLT NO.", "AUDITEE\n(LIP)")], auditee="AUDITEE\n(LIP)",
    sections=[
        ("Training Preparation", [
            ("1.1", "Review trainee's record for history and progress", "FCTTG 8.3", "ISM FLT 2.1.20"),
            ("1.2", "Formulate training details to match trainee's previous progress", "", "ISM FLT 2.1.19"),
            ("1.3", "Positively encourage discussion and questions", "", "ISM FLT 2.1.27"),
            ("1.4", "Discuss essential and necessary (useful) items with trainee", "LCPM 4.4", ""),
            ("1.5", "Preflight briefing time properly allocated (for each item)", "", "ISM FLT 3.11.23"),
            ("1.6", "LIP and trainee report time properly (-30mins)", "", "ISM FLT 3.11.23"),
            ("1.7", "Discuss common errors", "", "ISM FLT 2.1.27"),
            ("1.8", "Request trainee's feedback in a relaxed setting", "", "ISM FLT 3.11.23"),
            ("1.9", "Total briefing time was reasonable", "", "ISM FLT 3.11.23"),
        ]),
        ("Conduct of Instructing(during flight)", [
            ("2.1", "Allows trainee to make operational decision without interference", "FCTTG 8.2.1", "ISM FLT 1.3.8"),
            ("2.2", "Corrects errors at an appropriate time and in constructive way", "FCTTG 8.2.1", ""),
            ("2.3", "Refrain from unnecessary intervention unless safety in an issue", "LCPM Chap.6", "ISM FLT 2.1"),
            ("2.4", "Communicates in a calm but positive manner", "LCPM 2.1.4", "ISM FLT 2.1.27"),
            ("2.5", "Proper explanation based on clear evidence for best practice (BP)", "", "ISM FLT 2.1.1 B"),
            ("2.6", "PF and PF roles clearly stated for OE", "FOM 2.1.6", "ISM FLT 3.11.18"),
            ("2.7", "Control intervention clearly explained for OE", "LCPM Chap.6", ""),
            ("2.8", "Establish professional cockpit atmosphere", "FOM 2.2.2", ""),
            ("2.9", "Helps in planning and decision making (if necessary)", "FOM 3.6.1", ""),
            ("2.10", "Cockpit preparation, flow patterns and checklist usage", "FOM 2.1.5.2", ""),
        ]),
        ("Training Management(General)", [
            ("3.1", "Ensures trainee gets adequate exposure to PF/PM duties", "LCPM 4.2.2", "ISM FLT 3.11.28"),
            ("3.2", "Proper and practical allocation of duties", "LCPM 4.2.3.4", ""),
            ("3.3", "Considers the skill level of trainee in the conduct of instruction", "LCPM 2.1.4", ""),
            ("3.4", "Conducts OE training with calm and positive attitude", "LCPM 2.1.4", ""),
            ("3.5", "Positively motivates and encourages trainee", "LCPM 2.1.4", ""),
            ("3.6", "Explains Risk Management", "LCPM 4.5 CHART", ""),
            ("3.7", "Explains Energy Management", "LCPM 4.5 CHART", ""),
        ]),
        ("Operational Knowledge(LIP)", [
            ("4.1", "Teaches the policy and SOP as set out in the FOM/POM", "FOTM 3.1.1.4", ""),
            ("4.2", "Understands new or revised policy and procedure", "FOTM 3.1.1.4", ""),
            ("4.3", "Knowledge of limitations, performance, PQS procedures, etc.", "FOTM 2.8.3", ""),
            ("4.4", "Knowledge of general aviation rules", "FOTM 3.1.1.4", ""),
        ]),
        ("Debriefing", [
            ("5.1", "Comments are appropriate and respectful", "LCPM 2.1.4", ""),
            ("5.2", "Trainee understanding of unsatisfactory items is verified", "FCTTG 9.4.2.7", ""),
            ("5.3", "Debriefing and evaluations are fair and objective", "FCTTG 9.4.2.7", ""),
            ("5.4", "Encourages trainee to ask question", "FCTTG 1.2.7.3", "ISM FLT 2.1.27"),
            ("5.5", "Allocate proper time for deficiencies correction", "LCPM 6.3", ""),
            ("5.6", "Emphasize important items", "LCPM 7.2.3", ""),
            ("5.7", "Ensures trainee understands items needing improvement", "LCPM 7.2.3", ""),
            ("5.8", "Confirms trainee's agreement with LIP assessment", "LCPM 7.2.3", ""),
            ("5.9", "Considers trainee's opinion", "LCPM 7.2.3", ""),
            ("5.10", "Formulates training advice to enhance and aid trainee future progress", "LCPM 7.2.3", ""),
            ("5.11", "Highlights positive performance as well as negative ones", "LCPM 7.2.3", ""),
            ("5.12", "Motivates student instead of discouraging them", "LCPM 7.2.3", ""),
            ("5.13", "Others (Auditor's option)", "", "ISM FLT 2.1.27"),
        ]),
        ("Temporary directive", [
            ("6.1", "Emphasize ATC communication (short haul)", "FOM 2.1.12.1", ""),
            ("6.2", "Review record for ATC comments", "FOM 2.1.12.1", ""),
            ("6.3", "Others (Auditor's option)", "FOM 2.1.12.1", ""),
        ]),
        ("Language", [
            ("7.1", "Ability to Communicate with foreign crews", "FOM 2.1.5", "ISM FLT 3.1.2"),
            ("7.2", "Comprehends English language manuals", "FOM 2.1.5", "ISM FLT 1.7.2"),
            ("7.3", "Others (Auditor's option)", "", "ISM FLT 2.1.27"),
        ]),
    ],
    spi=True,
)

SIM = dict(
    code="OQ-YY-05-XX", title="SIM CHECKER AUDIT CHECKLIST", area="SIM Checker (SIM LCP)",
    fields=[("DATE", "PLACE"), ("AUDITOR", "AUDITEE\n(SIM LCP)")], auditee="AUDITEE\n(SIM LCP)",
    sections=[
        ("Flight Training Program Elements", [
            ("1.1", "Simulator training consistent with Training Manual", "FCOM 1.2.1.2", "ISM FLT 2.1.10"),
            ("1.2", "Training information provided to flight crew members in preparation for an evaluation", "FOTM 1.2.2", "ISM FLT 2.2.28"),
            ("1.3", "Objectivity/no undue external interference in performance of training/evaluation", "FCTTG 4.1.1.4", "ISM FLT 2.1.2"),
            ("1.4", "Training/evaluation reflects current policies/procedures/aircraft modifications", "FOTM 2.6.1.1", "ISM FLT 2.1.3"),
            ("1.5", "Instructors/evaluators/facilities/devices meet required standards.", "FCTTG 7.2", "ISM FLT 2.1.19"),
            ("1.6", "Instructor/evaluator demonstrates competence to administer flight training", "FOTM 2.10.3", "ISM FLT 2.1.35"),
            ("1.7", "Simulator configuration consistent with aircraft type", "FOTM 1.2.4.1\nFOTM 3.1.1.3", "ISM FLT 2.1.45"),
            ("1.8", "Documented minimum simulator serviceability levels for type of training/evaluation to be conducted", "FOTM 2.10.3\nFCTTG 7.3.4", "ISM FLT 2.1.46"),
            ("1.9", "Training in application of CRM/TEM principles/skills to flight management", "FOTM 3.1.1.6", "ISM FLT 2.2.30\nISM FLT 3.11.16"),
            ("1.10", "Use of authorized documents in training/evaluation", "FCTTG 1.2.7\nFOTM 1.2.4.1", "ISM FLT 2.1.14"),
            ("1.11", "Training/evaluation in performance of normal/non-normal procedures/maneuvers", "FOTM 3.1.1.6\n(EBT)FCTTG 9.4.1.2", "ISM FLT 2.2.27"),
            ("1.12", "Training in aircraft upset prevention and recovery", "FOTM 2.9.1\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.17"),
            ("1.13", "Training/evaluation in flight crew operation of aircraft systems/limitations.", "FOTM 3.1.1.4\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.11"),
            ("1.14", "Training/evaluation in operations in adverse weather/environmental conditions", "FOTM 2.2.1.4\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.16A"),
            ("1.15", "Training using LOS profile", "FOTM 2.11.5\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.31"),
            ("1.16", "Training in normal/non-normal procedures/maneuvers", "FOTM 3.1.1.4.B\nFCOTM 3.1.3.3", "ISM FLT 2.2.26"),
            ("1.17", "Training/evaluation in windshear avoidance/recovery from predictive/actual windshear", "FOTM 3.1.1.6.2\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.32"),
            ("1.18", "Training in terrain awareness procedures/maneuvers", "FOTM 3.1.1.4.B\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.33"),
            ("1.19", "Training in low visibility operations", "FOTM 2.8.1.3\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.34"),
            ("1.20", "Training/evaluation in response to TCAS/ACAS alerts", "FOTM 2.9.3\n(EBT)FCTTG 9.4.1.4.B", "ISM FLT 2.2.35"),
        ]),
        ("Preflight Preparation", [
            ("2.1", "Preflight preparation duties/responsibilities", "FOM 1.3.2.3.E\nFOM 6.1.1.2.1", "ISM FLT 3.5.1"),
            ("2.2", "Use/applicability of OFP", "FOM 1.3.4.1\nFOM 5.4.1\nFOM 6.1.1.2.1\nFOM 6.5.3.6.", "ISM FLT 3.7.6"),
            ("2.3", "Determination of relevant airport RVR requirements/associated limitations", "FOM 4.2.1\nFOM 4.2.3\nFOM 4.2.4\nFOM 4.2.5", "ISM FLT 3.6.4"),
            ("2.4", "Determination of relevant approach/landing RVR requirements", "FOM 4.2.8", "ISM FLT 3.6.5"),
            ("2.5", "Determination of minimum dispatch/departure fuel", "FOM 5.5", "ISM FLT 3.7.1"),
            ("2.6", "Use/application of ATL/CDL/MEL; entry of information in accordance with OM", "FOM 3.2.1.1.E\nFOM 6.1.5\nFOM 6.1.6\nFOM 6.14", "ISM FLT 3.8.1"),
        ]),
        ("Flight Crew Operations", [
            ("3.1", "PIC demonstrates responsibility for safety of flight; ensures compliance with checklists", "FOM 3.2.1, 3.1.2.F,G\nFOM 2.1.1.E", "ISM FLT 1.3.6"),
            ("3.2", "Instructor/flight crew use of designated common language(s)", "FOTM 2.9.7, 2.5.3\nFCTTG 1.2.6", "ISM FLT 2.2.19\nISM FLT 3.1.1"),
            ("3.3", "Flight crew use/interpretation of OM and related checklists.", "FOM 1.3.1~1.3.3\nFOM 1.1.1.1.F", "ISM FLT 1.7.1\nISM FLT 1.7.4"),
            ("3.4", "Flight crew compliance with seat belt/safety harness requirements", "FOM 2.2.2.3", "ISM FLT 3.12.2"),
            ("3.5", "Flight crew task sharing/prioritization", "FOM 2.1.1.2, 2.1.2, 7.1.2", "ISM FLT 3.11.18"),
            ("3.6", "Flight crew crosscheck/confirmation when performing critical actions", "FOM 2.1.10.C\nFOM 2.1.8.1C4),6)\nFOM 2.2.2.2", "ISM FLT 3.11.20"),
            ("3.7", "Flight crew use of standardized verbal callouts", "FOM 2.1.1.3", "ISM FLT 3.11.21"),
            ("3.8", "Management of flight automation; use of level appropriate for conditions", "FOM 2.1.3.2.C\nFOM 2.1.10\nFOM 2.1.3.2 G,H,J", "ISM FLT 3.11.22"),
            ("3.9", "Procedures for transfer of aircraft control", "FOM 2.2.2.2\nFOM 3.1.1.G\nFOM 3.1.1.B,G", "ISM FLT 3.12.3"),
            ("3.10", "Application of altitude awareness/actions in accordance OM procedures", "FOM 2.1.8.2\nFOM 11.1.1.D\nFOM 2.1.8.2.D", "ISM FLT 3.11.28"),
            ("3.11", "Adherence to minimum altitudes", "FOM 2.1.1.1.C\nFOM 6.8.2", "ISM FLT 3.11.4"),
            ("3.12", "ATC communications; use of standard phraseology", "FOM 11.1.1C\nFOM 11.1.3.2.B\nFOM 11.1.3", "ISM FLT 3.10.4"),
            ("3.13", "English language proficiency in communication with ATC", "FOM 3.5.1.C\nFOTM 2.9.7\nFOTM 2.5.3", "ISM FLT 2.2.20"),
            ("3.14", "Use of oxygen masks/supplemental oxygen", "FOM 7.2.6.1\nFOM 12.1.6.4.B", "ISM FLT 3.11.49"),
            ("3.15", "Conduct of departure/approach briefings that include:\n• Aircraft technical status (unless previously reviewed/briefed);\n• Normal/non-normal considerations;\n• Flight deck jump seat occupant briefing", "FOM 6.1.16.B.7)\nFOM 2.1.10", "ISM FLT 3.11.23"),
            ("3.16", "Determination of airport operating minima", "FOM 4.2", "ISM FLT 3.6.3"),
            ("3.17", "Determination of airport RVR requirements/associated limitations", "FOM 4.2.1\nFOM 4.2.3\nFOM 4.2.4\nFOM 4.2.5", "ISM FLT 3.6.4"),
            ("3.18", "Conduct of low visibility operations", "FOM 6.7.7", "ISM FLT 3.11.9"),
            ("3.19", "Use/setting of barometric altimeter", "FOM 4.5.1\nFOM 4.5.2", "ISM FLT 3.11.29"),
            ("3.20", "Barometric altimeters referenced to QNH for takeoff/approach/landing", "FOM 4.5.1.B\nFOM 4.5.2.A", "ISM FLT 3.11.30"),
            ("3.21", "Barometric altimeter conversion/corrections", "FOM 4.5.1.E\nFLEET BRIEFING CARDS", "ISM FLT 3.11.31\nISM FLT 3.11.32"),
            ("3.22", "Windshear awareness/avoidance", "FOM 8.3.C", "ISM FLT 3.11.39"),
            ("3.23", "Compliance with aircraft operating limitations", "[A330]POM CHAP.4\n[B737]POM CHAP.4", "ISM FLT 3.11.46"),
            ("3.24", "Compliance with wind component limitations", "FOM APPX 12,13", "ISM FLT 3.11.47"),
            ("3.25", "Computation of relevant aircraft performance", "FOM 6.1.14\nFOM 6.5.5\nFLYSMART, OPT", "ISM FLT 3.11.51"),
            ("3.26", "Runway incursion prevention/risk reduction", "FOM 2.1.9.1", "ISM FLT 3.12.7"),
        ]),
        ("Taxi/Takeoff/Climb/Cruise Operations", [
            ("4.1", "Compliance with turn-after-takeoff altitude limitations", "FLT 3.11.48", "ISM FLT 3.11.48"),
            ("4.2", "Conduct of specialized navigation operations (LOS scenario)", "FLT 3.11.11", "ISM FLT 3.11.11"),
            ("4.3", "Conduct of EDTO (LOS scenario)", "FLT 3.11.10", "ISM FLT 3.11.10"),
            ("4.4", "In-flight fuel management procedures (LOS scenario)", "FLT 3.14.15~17", "ISM FLT 3.14.15~17"),
        ]),
        ("Descent/Approach/Landing Operations", [
            ("5.1", "Compliance with descent rate restrictions at low altitudes", "FOM 6.4.6\nFOM 6.6.2", "ISM FLT 3.11.50B"),
            ("5.2", "Determination of conditions for approach/landing", "FOM 6.7.6.2.A\nFOM 6.7.6.3\nFOM 6.7.8.C", "ISM FLT 3.11.58"),
            ("5.3", "Adherence to approach/landing operating minima", "FOM 6.7.16.B\nFOM 6.7.2", "ISM FLT 3.11.62~63"),
            ("5.4", "Assessment of landing factors/computation of landing distance", "FOM 4.4.3\nFOM 6.8.4", "ISM FLT 3.11.68A"),
            ("5.5", "Application of stabilized approach criteria", "FOM 6.7.1", "ISM FLT 3.11.59A,B"),
            ("5.6", "Missed approach/go-around from unstabilized approach", "FLT 3.11.60", "ISM FLT 3.11.60"),
            ("5.7", "Landing in touchdown zone", "FLT 3.11.61", "ISM FLT 3.11.61"),
            ("5.8", "Visual approach operations", "FLT 3.11.64", "ISM FLT 3.11.64"),
            ("5.9", "Non-ILS approach operations", "FLT 3.11.65", "ISM FLT 3.11.65"),
            ("5.10", "Non-ILS approach operations; final segment profile", "FLT 3.11.66", "ISM FLT 3.11.66"),
            ("5.11", "ILS approach operations", "FLT 3.11.67", "ISM FLT 3.11.67"),
            ("5.12", "Circling approach operations", "FLT 3.11.69", "ISM FLT 3.11.69"),
        ]),
        ("Training in Non-Normal/Abnormal and Emergency Operations", [
            ("6.1", "Standardized flight-cabin crew communication during normal/non-normal/abnormal/emergency situations", "FOM 2.1.12\nFOM 2.1.12.2\nFOM 7.1.6.3\nFOM 7.2.9, 7.2.10", "ISM FLT 3.13.5"),
            ("6.2", "Communication procedures for abnormal/emergency situations", "FOM 7.1.5\nTIP REF.", "ISM FLT 3.14.11"),
            ("6.3", "Flight crew execution of normal/non-normal/emergency procedures", "FOM 7.1.6.1", "ISM FLT 3.14.3"),
            ("6.4", "Rejected takeoff procedures/considerations", "FOM 7.2.8", "ISM FLT 3.14.6"),
            ("6.5", "Engine fire/failure after V1 procedures", "FOM 6.4.4", "ISM FLT 3.14.7"),
            ("6.6", "TCAS/ACAS RA procedures", "FOM 8.7", "ISM FLT 3.14.8"),
            ("6.7", "GPWS/terrain alert/warning procedures", "FOM 8.8", "ISM FLT 3.14.9"),
            ("6.8", "Emergency descent procedure", "FOM 7.2.6", "ISM FLT 3.14.10"),
            ("6.9", "Flight-cabin crew emergency evacuation procedures", "FOM 7.2.9", "ISM FLT 3.14.4"),
            ("6.10", "Flight crew incapacitation procedures", "FOM 7.1.6.1\nFOTM CHART 3.1.1.6.4", "ISM FLT 2.2.40\nISM FLT 3.14.13"),
        ]),
    ],
    spi=False,
)

TEM_SECTIONS = [
    ("1. Threat", [
        ("1.1", "1) Environmental Threat", [
            ("1.1.1", "Weather", "-Windshear\n-Turbulence\n-Low visibility\n-Cold Temperature\n-Icing Condition\n-Volcanic Ash\n-Gust wind\n-Wet or Slippery Runway\n-Contaminated Runway"),
            ("1.1.2", "Airport", "-Unfamiliar/Special airport\n-Poor signage/ lighting system/ marking\n-Airport under construction\n-Inoperative NAVAIDS\n-Complicate engine out procedure\n-Non-precision approach\n-Visual/Circling approach\n-Flock of birds in the vicinity airport\n-Use of Metric altitude and/or QFE"),
            ("1.1.3", "ATC", "-ATC command – challenging clearances, late changes\n-ATC controller error\n-Ambiguous clearance/restrictions\n-ATC language difficulty\n-ATC radio congestion\n-Non-standard phraseology\n-Similar call signs\n-Poor radio reception"),
            ("1.1.4", "Other Operational Threats", "-Flight diversion\n-Missed approach or Go-around\n-High Terrain/High MORA, MEA\n-Take-off near maximum T/O gross weight\n-Landing near maximum L/D gross weight\n-TCAS TA/RA\n-GPWS/PWS warning"),
        ]),
        ("1.2", "2) Airline Threat", [
            ("1.2.1", "Cabin", "-Cabin event/distraction/interruption\n-Flight attendant error\n-Incorrect procedure for cockpit entry/access"),
            ("1.2.2", "Operational Time Pressure", "-Delays\n-Late arriving pilot or aircraft\n-Air or ground congestion"),
            ("1.2.3", "Aircraft", "-Aircraft system malfunction or anomalies\n-MEL items\n-Other aircraft threat"),
            ("1.2.4", "Maintenance", "-Maintenance event\n(Maintenance logbook problem, Wrong defer procedure, etc)\n-Maintenance personnel errors"),
            ("1.2.5", "Ground / Ramp Coordinator", "-Ground handling event\n-Loading event\n-Refueling event"),
            ("1.2.6", "Dispatch / Flight Document, Other Paperwork", "-Weight and balance event\n-Paperwork event"),
            ("1.2.7", "Crew Support", "-Fatigue caused by company\n-Crew scheduling event (Qualification, Crew paring, etc.)\n-Aircraft change in a flight day\n-Security problem event\n-Incorrect Manual/chart"),
            ("1.2.8", "Other Airline threat", ""),
        ]),
    ]),
    ("2. Error", [
        ("2.1", "1) Intentional Noncompliance Error", [
            ("2.1.1", "Sterile cockpit violation", ""),
            ("2.1.2", "Callout Errors", "-Omitted takeoff callouts (i.e., V-speeds)\n-Omitted Standard callouts\n-Omitted General callouts\n-Omitted FMA callouts"),
            ("2.1.3", "Crew to ATC Errors", "-Altitude deviation without ATC clearance\n-Course or heading deviation without ATC clearance (deviation more than 20 degrees)\n-Use of nonstandard ATC phraseology\n-Omitted position report to ATC\n-Omitted non-radar environment report to ATC\n-Omitted call signs to ATC"),
            ("2.1.4", "Checklist Errors", "-Checklist performed from memory\n-Completed checklist not called “complete”\n-Checklist not performed to completion\n-Omitted Checklist\n-Checklist performed late or at wrong time"),
            ("2.1.5", "Cross-Verification Errors", "-Failure to cross-verify MCP/FCU changes\n-Failure to cross-verify FMC/FMGEC/CDU changes before execution\n-Failure to cross-verify altimeter settings"),
            ("2.1.6", "Hard Warning Errors", "-Failure to respond to GPWS warnings\n-Failure to respond to TCAS warnings\n-Failure to respond to overspeed warning"),
            ("2.1.7", "Briefing Errors", "-Omitted T/O briefing\n-Omitted approach briefing\n-Omitted engine out briefing\n-Omitted flight attendant briefing (only for the first flight of a trip or crew change)"),
            ("2.1.8", "Approach Errors", "-Failure to execute G/A before reaching the procedural bottom lines of an unstable approach\n-Speed deviation without ATC clearance\n-Intentionally flying below the G/S"),
            ("2.1.9", "Automation and Instrument Setting Errors", "-Setting altimeter before the transition altitude\n-Failure to set approach minimum\n-Using equipment placarded inoperative\n-Head down FMC/FMGEC operation with both PF/PM"),
            ("2.1.10", "Other Intentional Noncompliance Errors", "-Taxi-in or out without a wing walker\n-A/C operation with unresolved MEL item\n-Other noncompliance errors not listed"),
        ]),
        ("2.2", "2) Procedural Error", [
            ("2.2.1", "Callout", "-Omitted takeoff callouts (i.e., V-speeds)\n-Omitted Standard callouts\n-Omitted General callouts\n-Incorrect Standard callouts\n-Inadequate General callouts\n-Other callout error"),
            ("2.2.2", "Checklist", "-Missed checklist item\n-Wrong checklist performed\n-Checklist performed late or at the wrong time\n-Forgot to call for checklist\n-Completed checklist not called \"complete\"\n-Omitted checklist\n-Self-performed checklist (No challenge or response)\n-Other checklist errors"),
            ("2.2.3", "Briefing", "-Omitted to check essential document/certification\n-Omitted or improper briefing (Take-off)\n-Omitted or improper briefing (Landing)\n-Omitted or improper briefing (Cruise/RVSM/EDTO)\n-Other briefing errors"),
            ("2.2.4", "Cross-Verification", "-Failure to cross-verify documentation or paperwork (MAINT logbook, EFB update status, etc.)\n-Failure to cross-check ATC Clearance with FMS/FMGEC/MCP/FCU\n-Failure to remind HAA (Check holding sign/ND, RWY HDG etc) before takeoff\n-Failure to cross-verify NAV mode, FMA, RAW data, automation mode when needed\n-Failure to check clearance obstacle during taxi\n-Failure to cross-verify MCP/FCU settings\n-Failure to cross-check System status (Panel, Light, Annunciator, etc.)\n-Failure to cross-verify FMC/FMGEC/CDU changes before execution\n-Failure to cross-verify altimeter settings\n-Failure to cross-check feet/metric conversion altitude\n-Failure to cross-verify radio panel settings\n-Failure to cross-check configuration (flaps, landing gear, speed brake) settings\n-Omitted or improper check of take-off or landing performance\n-Omitted cross-check of MEL/CDL procedure\n-Omitted to check waypoint passage procedure\n-Omitted to check performance of altimeter for RVSM flight (on the ground & in flight)\n-Omitted to check HF SELCAL on the ground/in flight when needed\n-Omitted to check minimum safe altitude (above 10,000ft MEA, MORA, etc.) during cruise\n-Omitted or Improper Cold Temperature Compensation"),
            ("2.2.5", "Lever and Switch", "-Failure to extend/retract the flaps on schedule\n-Failure to engage thrust reversers on landing\n-Failure to retract thrust reversers after landing\n-Failure to extend the speed brakes on landing\n-Failure to retract the speed brakes\n-Failure to arm spoilers\n-Failure to turn on the A/C packs\n-Failure to turn on the landing lights\n-Wrong fuel switch setting\n-Failure to turn on TCAS\n-Failure to turn on the fasten seat belt sign\n-Wrong panel setup for an engine start\n-Wrong power settings for T/O\n-Wrong autobrake setting\n-Wrong radio frequency or inadequate radio set\n-Wrong squawk set\n-Other incorrect switch or lever setting"),
            ("2.2.6", "ATC Procedure", "-Altitude/Speed deviation without ATC clearance\n-Course/Heading deviation without ATC clearance\n-Omitted position report to ATC when needed\n-Omitted call signs to ATC"),
            ("2.2.7", "Hard Warning", "-Failure to respond to GPWS/PWS/TCAS warnings\n-Failure to respond to TO CONFIG warnings\n-Failure to respond to MASTER CAUTION"),
            ("2.2.8", "Cockpit Discipline", "-Failure to execute a go-around after passing procedural bottom lines of an unstable approach\n-Both pilots are not monitor the aircraft (i.e. Heads down)"),
            ("2.2.9", "Documentation", "-Wrong ATIS/weather information recorded\n-Wrong runway information recorded\n-Wrong V-speeds recorded\n-Wrong weights and balance information recorded\n-Wrong fuel information recorded\n-Missed items on the documentation (flight plan, NOTAMS, or dispatch release)\n-Misinterpreted items on the documentation (flight plan, NOTAMS, or dispatch release)\n-Wrong time calculated in the flight plan\n-Wrong clearance recorded"),
            ("2.2.10", "Other Procedural", "-Omitted or improper company procedure\n-Omitted or improper Local procedure\n-Other procedural error not listed"),
        ]),
        ("2.3", "3) Aircraft Handling Errors", [
            ("2.3.1", "Automation", "-Incorrect altitude, speed, heading, auto-throttle mode, mode executed, or entries\n-Use of unreliable vertical/lateral guidance\n-Improper use of automation mode\n-Improper AP disengages\n-Other automation errors"),
            ("2.3.2", "Manual Control", "-Lateral, vertical, speed deviation with manual control\n-Lack of wheel and rudder proficiency\n-Improper takeoff technique\n-Improper landing/crosswind landing\n-Improper flare technique\n-Improper manual go-around\n-Improper bounce recovery\n-Improper landing roll/runway vacate\n-Other manual control errors"),
            ("2.3.3", "Taxi", "-Taxi above speed limits\n-Improper braking during taxi\n-Inadequate oversteering\n-Inadequate hold short position\n-Discomfort taxi\n-High taxi speed for turning or specific circumstance\n-Decision to navigate without ground clearance\n-Attempting or actually turning down the wrong runway\n-Attempting or actually turning down the wrong ramp/taxiway/gate\n-Attempting or actually lining up for incorrect runway\n-Other taxi error"),
            ("2.3.4", "Navigation", "-Lateral track or heading deviation error\n-Vertical track or altitude deviation error\n-Route deviation error\n-Weather deviation error\n-Improper energy management (e.g. Decision to start the descent late)\n-Other navigation errors"),
            ("2.3.5", "MCP", "-Wrong MCP/FCU altitude set\n-Wrong MCP/FCU vertical speed set\n-Wrong MCP/FCU speed set\n-Wrong MCP course set\n-Wrong MCP/FCU autopilot and/or FD set\n-Wrong MCP/FCU mode executed"),
            ("2.3.6", "Other Aircraft Handling Errors", ""),
        ]),
        ("2.4", "4) Proficiency Error", [
            ("2.4.1", "Flight Crew to ATC Errors", ""),
            ("2.4.2", "Flight Crew to Company Errors", ""),
            ("2.4.3", "Flight Crew to Ground Crew Errors", ""),
            ("2.4.4", "Flight Crew to Cabin Crew Errors", ""),
            ("2.4.5", "Flight Crew to Flight Crew Errors", ""),
            ("2.4.6", "Other Communication Errors", ""),
        ]),
        ("2.5", "5) Communication Error", [
            ("2.5.1", "Flight Crew to ATC Errors", "-Wrong readbacks or callbacks to ATC\n-Missed ATC calls\n-Omitted call signs to ATC\n-Failure to give readbacks or callback to ATC\n-Omitted position report to ATC\n-Misinterpretation of ATC instructions"),
            ("2.5.2", "Flight Crew to external", "-Wrong/Omitted cabin call or notification\n-Wrong/Omitted ground personnel communication\n-Wrong/Omitted dispatcher communication\n-Wrong/Omitted OCC/MCC"),
            ("2.5.3", "Flight Crew to Flight Crew", "-Crew miscommunication from misunderstanding\n-Wrong/Omitted communication\n-Missed command within crew\n-Lack of communication skill"),
            ("2.5.4", "Communication Errors", ""),
        ]),
    ]),
    ("3. Undesired Aircraft States(UAS)", [
        ("3", "", [
            ("3.1", "Ground States", "RWY incursion\nTaxiway incursion\nWrong gate"),
            ("3.2", "Aircraft Configuration States", ""),
            ("3.3", "Aircraft Handling States-All phase", "Vertical(altitude)/lateral deviation\nSpeed too high/low\nAbrupt A/C control (Attitude)\nExcessive banking\nOperation outside A/C limitation\nUnnecessary WX penetration"),
            ("3.4", "Approach / Landing States", "Unstable approach\nDeviation below/above G/S\nFloated/ firm /hard landing\nLanding out side TD"),
        ]),
    ]),
]

TEM = dict(code="OQ-YY-01-XX", title="TEM(Threat & Error Management) CHECKLIST",
           area="TEM (Threat & Error Management)",
           fields=[("DATE", "AUDITOR"), ("FLT NO.", "ROUTE")], auditee=None, spi=True, tem=True)

SPI = [
    ("1. Flight Preparation", [
        ("1.1", "4. 제어상실\n9. 운항 중 부상", ["합동 브리핑시 난기류 및 항로기상 정보 공유 확인"]),
        ("1.2", "6. 지형충돌", ["High Terrain 지역 확인"]),
        ("1.3", "14. 유도로 오진입 이탈\n2. 활주로 침범", ["Taxiway and Runway Closure, Construction 등으로 인한 Taxiway 제한 등 NOTAM 확인"]),
        ("1.4", "15. 경로고도 이탈", ["관제기관에 제출된 비행계획서와 OFP의 경로 및 제반사항 비교"]),
    ]),
    ("2. Preflight Procedure", [
        ("2.1", "11. 고속 이륙중단\n17. 저속 이륙중단", ["Reject Consideration 관련 브리핑"]),
        ("2.2", "1. 활주로 이탈", ["Takeoff Performance calculated by using OPT or Flight Smart and compared between crew member"]),
        ("2.3", "2. 활주로침범\n3. 활주로 침범시도\n14. 유도로 오진입 이탈", ["Taxi Considerations briefing including Taxiway and Runway Closure"]),
        ("2.4", "15. 경로 고도 이탈", ["Chart 와 FMS Data 비교 확인"]),
        ("2.5", "19. 조류충돌", ["ATIS에 Caution Birds activity 정보가 있을 경우 Birds Strike 브리핑"]),
    ]),
    ("3. Flight Crew Operations", [
        ("3.1", "11. 고속 이륙중단\n17. 저속 이륙중단", ["Takeoff Configuration Check (B737 only)"]),
        ("3.2", "2. 활주로침범\n3. 활주로 침범시도\n14. 유도로 오진입 이탈", ["Clearance Awareness 절차 준수", "Taxiway Awareness 절차 준수", "Sterile Cockpit 절차 준수"]),
        ("3.3", "7. 지상에서 충돌", ["지상에서 좌우 경계 확인 및 Clear 상태 확인"]),
        ("3.4", "6. 지형충돌", ["EGPWS TERR on ND mode 운용"]),
        ("3.5", "15. 경로고도이탈", ["Clearance Awareness 절차 준수", "Altitude Awareness 절차 준수"]),
        ("3.6", "18. ACAS RA", ["TCAS monitor 확인", "5NM, 2000ft 이내 Traffic 시 VS 1000 fpm 이내 유지"]),
        ("3.7", "4. 제어상실\n9. 운항 중 부상", ["기내 표준신호 절차 준수"]),
        ("3.8", "16. 하드랜딩\n8. 비정상 활주로 접촉", ["Consider Avoidance Procedure 브리핑 수행 확인", "Stabilized Approach Criteria 준수 및 조언"]),
        ("3.9", "1. 활주로 이탈", ["Landing performance calculated by using OPT or Flight Smart"]),
        ("3.10", "19. 조류충돌", ["L/D 브리핑시 포함 여부 확인"]),
    ]),
]
SPI_TEM_EXTRA = ("3.11", "·불안정한 접근 (자체지표)\n·불안정한 측풍 착륙 (자체지표)",
                 ["Any significant deviation call-out\n - “Bank”, “LOC”, “Glide Slope”, “Speed High/Low”, “Altitude”, “ARC”, “CDI”, “Bearing”, “LNAV”, “Radial”, “Sink Rate”, “Pitch”"])


# ---------------------------------------------------------------- cover
def build_cover(wb, cfg):
    ws = wb.active
    ws.title = "표지"
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEF", [4, 16, 24, 16, 24, 4]):
        ws.column_dimensions[col].width = w
    ws["B1"] = cfg["code"]
    ws["B1"].font = f(10, True, "Arial")
    ws.row_dimensions[3].height = 70
    box(ws, "B3:E3", cfg["title"].replace(" CHECKLIST", "\nCHECKLIST"), f(24, True), align=CENTER, border=False)
    for r in range(4, 8):
        ws.row_dimensions[r].height = 18
    refs = {}
    r = 8
    for left, right in cfg["fields"]:
        ws.row_dimensions[r].height = 30
        for lab, lc, vc in ((left, "B", "C"), (right, "D", "E")):
            c = ws[f"{lc}{r}"]
            c.value = lab
            c.font = f(10, True)
            c.fill = BEIGE
            c.alignment = CENTER
            c.border = B
            v = ws[f"{vc}{r}"]
            v.fill = INPUT
            v.border = B
            v.alignment = CENTER
            v.font = f(11)
            if lab == "DATE":
                v.number_format = "DD MMM YYYY"
            refs[lab] = f"{vc}{r}"
        r += 1
    ws.row_dimensions[11].height = 26
    box(ws, "B11:E11", "Flight Operations Quality Assurance", f(14, True), align=CENTER, border=False)
    img = XLImage(LOGO)
    img.width, img.height = 151, 83
    ws.add_image(img, "C12")
    for rr in range(12, 17):
        ws.row_dimensions[rr].height = 15

    r = 18
    if cfg.get("tem"):
        box(ws, f"B{r}:E{r}", "■ 참조 문서 (Reference Document)", f(12, True, KFONT), border=False)
        r += 1
        box(ws, f"B{r}:E{r}", "This checklist has been prepared and reviewed in accordance with the following standards and procedures.", f(9), border=False)
        r += 1
        for col, txt in (("B", "No."), ("C", "문서 구분"), ("D", "문서 번호/명칭")):
            pass
        ws[f"B{r}"] = "No."
        ws[f"C{r}"] = "문서 구분"
        box(ws, f"D{r}:E{r}", "문서 번호/명칭")
        for c in ("B", "C", "D", "E"):
            ws[f"{c}{r}"].font = f(10, True, KFONT)
            ws[f"{c}{r}"].fill = BEIGE
            ws[f"{c}{r}"].border = B
            ws[f"{c}{r}"].alignment = CENTER if c in "BC" else LEFT
        refsdoc = [("External Ref.", "Line Operations Safety (LOSA) Manual (Doc 9803)"),
                   ("External Ref.", "Human Factors Guidelines for Safety Audit (Doc 9806)"),
                   ("External Ref.", "운항기술기준 (FSR for Aeroplan)"),
                   ("External Ref.", "OPSPEC 운영 기준"),
                   ("Internal Ref.", "항공안전관리시스템 매뉴얼 4.1.2.5"),
                   ("Internal Ref.", "Flight Operations Manual (FOM)"),
                   ("Internal Ref.", "FCTM (B737, A330, B777)"),
                   ("Internal Ref.", "FCOM (B737, A330, B777)"),
                   ("Internal Ref.", "POM (B737, B777)")]
        for i, (k, n) in enumerate(refsdoc, 1):
            r += 1
            ws[f"B{r}"] = i
            ws[f"C{r}"] = k
            box(ws, f"D{r}:E{r}", n, f(10, name=KFONT))
            for c in ("B", "C"):
                ws[f"{c}{r}"].font = f(10)
                ws[f"{c}{r}"].border = B
                ws[f"{c}{r}"].alignment = CENTER
        r += 2
        box(ws, f"B{r}:E{r}", "■ 심사 결과 기록 (Behavior & Result)", f(12, True, KFONT), border=False)
        legend = [("DA", "Detected & Action", "UAS", "Undesired aircraft states"),
                  ("DI", "Detected & ignored", "AE", "Additional Error"),
                  ("UD", "Undetected", "IC", "Inconsequential")]
        r += 1
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = "Behavior", "", "Result", ""
        for a, b_, c_, d in legend:
            r += 1
            for col, val, bold in (("B", a, True), ("C", b_, False), ("D", c_, True), ("E", d, False)):
                cell = ws[f"{col}{r}"]
                cell.value = val
                cell.font = f(10, bold)
                cell.border = B
                cell.alignment = CENTER
                if bold:
                    cell.fill = BEIGE
        for col in "BCDE":
            ws[f"{col}{r-3}"].font = f(10, True)
        r += 2

    box(ws, f"B{r}:E{r}", "■ 작성 안내", f(12, True, KFONT), border=False)
    guide = ["• 노란색 셀 = 입력 칸.",
             ("• 'Checklist' 시트: 각 항목의 DA/DI/UD(Behavior), UAS/AE/IC(Result) 칸에 발생 횟수(숫자)를 입력하고, Comments 를 작성하십시오. (예: DA 2)"
              if cfg.get("tem") else
              "• 'Checklist' 시트: Result 칸에서 S / U / N/A 를 선택하고, 필요 시 Remarks 및 Comments 를 입력하십시오. (예: 1.1 → S)"),
             ("• '안전성과지표' 시트: 각 내용별 Rating(1~4)을 선택하십시오." if cfg.get("spi") else None),
             ]
    for g in guide:
        if g is None:
            continue
        r += 1
        box(ws, f"B{r}:E{r}", g, f(9, name=KFONT), border=False)
        ws.row_dimensions[r].height = 26 if len(g) > 70 else 16
    r += 2
    ws[f"B{r}"] = "Date of Issue: 30 DEC 2025"
    ws[f"B{r+1}"] = "Date of Revision: 20 JUN 2026"
    ws[f"E{r}"] = "REV. 1"
    for c in (f"B{r}", f"B{r+1}", f"E{r}"):
        ws[c].font = f(9)
    ws[f"E{r}"].alignment = Alignment(horizontal="right")
    page_setup(ws, None, "", "")
    ws.print_area = f"A1:F{r+1}"
    ws.page_setup.fitToHeight = 1
    return refs


# ---------------------------------------------------------------- S/U/N/A checklist
def build_su(wb, cfg):
    ws = wb.create_sheet("Checklist")
    ws.sheet_view.showGridLines = False
    widths = {"A": 7, "B": 50, "C": 10, "D": 19, "E": 18, "F": 28, "H": 6, "I": 6}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    box(ws, "A1:F1", cfg["title"], f(16, True), align=CENTER, border=False)
    ws.row_dimensions[1].height = 28
    box(ws, "A2:F2", "S: Satisfactory     U: Unsatisfactory     N/A: Non-Applicable", f(10, True), align=Alignment(horizontal="right", vertical="center"), border=False)
    dv = DataValidation(type="list", formula1='"S,U,N/A"', allow_blank=True)
    dv.error = "S, U, N/A 중에서 선택하십시오."
    dv.errorTitle = "Result"
    ws.add_data_validation(dv)
    r = 4
    item_rows = []
    sec_ranges = []
    for si, (title, items) in enumerate(cfg["sections"], 1):
        box(ws, f"A{r}:F{r}", f"{si}. {title}", f(13, True), border=False)
        ws.row_dimensions[r].height = 24
        r += 1
        for col, h in zip("ABCDEF", ["No.", "Audit Item(s)", "Result\n(S/U/N/A)", "Internal Ref.", "External Ref.", "Remarks"]):
            c = ws[f"{col}{r}"]
            c.value = h
            c.font = f(10, True)
            c.fill = BEIGE
            c.alignment = CENTER
            c.border = B
        ws.row_dimensions[r].height = 30
        r += 1
        start = r
        for no, item, iref, eref in items:
            ws[f"A{r}"] = no
            ws[f"B{r}"] = item
            ws[f"D{r}"] = iref or None
            ws[f"E{r}"] = eref or None
            for col in "ABCDEF":
                c = ws[f"{col}{r}"]
                c.border = B
            ws[f"A{r}"].font = f(10, True)
            ws[f"A{r}"].fill = BEIGE
            ws[f"A{r}"].alignment = CENTER
            ws[f"B{r}"].font = f(10.5)
            ws[f"B{r}"].alignment = LEFT
            ws[f"C{r}"].fill = INPUT
            ws[f"C{r}"].alignment = CENTER
            ws[f"C{r}"].font = f(11, True)
            for col in "DE":
                ws[f"{col}{r}"].font = f(8.5)
                ws[f"{col}{r}"].alignment = LEFT
            ws[f"F{r}"].fill = INPUT
            ws[f"F{r}"].alignment = TOPLEFT
            ws[f"F{r}"].font = f(9)
            dv.add(f"C{r}")
            n = max(lines(item, 46), lines(iref, 20), lines(eref, 19), 2)
            ws.row_dimensions[r].height = n * 14 + 4
            item_rows.append(r)
            r += 1
        sec_ranges.append((si, title, start, r - 1))
        if cfg.get("section_comments", True):
            box(ws, f"A{r}:F{r}", "Any Comments or Recommended Practices", f(10, True), fill=BEIGE)
            r += 1
            box(ws, f"A{r}:F{r}", None, f(10), fill=INPUT, align=TOPLEFT)
            ws.row_dimensions[r].height = 80
            r += 1
        r += 1
    box(ws, f"A{r}:F{r}", "The End of Audit", f(14, True), align=CENTER, border=False)
    last = r
    # conditional formatting
    red = PatternFill("solid", fgColor="F8CBAD")
    green = PatternFill("solid", fgColor="C6EFCE")
    ws.conditional_formatting.add(f"C5:C{last}", FormulaRule(formula=['C5="U"'], fill=red, font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add(f"C5:C{last}", FormulaRule(formula=['C5="S"'], fill=green))
    ws.freeze_panes = "A4"
    page_setup(ws, cfg["title"], CL_FOOT, "REV. 1")
    ws.print_area = f"A1:F{last}"
    return dict(sections=sec_ranges, n_items=len(item_rows))


# ---------------------------------------------------------------- TEM checklist
TEM_CODES = ["DA", "DI", "UD", "UAS", "AE", "IC"]


def build_tem(wb, cfg):
    ws = wb.create_sheet("Checklist")
    ws.sheet_view.showGridLines = False
    widths = {"A": 7, "B": 20, "C": 52, "D": 5.5, "E": 5.5, "F": 5.5, "G": 5.5, "H": 5.5, "I": 5.5, "J": 30,
              "K": 6, "L": 6, "M": 14}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    box(ws, "A1:J1", "TEM(Threat and Error Management) Checklist", f(16, True), align=CENTER, border=False)
    ws.row_dimensions[1].height = 28
    box(ws, "A2:J2", "Behavior — DA: Detected & Action  DI: Detected & ignored  UD: Undetected   |   Result — UAS: Undesired aircraft states  AE: Additional Error  IC: Inconsequential",
        f(8.5, True), align=Alignment(horizontal="right", vertical="center"), border=False)
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv.error = "0 이상의 숫자(발생 횟수)를 입력하십시오."
    dv.errorTitle = "TEM"
    ws.add_data_validation(dv)
    r = 4
    secs = []
    for big, subs in TEM_SECTIONS:
        box(ws, f"A{r}:J{r}", big, f(14, True), border=False)
        ws.row_dimensions[r].height = 26
        r += 1
        for sid, stitle, items in subs:
            if stitle:
                box(ws, f"A{r}:J{r}", stitle, f(12, True), border=False)
                ws.row_dimensions[r].height = 20
                r += 1
            # header 2 rows
            for col, h in (("A", "No."), ("B", "Audit Item(s)"), ("C", "Details"), ("J", "Comments")):
                box(ws, f"{col}{r}:{col}{r+1}", h, f(10, True), fill=BEIGE, align=CENTER)
            box(ws, f"D{r}:F{r}", "Behavior", f(10, True), fill=BEIGE, align=CENTER)
            box(ws, f"G{r}:I{r}", "Result", f(10, True), fill=BEIGE, align=CENTER)
            for col, code in zip("DEFGHI", TEM_CODES):
                box(ws, f"{col}{r+1}", code, f(9, True), fill=BEIGE, align=CENTER)
            r += 2
            start = r
            for no, item, det in items:
                ws[f"A{r}"] = no
                ws[f"B{r}"] = item
                ws[f"C{r}"] = det or None
                for col in "ABCDEFGHIJ":
                    ws[f"{col}{r}"].border = B
                ws[f"A{r}"].font = f(10, True)
                ws[f"A{r}"].fill = BEIGE
                ws[f"A{r}"].alignment = CENTER
                ws[f"B{r}"].font = f(10.5)
                ws[f"B{r}"].alignment = CENTER
                ws[f"C{r}"].font = f(9.5)
                ws[f"C{r}"].alignment = LEFT
                for col in "DEFGHI":
                    ws[f"{col}{r}"].fill = INPUT
                    ws[f"{col}{r}"].alignment = CENTER
                    ws[f"{col}{r}"].font = f(11, True)
                ws[f"J{r}"].fill = INPUT
                ws[f"J{r}"].alignment = TOPLEFT
                ws[f"J{r}"].font = f(9)
                dv.add(f"D{r}:I{r}")
                n = max(lines(det, 55), lines(item, 18), 3)
                ws.row_dimensions[r].height = n * 13 + 8
                r += 1
            secs.append((sid, stitle or big, start, r - 1))
            r += 1
    box(ws, f"A{r}:J{r}", "The End of Audit", f(14, True), align=CENTER, border=False)
    last = r
    ws.freeze_panes = "A4"
    page_setup(ws, "TEM(Threat and Error Management) Checklist", CL_FOOT, "REV. 1", landscape=False)
    ws.print_area = f"A1:J{last}"
    return dict(sections=secs)


# ---------------------------------------------------------------- SPI
def build_spi(wb, extra=None):
    ws = wb.create_sheet("안전성과지표")
    ws.sheet_view.showGridLines = False
    for k, v in {"A": 7, "B": 24, "C": 58, "D": 10, "F": 6, "G": 6, "H": 8, "I": 20}.items():
        ws.column_dimensions[k].width = v
    box(ws, "A1:D1", "안전성과지표 이행사항 확인", f(16, True, KFONT, underline="single"), align=CENTER, border=False)
    ws.row_dimensions[1].height = 30
    box(ws, "A3:D3", "* Rating Criteria", f(12, True), border=False)
    crit = [(1, "Poor", "Observed performance had safety implications"),
            (2, "Marginal", "Observed performance was barely adequate"),
            (3, "Good", "Observed performance was effective"),
            (4, "Outstanding", "Observed performance was truly noteworthy")]
    r = 4
    for n, lab, d in crit:
        box(ws, f"A{r}", n, f(10, True), fill=BEIGE, align=CENTER)
        box(ws, f"B{r}", lab, f(10, True, "Arial"), align=CENTER)
        box(ws, f"C{r}:D{r}", d, f(9, name="Arial"), align=LEFT)
        r += 1
    r += 1
    dv = DataValidation(type="list", formula1='"1,2,3,4"', allow_blank=True)
    dv.error = "1~4 중에서 선택하십시오."
    ws.add_data_validation(dv)
    data = [list(s) for s in SPI]
    if extra:
        data[2] = (data[2][0], data[2][1] + [extra])
    secs = []
    for si, (title, items) in enumerate(data, 1):
        box(ws, f"A{r}:D{r}", title, f(13, True), border=False)
        ws.row_dimensions[r].height = 22
        r += 1
        for col, h in zip("ABCD", ["No.", "지표명", "내용", "Rating"]):
            box(ws, f"{col}{r}", h, f(10, True, KFONT), fill=BEIGE, align=CENTER)
        r += 1
        start = r
        for no, name, contents in items:
            top = r
            for ct in contents:
                ws[f"C{r}"] = ct
                ws[f"C{r}"].font = f(9.5, name=KFONT)
                ws[f"C{r}"].alignment = LEFT
                ws[f"C{r}"].border = B
                ws[f"D{r}"].fill = INPUT
                ws[f"D{r}"].border = B
                ws[f"D{r}"].alignment = CENTER
                ws[f"D{r}"].font = f(11, True)
                dv.add(f"D{r}")
                nl = max(lines(ct, 52), 1)
                ws.row_dimensions[r].height = max(nl * 15 + 6, 22 if len(contents) > 1 else 15 * max(name.count("\n") + 1, nl) + 8)
                r += 1
            box(ws, f"A{top}:A{r-1}", no, f(10, True), fill=BEIGE, align=CENTER)
            box(ws, f"B{top}:B{r-1}", name, f(9.5, name=KFONT), align=LEFT)
            if len(contents) > 1:
                need = 15 * (name.count("\n") + 1) + 8
                tot = sum(ws.row_dimensions[x].height for x in range(top, r))
                if tot < need:
                    for x in range(top, r):
                        ws.row_dimensions[x].height = need / len(contents)
        secs.append((si, title, start, r - 1))
        r += 1
    last = r
    red = PatternFill("solid", fgColor="F8CBAD")
    ws.conditional_formatting.add(f"D4:D{last}", FormulaRule(formula=['AND(ISNUMBER(D4),D4<=2)'], fill=red))
    page_setup(ws, "안전성과지표 이행사항 확인", CL_FOOT, "REV. 1")
    ws.print_area = f"A1:D{last}"
    return dict(sections=secs, last=last)


# ---------------------------------------------------------------- QAR (별지 제1호 서식)
def build_qar(wb, cfg, cover, cl, spi):
    ws = wb.create_sheet("QAR")
    ws.sheet_view.showGridLines = False
    for col in "ABCDEFGHI":
        ws.column_dimensions[col].width = 11
    ws.column_dimensions["A"].width = 9
    CV = "'표지'!"

    def link(label):
        return f'=IF({CV}{cover[label]}="","",{CV}{cover[label]})'

    def label(rng, txt):
        box(ws, rng, txt, f(10, True), fill=BEIGE, align=CENTER)

    def val(rng, v, auto=False, fmt=None):
        c = box(ws, rng, v, f(10), fill=AUTO if auto else INPUT, align=CENTER)
        if fmt:
            c.number_format = fmt
        return c

    def heading(r, txt):
        box(ws, f"A{r}:I{r}", txt, f(13, True), border=False)
        ws.row_dimensions[r].height = 24

    # ---- form page 1 (cover)
    box(ws, "A1:I1", "■ 운항품질 업무 매뉴얼 [별지 제1호 서식]", f(10, name=KFONT), border=False)
    ws.row_dimensions[3].height = 50
    box(ws, "A3:I3", "QUALITY AUDIT REPORT", f(26, True, underline="single"), align=CENTER, border=False)
    for rr in range(4, 10):
        ws.row_dimensions[rr].height = 22
    ws.row_dimensions[10].height = 30
    ws.row_dimensions[11].height = 30
    label("A10:B10", "DATE")
    val("C10:E10", link("DATE"), True, "DD MMM YYYY")
    label("F10:G10", "AUDITOR")
    val("H10:I10", link("AUDITOR"), True)
    label("A11:B11", "AUDIT\nDIVISION")
    val("C11:E11", None)
    label("F11:G11", "AUDIT AREA")
    val("H11:I11", cfg["area"])
    ws.row_dimensions[13].height = 26
    box(ws, "A13:I13", "Flight Operations Quality Assurance", f(14, True), align=CENTER, border=False)
    img = XLImage(LOGO)
    img.width, img.height = 151, 83
    ws.add_image(img, "E14")
    for rr in range(14, 20):
        ws.row_dimensions[rr].height = 15
    ws.row_breaks.append(Break(id=19))

    # ---- form page 2
    r = 21
    box(ws, f"A{r}:I{r}", "QUALITY AUDIT REPORT", f(16, True, underline="single"), align=CENTER, border=False)
    ws.row_dimensions[r].height = 28
    r += 2
    heading(r, "1. General")
    r += 1
    label(f"A{r}:B{r}", "AUDIT DIVISION")
    val(f"C{r}:E{r}", '=IF(C11="","",C11)', True)
    label(f"F{r}:G{r}", "AUDIT NO.")
    val(f"H{r}:I{r}", None)
    ws.row_dimensions[r].height = 24
    r += 1
    label(f"A{r}:B{r}", "AUDIT AREA")
    val(f"C{r}:E{r}", '=IF(H11="","",H11)', True)
    label(f"F{r}:G{r}", "AUDITEE(S)")
    if cfg.get("auditee"):
        val(f"H{r}:I{r}", link(cfg["auditee"]), True)
    else:  # TEM: flight crew of observed flight
        fl, rt = cover["FLT NO."], cover["ROUTE"]
        val(f"H{r}:I{r}", f'=IF({CV}{fl}="","","Flight Crew / "&{CV}{fl}&IF({CV}{rt}="",""," ("&{CV}{rt}&")"))', True)
    ws.row_dimensions[r].height = 24

    # ---- 2. Summary
    r += 2
    heading(r, "2. Summary")
    r += 1
    if cfg.get("tem"):
        hdr = [("A", "B", "Section"), ("C", "C", "Items"), ("D", "D", "DA"), ("E", "E", "DI"), ("F", "F", "UD"),
               ("G", "G", "UAS"), ("H", "H", "AE"), ("I", "I", "IC")]
    else:
        hdr = [("A", "D", "Section"), ("E", "E", "Items"), ("F", "F", "S"), ("G", "G", "U"), ("H", "H", "N/A"),
               ("I", "I", "미평가")]
    for a, b_, t in hdr:
        box(ws, f"{a}{r}:{b_}{r}", t, f(10, True, KFONT if t == "미평가" else FONT), fill=BEIGE, align=CENTER)
    r += 1
    sum_start = r
    for sec in cl["sections"]:
        sid, title, s0, s1 = sec
        if cfg.get("tem"):
            box(ws, f"A{r}:B{r}", f"{sid}  {title.split(') ',1)[-1]}" if sid != "3" else "3  UAS", f(9), align=LEFT)
            box(ws, f"C{r}", f'=COUNTIF(Checklist!$K:$K,"{sid}")', f(10), fill=AUTO, align=CENTER)
            for col, src in zip("DEFGHI", "DEFGHI"):
                box(ws, f"{col}{r}", f'=COUNTIFS(Checklist!$K:$K,"{sid}",Checklist!${src}:${src},"<>")', f(10), fill=AUTO, align=CENTER)
        else:
            box(ws, f"A{r}:D{r}", f"{sid}. {title}", f(9), align=LEFT)
            box(ws, f"E{r}", f"=COUNTIF(Checklist!$H:$H,{sid})", f(10), fill=AUTO, align=CENTER)
            for col, v in zip("FGH", ["S", "U", "N/A"]):
                box(ws, f"{col}{r}", f'=COUNTIFS(Checklist!$H:$H,{sid},Checklist!$C:$C,"{v}")', f(10), fill=AUTO, align=CENTER)
            box(ws, f"I{r}", f"=E{r}-F{r}-G{r}-H{r}", f(10), fill=AUTO, align=CENTER)
        ws.row_dimensions[r].height = 18
        r += 1
    # total
    if cfg.get("tem"):
        box(ws, f"A{r}:B{r}", "TOTAL", f(10, True), fill=BEIGE, align=CENTER)
        for col in "CDEFGHI":
            box(ws, f"{col}{r}", f"=SUM({col}{sum_start}:{col}{r-1})", f(10, True), fill=AUTO, align=CENTER)
        tot = r
        r += 1
        box(ws, f"A{r}:I{r}",
            f'="Threat/Error/UAS "&C{tot}&"개 항목 중 표기: DA "&D{tot}&", DI "&E{tot}&", UD "&F{tot}&" / UAS "&G{tot}&", AE "&H{tot}&", IC "&I{tot}',
            f(10, True, KFONT), fill=AUTO, align=LEFT)
    else:
        box(ws, f"A{r}:D{r}", "TOTAL", f(10, True), fill=BEIGE, align=CENTER)
        for col in "EFGHI":
            box(ws, f"{col}{r}", f"=SUM({col}{sum_start}:{col}{r-1})", f(10, True), fill=AUTO, align=CENTER)
        tot = r
        r += 1
        box(ws, f"A{r}:I{r}",
            f'="총 "&E{tot}&"개 항목 중 S "&F{tot}&", U "&G{tot}&", N/A "&H{tot}&", 미평가 "&I{tot}&"  →  "&IF(I{tot}>0,"미평가 항목 있음",IF(G{tot}>0,"Finding "&G{tot}&"건","No Finding"))',
            f(10, True, KFONT), fill=AUTO, align=LEFT)
    ws.row_dimensions[r].height = 20
    if spi:
        r += 1
        rng = f"'안전성과지표'!$D$4:$D${spi['last']}"
        box(ws, f"A{r}:I{r}",
            f'="안전성과지표: 평가 "&COUNT({rng})&"건 / 평균 Rating "&IF(COUNT({rng})=0,"-",TEXT(AVERAGE({rng}),"0.0"))&" / Rating 1~2: "&COUNTIF({rng},"<=2")&"건"',
            f(10, True, KFONT), fill=AUTO, align=LEFT)
        ws.row_dimensions[r].height = 20
    r += 1
    box(ws, f"A{r}:I{r}", None, f(10, name=KFONT), fill=INPUT, align=TOPLEFT)
    ws.row_dimensions[r].height = 70

    # ---- 3. Findings / Observations
    r += 2
    heading(r, "3. Finding(s) / Observation(s)")
    r += 1
    box(ws, f"A{r}:I{r}", "Finding(s)", f(10, True), fill=BEIGE)
    r += 1
    NF = 10
    if cfg.get("tem"):
        sub = [("A", "A", "No."), ("B", "D", "Audit Item(s)"), ("E", "F", "Marked"), ("G", "I", "Comments")]
        cnt = 'MAX(Checklist!$L:$L)'
    else:
        sub = [("A", "A", "No."), ("B", "F", "Audit Item(s)"), ("G", "I", "Remarks")]
        cnt = 'COUNTIF(Checklist!$C:$C,"U")'
    for a, b_, t in sub:
        box(ws, f"{a}{r}:{b_}{r}", t, f(9, True), fill=BEIGE, align=CENTER)
    r += 1
    for k in range(1, NF + 1):
        if cfg.get("tem"):
            m = f"MATCH({k},Checklist!$L:$L,0)"
            box(ws, f"A{r}", f'=IFERROR(""&INDEX(Checklist!$A:$A,{m}),"")', f(9, True), fill=AUTO, align=CENTER)
            box(ws, f"B{r}:D{r}", f'=IFERROR(""&INDEX(Checklist!$B:$B,{m}),"")', f(9), fill=AUTO, align=LEFT)
            box(ws, f"E{r}:F{r}", f'=IFERROR(""&INDEX(Checklist!$M:$M,{m}),"")', f(9), fill=AUTO, align=CENTER)
            box(ws, f"G{r}:I{r}", f'=IFERROR(""&INDEX(Checklist!$J:$J,{m}),"")', f(9), fill=AUTO, align=LEFT)
        else:
            m = f"MATCH({k},Checklist!$I:$I,0)"
            box(ws, f"A{r}", f'=IFERROR(""&INDEX(Checklist!$A:$A,{m}),"")', f(9, True), fill=AUTO, align=CENTER)
            box(ws, f"B{r}:F{r}", f'=IFERROR(""&INDEX(Checklist!$B:$B,{m}),"")', f(9), fill=AUTO, align=LEFT)
            box(ws, f"G{r}:I{r}", f'=IFERROR(""&INDEX(Checklist!$F:$F,{m}),"")', f(9), fill=AUTO, align=LEFT)
        ws.row_dimensions[r].height = 22
        r += 1
    box(ws, f"A{r}:I{r}", f'=IF({cnt}>{NF},"※ 추가 "&({cnt}-{NF})&"건은 Checklist 시트 참조",IF({cnt}=0,"해당 없음 (자동 집계 기준)",""))',
        f(9, name=KFONT, color="C00000"), align=LEFT, border=False)
    r += 1
    box(ws, f"A{r}:I{r}", None, f(10, name=KFONT), fill=INPUT, align=TOPLEFT)
    ws.row_dimensions[r].height = 50
    ws.row_breaks.append(Break(id=r))
    r += 1
    box(ws, f"A{r}:I{r}", "Observation(s)", f(10, True), fill=BEIGE)
    r += 1
    if spi:
        box(ws, f"A{r}:I{r}", "안전성과지표 Rating 1~2 항목 (자동)", f(9, True, KFONT), align=LEFT)
        r += 1
        for a, b_, t in (("A", "A", "No."), ("B", "D", "지표명"), ("E", "H", "내용"), ("I", "I", "Rating")):
            box(ws, f"{a}{r}:{b_}{r}", t, f(9, True, KFONT), fill=BEIGE, align=CENTER)
        r += 1
        SP = "'안전성과지표'!"
        for k in range(1, 9):
            m = f"MATCH({k},{SP}$G:$G,0)"
            box(ws, f"A{r}", f'=IFERROR(""&INDEX({SP}$H:$H,{m}),"")', f(9, True), fill=AUTO, align=CENTER)
            box(ws, f"B{r}:D{r}", f'=IFERROR(""&INDEX({SP}$I:$I,{m}),"")', f(8.5, name=KFONT), fill=AUTO, align=LEFT)
            box(ws, f"E{r}:H{r}", f'=IFERROR(""&INDEX({SP}$C:$C,{m}),"")', f(8.5, name=KFONT), fill=AUTO, align=LEFT)
            box(ws, f"I{r}", f'=IFERROR(INDEX({SP}$D:$D,{m}),"")', f(10, True), fill=AUTO, align=CENTER)
            ws.row_dimensions[r].height = 26
            r += 1
    box(ws, f"A{r}:I{r}", None, f(10, name=KFONT), fill=INPUT, align=TOPLEFT)
    ws.row_dimensions[r].height = 90
    ws.row_breaks.append(Break(id=r))

    # ---- form page 3
    r += 2
    box(ws, f"A{r}:I{r}", "QUALITY AUDIT REPORT", f(16, True, underline="single"), align=CENTER, border=False)
    ws.row_dimensions[r].height = 28
    r += 2
    heading(r, "4. Evaluation for effectiveness of corrective action")
    r += 1
    for lab, h in (("CAR NO.", 24), ("Finding Description", 50), ("Corrective Action", 50),
                   ("Evaluation for continuity & effectiveness of corrective action", 60)):
        box(ws, f"A{r}:D{r}", lab, f(10, True), fill=BEIGE, align=LEFT)
        box(ws, f"E{r}:I{r}", None, f(10, name=KFONT), fill=INPUT, align=TOPLEFT)
        ws.row_dimensions[r].height = h
        r += 1
    r += 1
    heading(r, "5. Conclusion")
    r += 1
    box(ws, f"A{r}:I{r}", None, f(10, name=KFONT), fill=INPUT, align=TOPLEFT)
    ws.row_dimensions[r].height = 260
    r += 2
    box(ws, f"A{r}:I{r}", "The End of Audit", f(16, True), align=CENTER, border=False)
    ws.row_dimensions[r].height = 26
    page_setup(ws, None, QAR_FOOT, "REV. 3")
    ws.print_area = f"A1:I{r}"
    return ws


def build(cfg, fname):
    wb = Workbook()
    cover = build_cover(wb, cfg)
    cl = build_tem(wb, cfg) if cfg.get("tem") else build_su(wb, cfg)
    spi = build_spi(wb, SPI_TEM_EXTRA if cfg.get("tem") else None) if cfg.get("spi") else None
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 100
    wb.save(os.path.join(OUT, fname))
    print("saved", fname)


import copy
SIMI = copy.deepcopy(SIM)
SIMI.update(code="OQ-YY-06-XX", title="SIM INSTRUCTOR AUDIT CHECKLIST", area="SIM Instructor (SIM LIP)",
            fields=[("DATE", "PLACE"), ("AUDITOR", "AUDITEE\n(SIM LIP)")])
sec1 = SIMI["sections"][0][1]
sec1[0] = ("1.1", sec1[0][1], "FOTM 1.2.1.2", sec1[0][3])
sec1[15] = ("1.16", sec1[15][1], "FOTM 3.1.1.4.B\nFOTM 3.1.3.3", sec1[15][3])

GS = dict(
    code="OQ-YY-07-XX", title="Ground School AUDIT CHECKLIST", area="Ground School",
    fields=[("DATE", "PLACE"), ("AUDITOR", "SUBJECT")], spi=False,
    sections=[
        ("Ground School Training Elements", [
            ("1.1", "Classroom set-up", "", "ISM FLT 2.1.19"),
            ("1.2", "Training equipment", "", "ISM FLT 2.1.19"),
            ("1.3", "Required supporting documentation", "FCTTG 4.1.1.2 가.", "ISM FLT 2.1.19"),
            ("1.4", "Appropriate supporting materials", "FCTTG 4.1.1.2 가.", "ISM FLT 2.1.14"),
            ("1.5", "Data and materials current", "", "ISM FLT 2.1.14"),
            ("1.6", "Data and materials legible", "", "ISM FLT 2.1.19"),
            ("1.7", "Others", "", "ISM FLT 2.1.19"),
        ]),
        ("Introduction of Lesson", [
            ("2.1", "Purpose of lesson", "FCTTG 2.6.1.3", "ISM FLT 2.2.7"),
            ("2.2", "Objective of lesson", "FCTTG 2.6.1.3", "ISM FLT 2.2.7"),
            ("2.3", "Timetable", "FCTTG 2.6.1.3", "ISM FLT 2.2.7"),
            ("2.4", "Others", "FCTTG 2.6.1.3", "ISM FLT 2.2.7"),
        ]),
        ("Training Facilities", [
            ("3.1", "Instructor's appearance (professional, tidy, healthy)", "", "ISM FLT 2.1.20"),
            ("3.2", "Positive attitude to subject", "", "ISM FLT 2.1.20"),
            ("3.3", "Sincerity in delivery", "", "ISM FLT 2.1.20"),
            ("3.4", "Others", "", "ISM FLT 2.1.20"),
        ]),
        ("Execution of Training", [
            ("4.1", "Does content properly address the subject", "", "ISM FLT 2.1.27"),
            ("4.2", "Instructor has adequate knowledge / understanding of subject", "", "ISM FLT 2.1.27"),
            ("4.3", "Utilization of assisting materials and equipment", "", "ISM FLT 2.1.27"),
            ("4.4", "Does instructor utilize interactive training methods", "", "ISM FLT 2.1.27"),
            ("4.5", "Does instructor reinforce instruction by Interrogation", "", "ISM FLT 2.1.27"),
            ("4.6", "Does instructor summarize the lesson in conclusion", "", "ISM FLT 2.1.27"),
            ("4.7", "Is lesson delivered in English if any non-Korean trainees", "", "ISM FLT 3.1.2"),
            ("4.8", "Does instructor generate an atmosphere conductive to learning", "", "ISM FLT 2.1.27"),
            ("4.9", "Does instructor allow adequate breaks to reduce fatigue", "", "ISM FLT 2.1.27"),
            ("4.10", "Others", "", "ISM FLT 2.1.27"),
        ]),
        ("Lecture Skill", [
            ("5.1", "Use of Standard Vocabulary", "", "ISM FLT 3.1.2"),
            ("5.2", "Tone, Speed & Timing", "", "ISM FLT 2.1.20"),
            ("5.3", "Eye Contact", "", "ISM FLT 2.1.20"),
            ("5.4", "Others", "", "ISM FLT 2.1.20"),
        ]),
        ("Conclusion", [
            ("6.1", "Does instructor review major points", "", "ISM FLT 2.1.28"),
            ("6.2", "Is end of class test / evaluation appropriate", "FCTTG 2.6.1.4", "ISM FLT 2.1.28"),
            ("6.3", "Is supervision of closed book / unassisted examination", "FCTTG 2.6.1.4", "ISM FLT 2.1.28"),
            ("6.4", "Others", "", "ISM FLT 2.1.28"),
        ]),
        ("Training Environment & Facilities", [
            ("7.1", "Is the seating provided, comfortable and adequate", "", "ISM FLT 2.1.19"),
            ("7.2", "Is lecture room lighting adequate", "", "ISM FLT 2.1.19"),
            ("7.3", "Is the lecture room adequately ventilated & is the temperature controlled at a level that allow proper concentration", "", "ISM FLT 2.1.19"),
            ("7.4", "Are noise levels low enough to prevent interference with learning", "", "ISM FLT 2.1.19"),
            ("7.5", "Others", "", "ISM FLT 2.1.19"),
        ]),
    ],
)

SVC = dict(
    code="OQ-YY-08-XX", title="Simulator Service AUDIT CHECKLIST", area="Simulator Service",
    fields=[("DATE", "Organization"), ("AUDITOR", "AUDITEE")], spi=False, section_comments=False,
    sections=[
        ("General Organization / Management", [
            ("1.1", 'The operator of the aviation training institution (hereinafter referred to as the "operator") shall obtain a certificate of approval from the Minister of Land, Infrastructure and Transport for an aviation training institution including training operation standards.', "", "FSR 3.2"),
            ("1.2", "The operator shall maintain records related to the qualification requirements, appointment training, and regular proficiency check of flight instructors and evaluators of simulator", "", "FSR 3.5.4\nFSR 3.5.6"),
            ("1.3", "The operator shall assign the instructor a duty to train within 8 hours for 24 consecutive hours and within 6days or 40 hours for 7 consecutive days, excluding briefings before and after training.", "", "FSR 3.5.4"),
            ("1.4", "The operator shall receive a certificate of designation of a simulator and maintain records such as designated inspection, regular inspection, self-inspection, and daily maintenance records.", "FTTG 6.4.2", "ASA 39\nASFT 12, 13"),
            ("1.5", "The operator must have standardized training facilities, flight training equipment, and educational materials, and have procedures for periodic review and supplementation.", "", "ISM FLT 2.1.19"),
            ("1.6", "Operators shall reflect flight-related documents registered in Trinity Airways's flight safety document system in training and apply procedures and mutual verification procedures to ensure proper management, control, maintenance and use of electronic flight information (EFB).", "", "ISM FLT 1.6.1\nISM FLT 3.5.3\nFSR 3.2.7 E"),
            ("1.7", "The operator shall meet the qualification requirements of the Ministry of Land, Infrastructure and Transport for employees of aviation training institutions (installer, responsible manager, chief instructor, instructor, evaluator, etc.).", "", "ISM FLT 1.5.3\nFSR 3.5.3\nFSR 3.5.4\nFSR 3.5.6"),
            ("1.8", "Alternative procedures shall be provided if training is not properly performed due to failure of the simulator and flight training device.", "", "FSR 3.6.2 A 3)"),
            ("1.9", "The operator shall have a procedure for reviewing and supplementing Trinity Airways's opinions, which have been derived from problems and improvements in simulator training.", "FCTTG 6.4.3.1", ""),
        ]),
        ("Training Facilities", [
            ("2.1", "Does the operator ensure that the flight training equipment (including Mock-up and procedural training equipment) and training materials are reasonably reflected in the configuration and environment of the simulator that conduct training?", "", "ISM FLT 2.1.45"),
            ("2.2", "Does the operator require instructors and evaluators to record technical problems related to the operation of simulated flight simulators or flight simulator?", "", "ASFT 13"),
            ("2.3", "Does the operator verify and appropriately record the results of the Corrective Action performed on the recorded defects and performed an appropriate record?", "", "ASFT 13"),
            ("2.4", "Are training and examination, special training, and line-oriented flight training conducted by applying the minimum equipment list (MEL) of flight simulator?", "", "ISM FLT 2.1.46\nASFT 14"),
            ("2.5", "Does the operator notify Trinity Airways of Deferred items that do not interfere with training at mutually agreed intervals?", "", "FCTTG 7.3.4"),
            ("2.6", "Is education not being conducted under repetitive or continuous defects that lead to deterioration in the quality of training or examination?", "", "FCTTG 6.4.3.1"),
            ("2.7", "Did the operator properly guide the escape procedure and emergency contact network for emergency situations?", "FCTTG 6.4.2", ""),
        ]),
        ("Quality Assurance System", [
            ("3.1", "Does the operator have a quality assurance system for training and teaching techniques?", "", "FSR 3.4.4"),
            ("3.2", "The operator shall have a quality assurance system that periodically conducts audit and evaluation to comply with all regulations, meet specified operating requirements, identify areas requiring improvement, and identify risk factors.", "", "ISM FLT 1.10.1"),
            ("3.3", "The operator shall have sufficient number of audit plans, implementations, and personnel and organizations to complete within a specified period of time to meet the management objectives.", "", "ISM FLT 1.10.2"),
            ("3.4", "The operator shall have a procedure in which the main problems arising from the audit are subject to management review.", "", "ISM FLT 1.10.3"),
            ("3.5", "Operators shall have procedures for identifying root causes, planning and implementing corrective actions, and evaluating the effectiveness of improvement measures on findings that occur in audit.", "", "ISM FLT 1.10.4"),
            ("3.6", "Did the Quality Manager and Quality Auditor complete the initial education and maintenance training in accordance with the regulations?", "", "ISM FLT 1.10.2"),
            ("3.7", "Does the operator maintain records of finding and corrective action derived from the quality management system within the external service provider?", "", "ISM FLT 1.10.4"),
            ("3.8", "Flight operations safety and security requirements are being met by the operator.", "", "ISM FLT 1.11.2"),
            ("3.9", "Have employees cooperating with Trinity Airways completed SMS training provided by Trinity Airways?", "", "ISM FLT 2.5.2"),
        ]),
    ],
)

ALL = {
    "1": (TEM, "1. TEM(Threat and Error Management) Checklist Rev.1.xlsx"),
    "3": (LCP, "3. LCP AUDIT Checklist Rev.1.xlsx"),
    "4": (LIP, "4. LIP AUDIT Checklist Rev.1.xlsx"),
    "5": (SIM, "5. SIM Checker AUDIT Checklist Rev.1.xlsx"),
    "6": (SIMI, "6. SIM Instructor AUDIT Checklist Rev.1.xlsx"),
    "7": (GS, "7. Ground School AUDIT Checklist Rev.1.xlsx"),
    "8": (SVC, "8. Simulator Service AUDIT Checklist Rev.1.xlsx"),
}
if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    for k in (sys.argv[3:] or ALL):
        build(*ALL[k])
