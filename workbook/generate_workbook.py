"""
Generates Allo_Innoware_Recurring_Task_Tracker.xlsx ready for direct import into Google Sheets.

Run:
    python workbook/generate_workbook.py
"""

from datetime import date, datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule


HEADER_FILL = PatternFill("solid", fgColor="1E293B")
SUBHEADER_FILL = PatternFill("solid", fgColor="334155")
BANNER_FILL = PatternFill("solid", fgColor="0F172A")
INFO_FILL = PatternFill("solid", fgColor="EFF6FF")
INPUT_FILL = PatternFill("solid", fgColor="FEF9C3")
KPI_LABEL_FILL = PatternFill("solid", fgColor="F1F5F9")
KPI_VAL_FILL = PatternFill("solid", fgColor="FFFFFF")

WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color="0F172A")
BODY_FONT = Font(name="Calibri", size=10, color="1E293B")
MUTED_FONT = Font(name="Calibri", size=10, italic=True, color="475569")
KPI_FONT = Font(name="Calibri", size=16, bold=True, color="0F172A")

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def style_range(ws, min_col, min_row, max_col, max_row, font=None, fill=None, alignment=None, border=THIN_BORDER):
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if alignment:
                cell.alignment = alignment
            if border:
                cell.border = border


def set_col_widths(ws, widths):
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w


def add_status_cf(ws, cell_range):
    rules = [
        ("Escalated", "FEE2E2", "991B1B"),
        ("Manager Alerted", "FFEDD5", "9A3412"),
        ("Overdue", "FECACA", "7F1D1D"),
        ("Due Today", "FEF3C7", "92400E"),
        ("Due Soon", "DBEAFE", "1E40AF"),
        ("Scheduled", "DCFCE7", "166534"),
        ("Resolved", "DCFCE7", "166534"),
        ("Open", "FEE2E2", "991B1B"),
        ("PASS", "DCFCE7", "166534"),
        ("FAIL", "FEE2E2", "991B1B"),
    ]
    for label, bg, fg in rules:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(
                operator="equal",
                formula=[f'"{label}"'],
                fill=PatternFill("solid", fgColor=bg),
                font=Font(name="Calibri", size=10, bold=True, color=fg),
            ),
        )


def build_workbook(out_path: Path):
    wb = openpyxl.Workbook()
    today_str = date.today().isoformat()

    # ------------------------------------------------------------------
    # 1. Employee_Pending_View
    # ------------------------------------------------------------------
    ws_pending = wb.active
    ws_pending.title = "Employee_Pending_View"
    ws_pending.views.sheetView[0].showGridLines = True

    ws_pending.merge_cells("A1:L1")
    ws_pending["A1"] = "ALLO INNOWARE — EMPLOYEE PENDING TASKS & SINGLE-POINT COMPLETION"
    style_range(ws_pending, 1, 1, 12, 1, font=TITLE_FONT, fill=BANNER_FILL, alignment=Alignment(horizontal="left", vertical="center", indent=1), border=None)
    ws_pending.row_dimensions[1].height = 30

    ws_pending["A2"] = "Filter by Employee:"
    ws_pending["B2"] = "All Employees"
    ws_pending["D2"] = "Last Synced:"
    ws_pending["E2"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_pending["G2"] = "Pending Tasks:"
    ws_pending["H2"] = '=COUNTIF(A6:A200,"TSK-*")'
    style_range(ws_pending, 1, 2, 12, 2, font=BODY_FONT, fill=KPI_LABEL_FILL, alignment=Alignment(vertical="center"))
    ws_pending["A2"].font = SECTION_FONT
    ws_pending["B2"].fill = INPUT_FILL
    ws_pending["B2"].font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    ws_pending["H2"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws_pending.row_dimensions[2].height = 24

    dv_emp = DataValidation(type="list", formula1='"All Employees,Employee A,Employee B,Employee C,Employee D"', allow_blank=False)
    ws_pending.add_data_validation(dv_emp)
    dv_emp.add("B2")

    ws_pending.merge_cells("A3:L3")
    ws_pending["A3"] = (
        "HOW TO COMPLETE: (1) Portal Tasks -> Enter Ticket ID in Column I. "
        "(2) Daily Tasks -> Post update in WhatsApp group, then check Column J (and optionally add summary/link in Column I). "
        "System logs completion and schedules the next cycle automatically."
    )
    style_range(ws_pending, 1, 3, 12, 3, font=MUTED_FONT, fill=INFO_FILL, alignment=Alignment(horizontal="left", vertical="center", wrap_text=True))
    ws_pending.row_dimensions[3].height = 28
    ws_pending.row_dimensions[4].height = 8

    pending_headers = [
        "Task ID", "Cycle ID", "Task Name", "Assigned To", "Frequency",
        "Due Date", "Cutoff Time", "Status", "Enter Ticket ID / Proof",
        "Daily Done?", "Optional Notes", "Required Proof Type"
    ]
    ws_pending.append([])  # row 4
    ws_pending.append(pending_headers)  # row 5
    style_range(ws_pending, 1, 5, 12, 5, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_pending.row_dimensions[5].height = 26

    initial_pending = [
        ["TSK-001", "TSK-001-C001", "Daily Operations Update", "Employee A", "Daily (Working Days)", today_str, "18:00", "Due Today", "", False, "", "WhatsApp Update + Check Box (Col J)"],
        ["TSK-002", "TSK-002-C001", "Portal Task A", "Employee B", "Every 7 Days", today_str, "17:00", "Due Today", "", False, "", "Enter Ticket ID (Col I)"],
        ["TSK-003", "TSK-003-C001", "Portal Task B", "Employee C", "Every 15 Days", today_str, "17:00", "Due Today", "", False, "", "Enter Ticket ID (Col I)"],
        ["TSK-004", "TSK-004-C001", "Portal Task C", "Employee D", "Every 30 Days", today_str, "17:00", "Due Today", "", False, "", "Enter Ticket ID (Col I)"],
    ]
    for row in initial_pending:
        ws_pending.append(row)

    style_range(ws_pending, 1, 6, 8, 9, font=BODY_FONT, fill=KPI_VAL_FILL, alignment=Alignment(vertical="center"))
    style_range(ws_pending, 9, 6, 11, 9, font=BODY_FONT, fill=INPUT_FILL, alignment=Alignment(vertical="center"))
    style_range(ws_pending, 12, 6, 12, 9, font=MUTED_FONT, fill=KPI_VAL_FILL, alignment=Alignment(vertical="center"))
    add_status_cf(ws_pending, "H6:H100")
    ws_pending.freeze_panes = "A6"
    set_col_widths(ws_pending, [11, 16, 26, 15, 20, 13, 12, 16, 28, 13, 24, 30])

    # ------------------------------------------------------------------
    # 2. Manager_Dashboard
    # ------------------------------------------------------------------
    ws_mgr = wb.create_sheet("Manager_Dashboard")
    ws_mgr.merge_cells("A1:N1")
    ws_mgr["A1"] = "ALLO INNOWARE — MANAGER VISIBILITY & ACKNOWLEDGEMENT DASHBOARD"
    style_range(ws_mgr, 1, 1, 14, 1, font=TITLE_FONT, fill=BANNER_FILL, alignment=Alignment(horizontal="left", vertical="center", indent=1), border=None)
    ws_mgr.row_dimensions[1].height = 30
    ws_mgr.row_dimensions[2].height = 8

    kpi_headers = ["Active Tasks", "Due Today", "Overdue / Alerted", "Pending Manager Ack", "Escalated (L2)", "Completions Logged"]
    kpi_formulas = [
        "=COUNTIF(Task_Master!M2:M100,TRUE)",
        '=COUNTIFS(Task_Master!M2:M100,TRUE,Task_Master!O2:O100,"Due Today")',
        '=COUNTIF(Task_Master!O2:O100,"Overdue")+COUNTIF(Task_Master!O2:O100,"Manager Alerted")+COUNTIF(Task_Master!O2:O100,"Escalated")',
        '=COUNTIFS(Escalation_Log!M2:M200,"Open",Escalation_Log!H2:H200,FALSE)',
        '=COUNTIFS(Task_Master!M2:M100,TRUE,Task_Master!O2:O100,"Escalated")',
        "=COUNTA(Completion_Log!A2:A500)",
    ]
    for idx, (lbl, formula) in enumerate(zip(kpi_headers, kpi_formulas), start=1):
        ws_mgr.cell(row=3, column=idx, value=lbl)
        ws_mgr.cell(row=4, column=idx, value=formula)
    style_range(ws_mgr, 1, 3, 6, 3, font=WHITE_BOLD, fill=SUBHEADER_FILL, alignment=Alignment(horizontal="center", vertical="center"))
    style_range(ws_mgr, 1, 4, 6, 4, font=KPI_FONT, fill=KPI_VAL_FILL, alignment=Alignment(horizontal="center", vertical="center"))
    ws_mgr.row_dimensions[3].height = 22
    ws_mgr.row_dimensions[4].height = 30
    ws_mgr.row_dimensions[5].height = 10

    team_headers = ["Employee", "Active Tasks", "Due Today / Soon", "Overdue / Alerted", "Escalated (L2)", "Completed Cycles"]
    for idx, h in enumerate(team_headers, start=1):
        ws_mgr.cell(row=6, column=idx, value=h)
    style_range(ws_mgr, 1, 6, 6, 6, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center"))

    employees = ["Employee A", "Employee B", "Employee C", "Employee D"]
    for offset, emp in enumerate(employees):
        r = 7 + offset
        ws_mgr.cell(row=r, column=1, value=emp)
        ws_mgr.cell(row=r, column=2, value=f'=COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!M2:M100,TRUE)')
        ws_mgr.cell(row=r, column=3, value=f'=COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!O2:O100,"Due Today")+COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!O2:O100,"Due Soon")')
        ws_mgr.cell(row=r, column=4, value=f'=COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!O2:O100,"Overdue")+COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!O2:O100,"Manager Alerted")')
        ws_mgr.cell(row=r, column=5, value=f'=COUNTIFS(Task_Master!C2:C100,A{r},Task_Master!O2:O100,"Escalated")')
        ws_mgr.cell(row=r, column=6, value=f'=COUNTIF(Completion_Log!E2:E500,A{r})')
    style_range(ws_mgr, 1, 7, 6, 10, font=BODY_FONT, fill=KPI_VAL_FILL, alignment=Alignment(horizontal="center", vertical="center"))
    ws_mgr.row_dimensions[11].height = 10

    ws_mgr.merge_cells("A13:N13")
    ws_mgr["A13"] = "ACTIVE ALERTS & ESCALATIONS — Manager: Check Col J (Manager Ack?) and record follow-up action in Col M"
    style_range(ws_mgr, 1, 13, 14, 13, font=SECTION_FONT, fill=INFO_FILL, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws_mgr.row_dimensions[13].height = 24

    mgr_alert_headers = [
        "Alert ID", "Task ID", "Cycle ID", "Task Name", "Assigned To", "Due Date",
        "Alert Stage", "Sent At", "Unresolved Hours", "Manager Ack?",
        "Ack By", "Ack At", "Manager Action / Follow-up Note", "Resolution Status"
    ]
    for idx, h in enumerate(mgr_alert_headers, start=1):
        ws_mgr.cell(row=14, column=idx, value=h)
    style_range(ws_mgr, 1, 14, 14, 14, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_mgr.row_dimensions[14].height = 26
    add_status_cf(ws_mgr, "N15:N200")
    ws_mgr.freeze_panes = "A15"
    set_col_widths(ws_mgr, [12, 11, 16, 24, 15, 13, 24, 20, 16, 14, 22, 20, 32, 16])

    # ------------------------------------------------------------------
    # 3. Task_Master
    # ------------------------------------------------------------------
    ws_master = wb.create_sheet("Task_Master")
    master_headers = [
        "Task ID", "Task Name", "Assigned To", "Employee Email", "Manager Email",
        "Frequency Type", "Interval Days", "Schedule Anchor", "Window Days",
        "Cutoff Time (HH:MM)", "Proof Type", "Ticket Pattern", "Active",
        "Current Cycle Num", "Cycle Status", "Current Cycle ID", "Current Due Date",
        "Last Completed At", "Last Completed By", "Last Proof / Ticket ID",
        "L1 Alert Sent Cycle", "L2 Escalated Cycle", "Manager Ack Cycle"
    ]
    ws_master.append(master_headers)
    style_range(ws_master, 1, 1, len(master_headers), 1, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_master.row_dimensions[1].height = 28

    seed_tasks = [
        ["TSK-001", "Daily Operations Update", "Employee A", "emp.a@alloinnoware.example", "manager.ops@alloinnoware.example", "DAILY", 1, "WORKING_DAY", 0, "18:00", "WHATSAPP_CHECK", "", True, 1, "Due Today", "TSK-001-C001", today_str, "", "", "", "", "", ""],
        ["TSK-002", "Portal Task A", "Employee B", "emp.b@alloinnoware.example", "manager.ops@alloinnoware.example", "EVERY_N_DAYS", 7, "DUE_DATE", 2, "17:00", "TICKET_ID", "^[A-Za-z0-9_-]{3,}$", True, 1, "Due Today", "TSK-002-C001", today_str, "", "", "", "", "", ""],
        ["TSK-003", "Portal Task B", "Employee C", "emp.c@alloinnoware.example", "manager.ops@alloinnoware.example", "EVERY_N_DAYS", 15, "DUE_DATE", 3, "17:00", "TICKET_ID", "^[A-Za-z0-9_-]{3,}$", True, 1, "Due Today", "TSK-003-C001", today_str, "", "", "", "", "", ""],
        ["TSK-004", "Portal Task C", "Employee D", "emp.d@alloinnoware.example", "manager.ops@alloinnoware.example", "EVERY_N_DAYS", 30, "DUE_DATE", 3, "17:00", "TICKET_ID", "^[A-Za-z0-9_-]{3,}$", True, 1, "Due Today", "TSK-004-C001", today_str, "", "", "", "", "", ""],
    ]
    for r in seed_tasks:
        ws_master.append(r)
    style_range(ws_master, 1, 2, len(master_headers), 5, font=BODY_FONT, fill=KPI_VAL_FILL, alignment=Alignment(vertical="center"))
    add_status_cf(ws_master, "O2:O100")

    dv_freq = DataValidation(type="list", formula1='"DAILY,EVERY_N_DAYS"', allow_blank=False)
    dv_anchor = DataValidation(type="list", formula1='"WORKING_DAY,DUE_DATE,COMPLETION_DATE"', allow_blank=False)
    dv_proof = DataValidation(type="list", formula1='"WHATSAPP_CHECK,TICKET_ID"', allow_blank=False)
    ws_master.add_data_validation(dv_freq)
    ws_master.add_data_validation(dv_anchor)
    ws_master.add_data_validation(dv_proof)
    dv_freq.add("F2:F100")
    dv_anchor.add("H2:H100")
    dv_proof.add("K2:K100")

    ws_master.freeze_panes = "A2"
    set_col_widths(ws_master, [11, 24, 14, 28, 28, 15, 13, 16, 12, 16, 16, 22, 9, 14, 16, 16, 16, 20, 22, 22, 18, 18, 18])

    # ------------------------------------------------------------------
    # 4. Completion_Log
    # ------------------------------------------------------------------
    ws_comp = wb.create_sheet("Completion_Log")
    comp_headers = [
        "Log ID", "Task ID", "Cycle ID", "Task Name", "Assigned To", "Due Date",
        "Completed At", "Completed By", "Proof Type", "Ticket ID / Proof",
        "Notes", "Completion Channel", "SLA Result", "Next Cycle ID", "Next Due Date"
    ]
    ws_comp.append(comp_headers)
    style_range(ws_comp, 1, 1, len(comp_headers), 1, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_comp.row_dimensions[1].height = 26
    ws_comp.freeze_panes = "A2"
    set_col_widths(ws_comp, [12, 11, 16, 24, 14, 13, 20, 24, 16, 26, 26, 18, 22, 16, 14])

    # ------------------------------------------------------------------
    # 5. Escalation_Log
    # ------------------------------------------------------------------
    ws_esc = wb.create_sheet("Escalation_Log")
    esc_headers = [
        "Alert ID", "Idempotency Key", "Task ID", "Cycle ID", "Task Name", "Assigned To",
        "Due Date", "Manager Ack", "Alert Level", "Trigger Reason", "Sent To",
        "Sent At", "Resolution Status", "Ack By", "Ack At", "Manager Notes", "Resolved At"
    ]
    ws_esc.append(esc_headers)
    style_range(ws_esc, 1, 1, len(esc_headers), 1, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_esc.row_dimensions[1].height = 26
    add_status_cf(ws_esc, "M2:M300")
    ws_esc.freeze_panes = "A2"
    set_col_widths(ws_esc, [12, 26, 11, 16, 24, 14, 13, 13, 24, 34, 28, 20, 16, 22, 20, 28, 20])

    # ------------------------------------------------------------------
    # 6. Config
    # ------------------------------------------------------------------
    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Setting Key", "Value", "Description"])
    style_range(ws_cfg, 1, 1, 3, 1, font=WHITE_BOLD, fill=HEADER_FILL, alignment=Alignment(horizontal="center", vertical="center"))
    ws_cfg.row_dimensions[1].height = 26

    cfg_rows = [
        ["TIMEZONE", "Asia/Kolkata", "Operating timezone for cutoffs and timestamps"],
        ["WORKING_DAYS", "1,2,3,4,5,6", "JS getDay() values (1=Mon..6=Sat; 0=Sun excluded)"],
        ["HOLIDAYS", "2026-12-25,2027-01-26", "Comma-separated YYYY-MM-DD company holidays skipped by scheduler"],
        ["DEFAULT_MANAGER_EMAIL", "manager.ops@alloinnoware.example", "Fallback manager email if Task_Master Manager Email is blank"],
        ["LEADERSHIP_EMAILS", "founder@alloinnoware.example,coo@alloinnoware.example", "Comma-separated leadership escalation recipients"],
        ["DAILY_L1_GRACE_MINUTES", "30", "Minutes after Daily cutoff (18:00) before same-day L1 alert (18:30)"],
        ["DAILY_L2_UNACK_HOURS", "16", "Hours after Daily L1 alert before L2 escalation if unacknowledged (~10:30 next day)"],
        ["DAILY_L2_UNRESOLVED_HOURS", "19", "Hours after Daily cutoff before hard L2 escalation even if acknowledged (13:00 next day)"],
        ["PORTAL_L1_GRACE_MINUTES", "30", "Minutes after Portal cutoff (17:00) before same-day L1 alert (17:30)"],
        ["PORTAL_L2_UNACK_HOURS", "24", "Hours after Portal L1 alert before L2 escalation if unacknowledged"],
        ["PORTAL_L2_UNRESOLVED_HOURS", "48", "Hours after Portal cutoff before hard L2 escalation even if acknowledged"],
        ["WEBHOOK_SECRET", "ALLO-OPS-DEMO-SECRET", "Shared secret for optional WhatsApp/Form doPost() webhook"],
        ["DRY_RUN_EMAILS", "FALSE", "Set TRUE to suppress MailApp.sendEmail during sandbox testing"],
    ]
    for r in cfg_rows:
        ws_cfg.append(r)
    style_range(ws_cfg, 1, 2, 3, len(cfg_rows) + 1, font=BODY_FONT, fill=KPI_VAL_FILL, alignment=Alignment(vertical="center"))
    ws_cfg.freeze_panes = "A2"
    set_col_widths(ws_cfg, [28, 48, 64])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Generated workbook: {out_path}")


if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "Allo_Innoware_Recurring_Task_Tracker.xlsx"
    build_workbook(target)
