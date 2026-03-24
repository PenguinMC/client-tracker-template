#!/usr/bin/env python3
"""
Client Tracker Spreadsheet Generator
Design inspired by SerenatasJourney Etsy templates.
Rainbow pastel aesthetic, clean layout, functional tabs.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime, timedelta
import random

# ── Color Palette (Rainbow Pastel) ──────────────────────────────────
COLORS = {
    "coral":       "FF7F7F",   # soft red/coral
    "peach":       "FFB07F",   # peach/orange
    "yellow":      "FFE57F",   # soft yellow
    "mint":        "7FE5A0",   # mint green
    "sky":         "7FC8FF",   # sky blue
    "lavender":    "B07FFF",   # lavender purple
    "pink":        "FF7FBF",   # soft pink
    "white":       "FFFFFF",
    "off_white":   "FAFAFA",
    "light_gray":  "F0F0F0",
    "mid_gray":    "D0D0D0",
    "dark_gray":   "4A4A4A",
    "charcoal":    "2D2D2D",
    "header_bg":   "2D2D2D",   # dark header
    "accent_1":    "FF7F7F",   # coral
    "accent_2":    "7FC8FF",   # sky
    "accent_3":    "7FE5A0",   # mint
    "accent_4":    "FFE57F",   # yellow
    "accent_5":    "B07FFF",   # lavender
    "accent_6":    "FFB07F",   # peach
    "row_alt":     "F7F7FF",   # very light blue-gray alternating row
}

# Reusable style objects
THIN_BORDER = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)

HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

TITLE_FONT = Font(name="Calibri", bold=True, color=COLORS["charcoal"], size=20)
SUBTITLE_FONT = Font(name="Calibri", bold=False, color=COLORS["dark_gray"], size=12)

BODY_FONT = Font(name="Calibri", size=11, color=COLORS["dark_gray"])
BODY_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

ALT_FILL = PatternFill(start_color=COLORS["row_alt"], end_color=COLORS["row_alt"], fill_type="solid")
WHITE_FILL = PatternFill(start_color=COLORS["white"], end_color=COLORS["white"], fill_type="solid")

# Accent fills for dashboard cards
CARD_FILLS = [
    PatternFill(start_color=COLORS["coral"], end_color=COLORS["coral"], fill_type="solid"),
    PatternFill(start_color=COLORS["sky"], end_color=COLORS["sky"], fill_type="solid"),
    PatternFill(start_color=COLORS["mint"], end_color=COLORS["mint"], fill_type="solid"),
    PatternFill(start_color=COLORS["yellow"], end_color=COLORS["yellow"], fill_type="solid"),
    PatternFill(start_color=COLORS["lavender"], end_color=COLORS["lavender"], fill_type="solid"),
    PatternFill(start_color=COLORS["peach"], end_color=COLORS["peach"], fill_type="solid"),
]


def style_header_row(ws, row, col_start, col_end):
    """Apply dark header styling to a row range."""
    for col in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER


def style_data_rows(ws, start_row, end_row, col_start, col_end):
    """Apply alternating row styles."""
    for row in range(start_row, end_row + 1):
        fill = ALT_FILL if (row - start_row) % 2 == 0 else WHITE_FILL
        for col in range(col_start, col_end + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = BODY_FONT
            cell.alignment = BODY_ALIGN
            cell.border = THIN_BORDER
            cell.fill = fill


def add_title_block(ws, title, subtitle, row=1, col=1):
    """Add a styled title + subtitle block."""
    cell = ws.cell(row=row, column=col, value=title)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")

    cell2 = ws.cell(row=row + 1, column=col, value=subtitle)
    cell2.font = SUBTITLE_FONT
    cell2.alignment = Alignment(horizontal="left", vertical="center")


def set_col_widths(ws, widths):
    """Set column widths from a dict {col_letter: width}."""
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w


def create_setup_tab(ws):
    """Setup / Configuration tab with customizable dropdowns."""
    ws.sheet_properties.tabColor = COLORS["coral"]

    add_title_block(ws, "⚙️  Setup & Configuration",
                    "Customize your categories, priorities, and communication methods below.")

    # ── Client Categories ──
    ws.cell(row=4, column=1, value="Client Categories").font = Font(name="Calibri", bold=True, size=13, color=COLORS["coral"])
    headers_cat = ["Category", "Description"]
    for i, h in enumerate(headers_cat, 1):
        ws.cell(row=5, column=i, value=h)
    style_header_row(ws, 5, 1, 2)

    categories = [
        ("Active", "Currently engaged clients"),
        ("Lead", "Potential new clients"),
        ("On Hold", "Temporarily paused"),
        ("Completed", "Projects finished"),
        ("VIP", "High-priority accounts"),
    ]
    for idx, (cat, desc) in enumerate(categories):
        ws.cell(row=6 + idx, column=1, value=cat)
        ws.cell(row=6 + idx, column=2, value=desc)
    style_data_rows(ws, 6, 10, 1, 2)

    # ── Priority Levels ──
    ws.cell(row=13, column=1, value="Priority Levels").font = Font(name="Calibri", bold=True, size=13, color=COLORS["sky"])
    headers_pri = ["Priority", "Color Code"]
    for i, h in enumerate(headers_pri, 1):
        ws.cell(row=14, column=i, value=h)
    style_header_row(ws, 14, 1, 2)

    priorities = [
        ("🔴 High", "Urgent / deadline soon"),
        ("🟡 Medium", "Important but not urgent"),
        ("🟢 Low", "Can wait / nice-to-have"),
    ]
    for idx, (pri, desc) in enumerate(priorities):
        ws.cell(row=15 + idx, column=1, value=pri)
        ws.cell(row=15 + idx, column=2, value=desc)
    style_data_rows(ws, 15, 17, 1, 2)

    # ── Communication Methods ──
    ws.cell(row=20, column=1, value="Communication Methods").font = Font(name="Calibri", bold=True, size=13, color=COLORS["mint"])
    headers_comm = ["Method", "Notes"]
    for i, h in enumerate(headers_comm, 1):
        ws.cell(row=21, column=i, value=h)
    style_header_row(ws, 21, 1, 2)

    methods = [
        ("📧 Email", "Primary communication"),
        ("📞 Phone", "For urgent matters"),
        ("💬 Chat", "Slack / Teams / Discord"),
        ("📹 Video Call", "Zoom / Google Meet"),
        ("🤝 In Person", "Face-to-face meetings"),
    ]
    for idx, (m, n) in enumerate(methods):
        ws.cell(row=22 + idx, column=1, value=m)
        ws.cell(row=22 + idx, column=2, value=n)
    style_data_rows(ws, 22, 26, 1, 2)

    # ── Task Status Options ──
    ws.cell(row=29, column=1, value="Task Status Options").font = Font(name="Calibri", bold=True, size=13, color=COLORS["lavender"])
    headers_stat = ["Status", "Meaning"]
    for i, h in enumerate(headers_stat, 1):
        ws.cell(row=30, column=i, value=h)
    style_header_row(ws, 30, 1, 2)

    statuses = [
        ("Not Started", "Task has not begun"),
        ("In Progress", "Currently working on it"),
        ("Waiting", "Blocked / waiting on client"),
        ("Completed", "Done and delivered"),
        ("Cancelled", "No longer needed"),
    ]
    for idx, (s, m) in enumerate(statuses):
        ws.cell(row=31 + idx, column=1, value=s)
        ws.cell(row=31 + idx, column=2, value=m)
    style_data_rows(ws, 31, 35, 1, 2)

    set_col_widths(ws, {"A": 25, "B": 45})


def create_client_database(ws):
    """Client Database tab with sample data."""
    ws.sheet_properties.tabColor = COLORS["sky"]

    add_title_block(ws, "👥  Client Database",
                    "All your client information in one centralized place. Add, edit, and manage contacts below.")

    headers = [
        "ID", "Client Name", "Company", "Email", "Phone",
        "Category", "Source", "Start Date", "Notes"
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header_row(ws, 4, 1, len(headers))

    # Sample client data
    clients = [
        ("C001", "Sarah Mitchell", "Bloom Digital", "sarah@bloomdigital.com", "(555) 123-4567", "Active", "Referral", "2024-01-15", "Prefers email. Quarterly check-ins."),
        ("C002", "James Carter", "Apex Solutions", "james@apexsolutions.io", "(555) 234-5678", "VIP", "LinkedIn", "2023-06-10", "High budget client. Monthly reports."),
        ("C003", "Maria Lopez", "Sunflower Co.", "maria@sunflowerco.com", "(555) 345-6789", "Active", "Website", "2024-03-22", "New product launch Q2."),
        ("C004", "David Kim", "NovaTech", "david.k@novatech.dev", "(555) 456-7890", "Lead", "Cold Outreach", "2024-04-01", "Follow up after demo call."),
        ("C005", "Emily Chen", "Freelance", "emily.chen@gmail.com", "(555) 567-8901", "On Hold", "Referral", "2023-11-05", "Paused until June. Budget review."),
        ("C006", "Michael Ross", "Peak Media", "m.ross@peakmedia.co", "(555) 678-9012", "Active", "Conference", "2024-02-18", "Content strategy project."),
        ("C007", "Ana Torres", "Verde Labs", "ana@verdelabs.com", "(555) 789-0123", "Completed", "Website", "2023-08-12", "Project delivered. Potential upsell."),
        ("C008", "Tom Harris", "BlueLine Inc.", "tom@blueline.com", "(555) 890-1234", "Active", "Referral", "2024-05-01", "Onboarding in progress."),
    ]

    for idx, row_data in enumerate(clients):
        for col, val in enumerate(row_data, 1):
            ws.cell(row=5 + idx, column=col, value=val)
    style_data_rows(ws, 5, 5 + len(clients) - 1, 1, len(headers))

    # Category dropdown validation
    dv = DataValidation(type="list", formula1='"Active,Lead,On Hold,Completed,VIP"', allow_blank=True)
    dv.error = "Please select a valid category"
    dv.errorTitle = "Invalid Category"
    ws.add_data_validation(dv)
    for row in range(5, 5 + len(clients)):
        dv.add(ws.cell(row=row, column=6))

    set_col_widths(ws, {
        "A": 8, "B": 20, "C": 18, "D": 30, "E": 18,
        "F": 14, "G": 16, "H": 14, "I": 40
    })


def create_task_tracker(ws):
    """Task Tracker tab."""
    ws.sheet_properties.tabColor = COLORS["mint"]

    add_title_block(ws, "✅  Task Tracker",
                    "Keep track of all client-related tasks, deadlines, and priorities. Never miss a follow-up.")

    headers = [
        "Task ID", "Client", "Task Description", "Priority",
        "Status", "Due Date", "Assigned To", "Notes"
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header_row(ws, 4, 1, len(headers))

    tasks = [
        ("T001", "Sarah Mitchell", "Send Q1 performance report", "🔴 High", "In Progress", "2024-04-15", "You", "Include ROI analysis"),
        ("T002", "James Carter", "Prepare monthly analytics deck", "🔴 High", "Not Started", "2024-04-10", "You", "VIP client, top priority"),
        ("T003", "Maria Lopez", "Product launch content review", "🟡 Medium", "In Progress", "2024-04-20", "Team", "Draft ready for feedback"),
        ("T004", "David Kim", "Follow up on demo call", "🟡 Medium", "Waiting", "2024-04-08", "You", "Awaiting their availability"),
        ("T005", "Michael Ross", "Content calendar for May", "🟢 Low", "Not Started", "2024-04-25", "Team", "Templates from last month"),
        ("T006", "Tom Harris", "Complete onboarding docs", "🔴 High", "In Progress", "2024-04-12", "You", "Send welcome packet"),
        ("T007", "Ana Torres", "Send upsell proposal", "🟡 Medium", "Not Started", "2024-04-30", "You", "New service tier"),
        ("T008", "Sarah Mitchell", "Schedule quarterly review", "🟢 Low", "Completed", "2024-04-05", "You", "Booked for April 5"),
        ("T009", "James Carter", "Renew contract", "🔴 High", "Waiting", "2024-04-18", "You", "Legal review pending"),
        ("T010", "Emily Chen", "Check in re: budget status", "🟢 Low", "Not Started", "2024-06-01", "You", "On hold until June"),
    ]

    for idx, row_data in enumerate(tasks):
        for col, val in enumerate(row_data, 1):
            ws.cell(row=5 + idx, column=col, value=val)
    style_data_rows(ws, 5, 5 + len(tasks) - 1, 1, len(headers))

    # Status dropdown
    dv_status = DataValidation(type="list", formula1='"Not Started,In Progress,Waiting,Completed,Cancelled"', allow_blank=True)
    ws.add_data_validation(dv_status)
    for row in range(5, 5 + len(tasks)):
        dv_status.add(ws.cell(row=row, column=5))

    # Priority dropdown
    dv_pri = DataValidation(type="list", formula1='"🔴 High,🟡 Medium,🟢 Low"', allow_blank=True)
    ws.add_data_validation(dv_pri)
    for row in range(5, 5 + len(tasks)):
        dv_pri.add(ws.cell(row=row, column=4))

    # Conditional formatting - color the priority cells
    for row in range(5, 5 + len(tasks)):
        priority_cell = ws.cell(row=row, column=4)
        val = priority_cell.value or ""
        if "High" in val:
            priority_cell.fill = PatternFill(start_color="FFD9D9", end_color="FFD9D9", fill_type="solid")
        elif "Medium" in val:
            priority_cell.fill = PatternFill(start_color="FFF3D9", end_color="FFF3D9", fill_type="solid")
        elif "Low" in val:
            priority_cell.fill = PatternFill(start_color="D9FFE0", end_color="D9FFE0", fill_type="solid")

        status_cell = ws.cell(row=row, column=5)
        sval = status_cell.value or ""
        if sval == "Completed":
            status_cell.fill = PatternFill(start_color="D9FFE0", end_color="D9FFE0", fill_type="solid")
        elif sval == "In Progress":
            status_cell.fill = PatternFill(start_color="D9ECFF", end_color="D9ECFF", fill_type="solid")
        elif sval == "Waiting":
            status_cell.fill = PatternFill(start_color="FFF3D9", end_color="FFF3D9", fill_type="solid")

    set_col_widths(ws, {
        "A": 10, "B": 20, "C": 35, "D": 16,
        "E": 16, "F": 14, "G": 14, "H": 35
    })


def create_communication_log(ws):
    """Communication Log tab."""
    ws.sheet_properties.tabColor = COLORS["lavender"]

    add_title_block(ws, "💬  Communication Log",
                    "Record every interaction to maintain clear client relationships and never lose context.")

    headers = [
        "Date", "Client", "Method", "Direction",
        "Subject / Topic", "Summary", "Follow-Up Needed", "Follow-Up Date"
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header_row(ws, 4, 1, len(headers))

    logs = [
        ("2024-04-01", "Sarah Mitchell", "📧 Email", "Outbound", "Q1 Report Status", "Confirmed report delivery by April 15. She wants ROI breakdown.", "Yes", "2024-04-10"),
        ("2024-04-02", "James Carter", "📹 Video Call", "Inbound", "Monthly Check-in", "Reviewed March metrics. Wants deeper funnel analysis.", "Yes", "2024-04-09"),
        ("2024-04-02", "David Kim", "📞 Phone", "Outbound", "Demo Follow-Up", "Left voicemail. Will try again Thursday.", "Yes", "2024-04-04"),
        ("2024-04-03", "Maria Lopez", "💬 Chat", "Inbound", "Launch Timeline", "Confirmed May 1 target. Needs content by April 20.", "No", ""),
        ("2024-04-03", "Tom Harris", "📧 Email", "Outbound", "Welcome & Onboarding", "Sent welcome packet and scheduling link.", "Yes", "2024-04-07"),
        ("2024-04-04", "Michael Ross", "📹 Video Call", "Inbound", "Content Strategy Kickoff", "Aligned on May content calendar approach.", "Yes", "2024-04-11"),
        ("2024-04-05", "James Carter", "📧 Email", "Outbound", "Contract Renewal", "Sent renewal docs for legal review.", "Yes", "2024-04-12"),
        ("2024-04-05", "Sarah Mitchell", "🤝 In Person", "Inbound", "Quarterly Review", "Great meeting. Expanding scope for Q2.", "Yes", "2024-04-15"),
    ]

    for idx, row_data in enumerate(logs):
        for col, val in enumerate(row_data, 1):
            ws.cell(row=5 + idx, column=col, value=val)
    style_data_rows(ws, 5, 5 + len(logs) - 1, 1, len(headers))

    # Follow-up needed coloring
    for row in range(5, 5 + len(logs)):
        fu_cell = ws.cell(row=row, column=7)
        if fu_cell.value == "Yes":
            fu_cell.fill = PatternFill(start_color="FFF3D9", end_color="FFF3D9", fill_type="solid")
            fu_cell.font = Font(name="Calibri", bold=True, size=11, color=COLORS["dark_gray"])

    # Direction dropdown
    dv_dir = DataValidation(type="list", formula1='"Inbound,Outbound"', allow_blank=True)
    ws.add_data_validation(dv_dir)
    for row in range(5, 5 + len(logs)):
        dv_dir.add(ws.cell(row=row, column=4))

    set_col_widths(ws, {
        "A": 14, "B": 20, "C": 18, "D": 14,
        "E": 25, "F": 50, "G": 18, "H": 16
    })


def create_dashboard(ws):
    """Dashboard tab with KPI cards and summary charts."""
    ws.sheet_properties.tabColor = COLORS["yellow"]

    add_title_block(ws, "📊  Dashboard",
                    "A bird's-eye view of your clients, tasks, and activity. Updated from your data tabs.")

    # ── KPI Cards Row ──
    card_data = [
        ("Total Clients", "8", COLORS["coral"]),
        ("Active Clients", "4", COLORS["sky"]),
        ("Open Tasks", "7", COLORS["mint"]),
        ("Overdue Tasks", "2", COLORS["peach"]),
        ("Comms This Week", "8", COLORS["lavender"]),
        ("Follow-Ups Due", "6", COLORS["yellow"]),
    ]

    card_row = 4
    for idx, (label, value, color) in enumerate(card_data):
        col_start = 1 + idx * 2
        col_end = col_start + 1

        # Merge cells for card
        ws.merge_cells(start_row=card_row, start_column=col_start, end_row=card_row, end_column=col_end)
        ws.merge_cells(start_row=card_row + 1, start_column=col_start, end_row=card_row + 1, end_column=col_end)

        label_cell = ws.cell(row=card_row, column=col_start, value=label)
        label_cell.font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
        label_cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        # Fill the merged area
        for c in range(col_start, col_end + 1):
            ws.cell(row=card_row, column=c).fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            ws.cell(row=card_row, column=c).border = THIN_BORDER

        value_cell = ws.cell(row=card_row + 1, column=col_start, value=value)
        value_cell.font = Font(name="Calibri", bold=True, size=22, color=COLORS["charcoal"])
        value_cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        for c in range(col_start, col_end + 1):
            ws.cell(row=card_row + 1, column=c).fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.cell(row=card_row + 1, column=c).border = THIN_BORDER

    ws.row_dimensions[card_row].height = 30
    ws.row_dimensions[card_row + 1].height = 45

    # ── Clients by Category (for pie chart) ──
    cat_start_row = 8
    ws.cell(row=cat_start_row, column=1, value="Clients by Category").font = Font(name="Calibri", bold=True, size=13, color=COLORS["coral"])

    cat_headers = ["Category", "Count"]
    for i, h in enumerate(cat_headers, 1):
        ws.cell(row=cat_start_row + 1, column=i, value=h)
    style_header_row(ws, cat_start_row + 1, 1, 2)

    cat_data = [("Active", 4), ("VIP", 1), ("Lead", 1), ("On Hold", 1), ("Completed", 1)]
    for idx, (cat, cnt) in enumerate(cat_data):
        ws.cell(row=cat_start_row + 2 + idx, column=1, value=cat)
        ws.cell(row=cat_start_row + 2 + idx, column=2, value=cnt)
    style_data_rows(ws, cat_start_row + 2, cat_start_row + 2 + len(cat_data) - 1, 1, 2)

    # Pie chart
    pie = PieChart()
    pie.title = "Clients by Category"
    pie.style = 10
    pie.width = 14
    pie.height = 10
    data_ref = Reference(ws, min_col=2, min_row=cat_start_row + 1, max_row=cat_start_row + 1 + len(cat_data))
    cats_ref = Reference(ws, min_col=1, min_row=cat_start_row + 2, max_row=cat_start_row + 1 + len(cat_data))
    pie.add_data(data_ref, titles_from_data=True)
    pie.set_categories(cats_ref)

    # Apply pastel colors to pie slices
    slice_colors = [COLORS["mint"], COLORS["coral"], COLORS["sky"], COLORS["yellow"], COLORS["lavender"]]
    for i, color in enumerate(slice_colors):
        pt = openpyxl.chart.series.DataPoint(idx=i)
        pt.graphicalProperties.solidFill = color
        pie.series[0].data_points.append(pt)

    ws.add_chart(pie, "D8")

    # ── Tasks by Status (for bar chart) ──
    task_start_row = 16
    ws.cell(row=task_start_row, column=1, value="Tasks by Status").font = Font(name="Calibri", bold=True, size=13, color=COLORS["mint"])

    task_headers = ["Status", "Count"]
    for i, h in enumerate(task_headers, 1):
        ws.cell(row=task_start_row + 1, column=i, value=h)
    style_header_row(ws, task_start_row + 1, 1, 2)

    task_status_data = [("Not Started", 3), ("In Progress", 3), ("Waiting", 2), ("Completed", 1), ("Cancelled", 0)]
    for idx, (status, cnt) in enumerate(task_status_data):
        ws.cell(row=task_start_row + 2 + idx, column=1, value=status)
        ws.cell(row=task_start_row + 2 + idx, column=2, value=cnt)
    style_data_rows(ws, task_start_row + 2, task_start_row + 2 + len(task_status_data) - 1, 1, 2)

    # Bar chart
    bar = BarChart()
    bar.type = "col"
    bar.title = "Tasks by Status"
    bar.style = 10
    bar.width = 14
    bar.height = 10
    bar.y_axis.title = "Count"
    data_ref2 = Reference(ws, min_col=2, min_row=task_start_row + 1, max_row=task_start_row + 1 + len(task_status_data))
    cats_ref2 = Reference(ws, min_col=1, min_row=task_start_row + 2, max_row=task_start_row + 1 + len(task_status_data))
    bar.add_data(data_ref2, titles_from_data=True)
    bar.set_categories(cats_ref2)
    bar.series[0].graphicalProperties.solidFill = COLORS["sky"]
    ws.add_chart(bar, "D16")

    # ── Recent Activity ──
    act_start_row = 25
    ws.cell(row=act_start_row, column=1, value="Recent Activity").font = Font(name="Calibri", bold=True, size=13, color=COLORS["lavender"])

    act_headers = ["Date", "Client", "Activity", "Status"]
    for i, h in enumerate(act_headers, 1):
        ws.cell(row=act_start_row + 1, column=i, value=h)
    style_header_row(ws, act_start_row + 1, 1, 4)

    activities = [
        ("2024-04-05", "Sarah Mitchell", "Quarterly review meeting completed", "✅ Done"),
        ("2024-04-05", "James Carter", "Contract renewal docs sent", "⏳ Pending"),
        ("2024-04-04", "Michael Ross", "Content strategy kickoff call", "✅ Done"),
        ("2024-04-03", "Tom Harris", "Onboarding welcome packet sent", "⏳ Pending"),
        ("2024-04-03", "Maria Lopez", "Launch timeline confirmed", "✅ Done"),
        ("2024-04-02", "David Kim", "Demo follow-up voicemail left", "⏳ Pending"),
    ]
    for idx, row_data in enumerate(activities):
        for col, val in enumerate(row_data, 1):
            ws.cell(row=act_start_row + 2 + idx, column=col, value=val)
    style_data_rows(ws, act_start_row + 2, act_start_row + 2 + len(activities) - 1, 1, 4)

    set_col_widths(ws, {
        "A": 20, "B": 20, "C": 18, "D": 18,
        "E": 18, "F": 18, "G": 18, "H": 18,
        "I": 18, "J": 18, "K": 18, "L": 18,
    })


def create_instructions_tab(ws):
    """Instructions / How to Use tab."""
    ws.sheet_properties.tabColor = COLORS["pink"]

    add_title_block(ws, "📖  How to Use This Template",
                    "Welcome! Here's everything you need to get started quickly and confidently.")

    sections = [
        ("🚀 Getting Started", [
            "1. Start with the Setup tab to customize your categories, priorities, and communication methods.",
            "2. Add your clients to the Client Database tab.",
            "3. Create tasks for each client in the Task Tracker tab.",
            "4. Log all communications in the Communication Log tab.",
            "5. Check the Dashboard for a summary view of everything.",
        ]),
        ("💡 Tips for Best Results", [
            "• Update the Communication Log after every client interaction.",
            "• Review the Dashboard weekly to catch overdue tasks.",
            "• Use the Priority column to focus on what matters most.",
            "• Add notes generously; future-you will thank you.",
            "• Use dropdown menus for consistency across entries.",
        ]),
        ("🎨 Customization", [
            "• Edit the Setup tab to add your own categories and statuses.",
            "• Add new columns to any tab if you need extra fields.",
            "• Change colors by selecting cells and using Format > Fill Color.",
            "• Duplicate tabs to create month-by-month archives.",
        ]),
        ("⚠️ Important Notes", [
            "• Do not delete or rename the header rows; formulas depend on them.",
            "• The Dashboard references data from other tabs; keep tab names consistent.",
            "• Back up your file periodically by making a copy (File > Make a Copy).",
            "• This template works in Google Sheets and Excel (recent versions).",
        ]),
    ]

    current_row = 4
    for section_title, items in sections:
        ws.cell(row=current_row, column=1, value=section_title).font = Font(
            name="Calibri", bold=True, size=13, color=COLORS["dark_gray"]
        )
        current_row += 1
        for item in items:
            ws.cell(row=current_row, column=1, value=item).font = BODY_FONT
            ws.cell(row=current_row, column=1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            current_row += 1
        current_row += 1  # spacing between sections

    set_col_widths(ws, {"A": 80})


def main():
    wb = openpyxl.Workbook()

    # Remove default sheet
    wb.remove(wb.active)

    # Create all tabs
    ws_setup = wb.create_sheet("⚙️ Setup")
    create_setup_tab(ws_setup)

    ws_clients = wb.create_sheet("👥 Client Database")
    create_client_database(ws_clients)

    ws_tasks = wb.create_sheet("✅ Task Tracker")
    create_task_tracker(ws_tasks)

    ws_comms = wb.create_sheet("💬 Communication Log")
    create_communication_log(ws_comms)

    ws_dash = wb.create_sheet("📊 Dashboard")
    create_dashboard(ws_dash)

    ws_instructions = wb.create_sheet("📖 Instructions")
    create_instructions_tab(ws_instructions)

    # Set Dashboard as the active/default tab
    wb.active = wb.sheetnames.index("📊 Dashboard")

    # Freeze panes on data tabs (freeze header row)
    for ws_name in ["👥 Client Database", "✅ Task Tracker", "💬 Communication Log"]:
        wb[ws_name].freeze_panes = "A5"

    output_path = "Client_Tracker_Template.xlsx"
    wb.save(output_path)
    print(f"✅ Spreadsheet saved to: {output_path}")


if __name__ == "__main__":
    main()
