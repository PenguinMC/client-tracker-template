#!/usr/bin/env python3
"""
All-in-One Service Business Manager Spreadsheet
Design matched to SerenatasJourney Etsy listing.
Pastel rainbow column headers, clean white backgrounds, 16 tabs.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers, NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import PieChart, BarChart, Reference, LineChart
from openpyxl.chart.series import DataPoint
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime, timedelta
import calendar

# ── Color Palette (Pastel Rainbow matching Serenatas) ───────────────
# These are the soft pastel header colors visible in the screenshots
P = {
    # Column header pastels (cycling rainbow)
    "h_pink":      "F8C8DC",   # soft pink
    "h_peach":     "FDDCB5",   # soft peach/orange
    "h_yellow":    "FFF2CC",   # soft yellow
    "h_green":     "D5F5E3",   # soft mint green
    "h_blue":      "D6EAF8",   # soft sky blue
    "h_lavender":  "E8DAEF",   # soft lavender
    "h_rose":      "FADBD8",   # soft rose
    "h_sage":      "D5F5E3",   # sage green
    # Tab accent colors
    "tab_pink":    "F1948A",
    "tab_peach":   "F0B27A",
    "tab_yellow":  "F9E79F",
    "tab_green":   "82E0AA",
    "tab_blue":    "85C1E9",
    "tab_lavender":"BB8FCE",
    "tab_rose":    "F1948A",
    "tab_sage":    "76D7C4",
    # UI colors
    "white":       "FFFFFF",
    "off_white":   "FDFEFE",
    "light_gray":  "F2F3F4",
    "border":      "E5E7E9",
    "mid_gray":    "D5D8DC",
    "text_dark":   "2C3E50",
    "text_med":    "566573",
    "text_light":  "ABB2B9",
    # Status colors (very soft)
    "status_green":  "D5F5E3",
    "status_yellow": "FEF9E7",
    "status_orange": "FDEBD0",
    "status_red":    "FADBD8",
    "status_blue":   "D6EAF8",
    "status_purple": "E8DAEF",
    # Dashboard card backgrounds
    "card_pink":   "F8C8DC",
    "card_peach":  "FDDCB5",
    "card_mint":   "D5F5E3",
    "card_blue":   "D6EAF8",
    "card_lavender":"E8DAEF",
    "card_yellow": "FFF2CC",
}

# Rainbow header color cycle
HEADER_COLORS = [
    P["h_pink"], P["h_peach"], P["h_yellow"], P["h_green"],
    P["h_blue"], P["h_lavender"], P["h_rose"], P["h_sage"],
]

THIN_BORDER = Border(
    left=Side(style="thin", color=P["border"]),
    right=Side(style="thin", color=P["border"]),
    top=Side(style="thin", color=P["border"]),
    bottom=Side(style="thin", color=P["border"]),
)

MEDIUM_BORDER_BOTTOM = Border(
    bottom=Side(style="medium", color=P["mid_gray"]),
)

# ── Helper Functions ────────────────────────────────────────────────

def pastel_header(ws, row, headers, col_start=1, row_height=28):
    """Apply pastel rainbow colored headers (each column a different pastel)."""
    ws.row_dimensions[row].height = row_height
    for i, h in enumerate(headers):
        col = col_start + i
        cell = ws.cell(row=row, column=col, value=h)
        color = HEADER_COLORS[i % len(HEADER_COLORS)]
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        cell.font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def style_rows(ws, start_row, end_row, col_start, col_end):
    """Style data rows with white bg and light borders."""
    for row in range(start_row, end_row + 1):
        ws.row_dimensions[row].height = 22
        for col in range(col_start, col_end + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=10, color=P["text_dark"])
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER
            cell.fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")


def title_cell(ws, row, col, text, size=16, color=None):
    """Create a title cell."""
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(name="Calibri", bold=True, size=size, color=color or P["text_dark"])
    cell.alignment = Alignment(horizontal="left", vertical="center")
    return cell


def subtitle_cell(ws, row, col, text, size=10):
    """Create a subtitle/description cell."""
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(name="Calibri", size=size, color=P["text_med"])
    cell.alignment = Alignment(horizontal="left", vertical="center")
    return cell


def kpi_card(ws, row, col, label, value, color_key, width=2):
    """Create a KPI summary card (2 cols wide)."""
    color = P[color_key]
    # Label row
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + width - 1)
    label_cell = ws.cell(row=row, column=col, value=label)
    label_cell.font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    label_cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(col, col + width):
        ws.cell(row=row, column=c).fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        ws.cell(row=row, column=c).border = THIN_BORDER

    # Value row
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col + width - 1)
    val_cell = ws.cell(row=row+1, column=col, value=value)
    val_cell.font = Font(name="Calibri", bold=True, size=18, color=P["text_dark"])
    val_cell.fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
    val_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(col, col + width):
        ws.cell(row=row+1, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        ws.cell(row=row+1, column=c).border = THIN_BORDER


def status_fill(status):
    """Return a fill based on status text."""
    s = (status or "").lower()
    if s in ("completed", "done", "paid", "active", "reconciled"):
        return PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
    elif s in ("in progress", "pending", "partial"):
        return PatternFill(start_color=P["status_blue"], end_color=P["status_blue"], fill_type="solid")
    elif s in ("waiting", "on hold", "draft", "overdue"):
        return PatternFill(start_color=P["status_yellow"], end_color=P["status_yellow"], fill_type="solid")
    elif s in ("cancelled", "lost", "unpaid"):
        return PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
    elif s in ("high", "urgent"):
        return PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
    elif s in ("medium", "normal"):
        return PatternFill(start_color=P["status_orange"], end_color=P["status_orange"], fill_type="solid")
    elif s in ("low"):
        return PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
    return None


def color_status_cells(ws, start_row, end_row, status_cols):
    """Apply status coloring to specific columns."""
    for row in range(start_row, end_row + 1):
        for col in status_cols:
            cell = ws.cell(row=row, column=col)
            fill = status_fill(cell.value)
            if fill:
                cell.fill = fill


def set_widths(ws, widths_dict):
    for letter, w in widths_dict.items():
        ws.column_dimensions[letter].width = w


# ── Tab 1: Instructions ─────────────────────────────────────────────

def create_instructions(ws):
    ws.sheet_properties.tabColor = P["tab_yellow"]
    ws.sheet_view.showGridLines = False

    # Title block with soft background
    for row in range(1, 4):
        for col in range(1, 10):
            ws.cell(row=row, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")

    title_cell(ws, 1, 2, "📋  READ ME - INSTRUCTIONS", 18)
    subtitle_cell(ws, 2, 2, "Get started with an easy-to-follow guide. Welcome to your All-in-One Service Business Manager!", 11)

    sections = [
        ("🚀  GETTING STARTED", P["h_pink"], [
            "1. Go to the Setup Page tab to configure your business details and preferences.",
            "2. Add your clients in the Client Management tab.",
            "3. Start logging communications in the Communication Log tab.",
            "4. Create and track tasks in the Task-Project Tracker tab.",
            "5. Manage invoices in the Invoices tab.",
            "6. Record income and expenses in the respective entry tabs.",
            "7. Review your Dashboard for a complete business overview.",
        ]),
        ("📑  TAB OVERVIEW", P["h_blue"], [
            "⚙️  Setup Page — Customize settings for your unique needs.",
            "📊  Dashboard — Stay informed with summaries and insights.",
            "📅  Calendar — Manage appointments and schedules effortlessly.",
            "👥  Client Management — Keep detailed client records.",
            "💬  Communication Log — Log and track all client communications.",
            "☑️  Task-Project Tracker — Organize tasks and projects efficiently.",
            "🧾  Invoices — Generate and manage invoices seamlessly.",
            "🖨️  Print-Invoice — Printable invoice template.",
            "🟢  Income Entry — Record all income transactions.",
            "🔴  Expense Entry — Track all business expenses.",
            "📆  Monthly View — Monthly financial summary.",
            "📊  12-Month View — Annual financial overview.",
            "🔄  Reconciliation — Reconcile your financial records.",
            "⚖️  Balance — View account balances and payment breakdowns.",
            "💰  Budget — Set and monitor budgets by category.",
        ]),
        ("💡  TIPS FOR BEST RESULTS", P["h_green"], [
            "• Update data regularly to keep your Dashboard accurate.",
            "• Use dropdown menus for consistent data entry.",
            "• Back up your file periodically (File > Make a Copy).",
            "• Do not rename or delete header rows — formulas depend on them.",
            "• Use filters to quickly find specific entries.",
        ]),
        ("⚠️  IMPORTANT NOTES", P["h_lavender"], [
            "• This template works with Google Sheets and Excel (recent versions).",
            "• Colors may vary slightly depending on screen settings.",
            "• This is a personal organization tool, not financial/legal advice.",
            "• All currencies are supported — just enter your preferred symbol.",
        ]),
    ]

    current_row = 5
    for section_title, color, items in sections:
        # Section header bar
        for col in range(2, 9):
            ws.cell(row=current_row, column=col).fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            ws.cell(row=current_row, column=col).border = THIN_BORDER
        ws.cell(row=current_row, column=2, value=section_title).font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
        ws.cell(row=current_row, column=2).fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        ws.row_dimensions[current_row].height = 28
        current_row += 1

        for item in items:
            ws.cell(row=current_row, column=2, value=item).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=current_row, column=2).alignment = Alignment(wrap_text=True, vertical="center")
            ws.row_dimensions[current_row].height = 22
            current_row += 1
        current_row += 1

    set_widths(ws, {"A": 3, "B": 70, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12})


# ── Tab 2: Setup Page ────────────────────────────────────────────────

def create_setup(ws):
    ws.sheet_properties.tabColor = P["tab_peach"]
    ws.sheet_view.showGridLines = False

    for row in range(1, 4):
        for col in range(1, 12):
            ws.cell(row=row, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")

    title_cell(ws, 1, 2, "⚙️  SETUP PAGE", 18)
    subtitle_cell(ws, 2, 2, "Customize settings for your unique needs. Edit the values below to match your business.", 11)

    # Business Info
    r = 5
    ws.cell(row=r, column=2, value="BUSINESS INFORMATION").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_pink"], end_color=P["h_pink"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    biz_fields = [
        ("Business Name", "Your Business Name"),
        ("Owner / Contact", "Your Name"),
        ("Email", "your@email.com"),
        ("Phone", "(555) 000-0000"),
        ("Address", "123 Main Street, City, State"),
        ("Currency Symbol", "$"),
        ("Tax Rate (%)", "10"),
        ("Default Payment Terms", "Net 30"),
    ]
    for label, default in biz_fields:
        ws.cell(row=r, column=2, value=label).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=2).fill = PatternFill(start_color=P["light_gray"], end_color=P["light_gray"], fill_type="solid")
        ws.cell(row=r, column=3, value=default).font = Font(name="Calibri", size=10, color=P["text_med"])
        ws.cell(row=r, column=3).border = THIN_BORDER
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        r += 1

    # Client Categories
    r += 1
    ws.cell(row=r, column=2, value="CLIENT CATEGORIES").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Category", "Description", "Color Code", "Active"], 2)
    r += 1
    cats = [
        ("Active Client", "Currently engaged and active", "🟢", "Yes"),
        ("Lead / Prospect", "Potential new client", "🔵", "Yes"),
        ("On Hold", "Temporarily paused engagement", "🟡", "Yes"),
        ("Completed", "Project delivered and closed", "⚪", "Yes"),
        ("VIP", "High-value priority client", "🟣", "Yes"),
        ("Lost", "Did not convert or churned", "🔴", "Yes"),
    ]
    for cat, desc, color, active in cats:
        ws.cell(row=r, column=2, value=cat)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=color)
        ws.cell(row=r, column=5, value=active)
        for c in range(2, 6):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Task Statuses
    r += 1
    ws.cell(row=r, column=2, value="TASK STATUSES").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Status", "Description", "Icon", "Active"], 2)
    r += 1
    statuses = [
        ("Not Started", "Task has not begun yet", "⬜", "Yes"),
        ("In Progress", "Currently being worked on", "🔵", "Yes"),
        ("Waiting", "Blocked or waiting on someone", "🟡", "Yes"),
        ("Completed", "Task is done", "✅", "Yes"),
        ("Cancelled", "No longer needed", "❌", "Yes"),
    ]
    for status, desc, icon, active in statuses:
        ws.cell(row=r, column=2, value=status)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=icon)
        ws.cell(row=r, column=5, value=active)
        for c in range(2, 6):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Priority Levels
    r += 1
    ws.cell(row=r, column=2, value="PRIORITY LEVELS").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Priority", "Description", "Color", "Active"], 2)
    r += 1
    priorities = [
        ("High", "Urgent, deadline approaching", "🔴", "Yes"),
        ("Medium", "Important but not urgent", "🟠", "Yes"),
        ("Low", "Can wait, nice to have", "🟢", "Yes"),
    ]
    for pri, desc, color, active in priorities:
        ws.cell(row=r, column=2, value=pri)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=color)
        ws.cell(row=r, column=5, value=active)
        for c in range(2, 6):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Communication Methods
    r += 1
    ws.cell(row=r, column=2, value="COMMUNICATION METHODS").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Method", "Description", "Icon", "Active"], 2)
    r += 1
    methods = [
        ("Email", "Electronic mail correspondence", "📧", "Yes"),
        ("Phone", "Voice call", "📞", "Yes"),
        ("Video Call", "Zoom / Google Meet / Teams", "📹", "Yes"),
        ("Chat", "Slack / Discord / Teams chat", "💬", "Yes"),
        ("In Person", "Face-to-face meeting", "🤝", "Yes"),
        ("SMS", "Text message", "📱", "Yes"),
    ]
    for method, desc, icon, active in methods:
        ws.cell(row=r, column=2, value=method)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=icon)
        ws.cell(row=r, column=5, value=active)
        for c in range(2, 6):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Payment Methods
    r += 1
    ws.cell(row=r, column=2, value="PAYMENT METHODS").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 6):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Method", "Description", "Default", "Active"], 2)
    r += 1
    payments = [
        ("Bank Transfer", "Direct bank payment", "Yes", "Yes"),
        ("Credit Card", "Visa / Mastercard / Amex", "No", "Yes"),
        ("PayPal", "PayPal online payment", "No", "Yes"),
        ("Cash", "Physical cash payment", "No", "Yes"),
        ("Check", "Paper check", "No", "Yes"),
    ]
    for method, desc, default, active in payments:
        ws.cell(row=r, column=2, value=method)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=default)
        ws.cell(row=r, column=5, value=active)
        for c in range(2, 6):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    set_widths(ws, {"A": 3, "B": 25, "C": 30, "D": 15, "E": 12, "F": 12})


# ── Tab 3: Dashboard ─────────────────────────────────────────────────

def create_dashboard(ws):
    ws.sheet_properties.tabColor = P["tab_blue"]
    ws.sheet_view.showGridLines = False

    # Title bar
    for col in range(1, 16):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
    title_cell(ws, 1, 2, "📊  DASHBOARD", 18)
    subtitle_cell(ws, 2, 2, "YOUR SERVICE BUSINESS OVERVIEW", 11)

    # KPI Cards Row (row 4-5)
    kpi_card(ws, 4, 2, "TOTAL CLIENTS", 8, "card_pink")
    kpi_card(ws, 4, 4, "ACTIVE CLIENTS", 5, "card_mint")
    kpi_card(ws, 4, 6, "TOTAL TASKS", 12, "card_blue")
    kpi_card(ws, 4, 8, "PENDING TASKS", 7, "card_peach")
    kpi_card(ws, 4, 10, "OPEN INVOICES", 4, "card_lavender")
    kpi_card(ws, 4, 12, "TOTAL REVENUE", "$24,500", "card_yellow")
    ws.row_dimensions[4].height = 28
    ws.row_dimensions[5].height = 40

    # Today's Summary bar
    r = 7
    ws.cell(row=r, column=2, value="📌  TODAY'S SUMMARY").font = Font(name="Calibri", bold=True, size=11, color=P["text_dark"])
    for col in range(2, 14):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_pink"], end_color=P["h_pink"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    today_items = [
        ("📞 Call with James Carter at 2:00 PM", "Task"),
        ("🧾 Invoice #1004 due today — Sarah Mitchell", "Invoice"),
        ("💬 Follow up with David Kim re: demo", "Communication"),
    ]
    for item, itype in today_items:
        ws.cell(row=r, column=2, value=item).font = Font(name="Calibri", size=10, color=P["text_dark"])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=10)
        ws.cell(row=r, column=11, value=itype).font = Font(name="Calibri", size=9, color=P["text_med"])
        for col in range(2, 14):
            ws.cell(row=r, column=col).border = THIN_BORDER
            ws.cell(row=r, column=col).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Tomorrow's Summary bar
    r += 1
    ws.cell(row=r, column=2, value="📌  TOMORROW'S SUMMARY").font = Font(name="Calibri", bold=True, size=11, color=P["text_dark"])
    for col in range(2, 14):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    tmrw_items = [
        ("📹 Video call with Maria Lopez — launch review", "Task"),
        ("📧 Send proposal to Ana Torres", "Communication"),
    ]
    for item, itype in tmrw_items:
        ws.cell(row=r, column=2, value=item).font = Font(name="Calibri", size=10, color=P["text_dark"])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=10)
        ws.cell(row=r, column=11, value=itype).font = Font(name="Calibri", size=9, color=P["text_med"])
        for col in range(2, 14):
            ws.cell(row=r, column=col).border = THIN_BORDER
            ws.cell(row=r, column=col).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Client Management Summary
    r += 2
    ws.cell(row=r, column=2, value="👥  CLIENT MANAGEMENT").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 8):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Client", "Company", "Category", "Status", "Last Contact"], 2)
    r += 1
    client_summary = [
        ("Sarah Mitchell", "Bloom Digital", "Active", "In Progress", "Apr 5, 2024"),
        ("James Carter", "Apex Solutions", "VIP", "Active", "Apr 5, 2024"),
        ("Maria Lopez", "Sunflower Co.", "Active", "In Progress", "Apr 3, 2024"),
        ("David Kim", "NovaTech", "Lead", "Pending", "Apr 2, 2024"),
        ("Tom Harris", "BlueLine Inc.", "Active", "Onboarding", "Apr 3, 2024"),
    ]
    for name, company, cat, status, last in client_summary:
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=company)
        ws.cell(row=r, column=4, value=cat)
        ws.cell(row=r, column=5, value=status)
        ws.cell(row=r, column=6, value=last)
        for c in range(2, 7):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        fill = status_fill(status)
        if fill:
            ws.cell(row=r, column=5).fill = fill
        r += 1

    # Pending Payments
    r += 1
    ws.cell(row=r, column=2, value="💳  PENDING PAYMENTS").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(2, 8):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Invoice #", "Client", "Amount", "Due Date", "Status"], 2)
    r += 1
    payments = [
        ("INV-1004", "Sarah Mitchell", "$2,500.00", "Apr 10, 2024", "Pending"),
        ("INV-1006", "Michael Ross", "$1,800.00", "Apr 15, 2024", "Pending"),
        ("INV-1007", "Tom Harris", "$3,200.00", "Apr 20, 2024", "Draft"),
        ("INV-1008", "David Kim", "$950.00", "Apr 25, 2024", "Draft"),
    ]
    for inv, client, amt, due, status in payments:
        ws.cell(row=r, column=2, value=inv)
        ws.cell(row=r, column=3, value=client)
        ws.cell(row=r, column=4, value=amt)
        ws.cell(row=r, column=5, value=due)
        ws.cell(row=r, column=6, value=status)
        for c in range(2, 7):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        fill = status_fill(status)
        if fill:
            ws.cell(row=r, column=6).fill = fill
        r += 1

    # Clients by Category pie chart data (hidden area)
    chart_data_row = r + 2
    ws.cell(row=chart_data_row, column=9, value="Category")
    ws.cell(row=chart_data_row, column=10, value="Count")
    chart_cats = [("Active", 4), ("VIP", 1), ("Lead", 1), ("On Hold", 1), ("Completed", 1)]
    for i, (cat, cnt) in enumerate(chart_cats):
        ws.cell(row=chart_data_row + 1 + i, column=9, value=cat)
        ws.cell(row=chart_data_row + 1 + i, column=10, value=cnt)

    pie = PieChart()
    pie.title = "Clients by Category"
    pie.style = 10
    pie.width = 12
    pie.height = 8
    data_ref = Reference(ws, min_col=10, min_row=chart_data_row, max_row=chart_data_row + len(chart_cats))
    cats_ref = Reference(ws, min_col=9, min_row=chart_data_row + 1, max_row=chart_data_row + len(chart_cats))
    pie.add_data(data_ref, titles_from_data=True)
    pie.set_categories(cats_ref)
    pie_colors = [P["h_green"], P["h_lavender"], P["h_blue"], P["h_yellow"], P["h_pink"]]
    for i, color in enumerate(pie_colors):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = color
        pie.series[0].data_points.append(pt)
    ws.add_chart(pie, "I7")

    # Tasks by Status bar chart data
    ws.cell(row=chart_data_row, column=12, value="Status")
    ws.cell(row=chart_data_row, column=13, value="Count")
    task_stats = [("Not Started", 3), ("In Progress", 4), ("Waiting", 2), ("Completed", 3)]
    for i, (status, cnt) in enumerate(task_stats):
        ws.cell(row=chart_data_row + 1 + i, column=12, value=status)
        ws.cell(row=chart_data_row + 1 + i, column=13, value=cnt)

    bar = BarChart()
    bar.type = "col"
    bar.title = "Tasks by Status"
    bar.style = 10
    bar.width = 12
    bar.height = 8
    data_ref2 = Reference(ws, min_col=13, min_row=chart_data_row, max_row=chart_data_row + len(task_stats))
    cats_ref2 = Reference(ws, min_col=12, min_row=chart_data_row + 1, max_row=chart_data_row + len(task_stats))
    bar.add_data(data_ref2, titles_from_data=True)
    bar.set_categories(cats_ref2)
    bar.series[0].graphicalProperties.solidFill = P["h_blue"]
    ws.add_chart(bar, "I18")

    set_widths(ws, {
        "A": 3, "B": 28, "C": 18, "D": 16, "E": 16,
        "F": 16, "G": 14, "H": 3, "I": 14, "J": 14,
        "K": 14, "L": 14, "M": 14, "N": 14, "O": 14,
    })


# ── Tab 4: Calendar ──────────────────────────────────────────────────

def create_calendar(ws):
    ws.sheet_properties.tabColor = P["tab_green"]
    ws.sheet_view.showGridLines = False

    # Title
    for col in range(1, 10):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")

    title_cell(ws, 1, 1, "  CALENDAR", 16)

    # Month/Year selectors
    ws.cell(row=3, column=1, value="MONTH").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=2, value="December").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=2).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
    ws.cell(row=3, column=2).border = THIN_BORDER

    ws.cell(row=3, column=4, value="YEAR").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=5, value="2025").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=5).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
    ws.cell(row=3, column=5).border = THIN_BORDER

    # Other Entries & Appointments section
    r = 5
    ws.cell(row=r, column=1, value="OTHER ENTRIES & APPOINTMENTS").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["ENTRY", "DATE", "TIME", "REMINDER"], 1)
    r += 1
    entries = [
        ("Website Design with John Doe", "08/12/2025", "10:00 AM", "Yes"),
        ("Quarterly Tax Review", "10/12/2025", "2:00 PM", "Yes"),
        ("Personal Training", "12/12/2025", "7:00 AM", "No"),
        ("Marketing Strategy Meeting", "15/12/2025", "11:00 AM", "Yes"),
        ("Holiday Party Planning", "18/12/2025", "3:00 PM", "No"),
        ("Client Appreciation Event", "20/12/2025", "6:00 PM", "Yes"),
        ("Personal Coaching Session", "22/12/2025", "9:00 AM", "No"),
        ("Inner Design Consultation", "28/12/2025", "1:00 PM", "Yes"),
    ]
    for entry, date, time, reminder in entries:
        ws.cell(row=r, column=1, value=entry)
        ws.cell(row=r, column=2, value=date)
        ws.cell(row=r, column=3, value=time)
        ws.cell(row=r, column=4, value=reminder)
        for c in range(1, 5):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=9, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Tasks with status
    r += 1
    ws.cell(row=r, column=6, value="DON'T SHOW:").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    ws.cell(row=r, column=7, value="TASKS WITH STATUS:").font = Font(name="Calibri", size=9, color=P["text_med"])

    # Calendar grid (December 2025)
    cal_start_row = 5
    cal_start_col = 6
    days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]

    ws.cell(row=cal_start_row - 1, column=cal_start_col, value="December 2025").font = Font(name="Calibri", bold=True, size=14, color=P["text_dark"])

    # Day headers
    for i, day in enumerate(days):
        col = cal_start_col + i
        cell = ws.cell(row=cal_start_row, column=col, value=day)
        cell.font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
        cell.fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    # December 2025 starts on Monday
    cal = calendar.monthcalendar(2025, 12)
    # Sample events to place on calendar
    events = {
        1: [("Serenata Co.", P["h_peach"])],
        3: [("Sarah & Co.", P["h_pink"])],
        5: [("Schedule Audit up", P["h_blue"])],
        8: [("Website Design", P["h_yellow"]), ("John Doe", P["h_peach"])],
        10: [("Quarterly Tax", P["h_green"])],
        12: [("Personal Training", P["h_lavender"])],
        15: [("Marketing Meeting", P["h_pink"]), ("Strategy Rev.", P["h_blue"])],
        18: [("Holiday Party", P["h_yellow"])],
        20: [("Client Event", P["h_peach"])],
        22: [("Coaching Session", P["h_green"])],
        24: [("Christmas Eve", P["h_pink"])],
        28: [("Design Consult.", P["h_lavender"])],
        31: [("Year End Review", P["h_blue"])],
    }

    for week_idx, week in enumerate(cal):
        day_row = cal_start_row + 1 + week_idx * 4  # 4 rows per week (1 for date, 3 for events)
        ws.row_dimensions[day_row].height = 14
        for day_idx, day in enumerate(week):
            col = cal_start_col + day_idx
            if day == 0:
                for sub_r in range(4):
                    ws.cell(row=day_row + sub_r, column=col).fill = PatternFill(
                        start_color=P["light_gray"], end_color=P["light_gray"], fill_type="solid")
                    ws.cell(row=day_row + sub_r, column=col).border = THIN_BORDER
                continue

            # Date number
            date_cell = ws.cell(row=day_row, column=col, value=day)
            date_cell.font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
            date_cell.alignment = Alignment(horizontal="right", vertical="top")
            date_cell.border = THIN_BORDER
            date_cell.fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")

            # Events for this day
            day_events = events.get(day, [])
            for ev_idx in range(3):
                ev_row = day_row + 1 + ev_idx
                ws.cell(row=ev_row, column=col).border = THIN_BORDER
                if ev_idx < len(day_events):
                    ev_text, ev_color = day_events[ev_idx]
                    ev_cell = ws.cell(row=ev_row, column=col, value=ev_text)
                    ev_cell.font = Font(name="Calibri", size=8, color=P["text_dark"])
                    ev_cell.fill = PatternFill(start_color=ev_color, end_color=ev_color, fill_type="solid")
                    ev_cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    ws.cell(row=ev_row, column=col).fill = PatternFill(
                        start_color=P["white"], end_color=P["white"], fill_type="solid")
                ws.row_dimensions[ev_row].height = 14

    set_widths(ws, {
        "A": 28, "B": 14, "C": 12, "D": 10,
        "E": 3, "F": 16, "G": 16, "H": 16, "I": 16,
        "J": 16, "K": 16, "L": 16,
    })


# ── Tab 5: Client Management ─────────────────────────────────────────

def create_clients(ws):
    ws.sheet_properties.tabColor = P["tab_yellow"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 16):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")

    title_cell(ws, 1, 1, "  CLIENTS", 16)
    subtitle_cell(ws, 2, 1, "  CLIENT DATABASE", 11)

    headers = [
        "NO.", "CLIENT NAME", "COMPANY", "EMAIL", "PHONE",
        "CATEGORY", "STATUS", "LEAD SOURCE", "START DATE",
        "SERVICE TYPE", "CONTRACT VALUE", "PAYMENT TERMS",
        "NOTES", "LAST CONTACT"
    ]
    pastel_header(ws, 4, headers)

    clients = [
        (1, "Sarah Mitchell", "Bloom Digital", "sarah@bloomdigital.com", "(555) 123-4567", "Active Client", "In Progress", "Referral", "01/15/2024", "Marketing", "$5,000", "Net 30", "Prefers email. Quarterly check-ins.", "04/05/2024"),
        (2, "James Carter", "Apex Solutions", "james@apexsolutions.io", "(555) 234-5678", "VIP", "Active", "LinkedIn", "06/10/2023", "Consulting", "$12,000", "Net 15", "High budget. Monthly reports required.", "04/05/2024"),
        (3, "Maria Lopez", "Sunflower Co.", "maria@sunflowerco.com", "(555) 345-6789", "Active Client", "In Progress", "Website", "03/22/2024", "Design", "$3,500", "Net 30", "Product launch Q2. Content needed by April 20.", "04/03/2024"),
        (4, "David Kim", "NovaTech", "david.k@novatech.dev", "(555) 456-7890", "Lead / Prospect", "Pending", "Cold Outreach", "04/01/2024", "Development", "$8,000", "50% Upfront", "Follow up after demo call. Interested in full package.", "04/02/2024"),
        (5, "Emily Chen", "Freelance", "emily.chen@gmail.com", "(555) 567-8901", "On Hold", "Paused", "Referral", "11/05/2023", "Content", "$1,200", "Net 30", "Paused until June. Budget review needed.", "03/15/2024"),
        (6, "Michael Ross", "Peak Media", "m.ross@peakmedia.co", "(555) 678-9012", "Active Client", "In Progress", "Conference", "02/18/2024", "Strategy", "$4,500", "Net 30", "Content strategy project. May calendar due.", "04/04/2024"),
        (7, "Ana Torres", "Verde Labs", "ana@verdelabs.com", "(555) 789-0123", "Completed", "Done", "Website", "08/12/2023", "Branding", "$2,800", "Net 15", "Project delivered. Potential upsell to new tier.", "03/28/2024"),
        (8, "Tom Harris", "BlueLine Inc.", "tom@blueline.com", "(555) 890-1234", "Active Client", "Onboarding", "Referral", "05/01/2024", "Full Service", "$7,500", "Net 30", "Onboarding in progress. Welcome packet sent.", "04/03/2024"),
    ]

    for idx, row_data in enumerate(clients):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(clients) - 1, 1, len(headers))
    color_status_cells(ws, 5, 5 + len(clients) - 1, [6, 7])

    # Dropdowns
    dv_cat = DataValidation(type="list", formula1='"Active Client,Lead / Prospect,On Hold,Completed,VIP,Lost"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"Active,In Progress,Pending,Onboarding,Paused,Done,Lost"', allow_blank=True)
    ws.add_data_validation(dv_cat)
    ws.add_data_validation(dv_status)
    for row in range(5, 5 + len(clients)):
        dv_cat.add(ws.cell(row=row, column=6))
        dv_status.add(ws.cell(row=row, column=7))

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 5, "B": 18, "C": 16, "D": 26, "E": 16,
        "F": 16, "G": 14, "H": 14, "I": 12, "J": 14,
        "K": 14, "L": 14, "M": 35, "N": 14,
    })


# ── Tab 6: Communication Log ─────────────────────────────────────────

def create_comms(ws):
    ws.sheet_properties.tabColor = P["tab_lavender"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 14):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")

    title_cell(ws, 1, 1, "  COMMUNICATION LOG", 16)

    headers = [
        "NO.", "DATE", "CLIENT", "COMPANY", "METHOD",
        "DIRECTION", "SUBJECT", "KEY FACTORS DISCUSSED",
        "FOLLOW-UP NEEDED", "FOLLOW-UP DATE", "STATUS", "NOTES"
    ]
    pastel_header(ws, 4, headers)

    logs = [
        (1, "04/01/2024", "Sarah Mitchell", "Bloom Digital", "Email", "Outbound", "Q1 Report Status", "Confirmed report delivery by April 15. ROI breakdown requested.", "Yes", "04/10/2024", "Pending", "High priority"),
        (2, "04/02/2024", "James Carter", "Apex Solutions", "Video Call", "Inbound", "Monthly Check-in", "Reviewed March metrics. Deeper funnel analysis needed.", "Yes", "04/09/2024", "Pending", "VIP client"),
        (3, "04/02/2024", "David Kim", "NovaTech", "Phone", "Outbound", "Demo Follow-Up", "Left voicemail. Will try again Thursday.", "Yes", "04/04/2024", "Waiting", "No response yet"),
        (4, "04/03/2024", "Maria Lopez", "Sunflower Co.", "Chat", "Inbound", "Launch Timeline", "Confirmed May 1 target. Needs content by April 20.", "No", "", "Completed", "On track"),
        (5, "04/03/2024", "Tom Harris", "BlueLine Inc.", "Email", "Outbound", "Welcome & Onboarding", "Sent welcome packet and scheduling link for kickoff.", "Yes", "04/07/2024", "Pending", "New client"),
        (6, "04/04/2024", "Michael Ross", "Peak Media", "Video Call", "Inbound", "Content Strategy", "Aligned on May content calendar approach and deliverables.", "Yes", "04/11/2024", "In Progress", ""),
        (7, "04/05/2024", "James Carter", "Apex Solutions", "Email", "Outbound", "Contract Renewal", "Sent renewal docs for legal review. Awaiting response.", "Yes", "04/12/2024", "Waiting", "Legal dept"),
        (8, "04/05/2024", "Sarah Mitchell", "Bloom Digital", "In Person", "Inbound", "Quarterly Review", "Great meeting. Expanding scope for Q2. New proposal needed.", "Yes", "04/15/2024", "Pending", "Upsell opp."),
        (9, "04/06/2024", "Ana Torres", "Verde Labs", "Email", "Outbound", "Upsell Proposal", "Sent new service tier proposal based on completed project.", "Yes", "04/13/2024", "Pending", ""),
        (10, "04/07/2024", "Emily Chen", "Freelance", "Email", "Outbound", "Status Check", "Checking if budget review is complete for June restart.", "Yes", "06/01/2024", "Waiting", "On hold"),
    ]

    for idx, row_data in enumerate(logs):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(logs) - 1, 1, len(headers))
    color_status_cells(ws, 5, 5 + len(logs) - 1, [11])

    # Follow-up needed highlighting
    for row in range(5, 5 + len(logs)):
        cell = ws.cell(row=row, column=9)
        if cell.value == "Yes":
            cell.fill = PatternFill(start_color=P["status_yellow"], end_color=P["status_yellow"], fill_type="solid")
            cell.font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 5, "B": 12, "C": 16, "D": 16, "E": 12,
        "F": 12, "G": 20, "H": 40, "I": 16, "J": 14,
        "K": 12, "L": 20,
    })


# ── Tab 7: Task-Project Tracker ──────────────────────────────────────

def create_tasks(ws):
    ws.sheet_properties.tabColor = P["tab_blue"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 14):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")

    title_cell(ws, 1, 1, "  TASK - PROJECT TRACKER", 16)

    # Date display
    ws.cell(row=2, column=8, value="January, 8 2024").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=2, column=8).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")

    headers = [
        "☐", "TASK", "CLIENT / COMPANY", "START DATE", "DUE DATE",
        "PRIORITY", "STATUS", "DELEGATE", "DESCRIPTION", "% COMPLETE"
    ]
    pastel_header(ws, 4, headers)

    tasks = [
        ("☐", "Send Q1 Performance Report", "Sarah Mitchell / Bloom Digital", "04/01/2024", "04/15/2024", "High", "In Progress", "You", "Include ROI analysis and quarterly comparison.", "60%"),
        ("☐", "Prepare Monthly Analytics Deck", "James Carter / Apex Solutions", "04/01/2024", "04/10/2024", "High", "Not Started", "You", "VIP client. Top priority. Include funnel metrics.", "0%"),
        ("☐", "Product Launch Content Review", "Maria Lopez / Sunflower Co.", "04/03/2024", "04/20/2024", "Medium", "In Progress", "Team", "Draft content ready for client feedback.", "40%"),
        ("☐", "Follow Up on Demo Call", "David Kim / NovaTech", "04/02/2024", "04/08/2024", "Medium", "Waiting", "You", "Awaiting client availability for next call.", "25%"),
        ("☐", "Content Calendar for May", "Michael Ross / Peak Media", "04/04/2024", "04/25/2024", "Low", "Not Started", "Team", "Use templates from last month as starting point.", "0%"),
        ("☐", "Complete Onboarding Docs", "Tom Harris / BlueLine Inc.", "04/03/2024", "04/12/2024", "High", "In Progress", "You", "Send welcome packet and schedule kickoff call.", "50%"),
        ("☐", "Send Upsell Proposal", "Ana Torres / Verde Labs", "04/06/2024", "04/30/2024", "Medium", "Not Started", "You", "New service tier proposal based on completed work.", "0%"),
        ("✅", "Schedule Quarterly Review", "Sarah Mitchell / Bloom Digital", "03/28/2024", "04/05/2024", "Low", "Completed", "You", "Meeting booked and completed on April 5.", "100%"),
        ("☐", "Renew Client Contract", "James Carter / Apex Solutions", "04/05/2024", "04/18/2024", "High", "Waiting", "You", "Legal review pending. Follow up with legal dept.", "30%"),
        ("☐", "Check In re: Budget Status", "Emily Chen / Freelance", "04/07/2024", "06/01/2024", "Low", "Not Started", "You", "Client on hold until June. Budget review needed.", "0%"),
        ("☐", "Create Invoice for Q1 Work", "Sarah Mitchell / Bloom Digital", "04/08/2024", "04/12/2024", "High", "Not Started", "You", "Finalize hours and deliverables for billing.", "0%"),
        ("☐", "Design Mockups Round 2", "Maria Lopez / Sunflower Co.", "04/10/2024", "04/22/2024", "Medium", "Not Started", "Team", "Revise based on client feedback from round 1.", "0%"),
    ]

    for idx, row_data in enumerate(tasks):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(tasks) - 1, 1, len(headers))
    color_status_cells(ws, 5, 5 + len(tasks) - 1, [6, 7])

    # Checkbox column styling
    for row in range(5, 5 + len(tasks)):
        cell = ws.cell(row=row, column=1)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if cell.value == "✅":
            cell.fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 5, "B": 28, "C": 28, "D": 12, "E": 12,
        "F": 10, "G": 14, "H": 10, "I": 40, "J": 12,
    })


# ── Tab 8: Invoices ──────────────────────────────────────────────────

def create_invoices(ws):
    ws.sheet_properties.tabColor = P["tab_rose"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 18):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")

    title_cell(ws, 1, 1, "  INVOICE", 16)

    headers = [
        "INV #", "DATE", "CLIENT", "COMPANY", "SERVICE 1", "QTY",
        "UNIT PRICE", "SERVICE 2", "QTY", "UNIT PRICE",
        "SUBTOTAL", "TAX %", "TAX AMOUNT", "TOTAL",
        "STATUS", "PAYMENT METHOD", "DUE DATE"
    ]
    pastel_header(ws, 4, headers)

    invoices = [
        ("INV-1001", "03/01/2024", "James Carter", "Apex Solutions", "Consulting", 10, 150, "Analytics", 5, 120, "$2,100", "10%", "$210", "$2,310", "Paid", "Bank Transfer", "03/15/2024"),
        ("INV-1002", "03/10/2024", "Sarah Mitchell", "Bloom Digital", "Marketing", 8, 125, "Content", 4, 100, "$1,400", "10%", "$140", "$1,540", "Paid", "PayPal", "03/25/2024"),
        ("INV-1003", "03/20/2024", "Ana Torres", "Verde Labs", "Branding", 12, 100, "Design", 6, 80, "$1,680", "10%", "$168", "$1,848", "Paid", "Credit Card", "04/03/2024"),
        ("INV-1004", "04/01/2024", "Sarah Mitchell", "Bloom Digital", "Q1 Report", 1, 2500, "", "", "", "$2,500", "10%", "$250", "$2,750", "Pending", "Bank Transfer", "04/10/2024"),
        ("INV-1005", "04/03/2024", "Maria Lopez", "Sunflower Co.", "Design", 15, 90, "Content", 8, 75, "$1,950", "10%", "$195", "$2,145", "Pending", "PayPal", "04/17/2024"),
        ("INV-1006", "04/05/2024", "Michael Ross", "Peak Media", "Strategy", 12, 150, "", "", "", "$1,800", "10%", "$180", "$1,980", "Draft", "Bank Transfer", "04/15/2024"),
        ("INV-1007", "04/07/2024", "Tom Harris", "BlueLine Inc.", "Full Service", 20, 160, "", "", "", "$3,200", "10%", "$320", "$3,520", "Draft", "Bank Transfer", "04/20/2024"),
        ("INV-1008", "04/08/2024", "David Kim", "NovaTech", "Development", 5, 190, "", "", "", "$950", "10%", "$95", "$1,045", "Draft", "Credit Card", "04/25/2024"),
    ]

    for idx, row_data in enumerate(invoices):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(invoices) - 1, 1, len(headers))
    color_status_cells(ws, 5, 5 + len(invoices) - 1, [15])

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 10, "B": 12, "C": 16, "D": 16, "E": 14, "F": 6,
        "G": 12, "H": 14, "I": 6, "J": 12, "K": 12, "L": 8,
        "M": 12, "N": 12, "O": 10, "P": 16, "Q": 12,
    })


# ── Tab 9: Print Invoice ─────────────────────────────────────────────

def create_print_invoice(ws):
    ws.sheet_properties.tabColor = P["tab_peach"]
    ws.sheet_view.showGridLines = False

    # Company header
    ws.merge_cells("A1:F1")
    ws.cell(row=1, column=1, value="YOUR BUSINESS NAME").font = Font(name="Calibri", bold=True, size=18, color=P["text_dark"])
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A2:F2")
    ws.cell(row=2, column=1, value="123 Main Street, City, State | (555) 000-0000 | your@email.com").font = Font(name="Calibri", size=9, color=P["text_med"])

    # Invoice title
    ws.merge_cells("D4:F4")
    ws.cell(row=4, column=4, value="INVOICE").font = Font(name="Calibri", bold=True, size=20, color=P["text_dark"])
    ws.cell(row=4, column=4).alignment = Alignment(horizontal="right")

    # Invoice details
    details = [
        ("Invoice Number:", "INV-1004"),
        ("Date:", "04/01/2024"),
        ("Due Date:", "04/10/2024"),
        ("Payment Terms:", "Net 30"),
    ]
    for i, (label, value) in enumerate(details):
        ws.cell(row=6 + i, column=4, value=label).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=6 + i, column=5, value=value).font = Font(name="Calibri", size=10, color=P["text_dark"])

    # Bill To
    ws.cell(row=6, column=1, value="BILL TO:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=7, column=1, value="Sarah Mitchell").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=8, column=1, value="Bloom Digital").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=9, column=1, value="sarah@bloomdigital.com").font = Font(name="Calibri", size=10, color=P["text_med"])

    # Line items
    r = 12
    line_headers = ["DESCRIPTION", "QTY", "UNIT PRICE", "AMOUNT"]
    for i, h in enumerate(line_headers):
        col = 1 + i
        cell = ws.cell(row=r, column=col, value=h)
        cell.font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        cell.fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)

    items = [
        ("Q1 Performance Report — Full analysis with ROI breakdown", "", 1, "$2,500.00", "$2,500.00"),
    ]
    r += 1
    for desc, _, qty, price, amount in items:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(row=r, column=1, value=desc).font = Font(name="Calibri", size=10, color=P["text_dark"])
        ws.cell(row=r, column=3, value=qty)
        ws.cell(row=r, column=4, value=price)
        ws.cell(row=r, column=5, value=amount)
        for c in range(1, 6):
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        r += 1

    # Totals
    r += 1
    totals = [
        ("Subtotal:", "$2,500.00"),
        ("Tax (10%):", "$250.00"),
        ("TOTAL:", "$2,750.00"),
    ]
    for label, amount in totals:
        ws.cell(row=r, column=4, value=label).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=r, column=5, value=amount).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=r, column=4).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=5).alignment = Alignment(horizontal="center")
        if label == "TOTAL:":
            ws.cell(row=r, column=4).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
            ws.cell(row=r, column=5).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        r += 1

    # Footer
    r += 2
    ws.cell(row=r, column=1, value="Thank you for your business!").font = Font(name="Calibri", italic=True, size=10, color=P["text_med"])
    r += 1
    ws.cell(row=r, column=1, value="Payment is due within 30 days. Please include the invoice number with your payment.").font = Font(name="Calibri", size=9, color=P["text_light"])

    set_widths(ws, {"A": 20, "B": 20, "C": 10, "D": 18, "E": 16, "F": 12})


# ── Tab 10: Income Entry ─────────────────────────────────────────────

def create_income(ws):
    ws.sheet_properties.tabColor = P["tab_green"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 12):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")

    title_cell(ws, 1, 1, "  INCOME", 16)

    headers = [
        "NO.", "DATE", "INVOICE #", "CLIENT", "CATEGORY",
        "DESCRIPTION", "PAYMENT METHOD", "TOTAL AMOUNT",
        "TAX %", "NET AMOUNT", "RECONCILED"
    ]
    pastel_header(ws, 4, headers)

    income = [
        (1, "03/15/2024", "INV-1001", "James Carter", "Consulting", "Monthly consulting — March", "Bank Transfer", "$2,310.00", "10%", "$2,100.00", "Yes"),
        (2, "03/25/2024", "INV-1002", "Sarah Mitchell", "Marketing", "Marketing services — March", "PayPal", "$1,540.00", "10%", "$1,400.00", "Yes"),
        (3, "04/03/2024", "INV-1003", "Ana Torres", "Branding", "Branding package — complete", "Credit Card", "$1,848.00", "10%", "$1,680.00", "Yes"),
        (4, "04/10/2024", "INV-1004", "Sarah Mitchell", "Reporting", "Q1 Performance Report", "Bank Transfer", "$2,750.00", "10%", "$2,500.00", "No"),
        (5, "04/17/2024", "INV-1005", "Maria Lopez", "Design", "Design & content package", "PayPal", "$2,145.00", "10%", "$1,950.00", "No"),
    ]

    for idx, row_data in enumerate(income):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(income) - 1, 1, len(headers))

    # Reconciled coloring
    for row in range(5, 5 + len(income)):
        cell = ws.cell(row=row, column=11)
        if cell.value == "Yes":
            cell.fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        elif cell.value == "No":
            cell.fill = PatternFill(start_color=P["status_yellow"], end_color=P["status_yellow"], fill_type="solid")

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 5, "B": 12, "C": 12, "D": 16, "E": 14,
        "F": 30, "G": 16, "H": 14, "I": 8, "J": 14, "K": 12,
    })


# ── Tab 11: Expense Entry ────────────────────────────────────────────

def create_expenses(ws):
    ws.sheet_properties.tabColor = P["tab_rose"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 14):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")

    title_cell(ws, 1, 1, "  EXPENSE", 16)

    headers = [
        "NO.", "DATE", "VENDOR / PAYEE", "CATEGORY", "SUBCATEGORY",
        "DESCRIPTION", "PAYMENT METHOD", "TOTAL AMOUNT",
        "TAX %", "NET AMOUNT", "COST TYPE", "RECONCILED"
    ]
    pastel_header(ws, 4, headers)

    expenses = [
        (1, "03/01/2024", "Adobe Inc.", "Software", "Subscriptions", "Creative Cloud annual plan", "Credit Card", "$54.99", "0%", "$54.99", "Operating", "Yes"),
        (2, "03/05/2024", "Google", "Advertising", "Paid Ads", "Google Ads — March campaign", "Credit Card", "$350.00", "0%", "$350.00", "Direct", "Yes"),
        (3, "03/10/2024", "WeWork", "Office", "Rent", "Co-working space — March", "Bank Transfer", "$500.00", "0%", "$500.00", "Operating", "Yes"),
        (4, "03/15/2024", "Canva Pro", "Software", "Subscriptions", "Design tool subscription", "Credit Card", "$12.99", "0%", "$12.99", "Operating", "Yes"),
        (5, "04/01/2024", "Zoom", "Software", "Subscriptions", "Video conferencing — April", "Credit Card", "$14.99", "0%", "$14.99", "Operating", "No"),
        (6, "04/03/2024", "Staples", "Office Supplies", "Materials", "Printer paper and ink cartridges", "Cash", "$87.50", "8%", "$81.02", "Operating", "No"),
        (7, "04/05/2024", "Meta", "Advertising", "Paid Ads", "Facebook/Instagram ads — April", "Credit Card", "$275.00", "0%", "$275.00", "Direct", "No"),
        (8, "04/07/2024", "FedEx", "Shipping", "Delivery", "Client document delivery", "Credit Card", "$32.50", "0%", "$32.50", "Direct", "No"),
    ]

    for idx, row_data in enumerate(expenses):
        row = 5 + idx
        for col, val in enumerate(row_data, 1):
            ws.cell(row=row, column=col, value=val)
    style_rows(ws, 5, 5 + len(expenses) - 1, 1, len(headers))

    for row in range(5, 5 + len(expenses)):
        cell = ws.cell(row=row, column=12)
        if cell.value == "Yes":
            cell.fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        elif cell.value == "No":
            cell.fill = PatternFill(start_color=P["status_yellow"], end_color=P["status_yellow"], fill_type="solid")

    ws.freeze_panes = "A5"
    set_widths(ws, {
        "A": 5, "B": 12, "C": 16, "D": 14, "E": 14,
        "F": 30, "G": 16, "H": 14, "I": 8, "J": 14, "K": 12, "L": 12,
    })


# ── Tab 12: Monthly View ─────────────────────────────────────────────

def create_monthly_view(ws):
    ws.sheet_properties.tabColor = P["tab_peach"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 10):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")

    title_cell(ws, 1, 1, "  MONTHLY VIEW", 16)

    # Month selector
    ws.cell(row=3, column=1, value="SELECTED MONTH:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=2, value="April 2024").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=2).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
    ws.cell(row=3, column=2).border = THIN_BORDER

    # Summary cards
    r = 5
    kpi_card(ws, r, 1, "TOTAL INCOME", "$8,593.00", "card_mint")
    kpi_card(ws, r, 3, "TOTAL EXPENSES", "$1,327.49", "card_pink")
    kpi_card(ws, r, 5, "NET PROFIT", "$7,265.51", "card_blue")
    kpi_card(ws, r, 7, "TAX COLLECTED", "$870.00", "card_yellow")

    # Category breakdown
    r = 9
    ws.cell(row=r, column=1, value="INCOME BY CATEGORY").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Category", "Amount", "% of Total", "Transactions"], 1)
    r += 1
    inc_cats = [
        ("Consulting", "$2,310.00", "26.9%", 1),
        ("Marketing", "$1,540.00", "17.9%", 1),
        ("Branding", "$1,848.00", "21.5%", 1),
        ("Reporting", "$2,750.00", "32.0%", 1),
        ("Design", "$2,145.00", "1.7%", 1),
    ]
    for cat, amt, pct, txns in inc_cats:
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=amt)
        ws.cell(row=r, column=3, value=pct)
        ws.cell(row=r, column=4, value=txns)
        for c in range(1, 5):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="EXPENSES BY CATEGORY").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Category", "Amount", "% of Total", "Transactions"], 1)
    r += 1
    exp_cats = [
        ("Software", "$82.97", "6.3%", 3),
        ("Advertising", "$625.00", "47.1%", 2),
        ("Office", "$500.00", "37.7%", 1),
        ("Office Supplies", "$87.50", "6.6%", 1),
        ("Shipping", "$32.50", "2.4%", 1),
    ]
    for cat, amt, pct, txns in exp_cats:
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=amt)
        ws.cell(row=r, column=3, value=pct)
        ws.cell(row=r, column=4, value=txns)
        for c in range(1, 5):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Cashflow summary
    r += 1
    ws.cell(row=r, column=1, value="CASHFLOW SUMMARY").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    cf = [
        ("Opening Balance", "$15,000.00"),
        ("+ Income", "$8,593.00"),
        ("- Expenses", "$1,327.49"),
        ("= Closing Balance", "$22,265.51"),
    ]
    for label, val in cf:
        ws.cell(row=r, column=1, value=label).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=r, column=2, value=val).font = Font(name="Calibri", size=10, color=P["text_dark"])
        for c in range(1, 3):
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        if "Closing" in label:
            ws.cell(row=r, column=1).fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
            ws.cell(row=r, column=2).fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        r += 1

    set_widths(ws, {"A": 22, "B": 16, "C": 14, "D": 14, "E": 3, "F": 16, "G": 16, "H": 16, "I": 16})


# ── Tab 13: 12-Month View ────────────────────────────────────────────

def create_annual_view(ws):
    ws.sheet_properties.tabColor = P["tab_blue"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 16):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")

    title_cell(ws, 1, 1, "  ANNUAL OVERVIEW", 16)

    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

    # Headers
    headers = ["METRIC"] + months + ["TOTAL"]
    pastel_header(ws, 4, headers)

    # Data rows
    metrics = {
        "Income":      [1200, 1800, 5698, 8593, 0, 0, 0, 0, 0, 0, 0, 0],
        "Expenses":    [820, 950, 1115, 1328, 0, 0, 0, 0, 0, 0, 0, 0],
        "Net Profit":  [380, 850, 4583, 7265, 0, 0, 0, 0, 0, 0, 0, 0],
        "Tax Collected":[120, 180, 570, 870, 0, 0, 0, 0, 0, 0, 0, 0],
        "Clients Active": [3, 4, 5, 5, 0, 0, 0, 0, 0, 0, 0, 0],
        "Tasks Completed": [5, 8, 12, 3, 0, 0, 0, 0, 0, 0, 0, 0],
        "Invoices Sent": [2, 3, 3, 5, 0, 0, 0, 0, 0, 0, 0, 0],
        "Comms Logged": [8, 12, 15, 10, 0, 0, 0, 0, 0, 0, 0, 0],
    }

    row = 5
    for metric, values in metrics.items():
        ws.cell(row=row, column=1, value=metric).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=row, column=1).border = THIN_BORDER
        total = sum(values)
        for i, val in enumerate(values):
            cell = ws.cell(row=row, column=2 + i, value=val if val > 0 else "")
            cell.font = Font(name="Calibri", size=10, color=P["text_dark"])
            cell.border = THIN_BORDER
            cell.fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row, column=14, value=total if total > 0 else "").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=row, column=14).border = THIN_BORDER
        ws.cell(row=row, column=14).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
        ws.cell(row=row, column=14).alignment = Alignment(horizontal="center", vertical="center")

        # Color first col based on metric type
        if metric in ("Income", "Net Profit"):
            ws.cell(row=row, column=1).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        elif metric == "Expenses":
            ws.cell(row=row, column=1).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        else:
            ws.cell(row=row, column=1).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        row += 1

    # Revenue chart
    chart_row = row + 2
    line = LineChart()
    line.title = "Monthly Revenue & Expenses"
    line.style = 10
    line.width = 22
    line.height = 12
    line.y_axis.title = "Amount ($)"
    line.x_axis.title = "Month"

    # Income line
    inc_ref = Reference(ws, min_col=2, max_col=13, min_row=5, max_row=5)
    line.add_data(inc_ref, from_rows=True, titles_from_data=False)
    line.series[0].title = openpyxl.chart.series.SeriesLabel(v="Income")
    line.series[0].graphicalProperties.line.solidFill = P["h_green"]

    # Expenses line
    exp_ref = Reference(ws, min_col=2, max_col=13, min_row=6, max_row=6)
    line.add_data(exp_ref, from_rows=True, titles_from_data=False)
    line.series[1].title = openpyxl.chart.series.SeriesLabel(v="Expenses")
    line.series[1].graphicalProperties.line.solidFill = P["h_rose"]

    cats = Reference(ws, min_col=2, max_col=13, min_row=4)
    line.set_categories(cats)

    ws.add_chart(line, f"A{chart_row}")

    set_widths(ws, {"A": 18})
    for i in range(2, 15):
        ws.column_dimensions[get_column_letter(i)].width = 10


# ── Tab 14: Reconciliation ───────────────────────────────────────────

def create_reconciliation(ws):
    ws.sheet_properties.tabColor = P["tab_sage"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 12):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_sage"], end_color=P["h_sage"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_sage"], end_color=P["h_sage"], fill_type="solid")

    title_cell(ws, 1, 1, "  RECONCILIATION", 16)

    # Filters
    ws.cell(row=3, column=1, value="FILTER:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=2, value="All Transactions").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=2).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
    ws.cell(row=3, column=2).border = THIN_BORDER

    ws.cell(row=3, column=4, value="PERIOD:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=5, value="April 2024").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=5).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
    ws.cell(row=3, column=5).border = THIN_BORDER

    # Summary
    r = 5
    ws.cell(row=r, column=7, value="NET RECONCILED").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    ws.cell(row=r+1, column=7, value="$5,128.00").font = Font(name="Calibri", bold=True, size=14, color=P["text_dark"])
    for c in [7, 8]:
        ws.cell(row=r, column=c).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=r, column=c).border = THIN_BORDER
        ws.cell(row=r+1, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        ws.cell(row=r+1, column=c).border = THIN_BORDER

    # Transaction table
    headers = [
        "NO.", "DATE", "TYPE", "CATEGORY", "TOTAL AMOUNT",
        "TAX", "NET AMOUNT", "DESCRIPTION", "RECONCILED"
    ]
    pastel_header(ws, r + 3, headers)

    txns = [
        (1, "03/15/2024", "Income", "Consulting", "$2,310.00", "$210.00", "$2,100.00", "James Carter — monthly consulting", "✅ Yes"),
        (2, "03/25/2024", "Income", "Marketing", "$1,540.00", "$140.00", "$1,400.00", "Sarah Mitchell — marketing services", "✅ Yes"),
        (3, "03/01/2024", "Expense", "Software", "$54.99", "$0.00", "$54.99", "Adobe Creative Cloud", "✅ Yes"),
        (4, "03/05/2024", "Expense", "Advertising", "$350.00", "$0.00", "$350.00", "Google Ads — March", "✅ Yes"),
        (5, "03/10/2024", "Expense", "Office", "$500.00", "$0.00", "$500.00", "WeWork co-working space", "✅ Yes"),
        (6, "04/03/2024", "Income", "Branding", "$1,848.00", "$168.00", "$1,680.00", "Ana Torres — branding package", "✅ Yes"),
        (7, "04/10/2024", "Income", "Reporting", "$2,750.00", "$250.00", "$2,500.00", "Sarah Mitchell — Q1 report", "⬜ No"),
        (8, "04/01/2024", "Expense", "Software", "$14.99", "$0.00", "$14.99", "Zoom subscription", "⬜ No"),
        (9, "04/05/2024", "Expense", "Advertising", "$275.00", "$0.00", "$275.00", "Meta ads — April", "⬜ No"),
    ]

    start = r + 4
    for idx, row_data in enumerate(txns):
        for col, val in enumerate(row_data, 1):
            ws.cell(row=start + idx, column=col, value=val)
    style_rows(ws, start, start + len(txns) - 1, 1, len(headers))

    # Color type and reconciled columns
    for row in range(start, start + len(txns)):
        type_cell = ws.cell(row=row, column=3)
        if type_cell.value == "Income":
            type_cell.fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        elif type_cell.value == "Expense":
            type_cell.fill = PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")

        rec_cell = ws.cell(row=row, column=9)
        if "Yes" in (rec_cell.value or ""):
            rec_cell.fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        else:
            rec_cell.fill = PatternFill(start_color=P["status_yellow"], end_color=P["status_yellow"], fill_type="solid")

    ws.freeze_panes = f"A{start}"
    set_widths(ws, {
        "A": 5, "B": 12, "C": 10, "D": 14, "E": 14,
        "F": 10, "G": 14, "H": 35, "I": 12,
    })


# ── Tab 15: Balance ───────────────────────────────────────────────────

def create_balance(ws):
    ws.sheet_properties.tabColor = P["tab_lavender"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 8):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")

    title_cell(ws, 1, 1, "  BALANCE", 16)
    subtitle_cell(ws, 2, 1, "  ACCOUNT DETAILS", 11)

    # Total Balance card
    r = 4
    ws.cell(row=r, column=1, value="TOTAL BALANCE").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    for col in range(1, 4):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_lavender"], end_color=P["h_lavender"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    ws.cell(row=r+1, column=1, value="$  4,692.67").font = Font(name="Calibri", bold=True, size=20, color=P["text_dark"])
    ws.merge_cells(start_row=r+1, start_column=1, end_row=r+1, end_column=3)
    for col in range(1, 4):
        ws.cell(row=r+1, column=col).border = THIN_BORDER
    ws.row_dimensions[r+1].height = 40

    # Date range
    r = 7
    ws.cell(row=r, column=1, value="DATE RANGE").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    for col in range(1, 4):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_peach"], end_color=P["h_peach"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    ws.cell(row=r+1, column=1, value="START DATE:").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    ws.cell(row=r+1, column=2, value="01/01/2024").font = Font(name="Calibri", size=9, color=P["text_dark"])
    ws.cell(row=r+2, column=1, value="END DATE:").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    ws.cell(row=r+2, column=2, value="04/30/2024").font = Font(name="Calibri", size=9, color=P["text_dark"])
    for rr in range(r+1, r+3):
        for c in range(1, 4):
            ws.cell(row=rr, column=c).border = THIN_BORDER

    # Account summary
    r = 11
    ws.cell(row=r, column=1, value="ACCOUNTS").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Account", "Income", "Expenses", "Balance"], 1)
    r += 1
    accounts = [
        ("Bank Transfer", "$4,158.00", "$500.00", "$3,658.00"),
        ("Credit Card", "$1,848.00", "$830.47", "$1,017.53"),
        ("PayPal", "$3,685.00", "$0.00", "$3,685.00"),
        ("Cash", "$0.00", "$87.50", "-$87.50"),
    ]
    for acct, inc, exp, bal in accounts:
        ws.cell(row=r, column=1, value=acct)
        ws.cell(row=r, column=2, value=inc)
        ws.cell(row=r, column=3, value=exp)
        ws.cell(row=r, column=4, value=bal)
        for c in range(1, 5):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    # Payment method breakdown
    r += 1
    ws.cell(row=r, column=5, value="Method").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    ws.cell(row=r, column=6, value="Amount").font = Font(name="Calibri", bold=True, size=9, color=P["text_dark"])
    pie_data = [("Bank Transfer", 3658), ("Credit Card", 1018), ("PayPal", 3685), ("Cash", -88)]
    for i, (method, amount) in enumerate(pie_data):
        ws.cell(row=r + 1 + i, column=5, value=method)
        ws.cell(row=r + 1 + i, column=6, value=amount)

    pie = PieChart()
    pie.title = "Balance by Payment Method"
    pie.style = 10
    pie.width = 12
    pie.height = 8
    data_ref = Reference(ws, min_col=6, min_row=r, max_row=r + len(pie_data))
    cats_ref = Reference(ws, min_col=5, min_row=r + 1, max_row=r + len(pie_data))
    pie.add_data(data_ref, titles_from_data=True)
    pie.set_categories(cats_ref)
    pie_colors = [P["h_blue"], P["h_pink"], P["h_peach"], P["h_green"]]
    for i, color in enumerate(pie_colors):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = color
        pie.series[0].data_points.append(pt)
    ws.add_chart(pie, "E4")

    set_widths(ws, {"A": 18, "B": 14, "C": 14, "D": 14, "E": 16, "F": 14})


# ── Tab 16: Budget ────────────────────────────────────────────────────

def create_budget(ws):
    ws.sheet_properties.tabColor = P["tab_yellow"]
    ws.sheet_view.showGridLines = False

    for col in range(1, 10):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
        ws.cell(row=2, column=col).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")

    title_cell(ws, 1, 1, "  BUDGET", 16)

    # Budget period
    ws.cell(row=3, column=1, value="BUDGET PERIOD:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=2, value="April 2024").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=2).fill = PatternFill(start_color=P["h_yellow"], end_color=P["h_yellow"], fill_type="solid")
    ws.cell(row=3, column=2).border = THIN_BORDER

    ws.cell(row=3, column=4, value="STARTING BALANCE:").font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
    ws.cell(row=3, column=5, value="$15,000.00").font = Font(name="Calibri", size=10, color=P["text_dark"])
    ws.cell(row=3, column=5).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
    ws.cell(row=3, column=5).border = THIN_BORDER

    # Income Budget
    r = 5
    ws.cell(row=r, column=1, value="💰  INCOME BUDGET").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 7):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_green"], end_color=P["h_green"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Category", "Budgeted", "Actual", "Difference", "% Used", "Status"], 1)
    r += 1

    inc_budget = [
        ("Consulting", "$3,000", "$2,310", "+$690", "77%", "Under Budget"),
        ("Marketing", "$2,000", "$1,540", "+$460", "77%", "Under Budget"),
        ("Branding", "$2,000", "$1,848", "+$152", "92%", "On Track"),
        ("Reporting", "$2,500", "$2,750", "-$250", "110%", "Over Budget"),
        ("Design", "$2,500", "$2,145", "+$355", "86%", "On Track"),
    ]
    for cat, budgeted, actual, diff, pct, status in inc_budget:
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=budgeted)
        ws.cell(row=r, column=3, value=actual)
        ws.cell(row=r, column=4, value=diff)
        ws.cell(row=r, column=5, value=pct)
        ws.cell(row=r, column=6, value=status)
        for c in range(1, 7):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        # Status coloring
        if "Over" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
            ws.cell(row=r, column=4).fill = PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
        elif "Under" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        elif "On Track" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_blue"], end_color=P["status_blue"], fill_type="solid")
        r += 1

    # Expense Budget
    r += 1
    ws.cell(row=r, column=1, value="💸  EXPENSE BUDGET").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 7):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_rose"], end_color=P["h_rose"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    pastel_header(ws, r, ["Category", "Budgeted", "Actual", "Difference", "% Used", "Status"], 1)
    r += 1

    exp_budget = [
        ("Software", "$100", "$83", "+$17", "83%", "Under Budget"),
        ("Advertising", "$500", "$625", "-$125", "125%", "Over Budget"),
        ("Office", "$500", "$500", "$0", "100%", "On Track"),
        ("Office Supplies", "$100", "$88", "+$12", "88%", "On Track"),
        ("Shipping", "$50", "$33", "+$17", "66%", "Under Budget"),
    ]
    for cat, budgeted, actual, diff, pct, status in exp_budget:
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=budgeted)
        ws.cell(row=r, column=3, value=actual)
        ws.cell(row=r, column=4, value=diff)
        ws.cell(row=r, column=5, value=pct)
        ws.cell(row=r, column=6, value=status)
        for c in range(1, 7):
            ws.cell(row=r, column=c).font = Font(name="Calibri", size=10, color=P["text_dark"])
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        if "Over" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
            ws.cell(row=r, column=4).fill = PatternFill(start_color=P["status_red"], end_color=P["status_red"], fill_type="solid")
        elif "Under" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_green"], end_color=P["status_green"], fill_type="solid")
        elif "On Track" in status:
            ws.cell(row=r, column=6).fill = PatternFill(start_color=P["status_blue"], end_color=P["status_blue"], fill_type="solid")
        r += 1

    # Budget Summary
    r += 1
    ws.cell(row=r, column=1, value="📋  BUDGET SUMMARY").font = Font(name="Calibri", bold=True, size=12, color=P["text_dark"])
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill(start_color=P["h_blue"], end_color=P["h_blue"], fill_type="solid")
        ws.cell(row=r, column=col).border = THIN_BORDER
    r += 1
    summary = [
        ("Total Income Budget", "$12,000"),
        ("Total Income Actual", "$10,593"),
        ("Total Expense Budget", "$1,250"),
        ("Total Expense Actual", "$1,329"),
        ("Net Budget (Income - Expense)", "$10,750"),
        ("Net Actual", "$9,264"),
    ]
    for label, val in summary:
        ws.cell(row=r, column=1, value=label).font = Font(name="Calibri", bold=True, size=10, color=P["text_dark"])
        ws.cell(row=r, column=2, value=val).font = Font(name="Calibri", size=10, color=P["text_dark"])
        for c in range(1, 3):
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).fill = PatternFill(start_color=P["white"], end_color=P["white"], fill_type="solid")
        r += 1

    set_widths(ws, {"A": 22, "B": 14, "C": 14, "D": 14, "E": 12, "F": 14})


def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    tabs = [
        ("📋 Instructions",      create_instructions),
        ("⚙️ Setup",              create_setup),
        ("📊 Dashboard",          create_dashboard),
        ("📅 Calendar",           create_calendar),
        ("👥 Clients",            create_clients),
        ("💬 Communication Log",  create_comms),
        ("☑️ Task-Project",       create_tasks),
        ("🧾 Invoices",           create_invoices),
        ("🖨️ Print-Invoice",     create_print_invoice),
        ("🟢 Income Entry",       create_income),
        ("🔴 Expense Entry",      create_expenses),
        ("📆 Monthly View",       create_monthly_view),
        ("📊 12-Month View",      create_annual_view),
        ("🔄 Reconciliation",     create_reconciliation),
        ("⚖️ Balance",            create_balance),
        ("💰 Budget",             create_budget),
    ]

    for tab_name, create_fn in tabs:
        ws = wb.create_sheet(tab_name)
        create_fn(ws)

    wb.active = wb.sheetnames.index("📊 Dashboard")

    output_path = "Client_Tracker_Template.xlsx"
    wb.save(output_path)
    print(f"✅ Spreadsheet saved: {output_path}")
    print(f"   {len(tabs)} tabs created")


if __name__ == "__main__":
    main()
