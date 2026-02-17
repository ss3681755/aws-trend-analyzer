"""Excel styling constants and timezone helpers."""

from datetime import datetime

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ── Colors ────────────────────────────────────────────────────────

DARK_BLUE = "1B3A5C"
MED_BLUE = "2E5984"
LIGHT_BLUE = "D6E4F0"
WHITE = "FFFFFF"
LIGHT_GRAY = "F2F2F2"
RED_BG = "FDE8E8"
GREEN_BG = "E8F5E9"
YELLOW_BG = "FFF9E6"
ORANGE_BG = "FFF3E0"


# ── Fills ─────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", fgColor=DARK_BLUE)
SUBHEADER_FILL = PatternFill("solid", fgColor=LIGHT_BLUE)
ALT_ROW_FILL = PatternFill("solid", fgColor=LIGHT_GRAY)
RED_FILL = PatternFill("solid", fgColor=RED_BG)
GREEN_FILL = PatternFill("solid", fgColor=GREEN_BG)
YELLOW_FILL = PatternFill("solid", fgColor=YELLOW_BG)
ORANGE_FILL = PatternFill("solid", fgColor=ORANGE_BG)


# ── Fonts ─────────────────────────────────────────────────────────

HEADER_FONT = Font(name="Arial", bold=True, color=WHITE, size=11)
SUBHEADER_FONT = Font(name="Arial", bold=True, color=DARK_BLUE, size=11)
LABEL_FONT = Font(name="Arial", bold=True, color="333333", size=10)
NORMAL_FONT = Font(name="Arial", color="333333", size=10)
MONEY_FONT = Font(name="Arial", color="333333", size=10)
RED_FONT = Font(name="Arial", color="CC0000", size=10, bold=True)
GREEN_FONT = Font(name="Arial", color="1B7A1B", size=10, bold=True)


# ── Borders & Formats ────────────────────────────────────────────

THIN_BORDER = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)
DOUBLE_BOTTOM = Border(top=Side(style="double"), bottom=Side(style="double"))
MONEY_FMT = '$#,##0.00'
PCT_FMT = '0.0%'


# ── Timezone Helpers ──────────────────────────────────────────────

def _local_now():
    """Return current time with local timezone info."""
    return datetime.now().astimezone()


def _tz_label():
    """Return short timezone label like 'IST', 'PST', 'UTC+5:30'."""
    return _local_now().strftime("%Z") or "UTC"
