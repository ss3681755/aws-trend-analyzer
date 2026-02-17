"""Excel report generation — builds a 5-tab workbook."""

from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

from .styles import (
    DARK_BLUE, MED_BLUE, LIGHT_BLUE, WHITE,
    HEADER_FILL, SUBHEADER_FILL, ALT_ROW_FILL,
    RED_FILL, GREEN_FILL, YELLOW_FILL, ORANGE_FILL,
    HEADER_FONT, SUBHEADER_FONT, LABEL_FONT, NORMAL_FONT, MONEY_FONT,
    RED_FONT, GREEN_FONT,
    THIN_BORDER, DOUBLE_BOTTOM, MONEY_FMT, PCT_FMT,
    _local_now, _tz_label,
)


# ── Cell Helpers ──────────────────────────────────────────────────

def apply_header(ws, row, col_count, fill=HEADER_FILL, font=HEADER_FONT):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def write_cell(ws, row, col, value, font=NORMAL_FONT, fill=None, fmt=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    cell.border = THIN_BORDER
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    return cell


# ── Tab 1: Executive Summary ─────────────────────────────────────

def build_executive_summary(wb, trend_acct, trend_svc, forecast, anomalies_api, lookback):
    ws = wb.active
    ws.title = "Executive Summary"
    ws.sheet_properties.tabColor = DARK_BLUE

    ws.merge_cells("A1:G1")
    ws["A1"] = f"AWS Cost Analysis Report — {_local_now().strftime('%B %Y')}"
    ws["A1"].font = Font(name="Arial", bold=True, color=WHITE, size=16)
    ws["A1"].fill = HEADER_FILL
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 8):
        ws.cell(row=1, column=c).fill = HEADER_FILL

    ws.merge_cells("A2:G2")
    now = _local_now()
    ws["A2"] = f"Generated: {now.strftime('%Y-%m-%d %H:%M')} {_tz_label()}  |  Lookback: {lookback} months"
    ws["A2"].font = Font(name="Arial", color="666666", size=9, italic=True)
    ws["A2"].alignment = Alignment(horizontal="center")

    row = 4
    ws.merge_cells(f"A{row}:G{row}")
    ws[f"A{row}"] = "Key Metrics"
    ws[f"A{row}"].font = SUBHEADER_FONT
    ws[f"A{row}"].fill = SUBHEADER_FILL
    for c in range(1, 8):
        ws.cell(row=row, column=c).fill = SUBHEADER_FILL

    months = trend_acct["months"]
    curr_total = trend_acct["totals"].get(months[-1], 0) if months else 0
    prev_total = trend_acct["totals"].get(months[-2], 0) if len(months) >= 2 else 0
    change_abs = curr_total - prev_total
    change_pct = (change_abs / prev_total) if prev_total > 0 else 0

    metrics = [
        ("Prior Month Total", prev_total, MONEY_FMT),
        ("Current Month Total", curr_total, MONEY_FMT),
        ("Month-over-Month Change ($)", change_abs, MONEY_FMT),
        ("Month-over-Month Change (%)", change_pct, PCT_FMT),
    ]

    for i, (label, value, fmt) in enumerate(metrics):
        r = row + 1 + i
        write_cell(ws, r, 1, label, font=LABEL_FONT)
        cell = write_cell(ws, r, 2, value, font=MONEY_FONT, fmt=fmt)
        if isinstance(value, (int, float)):
            if "Change" in label and value > 0:
                cell.font = RED_FONT
                cell.fill = RED_FILL
            elif "Change" in label and value <= 0:
                cell.font = GREEN_FONT
                cell.fill = GREEN_FILL

    if forecast:
        r = row + 5
        write_cell(ws, r, 1, "Forecasted Month-End Total", font=LABEL_FONT)
        forecast_amt = float(forecast.get("Total", {}).get("Amount", 0))
        write_cell(ws, r, 2, forecast_amt + curr_total, font=MONEY_FONT, fmt=MONEY_FMT, fill=ORANGE_FILL)

    alert_row = row + 7
    ws.merge_cells(f"A{alert_row}:G{alert_row}")
    ws[f"A{alert_row}"] = "Cost Increase Alerts (>10% MoM by Account)"
    ws[f"A{alert_row}"].font = SUBHEADER_FONT
    ws[f"A{alert_row}"].fill = SUBHEADER_FILL
    for c in range(1, 8):
        ws.cell(row=alert_row, column=c).fill = SUBHEADER_FILL

    alert_headers = ["Account / Service", "Prior Month ($)", "Current Month ($)", "Change ($)", "Change (%)", "Severity", "Notes"]
    alert_row += 1
    for i, h in enumerate(alert_headers, 1):
        ws.cell(row=alert_row, column=i, value=h)
    apply_header(ws, alert_row, 7, fill=PatternFill("solid", fgColor=MED_BLUE))

    all_alerts = trend_acct["alerts"] + trend_svc.get("alerts", [])
    all_alerts.sort(key=lambda x: x["change_abs"], reverse=True)

    if not all_alerts:
        alert_row += 1
        ws.merge_cells(f"A{alert_row}:G{alert_row}")
        write_cell(ws, alert_row, 1, "No significant cost increases detected (>10% MoM)", font=GREEN_FONT, fill=GREEN_FILL)
    else:
        for a in all_alerts[:15]:
            alert_row += 1
            severity = "HIGH" if a["change_pct"] > 0.30 else "MEDIUM" if a["change_pct"] > 0.15 else "LOW"
            sev_fill = RED_FILL if severity == "HIGH" else ORANGE_FILL if severity == "MEDIUM" else YELLOW_FILL
            write_cell(ws, alert_row, 1, a["name"], font=LABEL_FONT)
            write_cell(ws, alert_row, 2, a["prev"], fmt=MONEY_FMT)
            write_cell(ws, alert_row, 3, a["curr"], fmt=MONEY_FMT)
            write_cell(ws, alert_row, 4, a["change_abs"], font=RED_FONT, fmt=MONEY_FMT)
            write_cell(ws, alert_row, 5, a["change_pct"], font=RED_FONT, fmt=PCT_FMT)
            write_cell(ws, alert_row, 6, severity, fill=sev_fill, font=LABEL_FONT)
            write_cell(ws, alert_row, 7, "")

    if anomalies_api:
        anom_row = alert_row + 2
        ws.merge_cells(f"A{anom_row}:G{anom_row}")
        ws[f"A{anom_row}"] = "AWS Cost Anomaly Detection Results (Last 90 Days)"
        ws[f"A{anom_row}"].font = SUBHEADER_FONT
        ws[f"A{anom_row}"].fill = SUBHEADER_FILL
        for c in range(1, 8):
            ws.cell(row=anom_row, column=c).fill = SUBHEADER_FILL

        anom_row += 1
        anom_headers = ["Anomaly ID", "Service", "Start Date", "End Date", "Expected ($)", "Actual ($)", "Impact ($)"]
        for i, h in enumerate(anom_headers, 1):
            ws.cell(row=anom_row, column=i, value=h)
        apply_header(ws, anom_row, 7, fill=PatternFill("solid", fgColor=MED_BLUE))

        for anom in anomalies_api[:20]:
            anom_row += 1
            impact = anom.get("Impact", {})
            root = anom.get("RootCauses", [{}])[0] if anom.get("RootCauses") else {}
            write_cell(ws, anom_row, 1, anom.get("AnomalyId", "")[:12])
            write_cell(ws, anom_row, 2, root.get("Service", "N/A"))
            write_cell(ws, anom_row, 3, anom.get("AnomalyStartDate", ""))
            write_cell(ws, anom_row, 4, anom.get("AnomalyEndDate", ""))
            write_cell(ws, anom_row, 5, float(impact.get("TotalExpectedSpend", 0)), fmt=MONEY_FMT)
            write_cell(ws, anom_row, 6, float(impact.get("TotalActualSpend", 0)), fmt=MONEY_FMT)
            write_cell(ws, anom_row, 7, float(impact.get("TotalImpact", 0)), font=RED_FONT, fmt=MONEY_FMT)

    for col, w in {"A": 30, "B": 20, "C": 20, "D": 18, "E": 16, "F": 14, "G": 30}.items():
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False


# ── Tab 2: Account Breakdown ─────────────────────────────────────

def build_account_breakdown(wb, monthly_acct_data, account_names):
    ws = wb.create_sheet("Account Breakdown")
    ws.sheet_properties.tabColor = MED_BLUE
    months = sorted(monthly_acct_data.keys())

    ws.merge_cells(f"A1:{get_column_letter(len(months)+3)}1")
    ws["A1"] = "Monthly Cost by Linked Account"
    ws["A1"].font = Font(name="Arial", bold=True, color=WHITE, size=14)
    ws["A1"].fill = HEADER_FILL
    for c in range(1, len(months) + 4):
        ws.cell(row=1, column=c).fill = HEADER_FILL

    headers = ["Account ID", "Account Name"] + [m for m in months] + ["MoM Change (%)"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=3, column=i, value=h)
    apply_header(ws, 3, len(headers), fill=PatternFill("solid", fgColor=MED_BLUE))

    all_accounts = set()
    for m in months:
        all_accounts.update(monthly_acct_data[m].keys())
    all_accounts = sorted(all_accounts)

    for idx, acct_id in enumerate(all_accounts):
        r = 4 + idx
        write_cell(ws, r, 1, acct_id)
        write_cell(ws, r, 2, account_names.get(acct_id, acct_id), font=LABEL_FONT)
        fill = ALT_ROW_FILL if r % 2 == 0 else None
        for mi, m in enumerate(months):
            cost = monthly_acct_data[m].get(acct_id, 0)
            write_cell(ws, r, 3 + mi, cost, fmt=MONEY_FMT, fill=fill)
        if len(months) >= 2:
            prev = monthly_acct_data[months[-2]].get(acct_id, 0)
            curr = monthly_acct_data[months[-1]].get(acct_id, 0)
            pct = (curr - prev) / prev if prev > 0 else 0
            cell = write_cell(ws, r, len(months) + 3, pct, fmt=PCT_FMT)
            if pct > 0.10:
                cell.font = RED_FONT; cell.fill = RED_FILL
            elif pct < -0.05:
                cell.font = GREEN_FONT; cell.fill = GREEN_FILL

    total_row = 4 + len(all_accounts)
    write_cell(ws, total_row, 1, "TOTAL", font=Font(name="Arial", bold=True, size=10))
    for mi, m in enumerate(months):
        total = sum(monthly_acct_data[m].values())
        cell = write_cell(ws, total_row, 3 + mi, total, font=Font(name="Arial", bold=True, size=10), fmt=MONEY_FMT)
        cell.border = DOUBLE_BOTTOM

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 22
    for c in range(3, len(months) + 4):
        ws.column_dimensions[get_column_letter(c)].width = 15

    if len(months) >= 2 and len(all_accounts) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "stacked"
        chart.title = "Monthly Cost by Account"
        chart.y_axis.title = "Cost ($)"
        chart.x_axis.title = "Month"
        chart.style = 10
        chart.width = 28
        chart.height = 14
        cats = Reference(ws, min_col=3, max_col=2 + len(months), min_row=3)
        for idx in range(len(all_accounts)):
            data_ref = Reference(ws, min_col=3, max_col=2 + len(months), min_row=4 + idx)
            ws_name = ws.cell(row=4 + idx, column=2).value or ws.cell(row=4 + idx, column=1).value
            chart.append(data_ref)
            chart.series[-1].title = ws_name if isinstance(ws_name, str) else str(ws_name)
        chart.set_categories(cats)
        ws.add_chart(chart, f"A{total_row + 3}")

    ws.sheet_view.showGridLines = False


# ── Tab 3: Service Breakdown ─────────────────────────────────────

def build_service_breakdown(wb, monthly_svc_data):
    ws = wb.create_sheet("Service Breakdown")
    ws.sheet_properties.tabColor = "4A90D9"
    months = sorted(monthly_svc_data.keys())

    ws.merge_cells(f"A1:{get_column_letter(len(months)+2)}1")
    ws["A1"] = "Monthly Cost by AWS Service"
    ws["A1"].font = Font(name="Arial", bold=True, color=WHITE, size=14)
    ws["A1"].fill = HEADER_FILL
    for c in range(1, len(months) + 3):
        ws.cell(row=1, column=c).fill = HEADER_FILL

    headers = ["AWS Service"] + months + ["MoM Change (%)"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=3, column=i, value=h)
    apply_header(ws, 3, len(headers), fill=PatternFill("solid", fgColor=MED_BLUE))

    all_services = set()
    for m in months:
        all_services.update(monthly_svc_data[m].keys())
    latest = months[-1] if months else None
    all_services = sorted(all_services, key=lambda s: monthly_svc_data.get(latest, {}).get(s, 0), reverse=True)

    for idx, svc in enumerate(all_services):
        r = 4 + idx
        write_cell(ws, r, 1, svc)
        fill = ALT_ROW_FILL if r % 2 == 0 else None
        for mi, m in enumerate(months):
            cost = monthly_svc_data[m].get(svc, 0)
            write_cell(ws, r, 2 + mi, cost, fmt=MONEY_FMT, fill=fill)
        if len(months) >= 2:
            prev = monthly_svc_data[months[-2]].get(svc, 0)
            curr = monthly_svc_data[months[-1]].get(svc, 0)
            pct = (curr - prev) / prev if prev > 0 else 0
            cell = write_cell(ws, r, len(months) + 2, pct, fmt=PCT_FMT)
            if pct > 0.10:
                cell.font = RED_FONT; cell.fill = RED_FILL
            elif pct < -0.05:
                cell.font = GREEN_FONT; cell.fill = GREEN_FILL

    total_row = 4 + len(all_services)
    write_cell(ws, total_row, 1, "TOTAL", font=Font(name="Arial", bold=True, size=10))
    for mi, m in enumerate(months):
        total = sum(monthly_svc_data[m].values())
        cell = write_cell(ws, total_row, 2 + mi, total, font=Font(name="Arial", bold=True, size=10), fmt=MONEY_FMT)
        cell.border = DOUBLE_BOTTOM

    ws.column_dimensions["A"].width = 35
    for c in range(2, len(months) + 3):
        ws.column_dimensions[get_column_letter(c)].width = 15

    if len(months) >= 3 and len(all_services) > 0:
        chart = LineChart()
        chart.title = "Top Services — Monthly Trend"
        chart.y_axis.title = "Cost ($)"
        chart.style = 10
        chart.width = 28
        chart.height = 14
        cats = Reference(ws, min_col=2, max_col=1 + len(months), min_row=3)
        for idx in range(min(5, len(all_services))):
            data_ref = Reference(ws, min_col=2, max_col=1 + len(months), min_row=4 + idx)
            chart.append(data_ref)
            chart.series[-1].title = all_services[idx]
        chart.set_categories(cats)
        ws.add_chart(chart, f"A{total_row + 3}")

    ws.sheet_view.showGridLines = False


# ── Tab 4: Daily Breakdown ───────────────────────────────────────

def build_daily_breakdown(wb, daily_data):
    ws = wb.create_sheet("Daily (Current Month)")
    ws.sheet_properties.tabColor = "8E44AD"

    if not daily_data:
        ws["A1"] = "No daily data available yet for current month."
        return

    dates = sorted(daily_data.keys())
    all_services = set()
    for d in dates:
        all_services.update(daily_data[d].keys())
    all_services = sorted(all_services, key=lambda s: sum(daily_data[d].get(s, 0) for d in dates), reverse=True)
    top_services = all_services[:15]

    ws.merge_cells(f"A1:{get_column_letter(len(dates)+2)}1")
    ws["A1"] = f"Daily Cost Breakdown — {_local_now().strftime('%B %Y')}"
    ws["A1"].font = Font(name="Arial", bold=True, color=WHITE, size=14)
    ws["A1"].fill = HEADER_FILL
    for c in range(1, len(dates) + 3):
        ws.cell(row=1, column=c).fill = HEADER_FILL

    short_dates = [d[5:] for d in dates]
    headers = ["AWS Service"] + short_dates + ["MTD Total"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=3, column=i, value=h)
    apply_header(ws, 3, len(headers), fill=PatternFill("solid", fgColor=MED_BLUE))

    for idx, svc in enumerate(top_services):
        r = 4 + idx
        write_cell(ws, r, 1, svc)
        fill = ALT_ROW_FILL if r % 2 == 0 else None
        mtd = 0
        for di, d in enumerate(dates):
            cost = daily_data[d].get(svc, 0)
            mtd += cost
            write_cell(ws, r, 2 + di, cost, fmt=MONEY_FMT, fill=fill)
        write_cell(ws, r, len(dates) + 2, mtd, font=LABEL_FONT, fmt=MONEY_FMT)

    total_row = 4 + len(top_services)
    write_cell(ws, total_row, 1, "DAILY TOTAL", font=Font(name="Arial", bold=True, size=10))
    grand_total = 0
    for di, d in enumerate(dates):
        day_total = sum(daily_data[d].values())
        grand_total += day_total
        cell = write_cell(ws, total_row, 2 + di, day_total, font=Font(name="Arial", bold=True, size=10), fmt=MONEY_FMT)
        cell.border = DOUBLE_BOTTOM
    write_cell(ws, total_row, len(dates) + 2, grand_total, font=Font(name="Arial", bold=True, size=10), fmt=MONEY_FMT)

    ws.column_dimensions["A"].width = 35
    for c in range(2, len(dates) + 3):
        ws.column_dimensions[get_column_letter(c)].width = 11
    ws.sheet_view.showGridLines = False


# ── Tab 5: RI & Savings Plans ────────────────────────────────────

def build_ri_sp_sheet(wb, ri_coverage, sp_coverage):
    ws = wb.create_sheet("RI & Savings Plans")
    ws.sheet_properties.tabColor = "E67E22"

    ws.merge_cells("A1:F1")
    ws["A1"] = "Reserved Instance & Savings Plan Coverage"
    ws["A1"].font = Font(name="Arial", bold=True, color=WHITE, size=14)
    ws["A1"].fill = HEADER_FILL
    for c in range(1, 7):
        ws.cell(row=1, column=c).fill = HEADER_FILL

    row = 3
    ws.merge_cells(f"A{row}:F{row}")
    ws[f"A{row}"] = "Reserved Instance Coverage by Service"
    ws[f"A{row}"].font = SUBHEADER_FONT
    ws[f"A{row}"].fill = SUBHEADER_FILL
    for c in range(1, 7):
        ws.cell(row=row, column=c).fill = SUBHEADER_FILL

    row += 1
    for i, h in enumerate(["Month", "Service", "On-Demand Cost ($)", "RI Cost ($)", "Coverage (%)", "Total Cost ($)"], 1):
        ws.cell(row=row, column=i, value=h)
    apply_header(ws, row, 6, fill=PatternFill("solid", fgColor=MED_BLUE))

    for period in ri_coverage:
        month = period.get("TimePeriod", {}).get("Start", "")[:7]
        for group in period.get("Groups", []):
            row += 1
            svc = group.get("Attributes", {}).get("SERVICE", "N/A")
            hrs = group.get("Coverage", {}).get("CoverageHours", {})
            od_cost = float(hrs.get("OnDemandHours", 0))
            ri_hrs = float(hrs.get("ReservedHours", 0))
            pct = float(hrs.get("CoverageHoursPercentage", 0)) / 100
            write_cell(ws, row, 1, month)
            write_cell(ws, row, 2, svc)
            write_cell(ws, row, 3, od_cost, fmt='#,##0.0')
            write_cell(ws, row, 4, ri_hrs, fmt='#,##0.0')
            cell = write_cell(ws, row, 5, pct, fmt=PCT_FMT)
            if pct < 0.5:
                cell.font = RED_FONT; cell.fill = RED_FILL
            write_cell(ws, row, 6, od_cost + ri_hrs, fmt='#,##0.0')

    row += 2
    ws.merge_cells(f"A{row}:F{row}")
    ws[f"A{row}"] = "Savings Plans Coverage by Service"
    ws[f"A{row}"].font = SUBHEADER_FONT
    ws[f"A{row}"].fill = SUBHEADER_FILL
    for c in range(1, 7):
        ws.cell(row=row, column=c).fill = SUBHEADER_FILL

    row += 1
    for i, h in enumerate(["Month", "Service", "Spend Covered ($)", "Total Spend ($)", "Coverage (%)", "Status"], 1):
        ws.cell(row=row, column=i, value=h)
    apply_header(ws, row, 6, fill=PatternFill("solid", fgColor=MED_BLUE))

    for period in sp_coverage:
        month = period.get("TimePeriod", {}).get("Start", "")[:7]
        for group in period.get("Groups", []):
            row += 1
            svc_attr = group.get("Attributes", {})
            svc = svc_attr.get("SERVICE", "N/A") if svc_attr else "N/A"
            cov = group.get("Coverage", {}).get("SpendCoveredBySavingsPlans", "0")
            total = group.get("Coverage", {}).get("TotalCost", "0")
            pct_str = group.get("Coverage", {}).get("CoveragePercentage", "0")
            pct = float(pct_str) / 100 if pct_str else 0
            write_cell(ws, row, 1, month)
            write_cell(ws, row, 2, svc)
            write_cell(ws, row, 3, float(cov), fmt=MONEY_FMT)
            write_cell(ws, row, 4, float(total), fmt=MONEY_FMT)
            write_cell(ws, row, 5, pct, fmt=PCT_FMT)
            status = "Good" if pct > 0.7 else "Review" if pct > 0.4 else "Low Coverage"
            status_fill = GREEN_FILL if pct > 0.7 else YELLOW_FILL if pct > 0.4 else RED_FILL
            write_cell(ws, row, 6, status, fill=status_fill, font=LABEL_FONT)

    for col, w in {"A": 14, "B": 30, "C": 22, "D": 20, "E": 16, "F": 18}.items():
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False


# ── Report Orchestrator ──────────────────────────────────────────

def generate_report(trend_acct, trend_svc, monthly_acct_data, monthly_svc_data,
                    daily_data, ri_coverage, sp_coverage, forecast,
                    anomalies_api, account_names, lookback=3):
    wb = Workbook()
    build_executive_summary(wb, trend_acct, trend_svc, forecast, anomalies_api, lookback)
    build_account_breakdown(wb, monthly_acct_data, account_names)
    build_service_breakdown(wb, monthly_svc_data)
    build_daily_breakdown(wb, daily_data)
    build_ri_sp_sheet(wb, ri_coverage, sp_coverage)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer
