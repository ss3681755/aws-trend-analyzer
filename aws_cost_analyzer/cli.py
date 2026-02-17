"""CLI walkthrough — checks setup, fetches data, generates report."""

import argparse
import logging
import platform
import subprocess
import sys
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta

import boto3

from .fetchers import (
    get_account_names, get_monthly_costs_by_account, get_monthly_costs_by_service,
    get_daily_costs_current_month, get_ri_coverage, get_savings_plans_coverage,
    get_cost_forecast, get_cost_anomalies,
)
from .processors import parse_monthly_grouped, parse_daily_grouped, compute_trend_analysis
from .report import generate_report
from .styles import _local_now

# ── Terminal Colors ───────────────────────────────────────────────

G = "\033[32m"  # green
R = "\033[31m"  # red
Y = "\033[33m"  # yellow
D = "\033[2m"   # dim
B = "\033[1m"   # bold
N = "\033[0m"   # reset


def _ok(msg):   print(f"  {G}\u2713{N} {msg}")
def _fail(msg, hint=""): print(f"  {R}\u2717 {msg}{N}"); hint and print(f"    {D}{hint}{N}")
def _warn(msg): print(f"  {Y}! {msg}{N}")
def _info(msg): print(f"  {D}{msg}{N}")


# ── Main CLI ─────────────────────────────────────────────────────

def cli():
    parser = argparse.ArgumentParser(description="AWS Cost Health Report")
    parser.add_argument("--months", type=int, default=3, metavar="N",
                        help="months of history to analyze (default: 3)")
    args = parser.parse_args()
    lookback = max(1, min(24, args.months))

    logging.basicConfig(level=logging.WARNING, format="  %(message)s")

    print(f"\n  {B}AWS Cost Health Report{N}")
    print(f"  {D}Checks setup, then generates an Excel report{N}\n")

    # ── Step 1: AWS credentials ──────────────────────────────
    print(f"  {B}Checking AWS credentials...{N}")
    try:
        sts = boto3.client("sts")
        identity = sts.get_caller_identity()
        account_id = identity["Account"]
        arn = identity["Arn"]
    except Exception:
        _fail("AWS credentials not configured")
        print()
        _info("Run one of these to set up credentials:")
        _info("  aws configure              (access key + secret)")
        _info("  aws configure sso          (SSO / Identity Center)")
        _info("  export AWS_PROFILE=name    (if you have named profiles)")
        print()
        sys.exit(1)

    masked = f"{account_id[:4]}****{account_id[-4:]}"
    _ok(f"Account {masked} \u2014 {arn}")

    # ── Step 2: Cost Explorer access ─────────────────────────
    print(f"\n  {B}Checking Cost Explorer access...{N}")
    try:
        seven_days_ago = (datetime.utcnow() - timedelta(days=7)).strftime("%Y-%m-%d")
        today_str = datetime.utcnow().strftime("%Y-%m-%d")
        boto3.client("ce").get_cost_and_usage(
            TimePeriod={"Start": seven_days_ago, "End": today_str},
            Granularity="DAILY",
            Metrics=["BlendedCost"],
        )
        _ok("Cost Explorer is enabled and accessible")
    except Exception as e:
        err = str(e)
        if "OptIn" in err or "not enabled" in err.lower():
            _fail("Cost Explorer is not enabled")
            print()
            _info("Enable it in the AWS Console:")
            _info("  Billing Console \u2192 Cost Explorer \u2192 Enable Cost Explorer")
            _info("  Then wait 24 hours for data and run this again.")
        else:
            _fail("Cannot access Cost Explorer")
            _info(f"Error: {err}")
            print()
            _info("Your IAM user needs ce:GetCostAndUsage permission.")
            _info("See setup/iam-policy.json in this project for the full policy.")
        print()
        sys.exit(1)

    # ── Step 3: Fetch data + generate report ─────────────────
    print(f"\n  {B}Generating report ({lookback} months)...{N}")

    today = datetime.utcnow()
    end_date = today.replace(day=1).strftime("%Y-%m-%d")
    start_date = (today.replace(day=1) - relativedelta(months=lookback)).strftime("%Y-%m-%d")

    _info("Fetching account names...")
    account_names = get_account_names()
    if not account_names:
        _warn("Could not fetch account names (not in an Organization? \u2014 account IDs will be used instead)")

    _info("Fetching monthly costs by account...")
    monthly_acct_raw = get_monthly_costs_by_account(start_date, end_date)
    monthly_acct_data = parse_monthly_grouped(monthly_acct_raw)
    if not monthly_acct_data:
        _warn("No monthly cost data returned \u2014 Cost Explorer may need 24h after enabling")

    _info("Fetching monthly costs by service...")
    monthly_svc_data = parse_monthly_grouped(get_monthly_costs_by_service(start_date, end_date))

    _info("Fetching daily costs (current month)...")
    daily_data = parse_daily_grouped(get_daily_costs_current_month())
    if not daily_data:
        _warn("No daily data yet (normal on the 1st of the month)")

    _info("Fetching RI coverage...")
    ri_start = (today.replace(day=1) - relativedelta(months=3)).strftime("%Y-%m-%d")
    ri_coverage = get_ri_coverage(ri_start, end_date)
    if not ri_coverage:
        _info("No RI coverage data (normal if you don't use Reserved Instances)")

    _info("Fetching Savings Plans coverage...")
    sp_coverage = get_savings_plans_coverage(ri_start, end_date)
    if not sp_coverage:
        _info("No Savings Plans data (normal if you don't use Savings Plans)")

    _info("Fetching cost forecast...")
    forecast = get_cost_forecast()
    if not forecast:
        _info("No forecast available (normal at end of month or with limited data)")

    _info("Fetching cost anomalies...")
    anomalies = get_cost_anomalies()

    _info("Analyzing trends...")
    trend_acct = compute_trend_analysis(monthly_acct_data, account_names)
    trend_svc = compute_trend_analysis(monthly_svc_data, {})

    _info("Building Excel report...")
    report_buffer = generate_report(
        trend_acct, trend_svc, monthly_acct_data, monthly_svc_data,
        daily_data, ri_coverage, sp_coverage, forecast,
        anomalies, account_names, lookback,
    )

    now = _local_now()
    filename = f"aws_cost_report_{now.strftime('%Y-%m-%d_%H%M')}.xlsx"
    with open(filename, "wb") as f:
        f.write(report_buffer.getvalue())

    _ok(f"Report saved: {filename}")

    # ── Quick summary in terminal ────────────────────────────
    months = trend_acct["months"]
    if len(months) >= 2:
        curr = trend_acct["totals"].get(months[-1], 0)
        prev = trend_acct["totals"].get(months[-2], 0)
        change = curr - prev
        pct = (change / prev * 100) if prev > 0 else 0
        direction = f"{R}+${change:,.2f} ({pct:+.1f}%){N}" if change > 0 else f"{G}${change:,.2f} ({pct:+.1f}%){N}"

        print(f"\n  {B}Summary{N}")
        _info(f"Last month:    ${prev:,.2f}")
        _info(f"This month:    ${curr:,.2f}")
        print(f"  {D}Change:        {N}{direction}")

        alerts = trend_acct["alerts"]
        if alerts:
            print(f"\n  {Y}Top cost increases:{N}")
            for a in alerts[:5]:
                print(f"    {a['name']}: +${a['change_abs']:,.2f} ({a['change_pct']*100:.1f}%)")

    # ── Open the file ────────────────────────────────────────
    print(f"\n  {G}{B}Done!{N} \u2192 {filename}\n")
    try:
        if platform.system() == "Darwin":
            subprocess.Popen(["open", filename], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        elif platform.system() == "Linux":
            subprocess.Popen(["xdg-open", filename], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass
