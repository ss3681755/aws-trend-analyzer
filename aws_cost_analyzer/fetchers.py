"""AWS Cost Explorer data fetching."""

import logging
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta

from .clients import _ce, _org

logger = logging.getLogger(__name__)


def get_account_names():
    try:
        accounts = {}
        paginator = _org().get_paginator("list_accounts")
        for page in paginator.paginate():
            for acct in page["Accounts"]:
                accounts[acct["Id"]] = acct["Name"]
        return accounts
    except Exception as e:
        logger.warning(f"Could not fetch account names (not in an Org?): {e}")
        return {}


def get_monthly_costs_by_account(start_date, end_date):
    results = []
    kwargs = {
        "TimePeriod": {"Start": start_date, "End": end_date},
        "Granularity": "MONTHLY",
        "Metrics": ["UnblendedCost"],
        "GroupBy": [{"Type": "DIMENSION", "Key": "LINKED_ACCOUNT"}],
    }
    while True:
        resp = _ce().get_cost_and_usage(**kwargs)
        results.extend(resp["ResultsByTime"])
        if "NextPageToken" in resp:
            kwargs["NextPageToken"] = resp["NextPageToken"]
        else:
            break
    return results


def get_monthly_costs_by_service(start_date, end_date):
    results = []
    kwargs = {
        "TimePeriod": {"Start": start_date, "End": end_date},
        "Granularity": "MONTHLY",
        "Metrics": ["UnblendedCost"],
        "GroupBy": [{"Type": "DIMENSION", "Key": "SERVICE"}],
    }
    while True:
        resp = _ce().get_cost_and_usage(**kwargs)
        results.extend(resp["ResultsByTime"])
        if "NextPageToken" in resp:
            kwargs["NextPageToken"] = resp["NextPageToken"]
        else:
            break
    return results


def get_daily_costs_current_month():
    today = datetime.utcnow()
    start = today.replace(day=1).strftime("%Y-%m-%d")
    end = today.strftime("%Y-%m-%d")
    if start == end:
        return []
    results = []
    kwargs = {
        "TimePeriod": {"Start": start, "End": end},
        "Granularity": "DAILY",
        "Metrics": ["UnblendedCost"],
        "GroupBy": [{"Type": "DIMENSION", "Key": "SERVICE"}],
    }
    while True:
        resp = _ce().get_cost_and_usage(**kwargs)
        results.extend(resp["ResultsByTime"])
        if "NextPageToken" in resp:
            kwargs["NextPageToken"] = resp["NextPageToken"]
        else:
            break
    return results


def get_ri_coverage(start_date, end_date):
    try:
        resp = _ce().get_reservation_coverage(
            TimePeriod={"Start": start_date, "End": end_date},
            Granularity="MONTHLY",
            GroupBy=[{"Type": "DIMENSION", "Key": "SERVICE"}],
        )
        return resp.get("CoveragesByTime", [])
    except Exception as e:
        logger.warning(f"RI coverage fetch failed: {e}")
        return []


def get_savings_plans_coverage(start_date, end_date):
    try:
        resp = _ce().get_savings_plans_coverage(
            TimePeriod={"Start": start_date, "End": end_date},
            Granularity="MONTHLY",
            GroupBy=[{"Type": "DIMENSION", "Key": "SERVICE"}],
        )
        return resp.get("SavingsPlansCoverages", [])
    except Exception as e:
        logger.warning(f"SP coverage fetch failed: {e}")
        return []


def get_cost_anomalies():
    try:
        ninety_days_ago = (datetime.utcnow() - timedelta(days=90)).strftime("%Y-%m-%d")
        today = datetime.utcnow().strftime("%Y-%m-%d")
        resp = _ce().get_anomalies(
            DateInterval={"StartDate": ninety_days_ago, "EndDate": today},
            MaxResults=50,
        )
        return resp.get("Anomalies", [])
    except Exception as e:
        logger.warning(f"Anomaly fetch failed: {e}")
        return []


def get_cost_forecast():
    try:
        today = datetime.utcnow()
        tomorrow = (today + timedelta(days=1)).strftime("%Y-%m-%d")
        month_end = (today.replace(day=1) + relativedelta(months=1)).strftime("%Y-%m-%d")
        if tomorrow >= month_end:
            return None
        resp = _ce().get_cost_forecast(
            TimePeriod={"Start": tomorrow, "End": month_end},
            Metric="UNBLENDED_COST",
            Granularity="MONTHLY",
        )
        return resp
    except Exception as e:
        logger.warning(f"Forecast fetch failed: {e}")
        return None
