"""Data parsing and trend analysis."""

from collections import defaultdict


def parse_monthly_grouped(raw_results):
    data = defaultdict(lambda: defaultdict(float))
    for period in raw_results:
        month = period["TimePeriod"]["Start"][:7]
        for group in period.get("Groups", []):
            key = group["Keys"][0]
            cost = float(group["Metrics"]["UnblendedCost"]["Amount"])
            data[month][key] += cost
    return dict(data)


def parse_daily_grouped(raw_results):
    data = defaultdict(lambda: defaultdict(float))
    for period in raw_results:
        date = period["TimePeriod"]["Start"]
        for group in period.get("Groups", []):
            svc = group["Keys"][0]
            cost = float(group["Metrics"]["UnblendedCost"]["Amount"])
            data[date][svc] += cost
    return dict(data)


def compute_trend_analysis(monthly_data, account_names):
    months = sorted(monthly_data.keys())
    if len(months) < 2:
        return {"months": months, "alerts": [], "totals": {}}

    all_keys = set()
    for m in months:
        all_keys.update(monthly_data[m].keys())

    prev_month = months[-2]
    curr_month = months[-1]
    alerts = []

    for key in all_keys:
        prev_cost = monthly_data[prev_month].get(key, 0)
        curr_cost = monthly_data[curr_month].get(key, 0)
        if prev_cost > 10:
            pct_change = (curr_cost - prev_cost) / prev_cost
            if pct_change > 0.10:
                display_name = account_names.get(key, key)
                alerts.append({
                    "key": key,
                    "name": display_name,
                    "prev": prev_cost,
                    "curr": curr_cost,
                    "change_pct": pct_change,
                    "change_abs": curr_cost - prev_cost,
                })

    alerts.sort(key=lambda x: x["change_abs"], reverse=True)
    totals = {m: sum(monthly_data[m].values()) for m in months}
    return {"months": months, "alerts": alerts, "totals": totals}
