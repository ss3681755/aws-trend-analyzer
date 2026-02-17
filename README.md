# AWS Cost Health Report

Generate an Excel cost report from AWS Cost Explorer with one command.

## Setup

### 1. Install Python 3.8+

```bash
python3 --version
```

If not installed: [python.org/downloads](https://www.python.org/downloads/) or `brew install python` on macOS.

### 2. Install and configure AWS CLI

```bash
brew install awscli
aws configure
```

You'll need your **Access Key ID**, **Secret Access Key**, and **region** (e.g. `us-east-1`). For SSO, use `aws configure sso` instead.

### 3. Enable Cost Explorer

1. Log in to the [AWS Billing Console](https://console.aws.amazon.com/billing/)
2. Click **Cost Explorer** → **Enable Cost Explorer**
3. Wait **24 hours** for data to populate

### 4. IAM permissions

Attach the managed policy **AWSBillingReadOnlyAccess** to your IAM user, or create a policy with these actions:

```
ce:GetCostAndUsage
ce:GetCostForecast
ce:GetReservationCoverage
ce:GetSavingsPlansCoverage
ce:GetAnomalies
```

### 5. Run setup

```bash
python3 setup.py
```

Creates a virtual environment, installs dependencies, and verifies your AWS access.

## Run

```bash
source venv/bin/activate
python3 main.py
```

Options:

```bash
python3 main.py              # last 3 months (default)
python3 main.py --months 6   # last 6 months
python3 main.py --months 12  # full year
```

## What's in the Report

| Tab | Contents |
|---|---|
| **Executive Summary** | Total spend, month-over-month change, forecast, cost spike alerts, anomalies |
| **Account Breakdown** | Monthly cost per linked account with chart |
| **Service Breakdown** | Monthly cost per AWS service with chart |
| **Daily (Current Month)** | Day-by-day spend by service |
| **RI & Savings Plans** | Coverage percentages and low-coverage flags |

Cost spikes (>10% month-over-month) are flagged as **LOW**, **MEDIUM**, or **HIGH** severity.

## Troubleshooting

| Issue | Fix |
|---|---|
| `AccessDeniedException` | Enable Cost Explorer in Billing Console |
| `NoCredentialsError` | Run `aws configure` |
| Empty RI/SP data | Normal if you don't use Reserved Instances or Savings Plans |
| `ModuleNotFoundError` | Run `source venv/bin/activate` first |
