#!/usr/bin/env python3
"""
Setup script for AWS Cost Health Report.

Creates a virtual environment, installs dependencies, and verifies AWS configuration.

Usage:
  python3 setup.py
"""

import os
import subprocess
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
VENV_DIR = os.path.join(SCRIPT_DIR, "venv")
REQUIREMENTS = os.path.join(SCRIPT_DIR, "requirements.txt")

# ── Terminal Colors ───────────────────────────────────────────────
G = "\033[32m"
R = "\033[31m"
Y = "\033[33m"
D = "\033[2m"
B = "\033[1m"
N = "\033[0m"


def _ok(msg):   print(f"  {G}\u2713{N} {msg}")
def _fail(msg): print(f"  {R}\u2717 {msg}{N}")
def _info(msg): print(f"  {D}{msg}{N}")


def main():
    print(f"\n  {B}AWS Cost Health Report — Setup{N}\n")

    # ── Step 1: Python version ─────────────────────────────────
    print(f"  {B}Checking Python version...{N}")
    v = sys.version_info
    if v < (3, 8):
        _fail(f"Python 3.8+ required (you have {v.major}.{v.minor}.{v.micro})")
        _info("Download from https://www.python.org/downloads/")
        sys.exit(1)
    _ok(f"Python {v.major}.{v.minor}.{v.micro}")

    # ── Step 2: Create venv ────────────────────────────────────
    print(f"\n  {B}Setting up virtual environment...{N}")
    if os.path.isdir(VENV_DIR):
        _ok(f"venv already exists at {VENV_DIR}")
    else:
        _info("Creating venv...")
        subprocess.check_call([sys.executable, "-m", "venv", VENV_DIR])
        _ok(f"Created venv at {VENV_DIR}")

    # ── Step 3: Install dependencies ──────────────────────────
    print(f"\n  {B}Installing dependencies...{N}")
    pip = os.path.join(VENV_DIR, "bin", "pip")
    subprocess.check_call([pip, "install", "-q", "-r", REQUIREMENTS])
    _ok("boto3, openpyxl, python-dateutil installed")

    # ── Step 4: AWS credentials ───────────────────────────────
    print(f"\n  {B}Checking AWS credentials...{N}")
    python = os.path.join(VENV_DIR, "bin", "python")
    result = subprocess.run(
        [python, "-c", "import boto3; sts = boto3.client('sts'); i = sts.get_caller_identity(); print(i['Account'], i['Arn'])"],
        capture_output=True, text=True,
    )
    if result.returncode == 0:
        parts = result.stdout.strip().split(" ", 1)
        account_id = parts[0]
        masked = f"{account_id[:4]}****{account_id[-4:]}"
        _ok(f"Account {masked}")
    else:
        _fail("AWS credentials not configured")
        print()
        _info("Run one of these to set up credentials:")
        _info("  aws configure              (access key + secret)")
        _info("  aws configure sso          (SSO / Identity Center)")
        _info("  export AWS_PROFILE=name    (if you have named profiles)")
        print()
        _info("Then run this setup again to verify.")
        sys.exit(1)

    # ── Step 5: Cost Explorer access ──────────────────────────
    print(f"\n  {B}Checking Cost Explorer access...{N}")
    result = subprocess.run(
        [python, "-c", """
import boto3
from datetime import datetime, timedelta
ce = boto3.client('ce')
end = datetime.utcnow().strftime('%Y-%m-%d')
start = (datetime.utcnow() - timedelta(days=7)).strftime('%Y-%m-%d')
ce.get_cost_and_usage(TimePeriod={'Start': start, 'End': end}, Granularity='DAILY', Metrics=['BlendedCost'])
print('ok')
"""],
        capture_output=True, text=True,
    )
    if result.returncode == 0 and "ok" in result.stdout:
        _ok("Cost Explorer is enabled and accessible")
    else:
        err = result.stderr
        if "OptIn" in err or "not enabled" in err.lower():
            _fail("Cost Explorer is not enabled")
            print()
            _info("Enable it in the AWS Console:")
            _info("  Billing Console \u2192 Cost Explorer \u2192 Enable Cost Explorer")
            _info("  Then wait 24 hours for data and run this again.")
        else:
            _fail("Cannot access Cost Explorer")
            _info("Your IAM user needs ce:GetCostAndUsage permission.")
            _info("See README.md for the required IAM policy.")
        sys.exit(1)

    # ── Done ──────────────────────────────────────────────────
    print(f"\n  {G}{B}Setup complete!{N}\n")
    _info("To generate a report:")
    print(f"\n    source venv/bin/activate")
    print(f"    python3 main.py\n")


if __name__ == "__main__":
    main()
