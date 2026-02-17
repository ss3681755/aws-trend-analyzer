#!/usr/bin/env python3
"""
AWS Cost Health Report
======================
Requires: Python 3.8+

Usage:
  python3 main.py                # last 3 months, default
  python3 main.py --months 6     # last 6 months
  python3 main.py --months 12    # full year
"""

from aws_cost_analyzer.cli import cli

if __name__ == "__main__":
    cli()
