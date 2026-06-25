"""
Orchestrates the full pipeline: load -> transform -> report -> dispatch.

Usage:
    python run.py                # run once
    python run.py --seed         # regenerate sample data then run
    python run.py --schedule     # run on the 1st of every month at 07:00
    python run.py --email        # also send the email digest after building
"""

import argparse
import logging
from datetime import date
from pathlib import Path

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
)
log = logging.getLogger("runner")


def run_pipeline(send_email: bool = False):
    from transform import (
        load_all, monthly_pnl, dept_expense_summary,
        revenue_by_product, headcount_cost_ratio, ytd_kpis,
    )
    from report import build
    from dispatch import send_digest

    log.info("loading source data...")
    sales, expenses, headcount = load_all()

    log.info("transforming...")
    pnl      = monthly_pnl(sales, expenses)
    dept_exp = dept_expense_summary(expenses)
    prod     = revenue_by_product(sales)
    cph      = headcount_cost_ratio(expenses, headcount)
    kpis     = ytd_kpis(pnl)

    log.info("building Excel report...")
    path = build(kpis, pnl, dept_exp, prod, cph)
    log.info(f"report saved -> {path.name}")

    log.info(
        f"YTD Revenue: ${kpis['ytd_revenue']:,.0f} | "
        f"EBITDA Margin: {kpis['avg_ebitda_margin']:.1f}% | "
        f"Best month: {kpis['best_month']}"
    )

    if send_email:
        log.info("sending email digest...")
        send_digest(kpis, pnl, path)

    return kpis


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--seed",     action="store_true", help="regenerate sample data")
    parser.add_argument("--schedule", action="store_true", help="run on monthly schedule")
    parser.add_argument("--email",    action="store_true", help="send email digest")
    args = parser.parse_args()

    if args.seed:
        import seed_data
        seed_data.run()

    run_pipeline(send_email=args.email)

    if args.schedule:
        import schedule, time
        # first of every month at 07:00
        schedule.every().month.do(run_pipeline)
        log.info("scheduled for the 1st of every month at 07:00. ctrl-c to stop.")
        while True:
            schedule.run_pending()
            time.sleep(3600)


if __name__ == "__main__":
    main()
