"""Admin commands for the hosted app (run where the env vars point at the right database).

  oyu-admin waitlist                 who is waiting to get in
  oyu-admin approve EMAIL [EMAIL..]  let them in and email each a log-in link
  oyu-admin set-plan EMAIL PLAN      comp a plan by hand (free | pro | team), e.g. for beta testers
  oyu-admin stats                    anonymous usage counts
"""

from __future__ import annotations

import argparse
import sys

from .app import create_app
from .config import PLANS


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="oyu-admin", description="Own Your Underwriting hosted admin")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("waitlist")
    a = sub.add_parser("approve")
    a.add_argument("emails", nargs="+")
    sp = sub.add_parser("set-plan")
    sp.add_argument("email")
    sp.add_argument("plan", choices=list(PLANS))
    sub.add_parser("stats")
    args = p.parse_args(argv)

    app = create_app()
    store = app.state.store
    if args.cmd == "waitlist":
        rows = store.waitlist()
        for r in rows:
            print(f"{r['created_at']:%Y-%m-%d}  {r['email']}  {r['name']}  {r['company']}  {r['role']}  {r['heard_about'] or ''}")
        print(f"{len(rows)} waiting")
    elif args.cmd == "approve":
        for email in args.emails:
            if not store.set_status(email, "active"):
                print(f"no account: {email}", file=sys.stderr)
                continue
            app.state.send_link(store.user_by_email(email))
            print(f"approved and emailed: {email}")
    elif args.cmd == "set-plan":
        u = store.user_by_email(args.email)
        if not u:
            print(f"no account: {args.email}", file=sys.stderr)
            return 1
        store.set_billing(u["team_id"], plan=args.plan)
        print(f"{args.email}'s team is now on {args.plan}")
    elif args.cmd == "stats":
        for r in store.stats_summary():
            print(r)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
