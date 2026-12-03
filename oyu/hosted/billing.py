"""Stripe billing: Checkout for Pro and Team, the customer portal for card changes and cancelling,
and the webhook that tells the app when a plan changes. TEST MODE ONLY until Gate 4 (config.py
refuses a live key)."""

from __future__ import annotations

import json

import stripe

from .config import Settings
from .db import Store

ACTIVE = {"active", "trialing", "past_due"}  # past_due: keep access while Stripe retries the card


class Billing:
    def __init__(self, settings: Settings, store: Store):
        self.s = settings
        self.store = store
        self.client = stripe.StripeClient(settings.stripe_secret_key) if settings.stripe_secret_key else None

    def price_for(self, plan: str) -> str:
        return {"pro": self.s.stripe_price_pro, "team": self.s.stripe_price_team}.get(plan, "")

    def plan_for_price(self, price_id: str) -> str | None:
        return {self.s.stripe_price_pro: "pro", self.s.stripe_price_team: "team"}.get(price_id) if price_id else None

    def checkout_url(self, team: dict, user: dict, plan: str) -> str:
        if not self.client or not self.price_for(plan):
            raise RuntimeError("Billing isn't set up yet.")
        params = {
            "mode": "subscription",
            "line_items": [{"price": self.price_for(plan), "quantity": 1}],
            "client_reference_id": str(team["id"]),
            "metadata": {"team_id": str(team["id"]), "plan": plan},
            "subscription_data": {"metadata": {"team_id": str(team["id"]), "plan": plan}},
            "success_url": f"{self.s.base_url}/account?billing=success",
            "cancel_url": f"{self.s.base_url}/account?billing=cancelled",
            "allow_promotion_codes": True,
        }
        if team.get("stripe_customer_id"):
            params["customer"] = team["stripe_customer_id"]
        else:
            params["customer_email"] = user["email"]
        return self.client.v1.checkout.sessions.create(params=params).url

    def portal_url(self, team: dict) -> str:
        if not self.client or not team.get("stripe_customer_id"):
            raise RuntimeError("No billing account yet.")
        return self.client.v1.billing_portal.sessions.create(params={
            "customer": team["stripe_customer_id"], "return_url": f"{self.s.base_url}/account"}).url

    def handle_webhook(self, payload: bytes, sig_header: str | None) -> str:
        """Verify Stripe's signature, then update the team's plan. Returns what it did (for tests/logs)."""
        if not self.s.stripe_webhook_secret:
            raise ValueError("webhook secret not set")
        stripe.Webhook.construct_event(payload, sig_header, self.s.stripe_webhook_secret)  # raises if forged
        event = json.loads(payload)
        if self.store.seen_stripe_event(event["id"]):
            return "duplicate"
        kind, obj = event["type"], event["data"]["object"]

        if kind == "checkout.session.completed" and obj.get("mode") == "subscription":
            team_id = int((obj.get("metadata") or {}).get("team_id") or obj.get("client_reference_id") or 0)
            plan = (obj.get("metadata") or {}).get("plan")
            if not self.store.team(team_id) or plan not in ("pro", "team"):
                return "ignored"
            self.store.set_billing(team_id, plan=plan, stripe_customer_id=obj.get("customer"),
                                   stripe_subscription_id=obj.get("subscription"), subscription_status="active")
            return f"team {team_id} -> {plan}"

        if kind in ("customer.subscription.created", "customer.subscription.updated", "customer.subscription.deleted"):
            team = self.store.team_by_customer(obj.get("customer") or "")
            if not team:
                tid = (obj.get("metadata") or {}).get("team_id")
                team = self.store.team(int(tid)) if tid and str(tid).isdigit() else None
            if not team:
                return "ignored"
            status = obj.get("status")
            items = (obj.get("items") or {}).get("data") or []
            plan = self.plan_for_price(((items[0].get("price") or {}).get("id")) if items else "")
            if kind != "customer.subscription.deleted" and status == "incomplete":
                return "ignored"  # first payment still in progress; events can arrive out of order
            if kind == "customer.subscription.deleted" or status not in ACTIVE or plan is None:
                self.store.set_billing(team["id"], plan="free", subscription_status=status or "canceled",
                                       stripe_customer_id=obj.get("customer"),
                                       stripe_subscription_id=None if kind.endswith("deleted") else obj.get("id"))
                return f"team {team['id']} -> free"
            self.store.set_billing(team["id"], plan=plan, subscription_status=status,
                                   stripe_customer_id=obj.get("customer"), stripe_subscription_id=obj.get("id"))
            return f"team {team['id']} -> {plan}"
        return "ignored"
