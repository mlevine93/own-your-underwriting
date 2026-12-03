"""The hosted version (v0.3): accounts, plans, usage limits, Stripe billing (test mode), saved team
mappings and anonymous usage stats, wrapped around the same stateless engine as the self-host app.

Uploaded files are still never stored: not on disk, not in the database, not in logs.
Run locally: uvicorn oyu.hosted.app:app --reload   (see docs/HOSTED.md)
"""
