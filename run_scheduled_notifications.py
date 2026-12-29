"""Single daily Render Cron entry point for CETTP email reminders.

Run with the same DATABASE_URL and Gmail SMTP environment as the web service.
"""
import json
import os
import sys
import traceback

from app import app
from calendar_reminders import run as run_calendar_reminders


def main():
    results = {"calendar": None, "investment_wht": None}
    errors = []

    try:
        results["calendar"] = run_calendar_reminders()
    except Exception as exc:
        errors.append(f"calendar: {type(exc).__name__}: {exc}")
        traceback.print_exc()

    token = os.environ.get("INVESTMENT_WHT_CRON_TOKEN", "").strip()
    if not token:
        errors.append("investment_wht: INVESTMENT_WHT_CRON_TOKEN is not configured")
    else:
        try:
            with app.test_client() as client:
                response = client.post(
                    "/tax-investment-wht/reminders/run",
                    headers={"X-CETTP-CRON-TOKEN": token},
                )
                if response.status_code != 200:
                    errors.append(f"investment_wht: reminder endpoint returned HTTP {response.status_code}: {response.get_data(as_text=True)[:1000]}")
                else:
                    results["investment_wht"] = response.get_json(silent=True) or {"status": "completed"}
        except Exception as exc:
            errors.append(f"investment_wht: {type(exc).__name__}: {exc}")
            traceback.print_exc()

    print(json.dumps({"results": results, "errors": errors}, default=str, indent=2))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
