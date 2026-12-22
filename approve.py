"""Human-only approval step: show report and require exact confirmation."""
import argparse
from report_core import approve_human

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("report_id")
    args = parser.parse_args()
    raise SystemExit(0 if approve_human(args.report_id) else 1)
