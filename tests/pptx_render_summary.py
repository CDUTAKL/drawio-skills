"""Summarize real integration-test exports. The smoke test owns all acceptance decisions."""
import json
import sys
from pathlib import Path


def summary(folder):
    print("| Synthetic test | Export round | Selected | Passed regions |")
    print("| -- | -- | -- | -- |")
    for path in sorted(Path(folder).glob("*/qa.json")):
        report = json.loads(path.read_bytes())
        for run in report["rounds"]:
            checks = [item for page in run["pages"] for item in page["checks"]]
            count = sum(bool(item["passed"]) for item in checks)
            accepted = "yes" if run["round"] == report["selected"] else "no"
            print(f"| {path.parent.name} | {run['round']} | {accepted} | {count}/{len(checks)} |")
            for item in checks:
                if not item["passed"]:
                    print(path.parent.name, run["round"], item["kind"], item["box"], item.get("error"),
                          file=sys.stderr)
    print("\nNegative controls must remain unselected. Each label is checked separately.")


if __name__ == "__main__":
    summary(sys.argv[1])
