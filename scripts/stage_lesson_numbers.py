"""Merge verified lesson headers into the published month without changing journal text."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
import re

from validate_journal_publish import validate

HEADER_FIELDS = {"sessionNumber", "monthNum", "weekNum"}


def stage(repo, snapshots):
    snapshot = json.loads((snapshots / "lesson-numbers.json").read_bytes())
    month = snapshot["month"]
    if not re.fullmatch(r"20[0-9]{2}-(?:0[1-9]|1[012])", month):
        raise ValueError("Invalid snapshot month")
    schedule = repo / f"schedule_{month}.json"
    schedule_bytes = schedule.read_bytes()
    git_bytes = schedule_bytes.replace(b"\r\n", b"\n")
    if hashlib.sha256(git_bytes).hexdigest() != snapshot["scheduleSha256"]:
        raise ValueError("Accepted schedule changed after the headers were read")
    keys = {
        "|".join(str(row.get(field, "")) for field in ("date", "time", "campus", "groupKey", "room")).replace("~", "～")
        for row in json.loads(schedule_bytes)
    }
    headers = snapshot["entries"]
    if not headers or set(headers) - keys:
        raise ValueError("The header snapshot contains unconfirmed lesson slots")
    for row in headers.values():
        if set(row) != HEADER_FIELDS or not re.fullmatch(r"(?:[0-9]{1,3}|特)", row["sessionNumber"]):
            raise ValueError("The snapshot contains fields other than verified lesson headers")
        if any(not re.fullmatch(r"[0-9]{0,2}", row[field]) for field in ("monthNum", "weekNum")):
            raise ValueError("The snapshot contains an invalid month or week")
    monthly = repo / f"journal_{month}.json"
    existed = monthly.exists()
    baseline = json.loads(monthly.read_bytes()) if existed else {"month": month, "entries": {}}
    if baseline["month"] != month or set(baseline["entries"]) - keys:
        raise ValueError("Published diary and accepted schedule identities differ")
    missing = {"teacher": "", "sessionNumber": "", "monthNum": "", "weekNum": ""}
    merged = {key: {**missing, **baseline["entries"].get(key, {})} for key in sorted(keys)}
    for key, row in headers.items():
        for field, value in row.items():
            if value and not merged[key].get(field):
                merged[key][field] = value
    if not existed or merged != baseline["entries"]:
        generated_at = snapshot["generatedAt"]
        if baseline.get("generatedAt"):
            old_date = datetime.fromisoformat(baseline["generatedAt"])
            if old_date.tzinfo is None:
                from datetime import timezone
                old_date = old_date.replace(tzinfo=timezone.utc)
            if old_date > datetime.fromisoformat(generated_at):
                generated_at = baseline["generatedAt"]
        candidate = snapshots / monthly.name
        candidate.write_text(json.dumps({**baseline, "month": month, "generatedAt": generated_at, "entries": merged},
                                        ensure_ascii=False, indent=2)+"\n", encoding="utf-8", newline="\n")
        if errors := validate(candidate, schedule, monthly if existed else None):
            raise ValueError("Diary validation failed: " + ", ".join(errors))
        monthly.write_bytes(candidate.read_bytes())
    name = f"journal_map_{month}.json"
    map_path = repo / name
    if not map_path.exists():
        mapping = json.loads((snapshots / name).read_bytes())
        if mapping["month"] != month or not mapping["slots"] or any(
                key not in keys or key.split("|")[3] != group
                for group, values in mapping["slots"].items() for key in values):
            raise ValueError("The diary index contains mismatched lesson slots")
        map_path.write_bytes((snapshots / name).read_bytes())
    print(json.dumps({"month": month, "confirmedInOriginals": len(headers),
                      "displayable": sum(bool(row["sessionNumber"]) for row in merged.values()), "total": len(keys)}))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("repo", type=Path)
    parser.add_argument("snapshots", type=Path)
    args = parser.parse_args()
    stage(args.repo, args.snapshots)
