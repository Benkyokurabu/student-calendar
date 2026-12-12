#!/usr/bin/env python3
"""Apply an independently prepared, journal-only plan to a publication checkout."""
from __future__ import annotations

import argparse
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path
import re

from prepare_read_only_journal_publication import JST, safely_approved_fields
from read_only_journal_publication import PUBLIC_INSTRUCTION_FIELDS


def check_candidate(previous_bytes, candidate_bytes, filename, today):
    month = filename.removeprefix("journal_").removesuffix(".json")
    previous = json.loads(previous_bytes)
    candidate = json.loads(candidate_bytes)
    if (previous.get("month") != month or candidate.get("month") != month
            or previous.keys() != candidate.keys()
            or previous["entries"].keys() != candidate["entries"].keys()):
        raise ValueError("The journal month, schema or timetable keys changed")
    for field in previous.keys() - {"entries"}:
        if previous[field] != candidate[field]:
            raise ValueError("Journal-wide metadata must be retained")
    changed = 0
    for key, old in previous["entries"].items():
        row = candidate["entries"][key]
        diffs = {
            field: row.get(field) for field in old.keys() | row.keys()
            if old.get(field) != row.get(field)
        }
        if not diffs:
            continue
        parts = key.split("|")
        if (len(parts) != 5 or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", parts[0])
                or parts[0][:7] != month or parts[0] > today
                or parts[2] not in ("hon", "minami") or "_special_" in parts[3]
                or set(diffs) - set(PUBLIC_INSTRUCTION_FIELDS)
                or any(old.get(field) or not value for field, value in diffs.items())):
            raise ValueError("The candidate modifies an unapproved lesson or field")
        planned = {field: row.get(field) for field in PUBLIC_INSTRUCTION_FIELDS}
        if any(safely_approved_fields(planned, old).get(field) != value for field, value in diffs.items()):
            raise ValueError("A candidate value is outside the public curriculum rules")
        changed += 1
    return changed


def stage_publication(repo, plan_directory, today):
    plan = json.loads((plan_directory / "publication-plan.json").read_bytes())
    if plan.get("originalsWritten") != 0 or plan.get("published") is not False:
        raise ValueError("Expected a read-only plan")
    ready = []
    for filename, proof in plan["files"].items():
        if not re.fullmatch(r"journal_\d{4}-(0[1-9]|1[0-2])\.json", filename):
            raise ValueError("Unexpected file in read-only publication")
        current = repo / filename
        proposed = plan_directory / filename
        if current.is_symlink() or proposed.is_symlink():
            raise ValueError("Refusing a linked file")
        before, after = current.read_bytes(), proposed.read_bytes()
        if (sha256(before).hexdigest() != proof["previousSha256"]
                or sha256(after).hexdigest() != proof["candidateSha256"]):
            raise ValueError("The prior publication or candidate bytes have changed")
        count = check_candidate(before, after, filename, today)
        if not count:
            raise ValueError("No safely publishable data in listed file")
        ready.append((current, after, count))
    # Only stage to the private checkout after every candidate has passed.
    for target, content, _ in ready:
        pending = target.with_suffix(".journal-pending")
        with pending.open("xb") as stream:
            stream.write(content)
        pending.replace(target)
    return {"files": [target.name for target, _, _ in ready],
            "changedLessons": sum(count for _, _, count in ready)}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--repo", type=Path, default=Path.cwd())
    parser.add_argument("--plan", type=Path, required=True)
    args = parser.parse_args()
    summary = stage_publication(args.repo.resolve(), args.plan.resolve(), datetime.now(JST).date().isoformat())
    print(json.dumps(summary))


if __name__ == "__main__":
    main()
