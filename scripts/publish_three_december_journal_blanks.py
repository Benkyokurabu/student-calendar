"""Preview curriculum blanks across the requested month using the standard safe reader."""
from datetime import datetime
import json
from pathlib import Path
import sys

from extract_journal_to_json import make_entry_key
import prepare_read_only_journal_publication as reader
from promote_read_only_journal_candidate import stage_publication



APPROVED = {
    "2026-12-12|4:45～6:15|minami|minami_j3_A_math|1": {"content", "page", "homework"},
    "2026-12-12|6:35～8:05|hon|hon_j3_S_sci|1": {"content", "homework"},
    "2026-12-12|6:35～8:05|minami|minami_j1_B_math|2": {"content", "homework"},
}

def occurred_lessons(events, today):
    result = {}
    for lesson in events:
        if lesson.get("date", "9999") > today.isoformat() or not reader.is_regular(lesson) or not lesson.get("groupKey"):
            continue
        key = make_entry_key(lesson)
        if key not in APPROVED:
            continue
        if key in result:
            raise ValueError("Duplicate timetable key")
        result[key] = (key, lesson)
    return result


def compare(repository, output, today):
    original = reader.next_lessons_and_previous
    original_months = reader.get_months
    try:
        reader.get_months = lambda check_date: [check_date.strftime("%Y-%m")]
        reader.next_lessons_and_previous = occurred_lessons
        plan = reader.plan(repository, today, output)
    finally:
        reader.next_lessons_and_previous = original
        reader.get_months = original_months
    check = stage_publication(repository, output, today.isoformat())
    print(json.dumps({"phase": "verifiedBlanks", "statuses": plan["statuses"], **check,
                      "originalsWritten": 0, "published": False}), flush=True)


if __name__ == "__main__":
    try:
        today = datetime.now(reader.JST).date()
        compare(Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve(), today)
    except Exception:
        print(json.dumps({"phase": "verification", "observed": "safe-scope-unconfirmed",
                          "originalsWritten": 0, "published": False}), flush=True)
        sys.exit(1)
