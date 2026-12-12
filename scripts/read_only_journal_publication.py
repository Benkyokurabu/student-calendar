"""Prepare a journal-only refresh from independent, version-checked reads.

This module does not open or write original files. Each supplied individual
result comes from the reader after schedule and workbook identity verification.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date
from typing import Mapping

from extract_journal_to_json import make_entry_key, workbook_filename_from_event

PUBLIC_INSTRUCTION_FIELDS = ("content", "page", "homework")


def timetable_by_key(events):
    indexed = {}
    for row in events:
        key = make_entry_key(row)
        if key in indexed:
            raise ValueError("The timetable has a duplicate lesson identity")
        indexed[key] = row
    return indexed


def verified_lesson_key_set(current_timetable, official_timetable):
    visible = timetable_by_key(current_timetable)
    original = timetable_by_key(official_timetable)
    # Different metadata, such as instructor display spelling, does not relax
    # the grouping or workbook alignment. Those fields affect extraction.
    compared = ("campus", "grade", "class", "subject", "groupKey", "special", "isSpecialLesson")
    return {
        key for key, row in visible.items() if key in original
        and all(row.get(field) == original[key].get(field) for field in compared)
    }


def prepare_independent_publication(baseline, current_timetable, official_timetable,
                                    verified_slots: Mapping, today: date):
    """Return a candidate and a status per slot. Failed reads preserve prior data.

    Fields approved for publication must be supplied in public_fields. The
    calling reader determines the scope of publication. This function never
    copies reports or recordings to the publicly served data.
    """
    trusted_keys = verified_lesson_key_set(current_timetable, official_timetable)
    current = timetable_by_key(current_timetable)
    year = int(baseline["month"][:4])
    unchanged = baseline["entries"]
    result = deepcopy(baseline)
    status = {}
    for key, source in verified_slots.items():
        if key not in current or key not in unchanged or key not in trusted_keys:
            status[key] = "timetable-disagrees"
            continue
        lesson = current[key]
        if lesson.get("isSpecialLesson"):
            status[key] = "no-journal-for-supplement"
            continue
        if date.fromisoformat(lesson["date"]) > today:
            status[key] = "future-lesson"
            continue
        expected_workbook = workbook_filename_from_event(lesson, year)
        if (not expected_workbook or not source or source.get("verified_version") is not True
                or source.get("workbook") != expected_workbook
                or source.get("date_column_matches") is not True):
            status[key] = "original-unconfirmed"
            continue
        old_entry = unchanged[key]
        if str(old_entry.get("sessionNumber", "")) != str(source.get("sessionNumber", "")):
            status[key] = "journal-session-disagrees"
            continue
        fields = source.get("public_fields", {})
        if (not isinstance(fields, dict)
                or set(fields) - set(PUBLIC_INSTRUCTION_FIELDS)
                or any(not valid_public_field(field, value) for field, value in fields.items())):
            status[key] = "publication-scope-unconfirmed"
            continue
        # An empty value is not evidence that a previous published field has
        # been intentionally removed. Only an independently proven override
        # should remove prior content.
        updated = {
            field: deepcopy(value) for field, value in fields.items()
            if value and value != old_entry.get(field)
        }
        result["entries"][key].update(updated)
        status[key] = "changed" if updated else "verified-no-change"
    return result, status


def valid_public_field(field, value):
    if field == "homework":
        return isinstance(value, list) and all(isinstance(item, str) and item.strip() for item in value)
    return isinstance(value, str) and (not value or bool(value.strip()))
