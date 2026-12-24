"""Build an entire monthly public journal from exact, verified source slots."""
import copy
import re
from datetime import datetime, timezone

FIELDS = ("content", "page", "homework")


def canonical(value):
    if isinstance(value, str):
        return re.sub(r"\s+", "", value).translate(str.maketrans({"＃":"#", "，":",", "、":","}))
    return value


def prepare_full_month(published, extracted, regular_keys, official_keys, local_today, approved_fields, completed_at, *, verified_teachers=None):
    baseline = published["entries"]
    source = extracted["entries"]
    if not baseline or baseline.keys() != source.keys() or not baseline.keys() <= official_keys:
        raise ValueError("official_month_not_completely_verified")
    result = copy.deepcopy(published)
    held = set()
    replacements = 0
    fields_added = 0
    lessons_changed = 0
    for key, previous in baseline.items():
        if key not in regular_keys or key[:10] > local_today:
            continue
        row = source[key]
        # When names have been removed from the public journal, compare with
        # the independently verified timetable in memory. Never add a name.
        teacher = previous.get("teacher")
        if not teacher and verified_teachers is not None:
            teacher = verified_teachers.get(key)
            if not teacher:
                held.add(key)
                continue
        if (not row.get("sessionNumber") or row.get("sessionNumber") != previous.get("sessionNumber")
                or row.get("teacher") != teacher):
            held.add(key)
            continue
        source_values = {name: source[key].get(name) for name in FIELDS}
        allowed = approved_fields(source_values, {})
        new = result["entries"][key]
        changed = False
        for name in FIELDS:
            old, raw = previous.get(name), source_values[name]
            if old == raw or not (old or raw):
                continue
            if not raw or name not in allowed:
                held.add(key)
                continue
            if not old:
                new[name] = allowed[name]
            elif name == "homework" and isinstance(old, list) and isinstance(raw, list):
                old_items = {canonical(component) for component in old}
                if not old_items.intersection(canonical(component) for component in raw):
                    held.add(key)
                    continue
                additions = []
                for component in raw:
                    canonical_component = canonical(component)
                    if canonical_component not in old_items:
                        old_items.add(canonical_component)
                        additions.append(component)
                if not additions:
                    continue
                new[name] = [*old, *additions]
            elif canonical(old) == canonical(raw):
                continue
            else:
                if (name == "content" and teacher and not previous.get("report")
                        and str(row.get("report") or "").strip()
                        and re.fullmatch(r"単元テスト[①-⑳](?:実施日)?", old)
                        and not raw.startswith("単元テスト")):
                    new[name] = allowed[name]
                    replacements += 1
                else:
                    held.add(key)
                    continue
            fields_added += 1
            changed = True
        lessons_changed += changed
    if completed_at.tzinfo is None:
        raise ValueError("completion_time_must_include_timezone")
    if not held:
        result["generatedAt"] = completed_at.astimezone(timezone.utc).isoformat()
    return result, {"changedLessons": lessons_changed, "changedFields": fields_added,
                    "wholeMonthVerified": not held, "preservedContent": len(held),
                    "replacedPlans": replacements, "verifiedLessons": len(baseline) - len(held),
                    "generatedAt": result["generatedAt"]}
