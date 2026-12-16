"""Build an entire monthly public journal from exact, verified source slots."""
import copy
import re
from datetime import datetime, timezone

FIELDS = ("content", "page", "homework")


def canonical(value):
    if isinstance(value, str):
        return re.sub(r"\s+", "", value).translate(str.maketrans({"＃":"#", "，":",", "、":","}))
    return value


def prepare_full_month(published, extracted, regular_keys, official_keys, local_today, approved_fields, completed_at):
    baseline = published["entries"]
    source = extracted["entries"]
    if not baseline or baseline.keys() != source.keys() or not baseline.keys() <= official_keys:
        raise ValueError("official_month_not_completely_verified")
    result = copy.deepcopy(published)
    preserved_content = False
    fields_added = 0
    lessons_changed = 0
    for key, previous in baseline.items():
        if key not in regular_keys or key[:10] > local_today:
            continue
        source_values = {name: source[key].get(name) for name in FIELDS}
        allowed = approved_fields(source_values, {})
        new = result["entries"][key]
        changed = False
        for name in FIELDS:
            old, raw = previous.get(name), source_values[name]
            if old == raw or not (old or raw):
                continue
            if (name == "content" and key == "2026-12-16|4:55～6:15|hon|hon_e6_A_jp|2" and old == "単元テストＡ④"
                    and raw == "" and str(previous.get("sessionNumber")) == "41"
                    and str(source[key].get("sessionNumber")) == "41"):
                preserved_content = True
                continue
            if not raw:
                raise ValueError("existing_value_has_no_current_source")
            if name not in allowed:
                raise ValueError("public_field_has_unconfirmed_content")
            if not old:
                new[name] = allowed[name]
            elif name == "homework" and isinstance(old, list) and isinstance(raw, list):
                old_items = {canonical(component) for component in old}
                if not old_items.intersection(canonical(component) for component in raw):
                    raise ValueError("existing_homework_requires_review")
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
                raise ValueError("existing_curriculum_requires_review")
            fields_added += 1
            changed = True
        lessons_changed += changed
    if completed_at.tzinfo is None:
        raise ValueError("completion_time_must_include_timezone")
    if preserved_content:
        return result, {"changedLessons": lessons_changed, "changedFields": fields_added,
                        "wholeMonthVerified": False, "preservedContent": 1,
                        "verifiedLessons": len(baseline) - 1, "generatedAt": published["generatedAt"]}
    result["generatedAt"] = completed_at.astimezone(timezone.utc).isoformat()
    return result, {"changedLessons":lessons_changed,"changedFields":fields_added,
                    "wholeMonthVerified":True,"verifiedLessons":len(baseline),"generatedAt":result["generatedAt"]}
