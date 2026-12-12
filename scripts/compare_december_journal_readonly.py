
"""Compare the December publication with stable copies of its referenced workbooks."""
import json
import unicodedata
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path, PurePosixPath
import subprocess
import sys
import threading

from datetime import datetime
from extract_journal_to_json import make_entry_key, workbook_filename_from_event
from prepare_read_only_journal_publication import JST, is_regular, official_timetables, safely_approved_fields
from read_only_journal_publication import verified_lesson_key_set
from safe_journal_upload import GraphClient, GraphError, UploadSafetyError, listing_identities, read_original, remote_listing

REMOTE = "onedrive:●勉強クラブ共有/09　授業日誌"
CLIENTS = threading.local()


def needed_books(events, month):
    return {
        name for event in events if str(event.get("date", ""))[:7] == month
        if (name := workbook_filename_from_event(event, int(month[:4]))) is not None
    }


def matching_books(needed, identities):
    matched = defaultdict(list)
    for relative, identity in identities.items():
        name = PurePosixPath(relative).name
        if name in needed:
            matched[name].append(identity)
    return {name: matches[0] for name, matches in matched.items() if len(matches) == 1}


def client():
    if not hasattr(CLIENTS, "graph"):
        CLIENTS.graph = GraphClient.from_rclone()
    return CLIENTS.graph


def read_book(name, identity, destination):
    try:
        data, metadata = read_original(client(), *identity)
        if metadata.get("name") != name:
            return "name-changed"
        (destination / name).write_bytes(data)
        return ("stable", metadata["eTag"])
    except GraphError as error:
        return f"http-{error.status}"
    except UploadSafetyError:
        return "version-or-transport-unconfirmed"
    except Exception:
        return "read-unconfirmed"


def emit(phase, **values):
    print(json.dumps({"phase": phase, **values, "published": False, "originalsWritten": 0}), flush=True)


def run(root, month, prepare_full_month=None):
    publication = Path.cwd()
    raw_schedule = (publication / f"schedule_{month}.json").read_bytes()
    events = json.loads(raw_schedule)
    needed = needed_books(events, month)
    if not needed:
        emit("select", observed="schedule-has-no-workbooks")
        return 1
    try:
        found = matching_books(needed, listing_identities(remote_listing(REMOTE)))
    except Exception:
        emit("select", observed="workbook-index-unavailable", workbooksExpected=len(needed))
        return 1
    emit("selected", workbooksExpected=len(needed), referencedWorkbooks=len(found))
    if set(found) != needed:
        emit("select", observed="missing-or-ambiguous-workbook", workbooksExpected=len(needed), referencedWorkbooks=len(found))
        return 1
    originals = root / "originals"
    originals.mkdir()
    outcomes = Counter()
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(read_book, name, identity, originals): identity for name, identity in found.items()}
        verified_versions = {}
        for future, identity in futures.items():
            result = future.result()
            if isinstance(result, tuple):
                state, version = result
                verified_versions[identity] = version
            else:
                state = result
            outcomes[state] += 1
    emit("read", workbooksExpected=len(needed), workbooksRead=outcomes["stable"], outcomes=outcomes)
    if outcomes["stable"] != len(needed):
        emit("readIncomplete", observed="some-workbooks-unconfirmed", workbooksExpected=len(needed), workbooksRead=outcomes["stable"], outcomes=outcomes)
        return 1

    for attempt in range(3 if prepare_full_month else 1):
        output = root / f"compare-{attempt}"
        output.mkdir()
        (output / f"schedule_{month}.json").write_bytes(raw_schedule)
        for name in (f"journal_map_{month}.json", "journal_map_latest.json"):
            source = publication / name
            if source.is_file():
                (output / name).write_bytes(source.read_bytes())
        with (root / "private-extract.log").open("wb") as log:
            result = subprocess.run([sys.executable, "scripts/extract_journal_to_json.py", "--month", month,
                                     "--journal-dir", str(originals), "--repo-dir", str(output)],
                                    stdout=log, stderr=subprocess.STDOUT, check=False)
        if result.returncode:
            emit("extract", observed="extraction-unconfirmed", workbooksRead=len(needed))
            return 1
        if not prepare_full_month:
            break

        def changed_since_read(workbook):
            name, identity = workbook
            return name if client().metadata(*identity).get("eTag") != verified_versions[identity] else None

        with ThreadPoolExecutor(max_workers=4) as pool:
            changed = [name for name in pool.map(changed_since_read, found.items()) if name]
        emit("verifiedWorkbookVersions", attempt=attempt+1, total=len(found), changedDuringRead=len(changed))
        if not changed:
            break
        if attempt == 2:
            emit("completeMonthNotStaged", code="workbooks_kept_changing")
            return 2
        with ThreadPoolExecutor(max_workers=4) as pool:
            refreshed = [(found[name], pool.submit(read_book, name, found[name], originals)) for name in changed]
            for identity, reading in refreshed:
                result = reading.result()
                if not isinstance(result, tuple) or result[0] != "stable":
                    emit("completeMonthNotStaged", code="changed_workbook_could_not_be_verified")
                    return 2
                verified_versions[identity] = result[1]

    current_document = json.loads((publication / f"journal_{month}.json").read_bytes())
    current = current_document["entries"]
    candidate_document = json.loads((output / f"journal_{month}.json").read_bytes())
    candidate = candidate_document["entries"]
    fields = ("content", "page", "homework")
    official, timetable_receipts = official_timetables([month])
    approved_keys = verified_lesson_key_set(events, official[month])
    tracked_by_key = {make_entry_key(event): event for event in events if is_regular(event)}
    local_today = datetime.now(JST).date().isoformat()
    unresolved = Counter()
    conflicts = []
    empty_public_fields = []
    missing_homework_lines = []
    equal = 0
    for key in current.keys() & candidate.keys():
        changed_fields = [field for field in fields if current[key].get(field) != candidate[key].get(field)]
        if "homework" in changed_fields and key in approved_keys and key in tracked_by_key and tracked_by_key[key]["date"] <= local_today:
            before_homework = current[key].get("homework") or []
            source_homework = candidate[key].get("homework") or []
            safe = safely_approved_fields({name: candidate[key].get(name) for name in fields}, {})
            if isinstance(before_homework,list) and isinstance(source_homework,list) and safe.get("homework") == source_homework:
                missing = sum(1 for row in source_homework if row not in before_homework)
                if missing:
                    missing_homework_lines.append({"lessonKey":key,"publicLines":len(before_homework),
                                                   "sourceLines":len(source_homework),"missingSourceLines":missing})
        if not changed_fields:
            equal += 1
            continue
        if key not in tracked_by_key or tracked_by_key[key]["date"] > local_today:
            unresolved["supplementOrFuture"] += 1
        elif key not in approved_keys:
            unresolved["officialTimetableMismatch"] += 1
        else:
            for field in changed_fields:
                old, new = current[key].get(field), candidate[key].get(field)
                if old and not new:
                    unresolved["existingValueOnly"] += 1
                elif old and new:
                    unresolved["bothContainDifferentValues"] += 1
                    def canonical(value):
                        if isinstance(value, list):
                            return [canonical(component) for component in value]
                        return " ".join(unicodedata.normalize("NFKC", value).split()) if isinstance(value, str) else value
                    conflicts.append({"lessonKey": key, "field": field, "sameNormalizedValue": canonical(old) == canonical(new)})
                elif new:
                    unresolved["sourceOnly"] += 1
                    approved = safely_approved_fields({name: candidate[key].get(name) for name in fields}, current[key])
                    empty_public_fields.append({"lessonKey": key, "field": field, "publicFilterPassed": field in approved})
                else:
                    unresolved["equivalentBlankRepresentations"] += 1
    for identity, etag in timetable_receipts.values():
        if client().metadata(*identity).get("eTag") != etag:
            raise UploadSafetyError("Official timetable changed during full review")
    emit("compared", workbooksRead=len(needed), currentLessons=len(current), verifiedLessons=len(candidate),
         sameKeys=current.keys() == candidate.keys(), officialKeysChecked=len(approved_keys),
         equalCurriculumLessons=equal, differences=unresolved, conflictingPublicKeys=conflicts, verifiedBlankKeys=empty_public_fields, missingHomeworkLines=missing_homework_lines)
    if prepare_full_month:

        try:
            staged, summary = prepare_full_month(current_document, candidate_document, set(tracked_by_key),
                                                 approved_keys, local_today, safely_approved_fields, datetime.now(JST))
        except ValueError as error:
            emit("completeMonthNotStaged", code=str(error))
            return 2
        (publication / f"journal_{month}.json").write_text(json.dumps(staged,ensure_ascii=False,indent=2)+"\n",encoding="utf8")
        emit("completeMonthStaged",workbooksRead=len(verified_versions),**summary)
    return 0


if __name__ == "__main__":
    try:
        status = run(Path(sys.argv[1]), sys.argv[2])
    except Exception:
        emit("comparison", observed="comparison-unconfirmed")
        status = 1
    sys.exit(status)
