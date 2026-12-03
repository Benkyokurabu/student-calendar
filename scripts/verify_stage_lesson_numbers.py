import hashlib
import json
from pathlib import Path
import tempfile
from stage_lesson_numbers import stage

def write(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")

with tempfile.TemporaryDirectory() as temp:
    root = Path(temp)
    repo, snapshot = root / "repo", root / "snapshot"
    repo.mkdir()
    snapshot.mkdir()
    month = "2027-01"
    key = "2027-01-08|18:00～19:00|hon|hon_j1_A_math|1"
    row = dict(zip(("date", "time", "campus", "groupKey", "room"), key.split("|")))
    schedule = repo / f"schedule_{month}.json"
    schedule.write_bytes(json.dumps([row], ensure_ascii=False, indent=2).replace("\n", "\r\n").encode("utf-8"))
    monthly = repo / f"journal_{month}.json"
    existing = dict(teacher="teacher", homework=["unchanged"], recordingUrl="existing", sessionNumber="", monthNum="", weekNum="")
    write(monthly, {"month": month, "entries": {key: existing}})
    write(snapshot / "lesson-numbers.json", {"month": month, "generatedAt": "2027-01-01T00:00:00+09:00",
          "scheduleSha256": hashlib.sha256(schedule.read_bytes().replace(b"\r\n", b"\n")).hexdigest(),
          "entries": {key: {"sessionNumber": "50", "monthNum": "1", "weekNum": "2"}}})
    write(snapshot / f"journal_map_{month}.json", {"month": month, "slots": {row["groupKey"]: [key]}})
    stage(repo, snapshot)
    received = json.loads(monthly.read_bytes())["entries"][key]
    assert received == {**existing, "sessionNumber": "50", "monthNum": "1", "weekNum": "2"}
    first = monthly.read_bytes()
    stage(repo, snapshot)
    assert monthly.read_bytes() == first
    write(schedule, [{**row, "room": "2"}])
    try:
        stage(repo, snapshot)
    except ValueError:
        assert monthly.read_bytes() == first
    else:
        raise AssertionError("Mismatched schedule was accepted")
print("Monthly rollover, existing journal contents, idempotence and schedule identity passed")
