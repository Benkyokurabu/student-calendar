"""Read-only check for the specified scheduled Zoom recording. Never outputs links."""
from collections import Counter
from datetime import date, timedelta
import json
from pathlib import Path
import sys
from urllib.error import HTTPError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

sys.path.insert(0, str(Path("scripts/zoomURL").resolve()))
import zoom_recording_urls as zoom

day = date.fromisoformat("2026-12-03")
month = day.strftime("%Y-%m")
target = [row for row in json.loads(Path(f"schedule_{month}.json").read_bytes())
          if (row.get("date"), row.get("teacher"), row.get("groupKey"), str(row.get("room")))
          == (day.isoformat(), "工藤", "hon_e4_A_arith", "3")]
if len(target) != 1:
    raise SystemExit("Expected exactly one approved lesson slot")
event = target[0]
start, end = zoom.parse_lesson_window(event)
configured = zoom.load_meeting_ids()
meeting_id = zoom.clean_meeting_id(zoom.meeting_id_for_event(event, configured) or "")
if not meeting_id:
    raise SystemExit("The target room is not registered with the recording publisher")
rooms = {zoom.clean_meeting_id(value): f"{campus}:{room}"
         for campus, group in configured.items() for room, value in group.items()}
try:
    client = zoom.ZoomClient()
    meetings = client.list_account_recordings(day, day)
except HTTPError as error:
    print(json.dumps({"zoomRead": False, "httpStatus": error.code}))
    raise SystemExit(1) from None
except Exception as error:
    print(json.dumps({"zoomRead": False, "errorKind": type(error).__name__}))
    raise SystemExit(1) from None

def metadata(meeting):
    files = meeting.get("recording_files") or []
    return {"start": str(meeting.get("start_time","")), "durationMinutes": meeting.get("duration"),
            "fileStatuses": dict(Counter(f.get("status") or "missing" for f in files)),
            "fileTypes": dict(Counter(f.get("file_type") or "missing" for f in files)),
            "eligibleVideoFiles": len(zoom.preferred_recording_files(meeting)),
            "topicCompatible": zoom.recording_topic_matches_event(event, str(meeting.get("topic") or ""))}

same_room = []
other_rooms = []
outside_room_today = []
for meeting in meetings:
    identity = zoom.clean_meeting_id(str(meeting.get("id") or meeting.get("meeting_id") or ""))
    ts = zoom.parse_zoom_time(str(meeting.get("start_time") or ""))
    file_starts = [x for f in meeting.get("recording_files") or []
                   if (x := zoom.parse_zoom_time(str(f.get("recording_start") or "")))]
    near = any(start - timedelta(minutes=35) <= value <= end + timedelta(minutes=12)
               for value in ([ts] if ts else []) + file_starts)
    if identity == meeting_id:
        (same_room if near else outside_room_today).append(meeting)
    elif near and identity in rooms:
        other_rooms.append({"room": rooms[identity], **metadata(meeting)})
expected_candidates = []
for meeting in same_room:
    expected_candidates.extend(zoom.flatten_recordings(meeting_id, {"meetings": [meeting]}))
candidate = zoom.match_recording(event, expected_candidates, 30, 30)
print(json.dumps({
    "zoomRead": True, "day": str(day), "lessonFrom":start.isoformat(), "lessonTo":end.isoformat(),
    "sameRoomOccurrences": [metadata(row) for row in same_room],
    "sameRoomOtherTimes": [metadata(row) for row in outside_room_today],
    "nearbyRegisteredRooms": other_rooms,
    "standardMatch": bool(candidate), "completedStandardMatch": bool(candidate and candidate.recording_completed),
    "standardCriteria": {"startBeforeMinutes":zoom.MAX_EARLY_START_MINUTES,"startAfterMinutes":zoom.MAX_LATE_START_MINUTES,
                          "minVideoMinutes":zoom.MIN_RECORDING_DURATION_MINUTES,"minOverlapMinutes":zoom.MIN_LESSON_OVERLAP_MINUTES,
                          "maxEarlyEndMinutes":zoom.MAX_EARLY_END_MINUTES,"maxLateEndMinutes":zoom.MAX_LATE_END_MINUTES}
}))

def zoom_read(path, query=None):
    url = "https://api.zoom.us/v2/" + path
    if query:
        url += "?" + urlencode(query)
    with urlopen(Request(url, headers={"Authorization": "Bearer " + client.access_token()}), timeout=20) as response:
        return json.load(response)

def stamp(raw):
    value = zoom.parse_zoom_time(str(raw or ""))
    return value.isoformat() if value else None

def live_videos(meeting):
    return [
        {"startedAt": stamp(f.get("recording_start")),
         "endedAt": stamp(f.get("recording_end")),
         "status": f.get("status"), "fileType": f.get("file_type")}
        for f in meeting.get("recording_files", []) if f.get("file_type") == "MP4"
    ]

detail = []
trash = {}
for occurrence in same_room:
    uuid = occurrence.get("uuid")
    if not uuid:
        detail.append({"occurrenceAvailable": False})
        continue
    host = occurrence.get("host_id")
    encoded = quote(uuid, safe="")
    if uuid.startswith("/") or "//" in uuid:
        encoded = quote(encoded, safe="")
    try:
        record = zoom_read("meetings/" + encoded + "/recordings")
        detail.append({"occurrenceAvailable": True, "videoFiles": live_videos(record)})
    except HTTPError as error:
        detail.append({"occurrenceHTTP": error.code})
    except Exception as error:
        detail.append({"errorKind": type(error).__name__})
    if not host:
        trash["hostEstablished"] = False
        continue
    for kind in ("meeting_recordings", "recording_file"):
        page_count = 0
        matching = 0
        potentially_matching = 0
        query = {"trash": "true", "trash_type":kind, "meeting_id":meeting_id, "page_size":100}
        try:
            while page_count < 5:
                page = zoom_read("users/"+quote(host,safe="")+"/recordings",query)
                page_count += 1
                for seen in page.get("meetings") or []:
                    if zoom.clean_meeting_id(str(seen.get("id") or seen.get("meeting_id") or "")) != meeting_id and seen.get("uuid") != uuid:
                        continue
                    event_times = [zoom.parse_zoom_time(str(seen.get("start_time") or ""))]
                    event_times.extend(zoom.parse_zoom_time(str(f.get("recording_start") or "")) for f in seen.get("recording_files") or [])
                    if any(start - timedelta(minutes=30) <= ts <= end for ts in event_times if ts):
                        matching += 1
                    elif not any(event_times):
                        potentially_matching += 1
                token = page.get("next_page_token")
                if not token:
                    break
                query["next_page_token"] = token
            trash[kind] = {"checked":not bool(token), "matching":matching,"missingTime":potentially_matching}
        except HTTPError as error:
            trash[kind] = {"checked":False,"httpStatus":error.code}
        except Exception as error:
            trash[kind] = {"checked":False,"errorKind":type(error).__name__}
print(json.dumps({"detailCheck":True,"recordingOccurrences":detail,"trash":trash}))
