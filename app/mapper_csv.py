
import csv, re
from app.utils.timecode import normalize_tc

HEADER_ALIASES = {
    "time": "timecode",
    "start": "timecode",
    "start time": "timecode",
    "start_time": "timecode",
    "timestamp": "timecode",
    "in": "timecode",
    "speaker": "description",
    "speaker name": "description",
    "name": "description",
    "description": "description",
    "role": "description",
    "text": "script",
    "content": "script",
    "transcript": "script",
    "dialogue": "script",
}

def trint_csv_to_segments(csv_path: str):
    segs = []
    with open(csv_path, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        field_map = {}
        for h in reader.fieldnames or []:
            k = (h or "").strip().lower()
            field_map[h] = HEADER_ALIASES.get(k, None)
        if not any(v for v in field_map.values() if v):
            ordered = reader.fieldnames or []
            for idx, h in enumerate(ordered):
                if idx == 0:
                    field_map[h] = "timecode"
                elif idx == 2:
                    field_map[h] = "description"
                elif idx == 3:
                    field_map[h] = "script"
        for row in reader:
            tc = ""
            desc = ""
            text = ""
            for h, v in row.items():
                mapped = field_map.get(h)
                if mapped == "timecode":
                    tc = normalize_tc(v)
                elif mapped == "description":
                    desc = (v or "").strip()
                elif mapped == "script":
                    text = (v or "").strip()
            if desc and text and re.match(rf'^{re.escape(desc)}\s*:', text, flags=re.I):
                segs.append({"timecode": tc, "description": "", "script": text})
            else:
                segs.append({"timecode": tc, "description": desc, "script": text})
    return segs
