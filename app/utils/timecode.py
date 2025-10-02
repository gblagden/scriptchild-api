
import re

def normalize_tc(val) -> str:
    s = str(val or "").strip()
    if not s:
        return "00:00:00"
    parts = s.split(":")
    try:
        if len(parts) == 3:
            h, m, rest = parts
        elif len(parts) == 2:
            h, m, rest = "00", parts[0], parts[1]
        else:
            h, m, rest = "00", "00", parts[0]
        sec = re.split(r"[.,]", rest)[0]
        h = int(h); m = int(m); sec = int(sec)
        if h<0 or m<0 or sec<0:
            return "00:00:00"
        return f"{h:02d}:{m:02d}:{sec:02d}"
    except Exception:
        return "00:00:00"
