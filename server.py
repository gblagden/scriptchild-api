# server.py — ScriptChild Formatter API (no UI)
import os, sys, io, tempfile, datetime, re
from typing import Optional

from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import StreamingResponse, JSONResponse

# Make ./app importable
ROOT = os.path.dirname(os.path.abspath(__file__))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

# ---- Import your working logic ----
from app.mapper_csv import trint_csv_to_segments
from app.exporter.export_docx import export_docx_table

APP_VERSION = "ScriptChild API v1"
BUILD_DATE  = datetime.date.today().isoformat()

# Assets and fixed strings
HOUSE_JSON_REL   = "app/house_style/HouseStyle_v1.json"
UI_LOGO_REL      = "assets/logo.png"                 # fallback
HEADER_LOGO_REL  = "assets/middlechild_logo.png"     # preferred in DOCX header

FIXED_ADDRESS_LINE = (
    "Middlechild Productions Ltd | 1 Buckingham Place | Brighton | BN1 3TB | "
    "Tel: 01273 974 144 | www.middlechild.tv | info@middlechild.tv"
)
FIXED_SCRIPT_TYPE = "POST PRODUCTION SCRIPT"

# Optional simple token (set AUTH_TOKEN env var to enable)
AUTH_TOKEN = os.environ.get("AUTH_TOKEN", "").strip()

def _resource_path(*parts: str) -> str:
    """Resolve assets whether dev or frozen."""
    here = ROOT
    base = getattr(sys, "_MEIPASS", None)
    candidates = []
    if base: candidates.append(os.path.join(base, *parts))
    candidates += [
        os.path.join(here, *parts),
        os.path.join(here, "assets", os.path.basename(os.path.join(*parts))),
        os.path.join(here, "app", "house_style", os.path.basename(os.path.join(*parts))),
    ]
    for c in candidates:
        if os.path.exists(c):
            return os.path.abspath(c)
    return os.path.abspath(os.path.join(here, *parts))

def _sanitize_filename(text: str, fallback: str = "Document") -> str:
    text = (text or "").strip() or fallback
    text = "".join(ch for ch in text if ch >= " " and ch not in {'\u2028','\u2029'})
    text = re.sub(r'[\\/:\*\?"<>\|]', " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text or fallback

app = FastAPI(title="ScriptChild Formatter API", version=APP_VERSION)

@app.get("/health")
def health():
    return {"ok": True, "version": APP_VERSION, "build_date": BUILD_DATE}

@app.post("/format")
async def format_script(
    file: UploadFile = File(..., description="Trint CSV file"),
    programme_title: Optional[str] = Form("", description="Programme Title"),
    series_line: Optional[str]     = Form("", description="Series / TX Line"),
    production_code: Optional[str] = Form("", description="Production Code"),
    executive_producer: Optional[str] = Form("", description="Executive Producer"),
    editors: Optional[str]         = Form("", description="Editors"),
    token: Optional[str]           = Form("", description="Optional auth token"),
):
    # Simple shared-secret check (optional)
    if AUTH_TOKEN and token != AUTH_TOKEN:
        raise HTTPException(status_code=401, detail="Unauthorized (bad token)")

    if not file.filename.lower().endswith(".csv"):
        raise HTTPException(status_code=400, detail="Please upload a .csv exported from Trint.")

    # Save upload to temp file for existing parser
    try:
        csv_bytes = await file.read()
        if not csv_bytes:
            raise ValueError("Empty upload.")
        with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tf:
            tf.write(csv_bytes)
            csv_path = tf.name
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read CSV: {e}")

    try:
        # Parse CSV -> segments (uses your mapper logic)
        segments = trint_csv_to_segments(csv_path)

        # Header + top-cell config used by exporter
        header_logo = _resource_path(HEADER_LOGO_REL)
        if not os.path.exists(header_logo):
            header_logo = _resource_path(UI_LOGO_REL)

        header_cfg = {"logo_path": header_logo, "address_line": FIXED_ADDRESS_LINE}
        topcell_cfg = {
            "programme_title": (programme_title or "").strip(),
            "series_line": (series_line or "").strip(),
            "script_type": FIXED_SCRIPT_TYPE,
            "production_code": (production_code or "").strip(),
            "executive_producer": (executive_producer or "").strip(),
            "editors": (editors or "").strip(),
        }

        # Ensure Series / TX line is present in the top block
        if not topcell_cfg["series_line"]:
            uploaded_stem = os.path.splitext(file.filename)[0]
            topcell_cfg["series_line"] = uploaded_stem
        
        # Export to a temp .docx then stream as response
        style_json = _resource_path(HOUSE_JSON_REL)
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as outf:
            out_path = outf.name

        export_docx_table(
            segments,
            out_path,
            style_json,
            header_cfg=header_cfg,
            topcell_cfg=topcell_cfg
        )

        # Prepare nice filename: "<Series / TX line> - Post Production Script.docx"
        stem = _sanitize_filename(series_line or os.path.splitext(file.filename)[0], "Document")
        final_name = f"{stem} - Post Production Script.docx"

        return StreamingResponse(
            open(out_path, "rb"),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": f'attachment; filename="{final_name}"'}
        )
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": str(e)})
    finally:
        try:
            os.remove(csv_path)
        except Exception:
            pass