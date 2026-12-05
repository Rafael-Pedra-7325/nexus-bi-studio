import base64
import io
import json
import os
import re
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any, Dict, List

import httpx
import numpy as np
import pandas as pd
from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, Response, StreamingResponse
from PIL import Image, ImageOps
from pydantic import BaseModel

from database import (
    execute_readonly_sql,
    get_dataset_meta,
    init_db,
    list_recent_datasets,
    load_dataset_dataframe,
    run_sql_analytics,
    save_dataset_to_sql,
)
from exporters import (
    DASHBOARD_TEMPLATES,
    generate_excel_dashboard,
    generate_excel_table,
    generate_powerbi_dashboard_pack,
    generate_powerbi_table_pack,
    get_template_by_id,
)

# Lazy-loaded OCR instance so server boots fast on Render free tier
_ocr_engine = None


def get_ocr_engine():
    global _ocr_engine
    if _ocr_engine is None:
        try:
            from rapidocr_onnxruntime import RapidOCR

            _ocr_engine = RapidOCR()
        except Exception:
            _ocr_engine = False
    return _ocr_engine if _ocr_engine is not False else None


@asynccontextmanager
async def lifespan(app: FastAPI):
    init_db()
    yield


app = FastAPI(
    title="Nexus BI Studio — Photo & File to SQL, Excel & Power BI",
    version="1.0.0",
    lifespan=lifespan,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"


class SQLQueryRequest(BaseModel):
    query: str


def _try_gemini_vision_ocr(image_bytes: bytes, mime_type: str) -> pd.DataFrame | None:
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        return None

    b64_data = base64.b64encode(image_bytes).decode("utf-8")
    prompt = (
        "Extract any table, receipt items, ledger, invoice lines, or structured data from this image. "
        "Return ONLY a valid JSON array of flat objects with consistent keys (numbers as JSON numbers, strings as strings). "
        "Do not wrap in markdown fences."
    )
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={api_key}"
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": mime_type or "image/jpeg", "data": b64_data}},
                ]
            }
        ],
        "generationConfig": {"temperature": 0.1},
    }
    try:
        with httpx.Client(timeout=25.0) as client:
            resp = client.post(url, json=payload)
            resp.raise_for_status()
            data = resp.json()
            raw_text = data["candidates"][0]["content"]["parts"][0]["text"].strip()
            raw_text = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text, flags=re.MULTILINE).strip()
            parsed = json.loads(raw_text)
            if isinstance(parsed, list) and len(parsed) > 0 and isinstance(parsed[0], dict):
                return pd.DataFrame(parsed)
    except Exception:
        return None
    return None


def _cluster_ocr_boxes_to_dataframe(ocr_result: List[Any]) -> pd.DataFrame:
    items = []
    heights = []
    for entry in ocr_result:
        box, text_val, score = entry[0], str(entry[1]).strip(), float(entry[2])
        if not text_val:
            continue
        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        x_center = sum(xs) / 4.0
        y_center = sum(ys) / 4.0
        height = max(ys) - min(ys)
        heights.append(height)
        items.append({"x": x_center, "y": y_center, "text": text_val, "score": round(score, 3)})

    if not items:
        return pd.DataFrame()

    median_h = float(np.median(heights)) if heights else 20.0
    row_tol = max(median_h * 0.65, 10.0)

    items.sort(key=lambda d: d["y"])
    rows: List[List[Dict[str, Any]]] = []
    for item in items:
        if not rows:
            rows.append([item])
        else:
            avg_y = sum(x["y"] for x in rows[-1]) / len(rows[-1])
            if abs(item["y"] - avg_y) <= row_tol:
                rows[-1].append(item)
            else:
                rows.append([item])

    for r in rows:
        r.sort(key=lambda d: d["x"])

    col_counts = [len(r) for r in rows]
    max_cols = max(col_counts) if col_counts else 1

    # Multi-column tabular layout detected
    if max_cols >= 2 and sum(1 for c in col_counts if c >= 2) >= 2:
        grid_rows = [r for r in rows if len(r) >= 2]
        target_cols = max(len(r) for r in grid_rows)
        normalized = []
        for r in grid_rows:
            vals = [cell["text"] for cell in r]
            if len(vals) < target_cols:
                vals.extend([""] * (target_cols - len(vals)))
            normalized.append(vals[:target_cols])

        first_row = normalized[0]
        first_row_numeric = sum(1 for v in first_row if re.match(r"^[$€£R\s]*-?\d+([.,]\d+)?%?$", v))
        if len(normalized) >= 2 and first_row_numeric == 0:
            headers = [h if h else f"Column_{i+1}" for i, h in enumerate(first_row)]
            return pd.DataFrame(normalized[1:], columns=headers)
        else:
            headers = [f"Column_{i+1}" for i in range(target_cols)]
            return pd.DataFrame(normalized, columns=headers)

    # Single-line / receipt key-value pattern fallback (e.g., "Coffee Latte   4.50")
    kv_records = []
    kv_pattern = re.compile(r"^(.*?)\s+([$€£R]?\s*-?\d+(?:[.,]\d+)?%?)$")
    for idx, r in enumerate(rows, start=1):
        full_line = " ".join(c["text"] for c in r).strip()
        match = kv_pattern.match(full_line)
        if match and match.group(1).strip():
            kv_records.append(
                {
                    "Line": idx,
                    "Description": match.group(1).strip(" .:-"),
                    "Amount": match.group(2).replace(",", "."),
                }
            )
        else:
            avg_conf = round(sum(c["score"] for c in r) / len(r), 3)
            kv_records.append({"Line": idx, "Detected_Text": full_line, "OCR_Confidence": avg_conf})

    return pd.DataFrame(kv_records)


def extract_dataframe_from_image(image_bytes: bytes, mime_type: str) -> pd.DataFrame:
    # 1. Try AI Vision OCR if GEMINI_API_KEY is configured
    ai_df = _try_gemini_vision_ocr(image_bytes, mime_type)
    if ai_df is not None and not ai_df.empty:
        return ai_df

    # 2. Local RapidOCR neural table & receipt extraction
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img).convert("RGB")
    if max(img.size) > 2000:
        img.thumbnail((2000, 2000), Image.Resampling.LANCZOS)

    ocr = get_ocr_engine()
    if ocr is not None:
        img_np = np.array(img)
        ocr_result, _ = ocr(img_np)
        if ocr_result:
            parsed_df = _cluster_ocr_boxes_to_dataframe(ocr_result)
            if not parsed_df.empty:
                return parsed_df

    # 3. Fallback visual grid telemetry if photo contains no readable text
    arr = np.array(img)
    h, w, _ = arr.shape
    quadrants = [
        ("Top-Left Zone", arr[: h // 2, : w // 2]),
        ("Top-Right Zone", arr[: h // 2, w // 2 :]),
        ("Bottom-Left Zone", arr[h // 2 :, : w // 2]),
        ("Bottom-Right Zone", arr[h // 2 :, w // 2 :]),
    ]
    fallback_rows = []
    for zone_name, region in quadrants:
        fallback_rows.append(
            {
                "Image_Zone": zone_name,
                "Mean_Luminance": round(float(region.mean()), 2),
                "Red_Channel": round(float(region[:, :, 0].mean()), 2),
                "Green_Channel": round(float(region[:, :, 1].mean()), 2),
                "Blue_Channel": round(float(region[:, :, 2].mean()), 2),
            }
        )
    return pd.DataFrame(fallback_rows)


def extract_dataframe_from_upload(file_bytes: bytes, filename: str, content_type: str) -> tuple[pd.DataFrame, str]:
    ext = Path(filename or "").suffix.lower()
    image_exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

    if ext in image_exts or (content_type and content_type.startswith("image/")):
        df = extract_dataframe_from_image(file_bytes, content_type or "image/png")
        return df, "photo"

    if ext in {".xlsx", ".xls"}:
        df = pd.read_excel(io.BytesIO(file_bytes))
        return df, "file"

    if ext == ".json":
        raw = json.loads(file_bytes.decode("utf-8"))
        if isinstance(raw, dict):
            for v in raw.values():
                if isinstance(v, list):
                    raw = v
                    break
            else:
                raw = [raw]
        df = pd.DataFrame(raw)
        return df, "file"

    if ext in {".tsv"}:
        df = pd.read_csv(io.BytesIO(file_bytes), sep="\t")
        return df, "file"

    try:
        df = pd.read_csv(io.BytesIO(file_bytes))
    except UnicodeDecodeError:
        df = pd.read_csv(io.BytesIO(file_bytes), encoding="latin-1")
    return df, "file"


@app.get("/healthz")
def health_check():
    return {"status": "ok", "service": "nexus-bi-studio"}


@app.get("/")
def serve_index():
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/api/templates")
def get_templates(offset: int = Query(0, ge=0), limit: int = Query(4, ge=1, le=20)):
    total = len(DASHBOARD_TEMPLATES)
    sliced = DASHBOARD_TEMPLATES[offset : offset + limit]
    return {
        "items": sliced,
        "offset": offset,
        "limit": limit,
        "total": total,
        "has_more": (offset + limit) < total,
    }


@app.get("/api/datasets")
def get_datasets():
    return {"items": list_recent_datasets(limit=12)}


@app.get("/api/datasets/{dataset_id}")
def get_single_dataset(dataset_id: str):
    meta = get_dataset_meta(dataset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Dataset not found in SQL storage.")
    analytics = run_sql_analytics(meta)
    return {"dataset": meta, "analytics": analytics}


@app.post("/api/ingest")
async def ingest_data(
    file: UploadFile = File(...),
    source_override: str = Form(""),
):
    file_bytes = await file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="Uploaded file or photo is empty.")
    if len(file_bytes) > 25 * 1024 * 1024:
        raise HTTPException(status_code=413, detail="File exceeds 25 MB limit.")

    try:
        df, detected_source = extract_dataframe_from_upload(
            file_bytes=file_bytes,
            filename=file.filename or "capture.png",
            content_type=file.content_type or "",
        )
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not parse input data: {exc}") from exc

    final_source = source_override if source_override in {"photo", "file"} else detected_source
    clean_title = Path(file.filename or "Captured_Photo_Data").stem.replace("_", " ").strip() or "Ingested Dataset"

    meta = save_dataset_to_sql(df, name=clean_title, source_type=final_source)
    analytics = run_sql_analytics(meta)
    return {"dataset": meta, "analytics": analytics}


@app.post("/api/sample")
def load_sample_dataset():
    sample_rows = [
        {"Region": "North America", "Product_Line": "Quantum Edge AI", "Quarter": "Q1", "Revenue_USD": 482000, "Units_Sold": 310, "Margin_Pct": 68.4},
        {"Region": "Europe", "Product_Line": "Nexus Cloud SQL", "Quarter": "Q1", "Revenue_USD": 391500, "Units_Sold": 425, "Margin_Pct": 72.1},
        {"Region": "Asia Pacific", "Product_Line": "Vision OCR Pro", "Quarter": "Q2", "Revenue_USD": 529000, "Units_Sold": 610, "Margin_Pct": 75.8},
        {"Region": "Latin America", "Product_Line": "Nexus Cloud SQL", "Quarter": "Q2", "Revenue_USD": 264000, "Units_Sold": 295, "Margin_Pct": 64.2},
        {"Region": "North America", "Product_Line": "Vision OCR Pro", "Quarter": "Q3", "Revenue_USD": 618400, "Units_Sold": 705, "Margin_Pct": 78.0},
        {"Region": "Middle East", "Product_Line": "Cyber Shield Telemetry", "Quarter": "Q3", "Revenue_USD": 312000, "Units_Sold": 215, "Margin_Pct": 69.5},
        {"Region": "Europe", "Product_Line": "Quantum Edge AI", "Quarter": "Q4", "Revenue_USD": 574200, "Units_Sold": 390, "Margin_Pct": 71.3},
        {"Region": "Asia Pacific", "Product_Line": "Cyber Shield Telemetry", "Quarter": "Q4", "Revenue_USD": 448900, "Units_Sold": 360, "Margin_Pct": 70.6},
    ]
    df = pd.DataFrame(sample_rows)
    meta = save_dataset_to_sql(df, name="Global AI Telemetry Revenue", source_type="sample")
    analytics = run_sql_analytics(meta)
    return {"dataset": meta, "analytics": analytics}


@app.post("/api/datasets/{dataset_id}/sql")
def query_dataset_sql(dataset_id: str, body: SQLQueryRequest):
    meta = get_dataset_meta(dataset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Dataset not found.")
    try:
        res = execute_readonly_sql(meta["table_name"], body.query)
        return res
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"SQL execution error: {exc}") from exc


@app.get("/api/datasets/{dataset_id}/csv")
def stream_dataset_csv(dataset_id: str):
    meta = get_dataset_meta(dataset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Dataset not found.")
    df = load_dataset_dataframe(meta["table_name"])
    csv_data = df.to_csv(index=False)
    return StreamingResponse(
        io.BytesIO(csv_data.encode("utf-8")),
        media_type="text/csv",
        headers={"Content-Disposition": f'attachment; filename="{meta["table_name"]}.csv"'},
    )


@app.get("/api/export/{dataset_id}")
def export_artifact(
    dataset_id: str,
    request: Request,
    mode: str = Query("dashboard", pattern="^(table|dashboard)$"),
    platform: str = Query("excel", pattern="^(excel|powerbi)$"),
    template_id: str = Query("cyber_neon"),
):
    meta = get_dataset_meta(dataset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Dataset not found.")

    df = load_dataset_dataframe(meta["table_name"])
    analytics = run_sql_analytics(meta)
    template = get_template_by_id(template_id)
    base_url = str(request.base_url).rstrip("/")
    safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", meta["name"]).strip("_") or "NexusExport"

    if platform == "excel" and mode == "table":
        payload = generate_excel_table(df, analytics, meta)
        filename = f"{safe_name}_Excel_Table.xlsx"
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    elif platform == "excel" and mode == "dashboard":
        payload = generate_excel_dashboard(df, analytics, meta, template)
        filename = f"{safe_name}_{template['id']}_Dashboard.xlsx"
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    elif platform == "powerbi" and mode == "table":
        payload = generate_powerbi_table_pack(df, analytics, meta, base_url=base_url)
        filename = f"{safe_name}_PowerBI_Table_Kit.zip"
        media_type = "application/zip"
    else:
        payload = generate_powerbi_dashboard_pack(df, analytics, meta, template, base_url=base_url)
        filename = f"{safe_name}_{template['id']}_PowerBI_Dashboard_Kit.zip"
        media_type = "application/zip"

    return Response(
        content=payload,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
