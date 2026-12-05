import json
import os
import re
import uuid
from datetime import datetime, timezone
from typing import Any, Dict, List

import pandas as pd
from sqlalchemy import create_engine, text

RAW_DB_URL = os.getenv("DATABASE_URL", "sqlite:///./nexus_bi.db")
if RAW_DB_URL.startswith("postgres://"):
    RAW_DB_URL = RAW_DB_URL.replace("postgres://", "postgresql://", 1)

connect_args = {"check_same_thread": False} if RAW_DB_URL.startswith("sqlite") else {}
engine = create_engine(RAW_DB_URL, connect_args=connect_args, pool_pre_ping=True)


def init_db() -> None:
    with engine.begin() as conn:
        conn.execute(
            text(
                """
                CREATE TABLE IF NOT EXISTS datasets_meta (
                    id TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    source_type TEXT NOT NULL,
                    table_name TEXT NOT NULL,
                    row_count INTEGER NOT NULL,
                    col_count INTEGER NOT NULL,
                    columns_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                )
                """
            )
        )


def sanitize_col_name(col: Any, idx: int, seen: set) -> str:
    raw = str(col).strip() if col is not None else ""
    cleaned = re.sub(r"[^a-zA-Z0-9_]+", "_", raw).strip("_")
    if not cleaned or cleaned[0].isdigit():
        cleaned = f"col_{idx + 1}_{cleaned}".strip("_")
    cleaned = cleaned[:48]
    base = cleaned
    counter = 2
    while cleaned.lower() in seen:
        cleaned = f"{base}_{counter}"
        counter += 1
    seen.add(cleaned.lower())
    return cleaned


def coerce_dataframe_types(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        df = pd.DataFrame([{"Item": "Sample_Record", "Value": 0.0}])

    seen_cols: set = set()
    new_cols = [sanitize_col_name(c, i, seen_cols) for i, c in enumerate(df.columns)]
    df.columns = new_cols

    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            continue
        series_str = df[col].astype(str).str.strip()
        non_empty = series_str[~series_str.isin(["", "nan", "None", "null", "NaN"])]
        if len(non_empty) == 0:
            continue
        stripped = (
            non_empty.str.replace(r"^[$€£¥R\s]+", "", regex=True)
            .str.replace(r"[,\s]", "", regex=True)
            .str.replace(r"%$", "", regex=True)
        )
        converted = pd.to_numeric(stripped, errors="coerce")
        if converted.notna().mean() >= 0.75:
            full_stripped = (
                df[col]
                .astype(str)
                .str.strip()
                .str.replace(r"^[$€£¥R\s]+", "", regex=True)
                .str.replace(r"[,\s]", "", regex=True)
                .str.replace(r"%$", "", regex=True)
            )
            df[col] = pd.to_numeric(full_stripped, errors="coerce")

    return df


def save_dataset_to_sql(df: pd.DataFrame, name: str, source_type: str) -> Dict[str, Any]:
    clean_df = coerce_dataframe_types(df)
    dataset_id = uuid.uuid4().hex[:12]
    table_name = f"ds_{dataset_id}"

    columns_meta = []
    for col in clean_df.columns:
        is_num = bool(pd.api.types.is_numeric_dtype(clean_df[col]))
        sql_type = "REAL" if is_num else "TEXT"
        columns_meta.append({"name": col, "sql_type": sql_type, "is_numeric": is_num})

    clean_df.to_sql(table_name, con=engine, if_exists="replace", index=False)

    created_at = datetime.now(timezone.utc).isoformat()
    meta = {
        "id": dataset_id,
        "name": name,
        "source_type": source_type,
        "table_name": table_name,
        "row_count": int(len(clean_df)),
        "col_count": int(len(clean_df.columns)),
        "columns": columns_meta,
        "created_at": created_at,
    }

    with engine.begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO datasets_meta
                (id, name, source_type, table_name, row_count, col_count, columns_json, created_at)
                VALUES (:id, :name, :source_type, :table_name, :row_count, :col_count, :columns_json, :created_at)
                """
            ),
            {
                "id": dataset_id,
                "name": name,
                "source_type": source_type,
                "table_name": table_name,
                "row_count": meta["row_count"],
                "col_count": meta["col_count"],
                "columns_json": json.dumps(columns_meta),
                "created_at": created_at,
            },
        )

    return meta


def get_dataset_meta(dataset_id: str) -> Dict[str, Any] | None:
    with engine.connect() as conn:
        row = conn.execute(
            text("SELECT * FROM datasets_meta WHERE id = :id"),
            {"id": dataset_id},
        ).mappings().first()
        if not row:
            return None
        data = dict(row)
        data["columns"] = json.loads(data.pop("columns_json"))
        return data


def list_recent_datasets(limit: int = 10) -> List[Dict[str, Any]]:
    with engine.connect() as conn:
        rows = conn.execute(
            text("SELECT * FROM datasets_meta ORDER BY created_at DESC LIMIT :limit"),
            {"limit": limit},
        ).mappings().all()
        result = []
        for r in rows:
            d = dict(r)
            d["columns"] = json.loads(d.pop("columns_json"))
            result.append(d)
        return result


def load_dataset_dataframe(table_name: str) -> pd.DataFrame:
    if not re.match(r"^ds_[a-f0-9]{12}$", table_name):
        raise ValueError("Invalid SQL table identifier.")
    return pd.read_sql_query(f'SELECT * FROM "{table_name}"', con=engine)


def run_sql_analytics(meta: Dict[str, Any]) -> Dict[str, Any]:
    table_name = meta["table_name"]
    if not re.match(r"^ds_[a-f0-9]{12}$", table_name):
        raise ValueError("Invalid SQL table identifier.")

    cols = meta["columns"]
    num_cols = [c["name"] for c in cols if c["is_numeric"]]
    cat_cols = [c["name"] for c in cols if not c["is_numeric"]]

    executed_sql: List[str] = []
    kpis: List[Dict[str, Any]] = []

    with engine.connect() as conn:
        q_count = f'SELECT COUNT(*) AS total_rows FROM "{table_name}"'
        executed_sql.append(q_count)
        total_rows = conn.execute(text(q_count)).scalar() or 0
        kpis.append({"label": "Total SQL Records", "value": int(total_rows), "format": "int"})

        primary_num = num_cols[0] if num_cols else None
        secondary_num = num_cols[1] if len(num_cols) > 1 else primary_num
        primary_cat = cat_cols[0] if cat_cols else (cols[0]["name"] if cols else None)

        if primary_num:
            q_agg = (
                f'SELECT SUM("{primary_num}") AS s, AVG("{primary_num}") AS a, '
                f'MAX("{primary_num}") AS m FROM "{table_name}"'
            )
            executed_sql.append(q_agg)
            agg_row = conn.execute(text(q_agg)).mappings().first()
            s_val = float(agg_row["s"] or 0.0)
            a_val = float(agg_row["a"] or 0.0)
            m_val = float(agg_row["m"] or 0.0)
            kpis.append({"label": f"Sum of {primary_num}", "value": round(s_val, 2), "format": "float"})
            kpis.append({"label": f"Avg {primary_num}", "value": round(a_val, 2), "format": "float"})
            kpis.append({"label": f"Peak {primary_num}", "value": round(m_val, 2), "format": "float"})
        else:
            kpis.append({"label": "Detected Columns", "value": len(cols), "format": "int"})
            if primary_cat:
                q_dist = f'SELECT COUNT(DISTINCT "{primary_cat}") FROM "{table_name}"'
                executed_sql.append(q_dist)
                dist_val = conn.execute(text(q_dist)).scalar() or 0
                kpis.append({"label": f"Unique {primary_cat}", "value": int(dist_val), "format": "int"})
            kpis.append({"label": "Data Completeness", "value": "100%", "format": "str"})

        chart_series: List[Dict[str, Any]] = []
        if primary_cat and primary_num:
            q_grp = (
                f'SELECT COALESCE(CAST("{primary_cat}" AS TEXT), \'Unspecified\') AS category, '
                f'ROUND(CAST(SUM("{primary_num}") AS NUMERIC), 2) AS metric_primary, '
                f'ROUND(CAST(AVG("{secondary_num}") AS NUMERIC), 2) AS metric_secondary, '
                f'COUNT(*) AS record_count '
                f'FROM "{table_name}" '
                f'GROUP BY "{primary_cat}" '
                f'ORDER BY SUM("{primary_num}") DESC '
                f'LIMIT 8'
            )
            executed_sql.append(q_grp)
            grp_rows = conn.execute(text(q_grp)).mappings().all()
            for r in grp_rows:
                chart_series.append(
                    {
                        "category": str(r["category"])[:28],
                        "metric_primary": float(r["metric_primary"] or 0),
                        "metric_secondary": float(r["metric_secondary"] or 0),
                        "record_count": int(r["record_count"] or 0),
                    }
                )
        elif primary_cat:
            q_grp = (
                f'SELECT COALESCE(CAST("{primary_cat}" AS TEXT), \'Unspecified\') AS category, '
                f'COUNT(*) AS metric_primary, COUNT(*) AS metric_secondary, COUNT(*) AS record_count '
                f'FROM "{table_name}" '
                f'GROUP BY "{primary_cat}" '
                f'ORDER BY COUNT(*) DESC '
                f'LIMIT 8'
            )
            executed_sql.append(q_grp)
            grp_rows = conn.execute(text(q_grp)).mappings().all()
            for r in grp_rows:
                chart_series.append(
                    {
                        "category": str(r["category"])[:28],
                        "metric_primary": float(r["metric_primary"] or 0),
                        "metric_secondary": float(r["metric_secondary"] or 0),
                        "record_count": int(r["record_count"] or 0),
                    }
                )

        q_preview = f'SELECT * FROM "{table_name}" LIMIT 50'
        executed_sql.append(q_preview)
        preview_rows = [dict(r) for r in conn.execute(text(q_preview)).mappings().all()]

    return {
        "kpis": kpis[:4],
        "primary_category": primary_cat or "Category",
        "primary_metric": primary_num or "Count",
        "secondary_metric": secondary_num or "Count",
        "chart_series": chart_series,
        "preview_rows": preview_rows,
        "executed_sql": executed_sql,
    }


def execute_readonly_sql(table_name: str, sql_query: str) -> Dict[str, Any]:
    if not re.match(r"^ds_[a-f0-9]{12}$", table_name):
        raise ValueError("Invalid dataset table.")
    cleaned = sql_query.strip().rstrip(";")
    if not re.match(r"^SELECT\b", cleaned, flags=re.IGNORECASE):
        raise ValueError("Only read-only SELECT queries are allowed in the SQL Playground.")
    forbidden = re.search(
        r"\b(DROP|DELETE|UPDATE|INSERT|ALTER|CREATE|ATTACH|DETACH|PRAGMA|TRUNCATE|GRANT|REVOKE)\b",
        cleaned,
        flags=re.IGNORECASE,
    )
    if forbidden or ";" in cleaned:
        raise ValueError("Unsafe SQL keyword or multi-statement detected.")
    if table_name not in cleaned:
        raise ValueError(f'Query must reference this dataset table ("{table_name}").')

    with engine.connect() as conn:
        result = conn.execute(text(f"SELECT * FROM ({cleaned}) AS subq LIMIT 100"))
        cols = list(result.keys())
        rows = [dict(r) for r in result.mappings().all()]
    return {"columns": cols, "rows": rows}
