"""Table exchange files between Excel and the engine.

Two formats:
- ``arrow``: Arrow IPC file. Fastest; needs an Arrow library on the C# side.
- ``json_columns``: a small self-describing JSON document the add-in can
  read and write with the .NET Framework's built-in serializer:

      {"columns": ["JE_ID", "Amount", "Posted"],
       "types":   ["string", "number", "date"],
       "data":    [["JE-1", "JE-2"], [10.5, null], [46023.0, 46024.5]]}

  Dates travel as Excel serial numbers (days since 1899-12-30), which is
  exactly what Range.Value2 returns, so neither side has to parse strings.
"""
from __future__ import annotations

import json
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, List

import polars as pl

EXCEL_EPOCH = datetime(1899, 12, 30)


def _from_serial(v: Any):
    if v is None:
        return None
    try:
        return EXCEL_EPOCH + timedelta(days=float(v))
    except (TypeError, ValueError, OverflowError):
        return None


def _to_serial(v: Any):
    if v is None:
        return None
    if isinstance(v, datetime):
        return (v - EXCEL_EPOCH).total_seconds() / 86400.0
    if isinstance(v, date):
        return float((v - EXCEL_EPOCH.date()).days)
    return None


def read_json_columns(path: Path) -> pl.DataFrame:
    doc = json.loads(Path(path).read_text(encoding="utf-8"))
    names: List[str] = doc["columns"]
    types: List[str] = doc.get("types") or ["auto"] * len(names)
    series = []
    for name, typ, values in zip(names, types, doc["data"]):
        if typ == "number":
            s = pl.Series(name, values, dtype=pl.Float64, strict=False)
        elif typ == "bool":
            s = pl.Series(name, values, dtype=pl.Boolean, strict=False)
        elif typ == "date":
            s = pl.Series(name, [_from_serial(v) for v in values], dtype=pl.Datetime("ms"))
        elif typ == "string":
            s = pl.Series(name, [None if v is None else str(v) for v in values], dtype=pl.Utf8)
        else:
            s = pl.Series(name, values, strict=False)
        series.append(s)
    return pl.DataFrame(series)


def write_json_columns(df: pl.DataFrame, path: Path) -> None:
    types, data = [], []
    for name, dtype in df.schema.items():
        col = df[name]
        if dtype.is_numeric():
            types.append("number")
            data.append([None if v is None or v != v else float(v) for v in col.to_list()])
        elif dtype == pl.Boolean:
            types.append("bool")
            data.append(col.to_list())
        elif dtype in (pl.Date, pl.Datetime) or isinstance(dtype, pl.Datetime):
            types.append("date")
            data.append([_to_serial(v) for v in col.to_list()])
        else:
            types.append("string")
            data.append([None if v is None else str(v) for v in col.to_list()])
    doc = {"columns": list(df.columns), "types": types, "data": data}
    Path(path).write_text(json.dumps(doc, separators=(",", ":"), allow_nan=False), encoding="utf-8")


def read_table(path: Path, fmt: str = "arrow") -> pl.DataFrame:
    if fmt == "json_columns":
        return read_json_columns(path)
    if fmt == "arrow":
        return pl.read_ipc(path, memory_map=False)
    raise ValueError(f"Unknown format '{fmt}'")


def write_table(df: pl.DataFrame, path: Path, fmt: str = "arrow") -> None:
    if fmt == "json_columns":
        write_json_columns(df, path)
    elif fmt == "arrow":
        df.write_ipc(path, compression="uncompressed")
    else:
        raise ValueError(f"Unknown format '{fmt}'")
