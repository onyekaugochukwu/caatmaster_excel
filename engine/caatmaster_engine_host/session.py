"""Datasets held by one engine process, each with its own transformation
pipeline, plus the methods the Excel add-in calls."""
from __future__ import annotations

import re
import tempfile
import uuid
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Dict, List, Optional

import polars as pl

from . import benford, exchange


class RpcError(Exception):
    """An error the add-in should show to the user (bad input, unknown id...)."""

    def __init__(self, message: str, code: int = -32000, data: Any = None):
        super().__init__(message)
        self.code = code
        self.data = data


@dataclass
class Dataset:
    id: str
    name: str
    source: Dict[str, Any]
    pipeline: Any  # core.data_processor.TransformationPipeline

    @property
    def frame(self) -> pl.DataFrame:
        return self.pipeline.apply()


def _jsonable(value: Any) -> Any:
    if isinstance(value, Enum):
        return value.value
    if isinstance(value, dict):
        return {k: _jsonable(v) for k, v in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [_jsonable(v) for v in value]
    return value


def _schema(df: pl.DataFrame) -> List[Dict[str, str]]:
    return [{"name": c, "dtype": str(t)} for c, t in df.schema.items()]


_PARAM = re.compile(r"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\s*\}\}")


def substitute_parameters(query: str, params: Dict[str, Any]) -> str:
    """Replace {{name}} with a SQL literal. Unknown names raise."""
    def literal(v: Any) -> str:
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, float)):
            return repr(v)
        return "'" + str(v).replace("'", "''") + "'"

    def repl(m: re.Match) -> str:
        key = m.group(1)
        if key not in params:
            raise RpcError(f"Unknown parameter {{{{{key}}}}}. Define it in the project parameters.")
        return literal(params[key])

    return _PARAM.sub(repl, query)


class Session:
    def __init__(self, workdir: Optional[Path] = None):
        from core.data_processor import TransformationPipeline  # engine import
        from core.operation_registry import OPERATION_REGISTRY

        self._Pipeline = TransformationPipeline
        self._registry = OPERATION_REGISTRY
        self.datasets: Dict[str, Dataset] = {}
        self.parameters: Dict[str, Any] = {}
        self.workdir = Path(workdir or tempfile.mkdtemp(prefix="caatmaster_"))
        self.workdir.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------ helpers
    def _get(self, dataset_id: str) -> Dataset:
        try:
            return self.datasets[dataset_id]
        except KeyError:
            raise RpcError(f"Unknown dataset '{dataset_id}'", code=-32001)

    def _describe(self, ds: Dataset) -> Dict[str, Any]:
        df = ds.frame
        return {
            "dataset_id": ds.id, "name": ds.name, "rows": df.height,
            "columns": _schema(df), "steps": len(ds.pipeline.steps), "source": ds.source,
        }

    def _add(self, name: str, df: pl.DataFrame, source: Dict[str, Any]) -> Dataset:
        ds = Dataset(id=uuid.uuid4().hex[:12], name=name, source=source, pipeline=self._Pipeline(df))
        ds.pipeline.set_parameters(self.parameters)
        self.datasets[ds.id] = ds
        return ds

    # ------------------------------------------------------------ methods
    def list_operations(self, category: Optional[str] = None) -> List[Dict[str, Any]]:
        ops = []
        for op_id, spec in self._registry.items():
            if category and spec.get("category") != category:
                continue
            ops.append({
                "id": op_id,
                "display_name": spec.get("display_name", op_id),
                "category": spec.get("category", "other"),
                "description": spec.get("description", ""),
                "parameter_schema": _jsonable(spec.get("parameter_schema", {})),
                "creates_columns": _jsonable(spec.get("creates_columns", False)),
            })
        return ops

    def set_parameters(self, parameters: Dict[str, Any]) -> Dict[str, Any]:
        self.parameters = dict(parameters or {})
        for ds in self.datasets.values():
            ds.pipeline.set_parameters(self.parameters)
        return {"parameters": self.parameters}

    def load_table(self, name: str, path: Optional[str] = None, format: str = "arrow",
                   columns: Optional[List[str]] = None, rows: Optional[List[list]] = None,
                   source: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        """Load a table from an exchange file (large ranges) or inline rows."""
        if path:
            p = Path(path)
            if not p.is_file():
                raise RpcError(f"File not found: {path}")
            try:
                df = exchange.read_table(p, format)
            except (ValueError, KeyError) as e:
                raise RpcError(f"Could not read {format} file: {e}")
        elif columns is not None and rows is not None:
            df = pl.DataFrame(rows, schema=columns, orient="row", strict=False, infer_schema_length=None)
        else:
            raise RpcError("load_table needs either 'path' or 'columns' and 'rows'")
        ds = self._add(name, df, source or {"kind": "excel"})
        return self._describe(ds)

    def describe(self, dataset_id: str) -> Dict[str, Any]:
        return self._describe(self._get(dataset_id))

    def list_datasets(self) -> List[Dict[str, Any]]:
        return [self._describe(ds) for ds in self.datasets.values()]

    def drop(self, dataset_id: str) -> Dict[str, Any]:
        self._get(dataset_id)
        del self.datasets[dataset_id]
        return {"dropped": dataset_id}

    def run_operation(self, dataset_id: str, operation_id: str, params: Dict[str, Any]) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        if operation_id not in self._registry:
            raise RpcError(f"Unknown operation '{operation_id}'", code=-32002)
        try:
            created = ds.pipeline.add_step(operation_id, dict(params or {}))
        except RpcError:
            raise
        except Exception as e:  # engine errors are user-facing messages
            raise RpcError(f"{self._registry[operation_id].get('display_name', operation_id)} failed: {e}")
        out = self._describe(ds)
        out["created_columns"] = created
        return out

    def steps(self, dataset_id: str) -> List[Dict[str, Any]]:
        ds = self._get(dataset_id)
        return [{
            "step": s.step_number, "operation_id": s.operation_id,
            "display_name": self._registry.get(s.operation_id, {}).get("display_name", s.operation_id),
            "params": _jsonable(s.params), "created_columns": getattr(s, "created_columns", []),
            "enabled": getattr(s, "enabled", True),
        } for s in ds.pipeline.steps]

    def undo(self, dataset_id: str) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        if not ds.pipeline.steps:
            raise RpcError("Nothing to undo")
        ds.pipeline.steps.pop()
        ds.pipeline._cache = {k: v for k, v in ds.pipeline._cache.items() if k <= len(ds.pipeline.steps)}
        return self._describe(ds)

    def export(self, dataset_id: str, path: Optional[str] = None, max_rows: Optional[int] = None,
               format: str = "arrow") -> Dict[str, Any]:
        """Write the dataset's current state to an exchange file for Excel."""
        ds = self._get(dataset_id)
        df = ds.frame
        total = df.height
        if max_rows is not None:
            df = df.head(int(max_rows))
        ext = "json" if format == "json_columns" else "arrow"
        target = Path(path) if path else self.workdir / f"{ds.id}_{uuid.uuid4().hex[:6]}.{ext}"
        try:
            exchange.write_table(df, target, format)
        except ValueError as e:
            raise RpcError(str(e))
        return {"path": str(target), "rows": df.height, "total_rows": total, "columns": _schema(df)}

    def benford(self, dataset_id: str, column: str, digits: int = 1, min_value: float = 10.0) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        try:
            return benford.summarize(ds.frame, column, digits=int(digits), min_value=float(min_value)).to_dict()
        except ValueError as e:
            raise RpcError(str(e))

    def sql(self, query: str, name: str = "Query result", preview_rows: int = 200) -> Dict[str, Any]:
        """Run DuckDB SQL over every loaded dataset (table name = dataset name,
        lower-cased with non-word characters as underscores)."""
        from services.sql_query_service import SQLQueryService

        svc = SQLQueryService()
        for ds in self.datasets.values():
            svc.register_dataframe(re.sub(r"\W+", "_", ds.name).strip("_").lower(), ds.frame)
        try:
            result = svc.execute_query(substitute_parameters(query, self.parameters))
        except RpcError:
            raise
        except Exception as e:
            raise RpcError(str(e))
        ds = self._add(name, result, {"kind": "sql", "query": query})
        out = self._describe(ds)
        out["preview"] = result.head(preview_rows).to_dicts()
        return out
