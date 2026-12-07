"""The engine host's state: one CaatMaster Project (the same .caat format the
desktop apps use) whose datasets each carry a transformation pipeline, plus
every method the Excel add-in calls.

Form building, parameter checks, previews, reports, findings, charts, the
engagement report and the AI assistant all come from the shared engine
(services/operation_forms, report_data, chart_render, engagement_report,
agent_runner), so Excel behaves exactly like the desktop app."""
from __future__ import annotations

import asyncio
import re
import tempfile
import time
import uuid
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


def _cell(v: Any) -> Any:
    """Preview cell: numbers stay numbers, everything else a display string."""
    if v is None:
        return None
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return None if isinstance(v, float) and v != v else v
    if hasattr(v, "strftime"):
        return v.strftime("%d %b %Y" if not getattr(v, "hour", 0) and not getattr(v, "minute", 0) else "%d %b %Y %H:%M")
    return str(v)


def sql_table_name(name: str) -> str:
    from services.sql_query_service import sanitize_table_name
    return sanitize_table_name(name)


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
        from core.data_processor import TransformationPipeline
        from core.operation_registry import OPERATION_REGISTRY
        from core.project_manager import Project

        self._Pipeline = TransformationPipeline
        self._registry = OPERATION_REGISTRY
        self.project = Project(name="Untitled project")
        self.project_path: Optional[str] = None
        self.dirty = False
        self.workdir = Path(workdir or tempfile.mkdtemp(prefix="caatmaster_"))
        self.workdir.mkdir(parents=True, exist_ok=True)
        self._ai = None
        self._agent = None
        self._ai_history: List[str] = []
        self._ai_pending: Dict[str, pl.DataFrame] = {}

    # ================================================================ helpers
    @property
    def datasets(self) -> Dict[str, Any]:
        return self.project.datasets

    @property
    def parameters(self) -> Dict[str, Any]:
        return self.project.parameters

    def _get(self, dataset_id: str):
        try:
            return self.project.datasets[dataset_id]
        except KeyError:
            raise RpcError(f"Unknown dataset '{dataset_id}'", code=-32001)

    def _by_name(self, name: str):
        return next((d for d in self.project.list_datasets() if d.name == name), None)

    def _frame(self, ds) -> pl.DataFrame:
        try:
            return ds.get_current_dataframe()
        except Exception as e:
            raise RpcError(f"{ds.name}: a step failed to replay: {e}")

    def _unique(self, base: str) -> str:
        names = {d.name for d in self.project.list_datasets()}
        name, i = base, 2
        while name in names:
            name, i = f"{base}_{i}", i + 1
        return name

    def _attach(self, ds):
        if ds.transformation_pipeline is None and ds.original_dataframe is not None:
            ds.set_pipeline(self._Pipeline(ds.original_dataframe))
        if ds.transformation_pipeline is not None:
            ds.transformation_pipeline.set_parameters(self.project.parameters)
            if self._ai is not None:
                ds.transformation_pipeline.set_ai_manager(self._ai)

    def _add(self, name: str, df: pl.DataFrame, source: Optional[Dict[str, Any]] = None,
             parents: Optional[List[str]] = None, operation: Optional[str] = None, unique: bool = True):
        from core.project_manager import Dataset
        src = source or {}
        ds = Dataset(name=self._unique(name) if unique else name, dataframe=df,
                     source_file_path=src.get("path"), source_sheet_name=src.get("sheet"),
                     source_dataset_ids=parents or [], source_operation=operation)
        ds.metadata["source"] = src
        self._attach(ds)
        self.project.add_dataset(ds)
        self.dirty = True
        return ds

    def _describe(self, ds, df: Optional[pl.DataFrame] = None) -> Dict[str, Any]:
        df = self._frame(ds) if df is None else df
        return {"dataset_id": ds.id, "name": ds.name, "rows": df.height, "columns": _schema(df),
                "steps": len(ds.transformation_pipeline.steps) if ds.transformation_pipeline else 0,
                "source": ds.metadata.get("source") or ({"kind": "file", "path": ds.source_file_path} if ds.source_file_path else
                                                        {"kind": ds.source_operation or "engine"}),
                "parents": list(ds.source_dataset_ids or []), "sql_name": sql_table_name(ds.name)}

    # ================================================================ catalogue
    def list_operations(self, category: Optional[str] = None) -> List[Dict[str, Any]]:
        from services.operation_forms import CATEGORY_LABELS, op_kind
        ops = []
        for op_id, spec in self._registry.items():
            if category and spec.get("category") != category:
                continue
            ops.append({
                "id": op_id, "display_name": spec.get("display_name", op_id),
                "category": spec.get("category", "other"),
                "category_label": CATEGORY_LABELS.get(spec.get("category"), spec.get("category", "").title()),
                "description": spec.get("description", ""), "kind": op_kind(op_id),
                "parameter_schema": _jsonable(spec.get("parameter_schema", {})),
                "creates_columns": _jsonable(spec.get("creates_columns", False)),
            })
        return ops

    # ================================================================ project
    def project_info(self) -> Dict[str, Any]:
        p = self.project
        return {"name": p.name, "client": p.client_name or "", "engagement": p.engagement_type or "",
                "phase": p.phase or "", "path": self.project_path or "", "dirty": self.dirty,
                "datasets": [self._describe_safe(d) for d in p.list_datasets()],
                "parameters": dict(p.parameters)}

    def _describe_safe(self, d) -> Dict[str, Any]:
        try:
            return self._describe(d)
        except RpcError as e:
            return {"dataset_id": d.id, "name": d.name, "rows": 0, "columns": [], "steps": 0, "error": str(e)}

    def new_project(self, name: str = "Untitled project", client: str = "", engagement: str = "financial audit",
                    phase: str = "planning") -> Dict[str, Any]:
        from core.project_manager import Project
        self.project = Project(name=name.strip() or "Untitled project", client_name=client.strip() or None,
                               engagement_type=engagement, phase=(phase or "planning").lower())
        self.project_path, self.dirty, self._ai_pending = None, False, {}
        return self.project_info()

    def update_project(self, name: Optional[str] = None, client: Optional[str] = None,
                       engagement: Optional[str] = None, phase: Optional[str] = None) -> Dict[str, Any]:
        p = self.project
        if name is not None and name.strip():
            p.name = name.strip()
        if client is not None:
            p.client_name = client.strip() or None
        if engagement is not None:
            p.engagement_type = engagement
        if phase is not None:
            p.phase = phase.lower()
        self.dirty = True
        return self.project_info()

    def open_project(self, path: str) -> Dict[str, Any]:
        from core.caat_format import is_caat_file, load_caat
        from core.recent_projects import add_recent
        if not Path(path).is_file():
            raise RpcError(f"File not found: {path}")
        try:
            if is_caat_file(path):
                project = load_caat(path)
            else:
                from core.project_manager import ProjectExporter
                project = ProjectExporter.import_project(path)
        except Exception as e:
            raise RpcError(f"Could not open {Path(path).name}: {e}")
        self.project, self.project_path, self.dirty, self._ai_pending = project, path, False, {}
        for d in project.list_datasets():
            self._attach(d)
        try:
            add_recent(path, project.name)
        except Exception:
            pass
        return self.project_info()

    def save_project(self, path: Optional[str] = None, active_dataset_id: Optional[str] = None) -> Dict[str, Any]:
        from core.caat_format import save_caat
        from core.recent_projects import add_recent
        path = path or self.project_path
        if not path:
            raise RpcError("Choose where to save the project", code=-32010)
        if not path.lower().endswith(".caat"):
            path += ".caat"
        try:
            save_caat(self.project, path, active_dataset_id=active_dataset_id)
        except Exception as e:
            raise RpcError(f"Could not save: {e}")
        self.project_path, self.dirty = path, False
        try:
            add_recent(path, self.project.name)
        except Exception:
            pass
        return self.project_info()

    def recent_projects(self) -> List[Dict[str, Any]]:
        from core.recent_projects import list_recent
        return [{"name": e.get("name", Path(e["path"]).stem), "path": e["path"], "when": e.get("last_opened", ""),
                 "exists": Path(e["path"]).exists()} for e in list_recent()]

    # ================================================================ parameters
    def set_parameters(self, parameters: Dict[str, Any]) -> Dict[str, Any]:
        self.project.parameters = dict(parameters or {})
        for d in self.project.list_datasets():
            if d.transformation_pipeline:
                d.transformation_pipeline.set_parameters(self.project.parameters)
        self.dirty = True
        return {"parameters": self.project.parameters}

    def get_parameters(self) -> Dict[str, Any]:
        return {"parameters": dict(self.project.parameters)}

    # ================================================================ datasets
    def load_table(self, name: str, path: Optional[str] = None, format: str = "arrow",
                   columns: Optional[List[str]] = None, rows: Optional[List[list]] = None,
                   source: Optional[Dict[str, Any]] = None, replace: bool = False) -> Dict[str, Any]:
        """Load a table from an exchange file (large ranges) or inline rows.
        With replace=True a dataset of the same name gets the new data as its
        source and its steps are replayed on it (refresh from Excel)."""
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
        src = dict(source or {"kind": "excel"})
        existing = self._by_name(name) if replace else None
        if existing is not None:
            steps = list(existing.transformation_pipeline.steps) if existing.transformation_pipeline else []
            existing.original_dataframe = df
            existing.set_pipeline(self._Pipeline(df))
            self._attach(existing)
            for s in steps:
                existing.transformation_pipeline.steps.append(s)
            existing.transformation_pipeline._cache = {0: df}
            existing.metadata["source"] = src
            self.dirty = True
            out = self._describe(existing)
            out["replayed_steps"] = len(steps)
            return out
        return self._describe(self._add(name, df, src))

    def excel_sheets(self, path: str) -> List[str]:
        from core.data_processor import LegacyDataProcessor
        if not path.lower().endswith((".xlsx", ".xls", ".xlsm")):
            return []
        try:
            return LegacyDataProcessor().get_excel_sheets(path)
        except Exception as e:
            raise RpcError(f"Could not read the workbook's sheets: {e}")

    def import_file(self, path: str, sheet: Optional[str] = None, name: Optional[str] = None) -> Dict[str, Any]:
        """Import CSV / Excel / JSON / Parquet / text straight into the engine
        (for files too large for a worksheet)."""
        from core.data_processor import LegacyDataProcessor
        if not Path(path).is_file():
            raise RpcError(f"File not found: {path}")
        try:
            df = LegacyDataProcessor().read_file(path, sheet or None)
        except Exception as e:
            raise RpcError(f"Could not read {Path(path).name}: {e}")
        base = (name or "").strip() or (Path(path).stem + (f"_{sheet}" if sheet else ""))
        return self._describe(self._add(base, df, {"kind": "file", "path": path, "sheet": sheet}))

    def refresh_from_source(self, dataset_id: str) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        if not ds.can_refresh():
            raise RpcError("This dataset was not imported from a file. Reload it from Excel instead.")
        try:
            ds.refresh_from_source()
        except Exception as e:
            raise RpcError(f"Refresh failed: {e}")
        self._attach(ds)
        self.dirty = True
        return self._describe(ds)

    def describe(self, dataset_id: str) -> Dict[str, Any]:
        return self._describe(self._get(dataset_id))

    def list_datasets(self) -> List[Dict[str, Any]]:
        return [self._describe_safe(d) for d in self.project.list_datasets()]

    def drop(self, dataset_id: str) -> Dict[str, Any]:
        self._get(dataset_id)
        self.project.remove_dataset(dataset_id)
        self.dirty = True
        return {"dropped": dataset_id}

    def rename_dataset(self, dataset_id: str, name: str) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        if name.strip() and name.strip() != ds.name:
            ds.name = self._unique(name.strip())
            self.dirty = True
        return self._describe(ds)

    def duplicate_dataset(self, dataset_id: str, name: Optional[str] = None) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        return self._describe(self._add(name or ds.name + "_copy", self._frame(ds), {"kind": "copy"}, [ds.id], "duplicate"))

    def column_profile(self, dataset_id: str) -> List[Dict[str, Any]]:
        df = self._frame(self._get(dataset_id))
        out = []
        for c, t in df.schema.items():
            s = df[c]
            item = {"name": c, "dtype": str(t), "nulls": s.null_count(), "distinct": s.n_unique()}
            if t.is_numeric():
                nn = s.drop_nulls()
                if len(nn):
                    item.update(min=float(nn.min()), max=float(nn.max()), mean=float(nn.mean()), sum=float(nn.sum()))
            out.append(item)
        return out

    def column_values(self, dataset_id: str, column: str, limit: int = 500) -> List[str]:
        df = self._frame(self._get(dataset_id))
        if column not in df.columns:
            raise RpcError(f"No column '{column}'")
        return df[column].drop_nulls().cast(pl.Utf8).unique().sort().head(int(limit)).to_list()

    # ================================================================ operations
    def operation_form(self, dataset_id: str, operation_id: str) -> Dict[str, Any]:
        """Typed form fields with initial values for the add-in's operation dialog."""
        from services.operation_forms import operation_info
        if operation_id not in self._registry:
            raise RpcError(f"Unknown operation '{operation_id}'", code=-32002)
        ds = self._get(dataset_id)
        df = self._frame(ds)
        info = operation_info(operation_id, df)
        info["columns"] = _schema(df)
        others = [d for d in self.project.list_datasets() if d.id != ds.id]
        info["other_datasets"] = [d.name for d in others]
        if any(f["kind"] in ("rightColumn",) for f in info["fields"]):
            info["dataset_columns"] = {}
            for d in others:
                try:
                    info["dataset_columns"][d.name] = list(self._frame(d).columns)
                except RpcError:
                    pass
        return _jsonable(info)

    def _other_frame(self, name: str) -> Optional[pl.DataFrame]:
        d = self._by_name(name)
        return self._frame(d) if d is not None else None

    def _run_free(self, ds, operation_id: str, params: Dict[str, Any], frame: pl.DataFrame):
        from services.operation_forms import run
        p = ds.transformation_pipeline
        return run(operation_id, params, frame, dataset_frame=self._other_frame,
                   parameters=p.parameters if p else self.project.parameters,
                   ai_manager=getattr(p, "ai_manager", None))

    def preview_operation(self, dataset_id: str, operation_id: str, values: Dict[str, Any],
                          max_rows: int = 200) -> Dict[str, Any]:
        """Run the operation on the current data without recording a step.
        Errors come back as {"error": ...} rather than as RPC errors, so the
        dialog can show them inline while the user types."""
        from services import report_data
        from services.operation_forms import MULTI_DATASET_OPS, coerce
        ds = self._get(dataset_id)
        frame = self._frame(ds)
        try:
            params = coerce(operation_id, dict(values or {}))
            is_ai = self._registry[operation_id]["category"] == "ai"
            sampled = is_ai or (frame.height > 200_000 and operation_id not in MULTI_DATASET_OPS)
            work = frame.head(10) if is_ai else frame.head(20_000) if sampled else frame
            t0 = time.perf_counter()
            out, extra = self._run_free(ds, operation_id, params, work)
            ms = (time.perf_counter() - t0) * 1000
            if out is None and extra:
                out = pl.DataFrame({"New dataset": [str(n) for n, _ in extra], "Rows": [d.height for _, d in extra]})
            new_cols = [c for c in out.columns if c not in work.columns]
            removed = [c for c in work.columns if c not in out.columns]
            report = None
            if report_data.has_report(operation_id) and not extra:
                try:
                    report = report_data.build(operation_id, out, params)
                except Exception as e:
                    report = {"title": "Report unavailable", "summary": [], "tables": [], "notes": [str(e)], "chart": None, "verdict": ""}
            head = out.head(int(max_rows))
            return {"error": "", "columns": _schema(head), "rows": [[_cell(v) for v in r] for r in head.rows()],
                    "rows_before": work.height, "rows_after": out.height, "new_columns": new_cols,
                    "removed_columns": removed, "ms": round(ms), "sampled": sampled, "sample_rows": work.height,
                    "datasets": len(extra), "report": report, "params": _jsonable(params)}
        except Exception as e:
            return {"error": str(e), "columns": [], "rows": [], "report": None}

    def run_operation(self, dataset_id: str, operation_id: str, params: Optional[Dict[str, Any]] = None,
                      values: Optional[Dict[str, Any]] = None, as_new_dataset: bool = False,
                      new_name: str = "") -> Dict[str, Any]:
        """Apply an operation. `values` (form values) are validated and completed
        with schema defaults; `params` are used as given. Two-dataset operations,
        and any operation with as_new_dataset, create a dataset; otherwise the
        operation is recorded as a step."""
        from services.operation_forms import MULTI_DATASET_OPS, coerce
        ds = self._get(dataset_id)
        if operation_id not in self._registry:
            raise RpcError(f"Unknown operation '{operation_id}'", code=-32002)
        label = self._registry[operation_id].get("display_name", operation_id)
        try:
            p = coerce(operation_id, dict(values)) if values is not None else coerce(operation_id, dict(params or {}))
        except Exception as e:
            raise RpcError(f"{label}: {e}")
        if operation_id in MULTI_DATASET_OPS or as_new_dataset:
            try:
                out, extra = self._run_free(ds, operation_id, p, self._frame(ds))
            except Exception as e:
                raise RpcError(f"{label} failed: {e}")
            parents = [ds.id]
            if p.get("right_dataset") and self._by_name(p["right_dataset"]):
                parents.append(self._by_name(p["right_dataset"]).id)
            if extra:
                made = [self._add(f"{ds.name}_{n}", df, {"kind": "operation", "operation": operation_id}, [ds.id], operation_id)
                        for n, df in extra]
                res = self._describe(made[0])
                res["created_datasets"] = [self._describe(m) for m in made]
                return res
            new = self._add(new_name.strip() or f"{ds.name}_{operation_id.split('_')[0]}", out,
                            {"kind": "operation", "operation": operation_id}, parents, operation_id)
            res = self._describe(new)
            res["created_dataset"] = True
            return res
        before = set(self._frame(ds).columns)
        pipeline = ds.transformation_pipeline
        pipeline.add_step(operation_id, p)
        try:
            after = pipeline.apply()
        except Exception as e:
            pipeline.remove_last_step()
            raise RpcError(f"{label} failed: {e}")
        self.dirty = True
        out = self._describe(ds, after)
        out["created_columns"] = [c for c in after.columns if c not in before]
        return out

    # ================================================================ steps
    def steps(self, dataset_id: str) -> List[Dict[str, Any]]:
        from services import report_data
        from services.operation_forms import describe_step
        ds = self._get(dataset_id)
        return [{
            "step": i + 1, "operation_id": s.operation_id,
            "display_name": self._registry.get(s.operation_id, {}).get("display_name", s.operation_id),
            "description": describe_step(s.operation_id, s.params),
            "params": _jsonable(s.params), "created_columns": getattr(s, "created_columns", None) or [],
            "enabled": bool(getattr(s, "enabled", True)), "has_report": report_data.has_report(s.operation_id),
            "when": s.timestamp.strftime("%d %b %Y %H:%M") if getattr(s, "timestamp", None) else "",
        } for i, s in enumerate(ds.transformation_pipeline.steps if ds.transformation_pipeline else [])]

    def _renumber(self, p):
        for i, s in enumerate(p.steps):
            s.step_number = i + 1
        p._cache = {0: p.original_df}

    def undo(self, dataset_id: str) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        p = ds.transformation_pipeline
        if not p or not p.steps:
            raise RpcError("Nothing to undo")
        p.remove_last_step()
        self.dirty = True
        return self._describe(ds)

    def delete_step(self, dataset_id: str, step: int) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        p = ds.transformation_pipeline
        if not p or not (1 <= int(step) <= len(p.steps)):
            raise RpcError(f"No step {step}")
        del p.steps[int(step) - 1]
        self._renumber(p)
        self.dirty = True
        return self._describe(ds)

    def move_step(self, dataset_id: str, step: int, delta: int) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        p = ds.transformation_pipeline
        i, j = int(step) - 1, int(step) - 1 + int(delta)
        if not p or not (0 <= i < len(p.steps) and 0 <= j < len(p.steps)):
            raise RpcError("Can't move that step there")
        p.steps[i], p.steps[j] = p.steps[j], p.steps[i]
        self._renumber(p)
        self.dirty = True
        return self._describe(ds)

    def set_step_enabled(self, dataset_id: str, step: int, enabled: bool) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        p = ds.transformation_pipeline
        if not p or not (1 <= int(step) <= len(p.steps)):
            raise RpcError(f"No step {step}")
        p.set_step_enabled(int(step), bool(enabled))
        self.dirty = True
        return self._describe(ds)

    def step_report(self, dataset_id: str, step: int) -> Dict[str, Any]:
        from services import report_data
        ds = self._get(dataset_id)
        p = ds.transformation_pipeline
        if not p or not (1 <= int(step) <= len(p.steps)):
            raise RpcError(f"No step {step}")
        s = p.steps[int(step) - 1]
        if not report_data.has_report(s.operation_id):
            raise RpcError("This step has no analysis report")
        try:
            rep = report_data.build(s.operation_id, p.apply(int(step)), s.params, getattr(s, "metrics", {}) or {})
        except Exception as e:
            raise RpcError(f"Could not build the report: {e}")
        rep["dataset"], rep["step"] = ds.name, int(step)
        return rep

    # ================================================================ export to Excel
    def export(self, dataset_id: str, path: Optional[str] = None, max_rows: Optional[int] = None,
               format: str = "arrow", filter_column: Optional[str] = None) -> Dict[str, Any]:
        """Write the dataset's current state (optionally only rows where a
        boolean flag column is true) to an exchange file for Excel."""
        ds = self._get(dataset_id)
        df = self._frame(ds)
        if filter_column:
            if filter_column not in df.columns:
                raise RpcError(f"No column '{filter_column}'")
            df = df.filter(pl.col(filter_column))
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

    def export_file(self, dataset_id: str, path: str) -> Dict[str, Any]:
        """Save the full dataset as CSV / Excel / Parquet / JSON (beyond the sheet row limit)."""
        from services.export_service import ExportService
        ds = self._get(dataset_id)
        df = self._frame(ds)
        try:
            out = ExportService().export_dataframe(df, path)
        except Exception as e:
            raise RpcError(f"Export failed: {e}")
        return {"path": str(out), "rows": df.height}

    # ================================================================ tests
    def benford(self, dataset_id: str, column: str, digits: int = 1, min_value: float = 10.0) -> Dict[str, Any]:
        ds = self._get(dataset_id)
        try:
            return benford.summarize(self._frame(ds), column, digits=int(digits), min_value=float(min_value)).to_dict()
        except ValueError as e:
            raise RpcError(str(e))

    def findings(self) -> List[Dict[str, Any]]:
        from services.engagement_report import project_findings
        return project_findings(self.project)

    def test_runs(self) -> List[Dict[str, Any]]:
        from services import report_data
        from services.operation_forms import describe_step
        out = []
        for d in self.project.list_datasets():
            for i, s in enumerate(d.transformation_pipeline.steps if d.transformation_pipeline else []):
                if report_data.has_report(s.operation_id):
                    out.append({"dataset": d.name, "dataset_id": d.id, "step": i + 1,
                                "title": self._registry.get(s.operation_id, {}).get("display_name", s.operation_id),
                                "description": describe_step(s.operation_id, s.params)})
        return out

    # ================================================================ SQL
    def _tables(self) -> Dict[str, pl.DataFrame]:
        out = {}
        for d in self.project.list_datasets():
            try:
                out[sql_table_name(d.name)] = self._frame(d)
            except RpcError:
                pass
        return out

    def sql_schema(self) -> List[Dict[str, Any]]:
        return [{"table": t, "rows": df.height, "columns": _schema(df)} for t, df in self._tables().items()]

    def sql(self, query: str, name: str = "Query result", preview_rows: int = 200,
            create_dataset: bool = True) -> Dict[str, Any]:
        """Run DuckDB SQL over every dataset (table names as the desktop app
        registers them); {{parameters}} come from the project."""
        from services.sql_query_service import SQLQueryService
        svc = SQLQueryService()
        for t, df in self._tables().items():
            svc.register_dataframe(t, df)
        t0 = time.perf_counter()
        try:
            result = svc.execute_query(substitute_parameters(query, self.project.parameters))
        except RpcError:
            raise
        except Exception as e:
            raise RpcError(str(e))
        ms = round((time.perf_counter() - t0) * 1000)
        if not create_dataset:
            head = result.head(int(preview_rows))
            return {"rows": result.height, "columns": _schema(head), "preview": [[_cell(v) for v in r] for r in head.rows()], "ms": ms}
        ds = self._add(name, result, {"kind": "sql", "query": query}, [], "sql_query")
        out = self._describe(ds, result)
        out["ms"] = ms
        out["preview"] = result.head(int(preview_rows)).to_dicts() if preview_rows else []
        return out

    def sql_as_step(self, dataset_id: str, query: str) -> Dict[str, Any]:
        """Record a query on one dataset as a 'SQL Query' step (table name: df)."""
        ds = self._get(dataset_id)
        q = re.sub(rf"\b{re.escape(sql_table_name(ds.name))}\b", "df", query, flags=re.IGNORECASE)
        return self.run_operation(dataset_id, "sql_query", params={"query": q})

    # ================================================================ charts
    def chart_types(self) -> List[Dict[str, Any]]:
        from services.chart_render import chart_types
        return chart_types()

    def chart(self, dataset_id: str, chart_type: str, params: Dict[str, Any], width_px: int = 960,
              height_px: int = 540, title: str = "", pin: bool = False) -> Dict[str, Any]:
        """Render an engine chart to PNG (for a sheet picture) and optionally
        pin it to the project's report."""
        from services.chart_render import render_png
        ds = self._get(dataset_id)
        try:
            png = render_png(chart_type, dict(params or {}), self._frame(ds),
                             (max(4.0, width_px / 110.0), max(3.0, height_px / 110.0)), title)
        except Exception as e:
            raise RpcError(str(e))
        path = self.workdir / f"chart_{uuid.uuid4().hex[:8]}.png"
        path.write_bytes(png)
        if pin:
            self.project.metadata.setdefault("charts", []).append(
                {"id": uuid.uuid4().hex[:8], "type": chart_type, "params": dict(params or {}), "title": title,
                 "dataset": ds.name, "datasetId": ds.id})
            self.dirty = True
        return {"path": str(path)}

    # ================================================================ report
    def export_report(self, path: str, title: str = "", author: str = "",
                      sections: Optional[List[str]] = None) -> Dict[str, Any]:
        """Engagement report: .html (self-contained) or .xlsx workbook."""
        from services.engagement_report import build_html, write_workbook
        try:
            if path.lower().endswith(".xlsx"):
                out = write_workbook(self.project, path)
            else:
                if not path.lower().endswith((".html", ".htm")):
                    path += ".html"
                doc, _ = build_html(self.project, title, author, sections)
                Path(path).write_text(doc, encoding="utf-8")
                out = path
        except Exception as e:
            raise RpcError(f"Could not build the report: {e}")
        return {"path": out}

    # ================================================================ AI
    def _ai_manager(self):
        if self._ai is None:
            from services.ai_service import AgentChat, create_ai_manager
            self._ai = create_ai_manager()
            self._agent = AgentChat(self._ai)
            for d in self.project.list_datasets():
                self._attach(d)
        return self._ai

    def ai_status(self) -> Dict[str, Any]:
        from services.ai_service import AIProviderFactory
        m = self._ai_manager()
        if not m.providers:
            return {"configured": False, "label": "Not connected"}
        name = m.default_provider if m.default_provider in m.providers else next(iter(m.providers))
        return {"configured": True, "provider": name,
                "label": f"{AIProviderFactory.get_display_name(name)} · {getattr(m.providers[name], 'model', '') or ''}".strip(" ·")}

    def ai_providers(self) -> List[Dict[str, Any]]:
        from services.ai_service import AIProviderFactory, BaseAIProvider, get_ai_credentials
        m = self._ai_manager()
        out = []
        for key in AIProviderFactory.list_providers():
            cfg = BaseAIProvider.DEFAULT_CONFIGS.get(key, {})
            try:
                creds = get_ai_credentials(key) or {}
            except Exception:
                creds = {}
            live = m.providers.get(key)
            out.append({"key": key, "label": AIProviderFactory.get_display_name(key),
                        "local": AIProviderFactory.is_local_provider(key),
                        "needs_key": AIProviderFactory.requires_api_key(key),
                        "configured": live is not None, "has_key": bool(creds.get("api_key")),
                        "model": creds.get("model") or getattr(live, "model", None) or (cfg.get("models") or [""])[0],
                        "models": cfg.get("models", []), "base_url": creds.get("base_url") or cfg.get("base_url", ""),
                        "is_default": bool(m.default_provider == key and live)})
        return out

    def ai_save_provider(self, key: str, api_key: str = "", model: str = "", base_url: str = "",
                         make_default: bool = True) -> Dict[str, Any]:
        from services.ai_service import get_ai_credentials, save_ai_credentials
        m = self._ai_manager()
        try:
            if not api_key:
                api_key = (get_ai_credentials(key) or {}).get("api_key") or ""
            save_ai_credentials(key, api_key, model or None, base_url or None)
            m.add_provider(key, api_key, model or None, base_url or None)
            if make_default or len(m.providers) == 1:
                save_ai_credentials("default_provider", key, None, None)
                m.default_provider = key
        except Exception as e:
            raise RpcError(f"Could not save the provider: {e}")
        for d in self.project.list_datasets():
            self._attach(d)
        return self.ai_status()

    def ai_remove_provider(self, key: str) -> Dict[str, Any]:
        from services.ai_service import save_ai_credentials
        m = self._ai_manager()
        m.remove_provider(key)
        save_ai_credentials(key, "", None, None)
        return self.ai_status()

    def ai_chat(self, message: str, dataset_id: Optional[str] = None) -> Dict[str, Any]:
        """One assistant turn. Operations and datasets come back as proposals:
        nothing changes until the add-in applies them."""
        from services.agent_runner import build_context, run_turn
        m = self._ai_manager()
        if not m.providers:
            raise RpcError("Connect an AI provider first (CaatMaster › AI providers)")
        frames = {}
        for d in self.project.list_datasets():
            try:
                frames[d.name] = self._frame(d)
            except RpcError:
                pass
        active = self.project.datasets.get(dataset_id) if dataset_id else None
        context = build_context(self._ai_history, self.project.name, self.project.client_name or "",
                                frames, active.name if active else "", [sql_table_name(n) for n in frames])
        tables = {sql_table_name(n): f for n, f in frames.items()}
        loop = asyncio.new_event_loop()
        try:
            res = loop.run_until_complete(run_turn(m, self._agent, context, message,
                                                   frames.get(active.name) if active else None, frames, tables))
        except Exception as e:
            raise RpcError(f"AI request failed: {e}")
        finally:
            loop.close()
        self._ai_history = (self._ai_history + [f"User: {message}", f"Assistant: {res.get('text', '')}"])[-16:]
        out = {"kind": res["kind"], "text": res.get("text", "")}
        if res["kind"] == "operation":
            from services.operation_forms import describe_step
            op = res["operation_id"]
            out.update(operation_id=op, params=_jsonable(res["params"]),
                       display_name=self._registry.get(op, {}).get("display_name", op),
                       description=describe_step(op, res["params"]))
        elif res["kind"] == "dataset":
            pid = uuid.uuid4().hex[:10]
            self._ai_pending[pid] = res["result"]
            head = res["result"].head(8)
            out.update(proposal_id=pid, name=res["name"], sql=res["sql"], rows=res["result"].height,
                       columns=_schema(head), preview=[[_cell(v) for v in r] for r in head.rows()])
        elif res["kind"] == "chart":
            path = self.workdir / f"ai_chart_{uuid.uuid4().hex[:8]}.png"
            path.write_bytes(res["image"])
            out.update(image_path=str(path))
        elif res.get("sql"):
            out["sql"] = res["sql"]
        return out

    def ai_create_dataset(self, proposal_id: str, name: str = "") -> Dict[str, Any]:
        df = self._ai_pending.pop(proposal_id, None)
        if df is None:
            raise RpcError("That proposal is no longer available")
        ds = self._add(name or "AI_dataset", df, {"kind": "ai"}, [], "ai_agent")
        self._ai_history.append(f"System: the auditor approved and created dataset '{ds.name}' ({df.height} rows).")
        return self._describe(ds)

    def ai_note(self, text: str) -> Dict[str, Any]:
        """Tell the assistant what the auditor did with a proposal."""
        self._ai_history.append(f"System: {text}")
        return {"ok": True}

    def ai_clear(self) -> Dict[str, Any]:
        self._ai_history, self._ai_pending = [], {}
        return {"ok": True}

    def ai_install_demo(self) -> Dict[str, Any]:
        """Scripted offline provider for tests (no network)."""
        from .demo_ai import install
        install(self._ai_manager())
        return self.ai_status()
