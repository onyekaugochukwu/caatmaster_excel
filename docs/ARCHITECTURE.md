# Architecture notes

## Process model
Excel loads `CaatMaster-AddIn.xll`. On `AutoOpen` the add-in starts
`engine\caatmaster-engine.exe` (or `CAATMASTER_ENGINE_CMD` in development) as a
hidden child process and keeps it for the Excel session. Calls are JSON-RPC 2.0,
one JSON object per line: requests on the engine's stdin, responses on its stdout.
The engine writes logs to stderr, which the add-in appends to `engine.log`.
When the engine is ready it sends `{"method": "ready", "params": {...}}`.

Excel's object model is only touched on Excel's main thread. Commands read from
Excel, call the engine on a background task, then write back with
`ExcelAsyncUtil.QueueAsMacro`. Worksheet functions (`CAAT.*`) do not call the
engine: they are computed in C# so recalculation stays fast and thread-safe.

## Methods
| Method | Params | Result |
|---|---|---|
| `ping` | | versions, pid, workdir |
| `list_operations` | `category?` | registry entries with `parameter_schema` |
| `set_parameters` | `parameters` | project parameters used by `{{name}}` in SQL and steps |
| `load_table` | `name`, `path` + `format` (`json_columns`/`arrow`) **or** `columns` + `rows`, `source?` | dataset description |
| `describe` / `list_datasets` / `drop` | `dataset_id` | |
| `run_operation` | `dataset_id`, `operation_id`, `params` | description + `created_columns` |
| `steps` / `undo` | `dataset_id` | |
| `export` | `dataset_id`, `format`, `max_rows?`, `path?` | `path`, `rows`, `total_rows` |
| `benford` | `dataset_id`, `column`, `digits`, `min_value` | per-digit table, MAD, conformity |
| `sql` | `query`, `name?`, `preview_rows?` | new dataset description + preview |
| `shutdown` | | |

Errors use JSON-RPC error objects; `-32000` and above are user-facing messages.

## `json_columns` exchange format
```json
{"columns": ["JE_ID", "Amount", "Posted"],
 "types":   ["string", "number", "date"],
 "data":    [["JE-1", "JE-2"], [10.5, null], [46023.0, 46024.5]]}
```
Column-major so each column converts in one pass. `date` values are Excel serial
numbers (days since 1899-12-30), exactly what `Range.Value2` returns. Excel error
values become `null`.
