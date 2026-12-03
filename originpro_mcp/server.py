"""MCP server for controlled OriginPro 2025 access through originpro + COM."""

from __future__ import annotations

import asyncio
import json
import sys
import time
from contextlib import suppress
from typing import Annotated, Any, Literal

from mcp.server.fastmcp import FastMCP
from mcp.server.fastmcp.exceptions import ToolError
from mcp.types import CallToolResult, ImageContent, TextContent, ToolAnnotations
from pydantic import Field

from . import bridge, dialogs, knowledge, powerpoint, preferences, sessions
from .config import (
    OPTIONAL_FULL_ONLY_TOOLS,
    PROGRESS_HEARTBEAT_INITIAL_DELAY_SECONDS,
    PROGRESS_HEARTBEAT_INTERVAL_SECONDS,
    PROGRESS_HEARTBEAT_TOOL_NAMES,
    SERVER_VERSION,
    STARTUP_TIMEOUT_SECONDS,
    get_tool_profile,
)

_READ_ONLY_ANNOTATIONS = ToolAnnotations(
    readOnlyHint=True,
    destructiveHint=False,
    idempotentHint=True,
    openWorldHint=False,
)
_MUTATING_ANNOTATIONS = ToolAnnotations(
    readOnlyHint=False,
    destructiveHint=True,
    idempotentHint=False,
    openWorldHint=False,
)
_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS = ToolAnnotations(
    readOnlyHint=False,
    destructiveHint=False,
    idempotentHint=False,
    openWorldHint=False,
)
_STARTUP_ANNOTATIONS = ToolAnnotations(
    readOnlyHint=False,
    destructiveHint=False,
    idempotentHint=True,
    openWorldHint=False,
)


def _structured_tool_result(result: object) -> dict[str, Any] | None:
    if isinstance(result, CallToolResult):
        if isinstance(result.structuredContent, dict):
            return result.structuredContent
        return None
    if isinstance(result, dict):
        return result
    if isinstance(result, tuple) and len(result) == 2 and isinstance(result[1], dict):
        return result[1]
    return None


def _is_error_result(tool_name: str, result: object) -> bool:
    """Recognize returned failures while retaining diagnostic origin_status."""
    if isinstance(result, CallToolResult) and result.isError:
        return True
    if tool_name == "origin_status":
        return False
    structured = _structured_tool_result(result)
    if structured is None:
        return False
    if structured.get("ok") is False:
        return True
    error = structured.get("error")
    return isinstance(error, str) and bool(error)


def _record_tool_call_best_effort(
    tool_name: str,
    arguments: dict[str, Any],
    *,
    result: Any = None,
    error: str | None = None,
    duration_ms: float | None = None,
) -> None:
    """Write a bounded JSONL observation without affecting the tool outcome."""
    try:
        sessions.append_tool_call_record(
            tool_name,
            arguments,
            result=result,
            error=error,
            duration_ms=duration_ms,
        )
    except Exception as exc:
        try:
            print(
                f"originpro-mcp: session memory write failed; tool outcome preserved: {exc}",
                file=sys.stderr,
                flush=True,
            )
        except Exception:
            pass


async def _progress_heartbeat_loop(ctx: Any, tool_name: str, started_at: float) -> None:
    """Emit periodic MCP progress notifications while a long-running tool executes."""
    try:
        await asyncio.sleep(PROGRESS_HEARTBEAT_INITIAL_DELAY_SECONDS)
        while True:
            elapsed = time.monotonic() - started_at
            try:
                await ctx.report_progress(
                    progress=round(elapsed, 2),
                    total=None,
                    message=f"{tool_name} running ({elapsed:.0f}s)...",
                )
            except Exception:
                return
            await asyncio.sleep(PROGRESS_HEARTBEAT_INTERVAL_SECONDS)
    except asyncio.CancelledError:
        return


class OriginFastMCP(FastMCP):
    """FastMCP wrapper for tool profiles, progress heartbeats, JSONL logging, and structured errors."""

    async def list_tools(self):
        tools = await super().list_tools()
        if get_tool_profile() == "core":
            return [t for t in tools if t.name not in OPTIONAL_FULL_ONLY_TOOLS]
        return tools

    def _active_progress_context(self):
        """Return active Context when the current MCP request supplied a progressToken."""
        try:
            ctx = self.get_context()
            req_ctx = ctx.request_context
        except (LookupError, ValueError):
            return None
        meta = getattr(req_ctx, "meta", None)
        if meta is None or getattr(meta, "progressToken", None) is None:
            return None
        return ctx

    async def _call_tool_offloaded(self, name: str, arguments: dict[str, Any]):
        """Run a sync tool in a worker thread so the event loop and stdio transport never block."""
        tool = self._tool_manager.get_tool(name)
        if tool is None or tool.is_async or tool.context_kwarg is not None:
            return await super().call_tool(name, arguments)
        try:
            pre_parsed = tool.fn_metadata.pre_parse_json(arguments)
            parsed_model = tool.fn_metadata.arg_model.model_validate(pre_parsed)
            parsed_dict = parsed_model.model_dump_one_level()
            raw_result = await asyncio.to_thread(tool.fn, **parsed_dict)
            return tool.fn_metadata.convert_result(raw_result)
        except Exception as exc:
            raise ToolError(f"Error executing tool {tool.name}: {exc}") from exc

    async def call_tool(self, name: str, arguments: dict[str, Any]):
        started_at = time.monotonic()
        heartbeat_task: asyncio.Task[None] | None = None
        progress_ctx = (
            self._active_progress_context()
            if name in PROGRESS_HEARTBEAT_TOOL_NAMES
            else None
        )
        try:
            if progress_ctx is not None:
                heartbeat_task = asyncio.create_task(
                    _progress_heartbeat_loop(progress_ctx, name, started_at)
                )
            result = await self._call_tool_offloaded(name, arguments)
        except BaseException as exc:
            duration_ms = (time.monotonic() - started_at) * 1000.0
            _record_tool_call_best_effort(
                name,
                arguments,
                error=f"{type(exc).__name__}: {exc}",
                duration_ms=duration_ms,
            )
            raise
        finally:
            if heartbeat_task is not None:
                heartbeat_task.cancel()
                with suppress(asyncio.CancelledError):
                    await heartbeat_task

        duration_ms = (time.monotonic() - started_at) * 1000.0
        structured_result = _structured_tool_result(result)
        is_error = _is_error_result(name, result)
        err_msg: str | None = None
        if is_error:
            raw_err = structured_result.get("error") if structured_result else None
            err_msg = str(raw_err) if raw_err else "Tool reported ok=False."

        _record_tool_call_best_effort(
            name,
            arguments,
            result=structured_result if structured_result is not None else result,
            error=err_msg,
            duration_ms=duration_ms,
        )

        if isinstance(result, CallToolResult):
            return result
        if is_error and structured_result is not None:
            return CallToolResult(
                content=[
                    TextContent(
                        type="text",
                        text=json.dumps(
                            structured_result,
                            ensure_ascii=False,
                            allow_nan=False,
                            separators=(",", ":"),
                        ),
                    )
                ],
                structuredContent=structured_result,
                isError=True,
            )
        return result


mcp = OriginFastMCP(
    "originpro-mcp",
    instructions=(
        "OriginPro 2025 automation via official originpro + COM on Windows. "
        "Startup: use ensure_origin to attach to a running OriginPro instance or launch "
        "Origin64.exe without stealing focus; never search the filesystem for Origin yourself. "
        "origin_status is read-only and never launches OriginPro. "
        "Safety & dialogs: COM operations are serialized with bounded timeouts and an "
        "unknown-outcome lock hold. If a call blocks or times out, inspect lock-free state "
        "with get_origin_state or get_origin_dialogs before calling dismiss_origin_dialogs "
        "(which only clicks Cancel/Close/OK or sends WM_CLOSE, never Save/Yes/Delete). "
        "Workflows (Origin-first): always import raw data directly into OriginPro first "
        "using import_multiple_files or import_delimited_text (or set_column_data), then "
        "inspect, transform, plot, and fit inside OriginPro rather than analyzing with "
        "external Python scripts. Use inspect_project for a single-shot overview of Project "
        "Explorer folders and open windows; create_graph, inspect_graph, and linear_fit / "
        "nonlinear_fit for plotting, figure inspection, and regression; execute_labtalk or "
        "run_xfunction for general analysis; capture_window to visually verify graph pages "
        "as PNG images; and get_user_preferences / set_user_preferences to manage "
        "persistent figure defaults and publication color palettes. "
        "Knowledge & session memory: use search_origin_knowledge, read_origin_document, and "
        "list_origin_guides when LabTalk/X-Function syntax or OriginPro conventions are uncertain. "
        "Tool calls are logged as bounded JSONL records (bulk data omitted); use "
        "search_session_memory, read_session_memory, and capture_session when recalling or "
        "recording session summaries."
    ),
)
mcp._mcp_server.version = SERVER_VERSION


# ---------------------------------------------------------------------------
# Control & Execution
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_STARTUP_ANNOTATIONS, structured_output=True)
def ensure_origin(
    timeout: Annotated[
        float,
        Field(
            ge=1.0,
            le=600.0,
            description="Maximum seconds to wait for OriginPro startup and COM attachment.",
        ),
    ] = STARTUP_TIMEOUT_SECONDS,
    show: Annotated[
        bool,
        Field(
            description="Ensure the OriginPro main window is visible on screen (recommended).",
        ),
    ] = True,
) -> dict[str, Any]:
    """Attach to a running OriginPro instance or launch Origin64.exe without stealing focus."""
    return bridge.ensure_origin(timeout=timeout, show=show)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def origin_status() -> dict[str, Any]:
    """Read-only diagnostic status of OriginPro processes, dialogs, and COM connection. Never launches OriginPro."""
    return bridge.origin_status()


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def execute_labtalk(
    script: Annotated[
        str,
        Field(description="LabTalk script to execute in OriginPro (max 16,000 UTF-8 bytes)."),
    ],
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (1 to 600; default 25s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Execute a LabTalk script in OriginPro."""
    return bridge.execute_labtalk(script=script, timeout=timeout)


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def run_xfunction(
    name: Annotated[
        str,
        Field(description="Origin X-Function name (e.g., 'nlfit', 'plotxy', 'impASC')."),
    ],
    args: Annotated[
        dict[str, Any] | None,
        Field(description="Optional mapping of X-Function parameter names to values."),
    ] = None,
    flags: Annotated[
        str,
        Field(description="Optional LabTalk flags (e.g., '-r 1')."),
    ] = "",
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (1 to 600; default 25s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Invoke an Origin X-Function with named LabTalk parameters."""
    return bridge.run_xfunction(name=name, args=args, flags=flags, timeout=timeout)


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def open_project(
    path: Annotated[
        str,
        Field(description="Path to an Origin project or window file (.opju, .opj, .ogwu, .oggu, .ogmu)."),
    ],
    readonly: Annotated[
        bool,
        Field(description="Open the project in read-only mode."),
    ] = False,
    ask_save: Annotated[
        bool,
        Field(description="Prompt to save the current project before opening (default False to avoid modal prompts)."),
    ] = False,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 60s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Open an Origin project file."""
    return bridge.open_project(path=path, readonly=readonly, ask_save=ask_save, timeout=timeout)


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def save_project(
    path: Annotated[
        str,
        Field(description="Optional .opju or .opj path for Save As; omit to save the current project in place."),
    ] = "",
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 60s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Save the current OriginPro project (or Save As to a specified .opju/.opj path)."""
    return bridge.save_project(path=path, timeout=timeout)


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def import_delimited_text(
    path: Annotated[
        str,
        Field(description="Path to a delimited text file (.csv, .tsv, .txt, .dat; max 25 MB)."),
    ],
    book_name: Annotated[
        str,
        Field(description="Target workbook short name (creates a new workbook if omitted or missing)."),
    ] = "",
    sheet_name: Annotated[
        str,
        Field(description="Target worksheet name within the workbook (defaults to first sheet)."),
    ] = "",
    dtype: Annotated[
        Literal["double", "float", "auto"],
        Field(description="Numeric column precision: 'double' (64-bit, default), 'float' (32-bit, halves RAM), or 'auto'."),
    ] = "double",
    keep_dc: Annotated[
        bool,
        Field(description="Keep Data Connector attached after import (default False avoids DC RAM overhead; True links large files)."),
    ] = False,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 60s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Validate and import a delimited text file (CSV/TSV/TXT/DAT) into an Origin worksheet."""
    return bridge.import_delimited_text(
        path=path,
        book_name=book_name,
        sheet_name=sheet_name,
        dtype=dtype,
        keep_dc=keep_dc,
        timeout=timeout,
    )


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def import_multiple_files(
    paths: Annotated[
        list[str] | None,
        Field(description="List of delimited text file paths (.csv, .tsv, .txt, .dat; max 25 MB each). Optional if folder is provided."),
    ] = None,
    book_name: Annotated[
        str,
        Field(description="Target workbook short name (creates a new workbook if omitted or missing)."),
    ] = "",
    shared_x: Annotated[
        bool,
        Field(description="If True (default), share one X column across all imported Y columns; if False, keep each file's X/Y pair."),
    ] = True,
    baseline_path: Annotated[
        str,
        Field(description="Optional baseline/reference file path to subtract directly inside OriginPro."),
    ] = "",
    folder: Annotated[
        str,
        Field(description="Optional folder path to discover files matching pattern with natural numeric sorting (alternative to paths)."),
    ] = "",
    pattern: Annotated[
        str,
        Field(description="Filename glob pattern when folder is used (default '*.txt')."),
    ] = "*.txt",
    dtype: Annotated[
        Literal["double", "float", "auto"],
        Field(description="Y-column numeric precision: 'double' (64-bit, default), 'float' (32-bit, halves RAM), or 'auto'."),
    ] = "double",
    keep_dc: Annotated[
        bool,
        Field(description="Keep Data Connector attached on the primary sheet (default False avoids DC RAM overhead; True links large files)."),
    ] = False,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 90s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Import multiple delimited text files into one Origin workbook with file stems as Long Names."""
    return bridge.import_multiple_files(
        paths=paths,
        book_name=book_name,
        shared_x=shared_x,
        baseline_path=baseline_path,
        folder=folder,
        pattern=pattern,
        dtype=dtype,
        keep_dc=keep_dc,
        timeout=timeout,
    )


# ---------------------------------------------------------------------------
# Inspection & Data
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def inspect_project(
    max_depth: Annotated[
        int,
        Field(ge=1, le=10, description="Maximum Project Explorer folder depth to traverse (1 to 10)."),
    ] = 5,
    max_folders: Annotated[
        int,
        Field(ge=1, le=200, description="Maximum number of folders to visit (1 to 200)."),
    ] = 100,
) -> dict[str, Any]:
    """Single-shot inspection of the Project Explorer hierarchy, open windows, and project metadata."""
    return bridge.inspect_project(max_depth=max_depth, max_folders=max_folders)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_workbooks(
    include_sheets: Annotated[
        bool,
        Field(description="Include worksheet names and dimensions for each workbook."),
    ] = True,
) -> dict[str, Any]:
    """List open Origin workbooks and optionally their worksheets."""
    return bridge.list_workbooks(include_sheets=include_sheets)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_columns(
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Worksheet name or 0-based index (default 0)."),
    ] = 0,
) -> dict[str, Any]:
    """List columns and metadata (short/long name, units, comments, type) for a worksheet."""
    return bridge.list_columns(book=book, sheet=sheet)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def get_column_data(
    col: Annotated[
        str | int,
        Field(description="Column short name or 0-based index (default 0)."),
    ] = 0,
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Worksheet name or 0-based index (default 0)."),
    ] = 0,
    start: Annotated[
        int,
        Field(ge=0, description="0-based starting row index."),
    ] = 0,
    max_points: Annotated[
        int,
        Field(ge=1, le=10000, description="Maximum number of points to return (1 to 10,000)."),
    ] = 1000,
) -> dict[str, Any]:
    """Read a paginated slice of values from an Origin worksheet column."""
    return bridge.get_column_data(
        col=col,
        book=book,
        sheet=sheet,
        start=start,
        max_points=max_points,
    )


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def set_column_data(
    data: Annotated[
        list[Any],
        Field(description="List of numeric or string values to write to the column (max 1,000,000 rows)."),
    ],
    col: Annotated[
        str | int,
        Field(description="Column short name or 0-based index (default 0)."),
    ] = 0,
    book: Annotated[
        str,
        Field(description="Target workbook short name; omit to use active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Target worksheet name or 0-based index (default 0)."),
    ] = 0,
    long_name: Annotated[str, Field(description="Optional column Long Name.")] = "",
    units: Annotated[str, Field(description="Optional column Units.")] = "",
    comments: Annotated[str, Field(description="Optional column Comments.")] = "",
    axis: Annotated[
        str,
        Field(description="Optional column designation (e.g., 'X', 'Y', 'Z', 'E')."),
    ] = "",
    create_if_missing: Annotated[
        bool,
        Field(description="Create the workbook/worksheet if missing (default True)."),
    ] = True,
) -> dict[str, Any]:
    """Write numeric or string data and optional metadata to an Origin worksheet column."""
    return bridge.set_column_data(
        data=data,
        col=col,
        book=book,
        sheet=sheet,
        long_name=long_name,
        units=units,
        comments=comments,
        axis=axis,
        create_if_missing=create_if_missing,
    )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def read_variable(
    name: Annotated[
        str,
        Field(description="LabTalk variable name (e.g., 'pi', '%G', 'myvar$')."),
    ],
    as_string: Annotated[
        bool,
        Field(description="Force reading the variable as a string."),
    ] = False,
) -> dict[str, Any]:
    """Read a LabTalk numeric or string variable from OriginPro."""
    return bridge.read_variable(name=name, as_string=as_string)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_windows(
    window_type: Annotated[
        str,
        Field(description="Filter by type: 'all', 'workbook', 'graph', 'matrix', or 'image'."),
    ] = "all",
    match: Annotated[
        str,
        Field(description="Wildcard pattern matched against window short or long name (default '*')."),
    ] = "*",
) -> dict[str, Any]:
    """List open Origin windows filtered by type and wildcard pattern."""
    return bridge.list_windows(window_type=window_type, match=match)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=False)
def capture_window(
    graph_name: Annotated[
        str,
        Field(description="Graph page short name to export; omit to capture the active graph."),
    ] = "",
    width: Annotated[
        int,
        Field(ge=200, le=4096, description="Exported PNG width in pixels (200 to 4096, default 1200)."),
    ] = 1200,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 45s).",
        ),
    ] = None,
) -> CallToolResult:
    """Capture an OriginPro graph page as a PNG image and return metadata + image content."""
    res = bridge.capture_window(graph_name=graph_name, width=width, timeout=timeout)
    if not res.get("ok"):
        return CallToolResult(
            content=[
                TextContent(
                    type="text",
                    text=json.dumps(res, ensure_ascii=False, separators=(",", ":")),
                )
            ],
            structuredContent=res,
            isError=True,
        )

    b64_png = str(res.pop("image_base64", ""))
    meta = res
    return CallToolResult(
        content=[
            TextContent(
                type="text",
                text=json.dumps(meta, ensure_ascii=False, separators=(",", ":")),
            ),
            ImageContent(type="image", data=b64_png, mimeType="image/png"),
        ],
        structuredContent=meta,
    )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def get_system_information() -> dict[str, Any]:
    """Return OriginPro version, program/user folders, Python version, and host OS details."""
    return bridge.get_system_information()


# ---------------------------------------------------------------------------
# Graphing & Analysis
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def create_graph(
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Worksheet name or 0-based index (default 0)."),
    ] = 0,
    x_col: Annotated[
        str | int,
        Field(description="X column short name or 0-based index (default 0)."),
    ] = 0,
    y_cols: Annotated[
        list[str | int] | None,
        Field(description="List of Y column short names or 0-based indices to plot (default [1])."),
    ] = None,
    plot_type: Annotated[
        str | int,
        Field(description="Plot type: 'l' (line), 's' (scatter), 'y' (linesymbol), 'c' (column), '?' (auto), or Origin int code."),
    ] = "l",
    template: Annotated[
        str,
        Field(description="Optional Origin graph template name (e.g., 'scatter', 'line')."),
    ] = "",
    long_name: Annotated[
        str,
        Field(description="Optional graph page Long Name."),
    ] = "",
    x_title: Annotated[
        str,
        Field(description="Optional X axis title."),
    ] = "",
    y_title: Annotated[
        str,
        Field(description="Optional Y axis title."),
    ] = "",
    apply_default_style: Annotated[
        bool,
        Field(
            description=(
                "Apply publication-quality default styling from user preferences (default True)."
            )
        ),
    ] = True,
    palette: Annotated[
        str,
        Field(
            description=(
                "Color palette mode when apply_default_style is True: 'auto' (sequential_spectra for "
                "multi-curve 'l' plots, categorical_traces otherwise), 'sequential', 'categorical', or 'none'."
            )
        ),
    ] = "auto",
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 45s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Create an OriginPro graph page from worksheet columns, rescale, and optionally apply default styling."""
    return bridge.create_graph(
        book=book,
        sheet=sheet,
        x_col=x_col,
        y_cols=y_cols,
        plot_type=plot_type,
        template=template,
        long_name=long_name,
        x_title=x_title,
        y_title=y_title,
        apply_default_style=apply_default_style,
        palette=palette,
        timeout=timeout,
    )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def inspect_graph(
    graph_name: Annotated[
        str,
        Field(description="Graph page short name to inspect; omit to inspect the active graph."),
    ] = "",
) -> dict[str, Any]:
    """Inspect a graph page's layers, x/y axis limits, scale types, titles, and plotted datasets."""
    return bridge.inspect_graph(graph_name=graph_name)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def linear_fit(
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Worksheet name or 0-based index (default 0)."),
    ] = 0,
    x_col: Annotated[
        str | int,
        Field(description="X column short name or 0-based index (default 0)."),
    ] = 0,
    y_col: Annotated[
        str | int,
        Field(description="Y column short name or 0-based index (default 1)."),
    ] = 1,
    fix_intercept: Annotated[
        float | None,
        Field(description="Optional fixed y-intercept value; omit for unconstrained linear fit."),
    ] = None,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 45s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Run linear regression on worksheet XY columns via originpro.LinearFit and return structured fit statistics."""
    return bridge.linear_fit(
        book=book,
        sheet=sheet,
        x_col=x_col,
        y_col=y_col,
        fix_intercept=fix_intercept,
        timeout=timeout,
    )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def nonlinear_fit(
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active worksheet."),
    ] = "",
    sheet: Annotated[
        str | int,
        Field(description="Worksheet name or 0-based index (default 0)."),
    ] = 0,
    x_col: Annotated[
        str | int,
        Field(description="X column short name or 0-based index (default 0)."),
    ] = 0,
    y_col: Annotated[
        str | int,
        Field(description="Y column short name or 0-based index (default 1)."),
    ] = 1,
    func_name: Annotated[
        str,
        Field(description="OriginPro fitting function name (e.g., 'Gauss', 'Lorentz', 'ExpDec1')."),
    ] = "Gauss",
    params: Annotated[
        dict[str, float] | None,
        Field(description="Optional initial parameter values keyed by parameter name."),
    ] = None,
    fixed_params: Annotated[
        dict[str, float | bool] | None,
        Field(description="Optional parameters to fix (bool or fixed numeric value)."),
    ] = None,
    iterations: Annotated[
        int | None,
        Field(ge=1, le=10000, description="Maximum fitting iterations (default 100)."),
    ] = 100,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 60s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Run nonlinear curve fitting via originpro.NLFit and return sanitized parameters, errors, R², and convergence info."""
    return bridge.nonlinear_fit(
        book=book,
        sheet=sheet,
        x_col=x_col,
        y_col=y_col,
        func_name=func_name,
        params=params,
        fixed_params=fixed_params,
        iterations=iterations,
        timeout=timeout,
    )


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def set_graph_axes(
    graph_name: Annotated[
        str,
        Field(description="Graph page short name; omit to modify the active graph."),
    ] = "",
    layer: Annotated[
        int,
        Field(ge=0, description="0-based graph layer index (default 0)."),
    ] = 0,
    x_from: Annotated[float | None, Field(description="X axis start limit.")] = None,
    x_to: Annotated[float | None, Field(description="X axis end limit.")] = None,
    x_step: Annotated[float | None, Field(description="X axis major tick increment.")] = None,
    y_from: Annotated[float | None, Field(description="Y axis start limit.")] = None,
    y_to: Annotated[float | None, Field(description="Y axis end limit.")] = None,
    y_step: Annotated[float | None, Field(description="Y axis major tick increment.")] = None,
    x_scale: Annotated[
        str | int | None,
        Field(description="X axis scale ('linear', 'log10', 'ln', 'log2', etc. or int code 1-9)."),
    ] = None,
    y_scale: Annotated[
        str | int | None,
        Field(description="Y axis scale ('linear', 'log10', 'ln', 'log2', etc. or int code 1-9)."),
    ] = None,
    x_title: Annotated[str | None, Field(description="X axis title text.")] = None,
    y_title: Annotated[str | None, Field(description="Y axis title text.")] = None,
    rescale: Annotated[
        bool,
        Field(description="Auto-rescale layer before applying explicit limits."),
    ] = False,
) -> dict[str, Any]:
    """Modify axis limits, scale types, and titles on an existing OriginPro graph layer without raw LabTalk."""
    return bridge.set_graph_axes(
        graph_name=graph_name,
        layer=layer,
        x_from=x_from,
        x_to=x_to,
        x_step=x_step,
        y_from=y_from,
        y_to=y_to,
        y_step=y_step,
        x_scale=x_scale,
        y_scale=y_scale,
        x_title=x_title,
        y_title=y_title,
        rescale=rescale,
    )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_matrices(
    include_sheets: Annotated[
        bool,
        Field(description="Include matrix sheets and dimensions (rows, cols, depth) for each MatrixBook."),
    ] = True,
) -> dict[str, Any]:
    """List open MatrixBooks and their matrix sheets and dimensions."""
    return bridge.list_matrices(include_sheets=include_sheets)


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def manage_sheet(
    book: Annotated[
        str,
        Field(description="Workbook short name; omit to use the active workbook."),
    ] = "",
    action: Annotated[
        str,
        Field(description="Action to perform: 'add' or 'rename'."),
    ] = "add",
    sheet_name: Annotated[
        str,
        Field(description="New sheet name for 'add', or source sheet name for 'rename' (omit for active sheet)."),
    ] = "",
    target_name: Annotated[
        str,
        Field(description="New name for the worksheet when action='rename'."),
    ] = "",
) -> dict[str, Any]:
    """Add or rename a worksheet in an OriginPro workbook."""
    return bridge.manage_sheet(
        book=book,
        action=action,
        sheet_name=sheet_name,
        target_name=target_name,
    )


# ---------------------------------------------------------------------------
# Notes
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_notes() -> dict[str, Any]:
    """List Notes windows in the current OriginPro project."""
    return bridge.list_notes()


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def read_note(
    name: Annotated[
        str,
        Field(description="Notes window short name; omit to read the active Notes window."),
    ] = "",
) -> dict[str, Any]:
    """Read text content and syntax mode from an OriginPro Notes window."""
    return bridge.read_note(name=name)


@mcp.tool(annotations=_MUTATING_ANNOTATIONS, structured_output=True)
def write_note(
    text: Annotated[str, Field(description="Text content to write or append to the Notes window.")],
    name: Annotated[
        str,
        Field(description="Notes window short name; creates a new Notes window if omitted or missing."),
    ] = "",
    append: Annotated[
        bool,
        Field(description="Append text to an existing Notes window instead of overwriting."),
    ] = False,
    syntax: Annotated[
        int | None,
        Field(description="Optional Notes syntax mode (e.g., 0=Text, 1=HTML, 2=Markdown)."),
    ] = None,
) -> dict[str, Any]:
    """Create or update an OriginPro Notes window."""
    return bridge.write_note(text=text, name=name, append=append, syntax=syntax)


# ---------------------------------------------------------------------------
# Dialogs & Diagnostics
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def get_origin_state() -> dict[str, Any]:
    """Lock-free snapshot of running OriginPro processes, visible modal dialogs, and worker_busy state."""
    procs = dialogs.list_origin_processes()
    dlgs = dialogs.get_origin_dialogs()
    return {
        "ok": True,
        "running": bool(procs),
        "processes": procs,
        "dialogs": dlgs,
        "dialog_count": len(dlgs),
        "worker_busy": bridge._worker_lock.locked(),
    }


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def get_origin_dialogs(
    include_uia: Annotated[
        bool,
        Field(description="Also inspect dialog text and button names via UI Automation."),
    ] = False,
) -> dict[str, Any]:
    """Lock-free enumeration of visible OriginPro modal/dialog windows."""
    dlgs = dialogs.get_origin_dialogs(include_uia=include_uia)
    return {"ok": True, "count": len(dlgs), "dialogs": dlgs}


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def dismiss_origin_dialogs(
    allow_ok: Annotated[
        bool,
        Field(description="Allow clicking 'OK' in addition to 'Cancel'/'Close' on non-destructive alerts."),
    ] = False,
) -> dict[str, Any]:
    """Safely dismiss visible OriginPro modal dialogs via UIA Cancel/Close (or WM_CLOSE). Never clicks Save/Yes/Delete."""
    return dialogs.dismiss_origin_dialogs(allow_ok=allow_ok)


# ---------------------------------------------------------------------------
# Knowledge
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def search_origin_knowledge(
    query: Annotated[str, Field(description="Search query for bundled OriginPro Markdown guides.")],
    collection: Annotated[
        str | None,
        Field(description="Optional collection filter."),
    ] = None,
    limit: Annotated[
        int,
        Field(ge=1, le=25, description="Maximum number of results to return (1 to 25)."),
    ] = 8,
) -> dict[str, Any]:
    """Search bundled OriginPro Markdown knowledge documents."""
    return knowledge.search_knowledge(query=query, collection=collection, limit=limit)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def read_origin_document(
    document_id: Annotated[str, Field(description="Document ID from search_origin_knowledge or list_origin_guides.")],
    offset: Annotated[int, Field(ge=0, description="Character offset to start reading from.")] = 0,
    max_chars: Annotated[
        int,
        Field(ge=500, le=50000, description="Maximum characters to return (500 to 50,000)."),
    ] = 8000,
) -> dict[str, Any]:
    """Read a character-bounded slice of a bundled OriginPro knowledge document."""
    return knowledge.read_document(document_id=document_id, offset=offset, max_chars=max_chars)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def list_origin_guides(
    collection: Annotated[
        str | None,
        Field(description="Optional collection filter."),
    ] = None,
) -> dict[str, Any]:
    """List available bundled OriginPro knowledge documents."""
    return knowledge.list_documents(collection=collection)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def query_origin_help(
    query: Annotated[str, Field(description="Search query for OriginPro reference manuals (collection='manuals').")],
    limit: Annotated[
        int,
        Field(ge=1, le=25, description="Maximum number of results to return (1 to 25)."),
    ] = 8,
) -> dict[str, Any]:
    """Search OriginPro reference manuals (collection='manuals') in the knowledge base."""
    return knowledge.search_knowledge(query=query, collection="manuals", limit=limit)


# ---------------------------------------------------------------------------
# PowerPoint / OLE Export
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def copy_graph_ole(
    graph_name: Annotated[
        str,
        Field(description="Graph page short name to copy; omit to copy the active graph."),
    ] = "",
    ratio: Annotated[
        int,
        Field(ge=10, le=400, description="OLE copy size factor percentage (10 to 400, default 100)."),
    ] = 100,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 30s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Copy an OriginPro graph page to the Windows clipboard as an editable OLE object."""
    return bridge.copy_graph_ole(graph_name=graph_name, ratio=ratio, timeout=timeout)


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def send_graphs_to_powerpoint(
    graphs: Annotated[
        list[str] | None,
        Field(description="Optional list of graph short names to export (omit for all graphs, capped at 30)."),
    ] = None,
    ppt_path: Annotated[
        str,
        Field(description="Optional .pptx or .ppt path to open/append or save to."),
    ] = "",
    ratio: Annotated[
        int,
        Field(ge=10, le=400, description="OLE copy size factor percentage (10 to 400, default 100)."),
    ] = 100,
    add_titles: Annotated[
        bool,
        Field(description="Add a slide title from each graph's Long Name (or short name)."),
    ] = True,
    append: Annotated[
        bool,
        Field(description="Append slides if ppt_path already exists (default True)."),
    ] = True,
    save: Annotated[
        bool,
        Field(description="Save the presentation to ppt_path when ppt_path is provided (default True)."),
    ] = True,
    visible: Annotated[
        bool,
        Field(description="Show the Microsoft PowerPoint application window (default True)."),
    ] = True,
    timeout: Annotated[
        float | None,
        Field(
            ge=1.0,
            le=600.0,
            description="Optional timeout in seconds (default 120s).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Export OriginPro graphs as editable OLE objects into Microsoft PowerPoint slides."""
    return powerpoint.send_graphs_to_powerpoint(
        graphs=graphs,
        ppt_path=ppt_path,
        ratio=ratio,
        add_titles=add_titles,
        append=append,
        save=save,
        visible=visible,
        timeout=timeout,
    )


# ---------------------------------------------------------------------------
# User Preferences
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def get_user_preferences() -> dict[str, Any]:
    """Return persistent user preferences for figure defaults and publication color palettes."""
    return {
        "ok": True,
        "path": str(preferences.get_preferences_path()),
        "preferences": preferences.get_user_preferences(),
    }


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def set_user_preferences(
    updates: Annotated[
        dict[str, Any] | None,
        Field(description="Partial nested dictionary of preference updates (figure_defaults, color_palettes)."),
    ] = None,
    reset: Annotated[
        bool,
        Field(description="If True, reset to built-in defaults before applying updates."),
    ] = False,
) -> dict[str, Any]:
    """Update and persist user preferences for figure defaults and publication color palettes."""
    try:
        updated = preferences.set_user_preferences(updates=updates, reset=reset)
    except ValueError as exc:
        return {"ok": False, "error": str(exc)}
    return {
        "ok": True,
        "path": str(preferences.get_preferences_path()),
        "preferences": updated,
    }


# ---------------------------------------------------------------------------
# Session Memory
# ---------------------------------------------------------------------------


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def search_session_memory(
    query: Annotated[str, Field(description="Space-separated search terms across tool logs and summaries.")] = "",
    record_type: Annotated[
        str,
        Field(description="Filter by record type: 'all', 'summary', or 'tool_call'."),
    ] = "all",
    limit: Annotated[
        int,
        Field(ge=1, le=50, description="Maximum number of hits to return (1 to 50)."),
    ] = 10,
) -> dict[str, Any]:
    """Search logged MCP tool calls and explicit Markdown session summaries."""
    return sessions.search_session_memory(query=query, record_type=record_type, limit=limit)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS, structured_output=True)
def read_session_memory(
    record_id: Annotated[str, Field(description="32-character lowercase hex record_id.")],
) -> dict[str, Any]:
    """Read a specific session memory record by its 32-character hex record_id."""
    return sessions.read_session_memory(record_id=record_id)


@mcp.tool(annotations=_NON_DESTRUCTIVE_MUTATING_ANNOTATIONS, structured_output=True)
def capture_session(
    title: Annotated[str, Field(description="Short title for the Markdown session summary.")],
    summary: Annotated[str, Field(description="Markdown summary content (max 64,000 bytes).")],
    tags: Annotated[
        list[str] | None,
        Field(description="Optional list of tags for categorization."),
    ] = None,
) -> dict[str, Any]:
    """Write an explicit Markdown session summary stamped with a 32-char hex record_id."""
    return sessions.capture_markdown_session(title=title, summary=summary, tags=tags)


def main() -> None:
    knowledge.start_background_warmup()
    mcp.run()


if __name__ == "__main__":
    main()
