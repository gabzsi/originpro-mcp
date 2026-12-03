#!/usr/bin/env python3
"""Build a validated local OriginPro 2025 knowledge bundle (.local/knowledge/).

Stdlib-only CLI that combines:
1. Project-authored curated guides (``knowledge/curated/*.md`` -> ``collection: "guides"``)
2. Local OriginPro 2025 reference manuals (``collection: "manuals"``):
   - ``originpro`` Python API reference (extracted via ``ast``)
   - OriginPro 2025 X-Function reference catalog (parsed from ``X-Functions/**/*.oxf``)
   - OriginPro 2025 Built-in Fitting Functions catalog (parsed from ``FitFunc/*.fdf``)
   - OriginPro 2025 Graph, Workbook & Matrix Templates catalog (``template.xml`` + template files)
3. Official OriginLab documentation books (downloaded as zip archives from GitHub):
   - Default books: ``labtalk``, ``python``, ``x-function``, ``originc``, ``user-guide``
   - Optional books: ``origin-help``, ``quick-help``, ``tutorials``
   - Converted to clean GFM Markdown via stdlib HTML parser (stripping navigation/toc clutter)

Writes files to a staging directory, computes SHA-256 digests + ``bundle_sha256``,
validates every entry, and atomically swaps the target directory and ``manifest.json``.
"""

from __future__ import annotations

import argparse
import ast
import hashlib
import html
import importlib.util
import io
import json
import os
import re
import shutil
import sys
import tempfile
import time
import urllib.request
import uuid
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path, PurePosixPath
from typing import Any

DEFAULT_BOOKS = ("labtalk", "python", "x-function", "originc", "user-guide")
ALL_BOOKS = (
    "labtalk",
    "python",
    "x-function",
    "originc",
    "user-guide",
    "origin-help",
    "quick-help",
    "tutorials",
)
CORE_TIER_BOOKS = frozenset({"labtalk", "python", "x-function"})
ON_DEMAND_TIER_BOOKS = frozenset(
    {"originc", "user-guide", "origin-help", "quick-help", "tutorials", "templates"}
)

_SLUG_RE = re.compile(r"[^a-z0-9]+")


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _slugify(value: str) -> str:
    slug = _SLUG_RE.sub("_", value.strip().lower()).strip("_")
    return slug or "misc"


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[1]


def _ensure_output_safe(project_root: Path, output: Path) -> Path:
    resolved_root = project_root.resolve()
    target = output.expanduser().resolve()
    curated_dir = (resolved_root / "knowledge").resolve()
    if target == resolved_root or target == curated_dir or target.is_relative_to(curated_dir):
        raise ValueError(f"Refusing to overwrite repository or curated source directory: {target}")
    if target.exists() and (target.is_symlink() or not target.is_dir()):
        raise ValueError(f"Output must be a normal directory, not a file or symlink: {target}")
    return target


def _find_origin_dir(explicit: Path | None = None) -> Path:
    if explicit is not None:
        resolved = explicit.expanduser().resolve()
        if not resolved.is_dir():
            raise FileNotFoundError(f"OriginPro directory not found: {resolved}")
        return resolved

    env_exe = os.environ.get("ORIGIN_PRO_EXE", "").strip()
    if env_exe:
        exe_path = Path(env_exe).expanduser().resolve()
        if exe_path.is_file():
            return exe_path.parent

    for root in (Path(r"C:\Program Files\OriginLab"), Path(r"C:\Program Files (x86)\OriginLab")):
        if not root.is_dir():
            continue
        for child in sorted(root.iterdir(), reverse=True):
            if child.is_dir() and ((child / "X-Functions").is_dir() or (child / "FitFunc").is_dir()):
                return child
    raise FileNotFoundError("Could not locate OriginPro 2025 installation directory.")


def _find_originpro_pkg_dir(explicit: Path | None = None) -> Path:
    if explicit is not None:
        resolved = explicit.expanduser().resolve()
        if not resolved.is_dir():
            raise FileNotFoundError(f"originpro package directory not found: {resolved}")
        return resolved

    spec = importlib.util.find_spec("originpro")
    if spec is not None and spec.submodule_search_locations:
        for loc in spec.submodule_search_locations:
            p = Path(loc).resolve()
            if p.is_dir():
                return p

    for base in (Path(sys.prefix), Path(sys.base_prefix)):
        candidate = base / "Lib" / "site-packages" / "originpro"
        if candidate.is_dir():
            return candidate
    raise FileNotFoundError("Could not locate installed originpro Python package.")


def _write_stage_doc(
    stage: Path,
    rel_posix: str,
    content: str,
    *,
    document_id: str,
    title: str,
    collection: str,
    tags: list[str],
    summary: str,
    knowledge_tier: str,
    knowledge_category: str,
    source_path: str,
    source_url: str = "",
) -> dict[str, Any]:
    rel = PurePosixPath(rel_posix)
    if rel.is_absolute() or "\\" in rel_posix or any(p in {"", ".", ".."} for p in rel.parts):
        raise ValueError(f"Unsafe relative bundle path: {rel_posix}")
    target = stage / Path(*rel.parts)
    target.parent.mkdir(parents=True, exist_ok=True)
    raw = content.encode("utf-8")
    target.write_bytes(raw)
    digest = _sha256_bytes(raw)
    return {
        "id": document_id,
        "document_id": document_id,
        "title": title,
        "collection": collection,
        "knowledge_tier": knowledge_tier,
        "knowledge_category": knowledge_category,
        "path": rel_posix,
        "tags": tags,
        "summary": summary,
        "sha256": digest,
        "bundle_sha256": digest.upper(),
        "bundle_bytes": len(raw),
        "source_path": source_path,
        "source_url": source_url,
    }


# ---------------------------------------------------------------------------
# 1. Curated guides
# ---------------------------------------------------------------------------

def _collect_curated_guides(project_root: Path, stage: Path) -> list[dict[str, Any]]:
    curated_manifest_path = project_root / "knowledge" / "manifest.json"
    if not curated_manifest_path.is_file():
        raise FileNotFoundError(f"Curated manifest not found: {curated_manifest_path}")
    curated_manifest = json.loads(curated_manifest_path.read_text(encoding="utf-8"))
    records: list[dict[str, Any]] = []
    for entry in curated_manifest.get("documents", []):
        if not isinstance(entry, dict):
            continue
        rel_path = str(entry.get("path", ""))
        src = (project_root / "knowledge" / rel_path).resolve()
        if not src.is_file():
            raise FileNotFoundError(f"Curated guide missing: {src}")
        text = src.read_text(encoding="utf-8")
        doc_id = str(entry.get("document_id") or entry.get("id") or src.stem)
        records.append(
            _write_stage_doc(
                stage,
                rel_path,
                text,
                document_id=doc_id,
                title=str(entry.get("title") or doc_id),
                collection="guides",
                tags=list(entry.get("tags", [])),
                summary=str(entry.get("summary", "")),
                knowledge_tier="core-reference",
                knowledge_category="project-guide",
                source_path=f"knowledge/{rel_path}",
                source_url=f"knowledge/{rel_path}",
            )
        )
    return records


# ---------------------------------------------------------------------------
# 2. originpro Python API reference (AST extraction)
# ---------------------------------------------------------------------------

def _format_arg(arg: ast.arg, default: ast.expr | None = None) -> str:
    out = arg.arg
    if arg.annotation is not None:
        out += f": {ast.unparse(arg.annotation)}"
    if default is not None:
        out += f" = {ast.unparse(default)}"
    return out


def _format_signature(fn: ast.FunctionDef | ast.AsyncFunctionDef) -> str:
    args = fn.args
    parts: list[str] = []

    pos_all = list(args.posonlyargs) + list(args.args)
    defaults = [None] * (len(pos_all) - len(args.defaults)) + list(args.defaults)
    for idx, (arg, default) in enumerate(zip(pos_all, defaults)):
        parts.append(_format_arg(arg, default))
        if args.posonlyargs and idx == len(args.posonlyargs) - 1:
            parts.append("/")

    if args.vararg is not None:
        parts.append("*" + _format_arg(args.vararg))
    elif args.kwonlyargs:
        parts.append("*")

    for arg, default in zip(args.kwonlyargs, args.kw_defaults):
        parts.append(_format_arg(arg, default))

    if args.kwarg is not None:
        parts.append("**" + _format_arg(args.kwarg))

    ret = f" -> {ast.unparse(fn.returns)}" if fn.returns is not None else ""
    return f"({', '.join(parts)}){ret}"


def _clean_docstring(doc: str | None) -> str:
    if not doc:
        return ""
    return "\n".join(line.rstrip() for line in doc.strip().splitlines())


def _generate_python_api_manuals(pkg_dir: Path, stage: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    py_files = sorted(p for p in pkg_dir.glob("*.py") if p.name != "__init__.py")
    for py_path in py_files:
        source = py_path.read_text(encoding="utf-8", errors="replace")
        tree = ast.parse(source, filename=str(py_path))
        mod_name = py_path.stem
        mod_doc = _clean_docstring(ast.get_docstring(tree))

        classes = [
            node
            for node in tree.body
            if isinstance(node, ast.ClassDef) and not node.name.startswith("_")
        ]
        funcs = [
            node
            for node in tree.body
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
            and not node.name.startswith("_")
        ]
        if not classes and not funcs:
            continue

        lines: list[str] = [
            f"# originpro.{mod_name} Python API Reference",
            "",
            f"Source: `{py_path}`",
            "",
        ]
        if mod_doc:
            lines.extend([mod_doc, ""])

        tags = ["python", "originpro", mod_name]

        for cls in classes:
            bases = ", ".join(ast.unparse(b) for b in cls.bases)
            header = f"## class `{cls.name}`" + (f"({bases})" if bases else "")
            lines.extend([header, ""])
            tags.append(cls.name.lower())
            cls_doc = _clean_docstring(ast.get_docstring(cls))
            if cls_doc:
                lines.extend([cls_doc, ""])

            methods = [
                n
                for n in cls.body
                if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))
                and (not n.name.startswith("_") or n.name in {"__init__", "__getitem__", "__setitem__", "__len__"})
            ]
            for method in methods:
                decs = [ast.unparse(d) for d in method.decorator_list]
                dec_prefix = " ".join(f"`@{d}`" for d in decs) + " " if decs else ""
                sig = _format_signature(method)
                lines.append(f"### `{cls.name}.{method.name}{sig}`")
                if dec_prefix:
                    lines.append(f"Decorators: {dec_prefix.strip()}")
                lines.append("")
                mdoc = _clean_docstring(ast.get_docstring(method))
                if mdoc:
                    lines.extend([mdoc, ""])

        if funcs:
            lines.extend(["## Module Functions", ""])
            for fn in funcs:
                sig = _format_signature(fn)
                lines.extend([f"### `originpro.{mod_name}.{fn.name}{sig}`", ""])
                tags.append(fn.name.lower())
                fdoc = _clean_docstring(ast.get_docstring(fn))
                if fdoc:
                    lines.extend([fdoc, ""])

        summary = (
            f"Python API reference for originpro.{mod_name}: "
            f"{len(classes)} classes, {len(funcs)} module functions."
        )
        records.append(
            _write_stage_doc(
                stage,
                f"manuals/python_api/{mod_name}.md",
                "\n".join(lines).rstrip() + "\n",
                document_id=f"manual_python_api_{mod_name}",
                title=f"originpro.{mod_name} Python API Reference",
                collection="manuals",
                tags=sorted(set(tags))[:20],
                summary=summary,
                knowledge_tier="core-reference",
                knowledge_category="python-api",
                source_path=str(py_path),
                source_url=f"originpro/{mod_name}.py",
            )
        )
    return records


# ---------------------------------------------------------------------------
# 3. X-Functions catalog (.oxf XML)
# ---------------------------------------------------------------------------

_CORE_XF_CATEGORIES = frozenset(
    {
        "fitting",
        "import and export",
        "data manipulation",
        "graph manipulation",
        "signal processing",
        "statistics",
        "mathematics",
        "peak analysis",
        "spectroscopy",
    }
)


def _xml_text(root: ET.Element, tag: str) -> str:
    el = root.find(tag)
    if el is None or el.text is None:
        return ""
    return " ".join(el.text.split())


def _parse_oxf(oxf_path: Path, xf_root: Path) -> dict[str, Any] | None:
    try:
        tree = ET.parse(oxf_path)
    except ET.ParseError:
        return None
    root = tree.getroot()
    name = _xml_text(root, "XFname") or oxf_path.stem
    desc = _xml_text(root, "xFdescription")
    rel_parts = oxf_path.relative_to(xf_root).parts
    folder_cat = rel_parts[0] if len(rel_parts) > 1 else "General"
    category = _xml_text(root, "category") or folder_cat
    subcategory = _xml_text(root, "subcategory")
    related = _xml_text(root, "relatedXF")

    syntax_el = root.find("syntax")
    syntax = syntax_el.text.strip() if syntax_el is not None and syntax_el.text else ""

    helpe = root.find("helpe")
    help_info = _xml_text(helpe, "info") if helpe is not None else ""
    help_summary = _xml_text(helpe, "summary") if helpe is not None else ""

    params: list[dict[str, str]] = []
    vars_el = root.find("vars")
    if vars_el is not None:
        for var in vars_el:
            vname = _xml_text(var, "name")
            if not vname:
                continue
            vtype = _xml_text(var, "type")
            vio_raw = _xml_text(var, "io").rstrip(".")
            vio = {"0": "in", "1": "out", "2": "in/out"}.get(vio_raw, vio_raw)
            vdefault = _xml_text(var, "valdata")
            vdesc = _xml_text(var, "description")
            params.append(
                {
                    "name": vname,
                    "type": vtype,
                    "io": vio,
                    "default": vdefault,
                    "description": vdesc,
                }
            )

    return {
        "name": name,
        "description": desc,
        "category": category,
        "subcategory": subcategory,
        "syntax": syntax,
        "help_info": help_info,
        "help_summary": help_summary,
        "related": related,
        "params": params,
        "rel_path": oxf_path.relative_to(xf_root).as_posix(),
    }


def _generate_xfunction_manuals(origin_dir: Path, stage: Path) -> list[dict[str, Any]]:
    xf_root = origin_dir / "X-Functions"
    if not xf_root.is_dir():
        return []

    by_category: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for oxf_path in sorted(xf_root.rglob("*.oxf")):
        parsed = _parse_oxf(oxf_path, xf_root)
        if parsed is not None:
            by_category[parsed["category"]].append(parsed)

    records: list[dict[str, Any]] = []
    used_ids: set[str] = set()
    for category, items in sorted(by_category.items(), key=lambda kv: kv[0].lower()):
        items.sort(key=lambda d: d["name"].lower())
        slug = _slugify(category)
        doc_id = f"manual_xfunctions_{slug}"
        if doc_id in used_ids:
            doc_id = f"{doc_id}_{len(used_ids)}"
        used_ids.add(doc_id)

        lines: list[str] = [
            f"# OriginPro 2025 X-Functions: {category}",
            "",
            f"Total X-Functions in this category: {len(items)}",
            "",
        ]
        tags = ["xfunction", "labtalk", slug]
        for item in items:
            tags.append(item["name"].lower())
            lines.append(f"## `{item['name']}`")
            lines.append("")
            if item["description"]:
                lines.append(f"**Description:** {item['description']}")
            if item["subcategory"]:
                lines.append(f"**Subcategory:** {item['subcategory']}")
            lines.append(f"**Definition:** `{item['rel_path']}`")
            if item["help_info"] and item["help_info"] != item["description"]:
                lines.append(f"**Info:** {item['help_info']}")
            if item["help_summary"]:
                lines.append(f"**Summary:** {item['help_summary']}")
            if item["syntax"]:
                lines.extend(["", "**Syntax:**", "```labtalk", item["syntax"], "```"])
            if item["params"]:
                lines.extend(
                    [
                        "",
                        "| Parameter | Type | I/O | Default | Description |",
                        "| --- | --- | --- | --- | --- |",
                    ]
                )
                for p in item["params"]:
                    p_desc = p["description"].replace("|", "\\|")
                    p_def = p["default"].replace("|", "\\|")
                    lines.append(
                        f"| `{p['name']}` | `{p['type']}` | {p['io']} | `{p_def}` | {p_desc} |"
                    )
            if item["related"]:
                lines.append(f"\n**Related X-Functions:** {item['related']}")
            lines.append("")

        records.append(
            _write_stage_doc(
                stage,
                f"manuals/xfunctions/{slug}.md",
                "\n".join(lines).rstrip() + "\n",
                document_id=doc_id,
                title=f"OriginPro 2025 X-Functions: {category}",
                collection="manuals",
                tags=sorted(set(tags))[:30],
                summary=f"Reference catalog of {len(items)} OriginPro 2025 X-Functions in '{category}'.",
                knowledge_tier="core-reference",
                knowledge_category="xfunctions",
                source_path=str(xf_root),
                source_url=f"OriginPro2025/X-Functions/{slug}",
            )
        )
    return records


# ---------------------------------------------------------------------------
# 4. Built-in Fitting Functions catalog (.fdf)
# ---------------------------------------------------------------------------

def _parse_fdf(fdf_path: Path) -> dict[str, Any]:
    text = fdf_path.read_text(encoding="utf-8", errors="replace")
    sections: dict[str, list[str]] = defaultdict(list)
    current = ""
    for line in text.splitlines():
        stripped = line.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            current = stripped[1:-1].strip()
            continue
        sections[current].append(line)

    def kv(sec_name: str) -> dict[str, str]:
        out: dict[str, str] = {}
        for ln in sections.get(sec_name, []):
            if "=" not in ln:
                continue
            k, v = ln.split("=", 1)
            if sec_name in {"General Information", "Fitting Parameters"} and ";" in v:
                v = v.split(";", 1)[0]
            out[k.strip()] = v.strip()
        return out

    gen = kv("General Information")
    fp = kv("Fitting Parameters")
    formula_lines = [ln.strip() for ln in sections.get("Formula", []) if ln.strip()]
    indep = [ln.strip() for ln in sections.get("Independent Variables", []) if ln.strip()]
    dep = [ln.strip() for ln in sections.get("Dependent Variables", []) if ln.strip()]
    consts = [ln.strip() for ln in sections.get("Constants", []) if ln.strip()]

    return {
        "file": fdf_path.name,
        "name": gen.get("Function Name") or fdf_path.stem,
        "description": gen.get("Brief Description", ""),
        "type": gen.get("Function Type", ""),
        "form": gen.get("Function Form", ""),
        "num_params": gen.get("Number Of Parameters", ""),
        "param_names": fp.get("Names", ""),
        "param_meanings": fp.get("Meanings", ""),
        "lower_bounds": fp.get("Lower bounds", ""),
        "upper_bounds": fp.get("Upper bounds", ""),
        "independent_vars": ", ".join(indep),
        "dependent_vars": ", ".join(dep),
        "constants": ", ".join(consts),
        "formula": "\n".join(formula_lines),
    }


def _generate_fitfunc_manuals(origin_dir: Path, stage: Path) -> list[dict[str, Any]]:
    fdf_root = origin_dir / "FitFunc"
    if not fdf_root.is_dir():
        return []

    items = [_parse_fdf(p) for p in sorted(fdf_root.rglob("*.fdf"))]
    if not items:
        return []

    items.sort(key=lambda d: d["name"].lower())
    buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for item in items:
        ch = item["name"][0].upper() if item["name"] else "A"
        if ch <= "D":
            key = ("a_d", "A - D")
        elif ch <= "H":
            key = ("e_h", "E - H")
        elif ch <= "M":
            key = ("i_m", "I - M")
        elif ch <= "R":
            key = ("n_r", "N - R")
        else:
            key = ("s_z", "S - Z")
        buckets[f"{key[0]}|{key[1]}"].append(item)

    records: list[dict[str, Any]] = []
    for bucket_key, group in sorted(buckets.items()):
        slug, label = bucket_key.split("|", 1)
        lines: list[str] = [
            f"# OriginPro 2025 Built-in Fitting Functions ({label})",
            "",
            f"Total fitting functions in this section: {len(group)}",
            "",
        ]
        tags = ["fitfunc", "fitting", "nlfit", "fdf"]
        for item in group:
            tags.append(item["name"].lower())
            lines.append(f"## `{item['name']}` (`{item['file']}`)")
            lines.append("")
            if item["description"]:
                lines.append(f"**Description:** {item['description']}")
            meta_parts = [
                p
                for p in (
                    f"Type: {item['type']}" if item["type"] else "",
                    f"Form: {item['form']}" if item["form"] else "",
                    f"Parameters: {item['num_params']}" if item["num_params"] else "",
                )
                if p
            ]
            if meta_parts:
                lines.append(" | ".join(meta_parts))
            if item["param_names"]:
                lines.append(f"**Parameter Names:** `{item['param_names']}`")
            if item["param_meanings"]:
                lines.append(f"**Parameter Meanings:** {item['param_meanings']}")
            if item["independent_vars"]:
                lines.append(f"**Independent Variables:** `{item['independent_vars']}`")
            if item["dependent_vars"]:
                lines.append(f"**Dependent Variables:** `{item['dependent_vars']}`")
            if item["constants"]:
                lines.append(f"**Constants:** `{item['constants']}`")
            if item["formula"]:
                lines.extend(["", "**Formula:**", "```", item["formula"], "```"])
            lines.append("")

        records.append(
            _write_stage_doc(
                stage,
                f"manuals/fitfunc/fitfunc_{slug}.md",
                "\n".join(lines).rstrip() + "\n",
                document_id=f"manual_fitfunc_{slug}",
                title=f"OriginPro 2025 Built-in Fitting Functions ({label})",
                collection="manuals",
                tags=sorted(set(tags))[:30],
                summary=f"Catalog of {len(group)} OriginPro 2025 built-in fitting functions ({label}) with formulas and parameters.",
                knowledge_tier="core-reference",
                knowledge_category="fitting-functions",
                source_path=str(fdf_root),
                source_url=f"OriginPro2025/FitFunc/{slug}",
            )
        )
    return records


# ---------------------------------------------------------------------------
# 5. Graph & Book Templates catalog
# ---------------------------------------------------------------------------

def _generate_template_manuals(origin_dir: Path, stage: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []

    categorized: dict[str, list[str]] = defaultdict(list)
    seen_in_xml: set[str] = set()
    txml = origin_dir / "template.xml"
    if txml.is_file():
        try:
            root = ET.parse(txml).getroot()
            for cat in root.iter():
                if cat.tag.startswith("Category"):
                    label = cat.attrib.get("Label", "Other")
                    for tpl in cat:
                        tname = tpl.attrib.get("Name", "")
                        if tname:
                            categorized[label].append(tname)
                            seen_in_xml.add(tname.lower())
        except ET.ParseError:
            pass

    all_graph_files = sorted(
        [p.name for p in origin_dir.glob("*.otp")] + [p.name for p in origin_dir.glob("*.otpu")],
        key=str.lower,
    )
    uncategorized = [name for name in all_graph_files if name.lower() not in seen_in_xml]
    if uncategorized:
        categorized["Additional Graph Templates (*.otp / *.otpu)"] = uncategorized

    if categorized:
        lines: list[str] = [
            "# OriginPro 2025 Graph Templates Catalog",
            "",
            f"Total graph template files on disk: {len(all_graph_files)}",
            "",
        ]
        for cat_label, tnames in categorized.items():
            lines.append(f"## {cat_label}")
            lines.append("")
            for tname in tnames:
                lines.append(f"- `{tname}`")
            lines.append("")

        records.append(
            _write_stage_doc(
                stage,
                "manuals/templates/graph_templates.md",
                "\n".join(lines).rstrip() + "\n",
                document_id="manual_templates_graph",
                title="OriginPro 2025 Graph Templates Catalog",
                collection="manuals",
                tags=["templates", "graph", "otp", "otpu", "plot"],
                summary=f"Categorized catalog of {len(all_graph_files)} OriginPro 2025 graph templates (.otp/.otpu).",
                knowledge_tier="on-demand",
                knowledge_category="templates",
                source_path=str(origin_dir),
                source_url="OriginPro2025/Templates/Graph",
            )
        )

    otw = sorted([p.name for p in origin_dir.glob("*.otw")] + [p.name for p in origin_dir.glob("*.otwu")], key=str.lower)
    otm = sorted([p.name for p in origin_dir.glob("*.otm")] + [p.name for p in origin_dir.glob("*.otmu")], key=str.lower)
    tpl_dir = origin_dir / "Templates"
    ogw = sorted([p.relative_to(tpl_dir).as_posix() for p in tpl_dir.rglob("*.ogw")], key=str.lower) if tpl_dir.is_dir() else []

    if otw or otm or ogw:
        lines = [
            "# OriginPro 2025 Workbook & Matrix Templates Catalog",
            "",
            f"Workbook templates: {len(otw)} | Matrix templates: {len(otm)} | Analysis workbook files (.ogw): {len(ogw)}",
            "",
        ]
        if otw:
            lines.extend(["## Workbook Templates (*.otw / *.otwu)", ""])
            lines.extend(f"- `{name}`" for name in otw)
            lines.append("")
        if otm:
            lines.extend(["## Matrix Templates (*.otm / *.otmu)", ""])
            lines.extend(f"- `{name}`" for name in otm)
            lines.append("")
        if ogw:
            lines.extend(["## Analysis Workbook Templates (Templates/*.ogw)", ""])
            lines.extend(f"- `{name}`" for name in ogw)
            lines.append("")

        records.append(
            _write_stage_doc(
                stage,
                "manuals/templates/workbook_matrix_templates.md",
                "\n".join(lines).rstrip() + "\n",
                document_id="manual_templates_workbook_matrix",
                title="OriginPro 2025 Workbook & Matrix Templates Catalog",
                collection="manuals",
                tags=["templates", "workbook", "matrix", "otw", "otm", "ogw"],
                summary=f"Catalog of {len(otw)} workbook, {len(otm)} matrix, and {len(ogw)} analysis templates.",
                knowledge_tier="on-demand",
                knowledge_category="templates",
                source_path=str(origin_dir),
                source_url="OriginPro2025/Templates/WorkbookMatrix",
            )
        )

    return records


# ---------------------------------------------------------------------------
# 6. Official OriginLab Documentation Books (HTML -> GFM Markdown)
# ---------------------------------------------------------------------------

class MediaWikiToMarkdown(HTMLParser):
    """Stdlib-only HTML-to-Markdown parser for MediaWiki static HTML exports."""

    def __init__(self) -> None:
        super().__init__()
        self.output: list[str] = []
        self.title: str = ""
        self._ignore_depth: int = 0
        self._tag_stack: list[str] = []
        self._in_pre: bool = False
        self._pre_lang: str = ""
        self._pre_buffer: list[str] = []
        self._in_table: bool = False
        self._table_rows: list[list[tuple[str, bool]]] = []
        self._current_row: list[tuple[str, bool]] = []
        self._current_cell: list[str] = []
        self._is_header_cell: bool = False
        self._in_link: bool = False
        self._link_href: str = ""
        self._link_text: list[str] = []
        self._h1_text: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attr_dict = {k.lower(): v or "" for k, v in attrs}
        t = tag.lower()

        tag_id = attr_dict.get("id", "").lower()
        tag_cls = attr_dict.get("class", "").lower()
        tag_style = attr_dict.get("style", "").replace(" ", "").lower()

        # Clutter to strip: head/title metadata, TOC, edit sections, doc nav tree, scripts, styles, hidden elements
        if (
            self._ignore_depth > 0
            or t in {"head", "script", "style", "noscript"}
            or tag_id in {"toc", "doc-nav-data"}
            or "mw-editsection" in tag_cls
            or "urlname" in tag_cls
            or "oindex" in tag_cls
            or "display:none" in tag_style
        ):
            self._ignore_depth += 1
            return

        self._tag_stack.append(t)

        if self._in_table:
            if t == "tr":
                self._current_row = []
            elif t in {"td", "th"}:
                self._current_cell = []
                self._is_header_cell = (t == "th")
            elif t == "a":
                href = attr_dict.get("href", "").strip()
                if href:
                    self._in_link = True
                    self._link_href = href
                    self._link_text = []
            return

        if t == "h1":
            self._h1_text = []
            self.output.append("\n\n# ")
        elif t in {"h2", "h3", "h4", "h5", "h6"}:
            level = int(t[1])
            self.output.append(f"\n\n{'#' * level} ")
        elif t == "p":
            self.output.append("\n\n")
        elif t == "br":
            self.output.append("\n")
        elif t == "pre":
            self._in_pre = True
            self._pre_buffer = []
            cls = tag_cls
            if "lt" in cls or "labtalk" in cls:
                self._pre_lang = "labtalk"
            elif "python" in cls or "py" in cls:
                self._pre_lang = "python"
            elif "c" in cls or "oc" in cls or "cpp" in cls:
                self._pre_lang = "c"
            else:
                self._pre_lang = ""
        elif t == "code" and not self._in_pre:
            self.output.append("`")
        elif t in {"b", "strong"}:
            self.output.append("**")
        elif t in {"i", "em"}:
            self.output.append("*")
        elif t == "li":
            depth = sum(1 for tag_name in self._tag_stack if tag_name in {"ul", "ol"})
            indent = "  " * max(0, depth - 1)
            self.output.append(f"\n{indent}- ")
        elif t == "dd":
            self.output.append("\n> ")
        elif t == "table":
            self._in_table = True
            self._table_rows = []
        elif t == "a":
            href = attr_dict.get("href", "").strip()
            if href and not self._in_pre:
                self._in_link = True
                self._link_href = href
                self._link_text = []

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if self._ignore_depth > 0:
            self._ignore_depth -= 1
            return

        if self._tag_stack and self._tag_stack[-1] == t:
            self._tag_stack.pop()

        if self._in_table:
            if t in {"td", "th"}:
                text = " ".join("".join(self._current_cell).split())
                self._current_row.append((text, self._is_header_cell))
                self._current_cell = []
            elif t == "tr":
                if self._current_row:
                    self._table_rows.append(self._current_row)
                    self._current_row = []
            elif t == "table":
                self._in_table = False
                if self._table_rows:
                    num_cols = max(len(r) for r in self._table_rows)
                    if num_cols > 0:
                        lines: list[str] = []
                        for i, r in enumerate(self._table_rows):
                            cells = [c[0].replace("|", "\\|") for c in r]
                            while len(cells) < num_cols:
                                cells.append("")
                            lines.append("| " + " | ".join(cells) + " |")
                            if i == 0:
                                lines.append("| " + " | ".join(["---"] * num_cols) + " |")
                        self.output.append("\n\n" + "\n".join(lines) + "\n\n")
                self._table_rows = []
            elif t == "a" and self._in_link:
                text = " ".join("".join(self._link_text).split())
                self._in_link = False
                if text:
                    self._current_cell.append(f"[{text}]({self._link_href})")
                self._link_href = ""
                self._link_text = []
            return

        if t == "h1":
            if not self.title and self._h1_text:
                self.title = " ".join("".join(self._h1_text).split())
            self.output.append("\n\n")
        elif t in {"h2", "h3", "h4", "h5", "h6"}:
            self.output.append("\n\n")
        elif t == "p":
            self.output.append("\n\n")
        elif t == "pre":
            self._in_pre = False
            pre_text = "".join(self._pre_buffer).strip("\r\n")
            self.output.append(f"\n\n```{self._pre_lang}\n{pre_text}\n```\n\n")
            self._pre_buffer = []
        elif t == "code" and not self._in_pre:
            self.output.append("`")
        elif t in {"b", "strong"}:
            self.output.append("**")
        elif t in {"i", "em"}:
            self.output.append("*")
        elif t == "a":
            if self._in_link:
                text = " ".join("".join(self._link_text).split())
                self._in_link = False
                if text:
                    self.output.append(f"[{text}]({self._link_href})")
                self._link_href = ""
                self._link_text = []

    def handle_data(self, data: str) -> None:
        if self._ignore_depth > 0:
            return
        if "h1" in self._tag_stack:
            self._h1_text.append(data)
        if self._in_pre:
            self._pre_buffer.append(data)
            return
        if self._in_link:
            self._link_text.append(data)
            return
        if self._in_table and self._current_cell is not None:
            self._current_cell.append(data)
            return
        if not data.strip() and self.output and self.output[-1].endswith(("\n", "- ")):
            return
        self.output.append(data)

    def handle_entityref(self, name: str) -> None:
        char = html.unescape(f"&{name};")
        self.handle_data(char)

    def handle_charref(self, name: str) -> None:
        char = html.unescape(f"&#{name};")
        self.handle_data(char)

    def get_markdown(self) -> str:
        raw = "".join(self.output)
        raw = re.sub(r"[ \t]+\n", "\n", raw)
        clean = re.sub(r"\n{3,}", "\n\n", raw)
        return clean.strip() + "\n"


def _clean_title(raw_title: str, fallback: str) -> str:
    title = raw_title.strip()
    if not title:
        title = fallback.replace("_", " ")
    cleaned = re.sub(r"^[\d\.]+\s+", "", title).strip()
    return cleaned or title


def _extract_summary(md_text: str, max_chars: int = 240) -> str:
    for block in md_text.split("\n\n"):
        block = block.strip()
        if not block:
            continue
        if block.startswith("#") or block.startswith("|") or block.startswith("```"):
            continue
        lines = " ".join(block.split())
        if len(lines) > max_chars:
            return lines[:max_chars].rstrip() + "..."
        return lines
    return ""


def _extract_tags(book: str, rel_path: PurePosixPath, title: str) -> list[str]:
    tags: set[str] = {book}
    for part in rel_path.parts[:-1]:
        slug = _slugify(part)
        if slug and slug != "en":
            tags.add(slug)
    for word in re.findall(r"[A-Za-z0-9_]{3,}", title):
        tags.add(word.lower())
    return sorted(tags)[:30]


def _fetch_or_cache_book_zip(
    book: str,
    cache_dir: Path,
    *,
    offline_only: bool = False,
) -> Path | None:
    cache_dir.mkdir(parents=True, exist_ok=True)
    zip_path = cache_dir / f"{book}.zip"
    if zip_path.is_file() and zip_path.stat().st_size > 1024:
        try:
            with zipfile.ZipFile(zip_path) as z:
                if any(n.endswith(".html") for n in z.namelist()[:50]):
                    return zip_path
        except Exception:
            zip_path.unlink(missing_ok=True)

    if offline_only:
        return None

    url = f"https://github.com/originlab/{book}/archive/refs/heads/main.zip"
    print(f"Downloading {book} documentation from {url}...")
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "originpro-mcp/0.1.0 (knowledge-updater)"},
    )
    with urllib.request.urlopen(req, timeout=180) as resp:
        data = resp.read()

    tmp_path = zip_path.with_suffix(".tmp")
    tmp_path.write_bytes(data)
    tmp_path.replace(zip_path)
    print(f"Saved {book}.zip ({len(data) / 1024 / 1024:.2f} MB)")
    return zip_path


def _generate_online_book_manuals(
    book: str,
    zip_path: Path,
    stage: Path,
    used_ids: set[str],
) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    knowledge_tier = "core-reference" if book in CORE_TIER_BOOKS else "on-demand"

    with zipfile.ZipFile(zip_path) as z:
        html_entries = [
            n
            for n in z.namelist()
            if "/en/" in n and n.endswith(".html") and not n.endswith("layout.html")
        ]
        html_entries.sort()

        for entry in html_entries:
            rel_after_en = entry.split("/en/", 1)[1]
            if not rel_after_en or rel_after_en.startswith("/"):
                continue

            raw_bytes = z.read(entry)
            parser = MediaWikiToMarkdown()
            parser.feed(raw_bytes.decode("utf-8", errors="replace"))
            md_content = parser.get_markdown()
            if len(md_content.strip()) < 15:
                continue

            fallback_name = PurePosixPath(rel_after_en).stem
            title = _clean_title(parser.title, fallback_name)
            summary = _extract_summary(md_content) or f"Official OriginLab documentation for {title}."
            tags = _extract_tags(book, PurePosixPath(rel_after_en), title)

            subpath_no_ext = str(PurePosixPath(rel_after_en).with_suffix(""))
            raw_id = f"manual_{_slugify(book)}_{_slugify(subpath_no_ext)}"
            doc_id = raw_id
            counter = 1
            while doc_id in used_ids:
                doc_id = f"{raw_id}_{counter}"
                counter += 1
            used_ids.add(doc_id)

            rel_posix = f"manuals/{book}/{subpath_no_ext}.md"
            source_url = f"https://docs.originlab.com/{book}/en/{rel_after_en}"
            source_path = f"github:originlab/{book}/en/{rel_after_en}"

            records.append(
                _write_stage_doc(
                    stage,
                    rel_posix,
                    md_content,
                    document_id=doc_id,
                    title=title,
                    collection="manuals",
                    tags=tags,
                    summary=summary,
                    knowledge_tier=knowledge_tier,
                    knowledge_category=book,
                    source_path=source_path,
                    source_url=source_url,
                )
            )

    return records


# ---------------------------------------------------------------------------
# Bundle validation & atomic swap
# ---------------------------------------------------------------------------

def _validate_bundle(stage: Path, manifest: dict[str, Any]) -> None:
    documents = manifest.get("documents")
    if not isinstance(documents, list) or not documents:
        raise ValueError("Generated manifest has no documents")
    seen_ids: set[str] = set()
    for doc in documents:
        doc_id = doc.get("document_id")
        if not isinstance(doc_id, str) or not doc_id:
            raise ValueError("Manifest document missing document_id")
        if doc_id in seen_ids:
            raise ValueError(f"Duplicate document_id: {doc_id}")
        seen_ids.add(doc_id)
        rel = PurePosixPath(doc["path"])
        target = (stage / Path(*rel.parts)).resolve()
        target.relative_to(stage.resolve())
        if not target.is_file():
            raise ValueError(f"Missing staged document file: {doc['path']}")
        actual_sha = _sha256_bytes(target.read_bytes())
        if actual_sha != str(doc.get("sha256", "")).lower():
            raise ValueError(f"SHA-256 mismatch for {doc_id}")


def resolve_books(books_spec: list[str] | str | None, offline_only: bool) -> list[str]:
    if offline_only or books_spec is None:
        return []
    if isinstance(books_spec, list):
        raw_list = books_spec
    else:
        raw_list = [b.strip() for b in books_spec.split(",") if b.strip()]

    selected: list[str] = []
    for item in raw_list:
        low = item.lower()
        if low == "default":
            for b in DEFAULT_BOOKS:
                if b not in selected:
                    selected.append(b)
        elif low == "all":
            for b in ALL_BOOKS:
                if b not in selected:
                    selected.append(b)
        elif low == "none":
            return []
        elif low in ALL_BOOKS:
            if low not in selected:
                selected.append(low)
        else:
            raise ValueError(f"Unknown book: '{item}'. Available books: {', '.join(ALL_BOOKS)}")
    return selected


def build_bundle(
    output: Path,
    *,
    origin_dir: Path | None = None,
    python_pkg_dir: Path | None = None,
    books: list[str] | str | None = None,
    offline_only: bool = False,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    project_root = _repo_root()
    target = _ensure_output_safe(project_root, output)
    resolved_origin = _find_origin_dir(origin_dir)
    resolved_pkg = _find_originpro_pkg_dir(python_pkg_dir)
    target_cache = (cache_dir or (project_root / ".local" / "cache" / "originlab_zips")).resolve()

    selected_books = resolve_books(books, offline_only)

    target.parent.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix=f".{target.name}.stage-", dir=target.parent))
    try:
        guides = _collect_curated_guides(project_root, stage)
        py_manuals = _generate_python_api_manuals(resolved_pkg, stage)
        xf_manuals = _generate_xfunction_manuals(resolved_origin, stage)
        fdf_manuals = _generate_fitfunc_manuals(resolved_origin, stage)
        tpl_manuals = _generate_template_manuals(resolved_origin, stage)

        used_ids: set[str] = {
            d["document_id"] for d in (guides + py_manuals + xf_manuals + fdf_manuals + tpl_manuals)
        }

        online_manuals: list[dict[str, Any]] = []
        online_breakdown: dict[str, int] = {}
        for book in selected_books:
            zip_file = _fetch_or_cache_book_zip(book, target_cache, offline_only=offline_only)
            if zip_file is not None and zip_file.is_file():
                t0 = time.time()
                book_docs = _generate_online_book_manuals(book, zip_file, stage, used_ids)
                online_manuals.extend(book_docs)
                online_breakdown[book] = len(book_docs)
                dt = time.time() - t0
                print(f"Processed book '{book}': {len(book_docs)} documents in {dt:.2f}s")

        all_manuals = py_manuals + xf_manuals + fdf_manuals + tpl_manuals + online_manuals
        all_docs = guides + all_manuals

        bundle_hash_input = "\n".join(
            f"{d['document_id']}:{d['sha256']}" for d in sorted(all_docs, key=lambda x: x["document_id"])
        ).encode("utf-8")
        bundle_sha256 = _sha256_bytes(bundle_hash_input).upper()

        manifest: dict[str, Any] = {
            "version": 1,
            "bundle": {
                "name": "originpro-2025-local-knowledge",
                "generated_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "bundle_sha256": bundle_sha256,
                "origin_dir": str(resolved_origin),
                "originpro_pkg_dir": str(resolved_pkg),
                "collections": {
                    "guides": {"document_count": len(guides)},
                    "manuals": {"document_count": len(all_manuals)},
                },
                "manual_breakdown": {
                    "python_api": len(py_manuals),
                    "xfunctions": len(xf_manuals),
                    "fitfunc": len(fdf_manuals),
                    "templates": len(tpl_manuals),
                    **online_breakdown,
                },
            },
            "documents": all_docs,
        }

        manifest_path = stage / "manifest.json"
        manifest_path.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        _validate_bundle(stage, manifest)
        manifest_sha256 = _sha256_bytes(manifest_path.read_bytes()).upper()

        previous: Path | None = None
        if target.exists():
            stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
            previous = target.with_name(f"{target.name}.previous-{stamp}-{uuid.uuid4().hex[:8]}")
            target.replace(previous)
        try:
            stage.replace(target)
        except Exception:
            if previous is not None and not target.exists():
                previous.replace(target)
            raise
        if previous is not None and previous.exists():
            shutil.rmtree(previous, ignore_errors=True)

        return {
            "output": str(target),
            "guides": len(guides),
            "manuals": len(all_manuals),
            "breakdown": manifest["bundle"]["manual_breakdown"],
            "bundle_sha256": bundle_sha256,
            "manifest_sha256": manifest_sha256,
            "book_counts": online_breakdown,
            "total_documents": len(all_docs),
        }
    finally:
        if stage.exists():
            shutil.rmtree(stage, ignore_errors=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    default_out = _repo_root() / ".local" / "knowledge"
    parser.add_argument(
        "--output",
        type=Path,
        default=default_out,
        help="Output bundle directory (default: .local/knowledge)",
    )
    parser.add_argument(
        "--origin-dir",
        type=Path,
        default=None,
        help="OriginPro 2025 installation directory",
    )
    parser.add_argument(
        "--python-pkg-dir",
        type=Path,
        default=None,
        help="Installed originpro Python package directory",
    )
    parser.add_argument(
        "--books",
        default="default",
        help="Documentation books to ingest: default, all, none, or comma-separated list (default: default)",
    )
    parser.add_argument(
        "--offline-only",
        action="store_true",
        help="Skip online book downloads and build only local catalogs",
    )
    parser.add_argument(
        "--cache-dir",
        type=Path,
        default=None,
        help="Directory to cache downloaded GitHub zip archives",
    )
    args = parser.parse_args(argv)

    t0 = time.time()
    try:
        summary = build_bundle(
            args.output,
            origin_dir=args.origin_dir,
            python_pkg_dir=args.python_pkg_dir,
            books=args.books,
            offline_only=args.offline_only,
            cache_dir=args.cache_dir,
        )
    except Exception as exc:
        print(f"Knowledge bundle update failed: {exc}", file=sys.stderr)
        return 1
    elapsed = time.time() - t0

    print(f"Knowledge bundle ready: {summary['output']} (took {elapsed:.2f}s)")
    print(
        f"Guides: {summary['guides']} | Manuals: {summary['manuals']} | Total docs: {summary['total_documents']}"
    )
    print(f"Breakdown: {json.dumps(summary['breakdown'], indent=2)}")
    print(f"Bundle SHA-256: {summary['bundle_sha256']}")
    print(f"Manifest SHA-256: {summary['manifest_sha256']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
