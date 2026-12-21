"""Stdlib-only deterministic Markdown knowledge search and bounded reader.

Supports both ``guides`` (curated) and ``manuals`` (generated/reference)
collections with compact ``array('H'/'I')`` bit-packed inverted postings,
``knowledge_tier`` filtering and scoring boosts, exact-word boundary bonuses,
command/symbol root detection, "what's new" and upgrade notes penalties,
early candidate pruning, heading-bound paragraph slicing with exact ``read_offset``,
bounded LRU document caching, and SHA-256 integrity verification.
"""

from __future__ import annotations

from array import array
from collections import OrderedDict, defaultdict
from dataclasses import dataclass
import hashlib
import json
import os
import re
import stat
import threading
from pathlib import Path, PurePosixPath
from typing import Any

from .config import get_bundled_knowledge_dir, get_knowledge_dir, repo_root

_TOKEN_RE = re.compile(r"[a-z0-9_]{2,}")
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*\s*$")
_PARAGRAPH_SEPARATOR_RE = re.compile(r"(?:\r?\n)[ \t]*(?:\r?\n)+")
_COMMAND_RE = re.compile(
    r"^[A-Za-z_][A-Za-z0-9_.]*(?:\s*[-/][A-Za-z0-9_.,=+*?()/-]+)?$"
)
_COMMAND_ROOT_RE = re.compile(r"[A-Za-z]+")

_MAX_CACHED_ROOTS = 8
_MAX_CACHED_DOCS = 8192
_MAX_CACHED_BYTES = 64_000_000
_MAX_EXCERPT_CHARS = 700
_DEFAULT_MAX_CHARS = 8000
_MAX_READ_CHARS = 50_000


@dataclass(slots=True)
class _CachedDoc:
    file_sig: tuple[int, int]
    expected_sha: str
    text: str
    text_lower: str
    headings: tuple[tuple[str, str, int], ...]
    sections: tuple[tuple[str, str, int], ...]
    byte_len: int


@dataclass(slots=True)
class _DocMeta:
    doc_idx: int
    doc_id: str
    title: str
    title_lower: str
    tags_lower: str
    tier: str
    collection: str
    is_command_doc: bool
    is_upgrade_doc: bool
    expected_sha: str
    rel_path: str


class _KnowledgeIndex:
    """In-memory cached index and LRU document store for one knowledge root."""

    def __init__(
        self,
        *,
        base_dir: Path,
        manifest_path: Path,
        manifest_sig: tuple[int, int],
        manifest: dict[str, Any],
        entry_roots: tuple[Path, ...] | None = None,
        bundled_dir: Path | None = None,
        bundled_manifest_sig: tuple[int, int] | None = None,
    ) -> None:
        self.base_dir = base_dir
        self.manifest_path = manifest_path
        self.manifest_sig = manifest_sig
        self.manifest = manifest
        self.bundled_dir = bundled_dir
        self.bundled_manifest_sig = bundled_manifest_sig
        raw_entries = [
            entry for entry in manifest.get("documents", []) if isinstance(entry, dict)
        ]
        self.entries: tuple[dict[str, Any], ...] = tuple(raw_entries)
        if entry_roots is not None:
            self.entry_roots: tuple[Path, ...] = entry_roots
        else:
            self.entry_roots = tuple(base_dir for _ in self.entries)
        self.by_id: dict[str, dict[str, Any]] = {}
        self.idx_by_id: dict[str, int] = {}
        for idx, entry in enumerate(self.entries):
            doc_id = entry.get("document_id") or entry.get("id")
            if isinstance(doc_id, str) and doc_id and doc_id not in self.by_id:
                self.by_id[doc_id] = entry
                self.idx_by_id[doc_id] = idx

        self.docs: OrderedDict[int, _CachedDoc] = OrderedDict()
        self.cached_bytes = 0

        # Postings arrays
        self._doc_count = len(self.entries)
        self._posting_typecode = "H" if self._doc_count <= 0xFFFF else "I"
        self._postings_shift = max(20, (self._doc_count + 1).bit_length())
        self._postings_mask = (1 << self._postings_shift) - 1

        self._postings_flat: array = array(self._posting_typecode)
        self._postings_spans: dict[str, int] = {}
        self._heading_postings_flat: array = array(self._posting_typecode)
        self._heading_postings_spans: dict[str, int] = {}

        self.postings_built = False
        self.updated_doc_indices: set[int] = set()

        # Pre-parsed metadata per document
        self.metas: list[_DocMeta] = []
        col_map: dict[str, list[int]] = defaultdict(list)
        tier_map: dict[str, list[int]] = defaultdict(list)

        for idx, entry in enumerate(self.entries):
            doc_id = _entry_doc_id(entry)
            doc_id_lower = doc_id.lower()
            title = str(entry.get("title", ""))
            title_lower = title.lower()
            tags_lower = " ".join(str(t).lower() for t in entry.get("tags", []))
            tier = str(entry.get("knowledge_tier", "on-demand")).lower()
            col = str(entry.get("collection", "guides")).lower()
            rel_path = str(entry.get("path", ""))

            is_command_doc = (
                "command" in doc_id_lower
                or "command" in title_lower
                or "xfunction" in doc_id_lower
                or "fitfunc" in doc_id_lower
            )
            is_upgrade_doc = (
                "upgrade" in title_lower
                or "upgrade" in doc_id_lower
                or "what's new" in title_lower
                or "release note" in title_lower
            )

            meta = _DocMeta(
                doc_idx=idx,
                doc_id=doc_id,
                title=title,
                title_lower=title_lower,
                tags_lower=tags_lower,
                tier=tier,
                collection=col,
                is_command_doc=is_command_doc,
                is_upgrade_doc=is_upgrade_doc,
                expected_sha=_entry_expected_sha(entry),
                rel_path=rel_path,
            )
            self.metas.append(meta)

            col_map[col].append(idx)
            if tier:
                tier_map[tier].append(idx)

        self._collection_indices: dict[str, tuple[int, ...]] = {"all": tuple(range(self._doc_count))}
        for col, idxs in col_map.items():
            self._collection_indices[col] = tuple(idxs)
        self._collection_sets: dict[str, frozenset[int]] = {
            col: frozenset(idxs) for col, idxs in col_map.items()
        }
        self._tier_sets: dict[str, frozenset[int]] = {
            tier: frozenset(idxs) for tier, idxs in tier_map.items()
        }


_CACHE_LOCK = threading.RLock()
_INDEX_CACHE: OrderedDict[Path, _KnowledgeIndex] = OrderedDict()
_WARMUP_LOCK = threading.Lock()
_WARMUP_THREADS: dict[Path, threading.Thread] = {}


def clear_cache() -> None:
    """Clear all cached knowledge indexes and document entries."""
    with _CACHE_LOCK:
        _INDEX_CACHE.clear()
    with _WARMUP_LOCK:
        _WARMUP_THREADS.clear()


def _stat_sig(path: Path) -> tuple[int, int]:
    st = os.stat(path)
    return (st.st_mtime_ns, st.st_size)


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _safe_resolve(base_dir: Path, rel_path: str) -> Path | None:
    if not rel_path or rel_path.startswith(("/", "\\")) or ".." in Path(rel_path).parts:
        return None
    resolved = (base_dir / rel_path).resolve()
    base_resolved = base_dir.resolve()
    try:
        resolved.relative_to(base_resolved)
    except ValueError:
        return None
    return resolved


def _normalize_collection(collection: str | None) -> str | None:
    if collection is None:
        return None
    cleaned = collection.strip().lower()
    if not cleaned or cleaned == "all":
        return None
    aliases = {"official": "manuals", "curated": "guides"}
    return aliases.get(cleaned, cleaned)


def _entry_doc_id(entry: dict[str, Any]) -> str:
    return str(entry.get("document_id") or entry.get("id") or "")


def _entry_expected_sha(entry: dict[str, Any]) -> str:
    raw = entry.get("sha256") or entry.get("bundle_sha256") or ""
    return str(raw).strip().lower()


def load_manifest(knowledge_dir: Path | None = None) -> tuple[dict[str, Any] | None, str | None]:
    base_dir = (knowledge_dir or get_knowledge_dir()).resolve()
    manifest_path = base_dir / "manifest.json"
    if not manifest_path.is_file():
        return None, f"Knowledge manifest not found at {manifest_path}"
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return None, f"Failed to parse manifest.json: {exc}"
    if not isinstance(data, dict) or not isinstance(data.get("documents"), list):
        return None, "Invalid manifest.json format."
    return data, None


def _should_merge_bundled(
    knowledge_dir: Path | None,
    base_dir: Path,
    include_bundled: bool | None,
) -> Path | None:
    bundled_dir = get_bundled_knowledge_dir().resolve()
    if base_dir == bundled_dir or not (bundled_dir / "manifest.json").is_file():
        return None
    if include_bundled is True:
        return bundled_dir
    if include_bundled is False:
        return None
    if knowledge_dir is None:
        return bundled_dir
    if base_dir == (repo_root() / ".local" / "knowledge").resolve():
        return bundled_dir
    return None


def _merge_manifests(
    local_manifest: dict[str, Any],
    local_dir: Path,
    bundled_manifest: dict[str, Any],
    bundled_dir: Path,
) -> tuple[dict[str, Any], tuple[Path, ...]]:
    """Merge local manifest with bundled curated guides (bundled guides take precedence)."""
    bundled_docs: dict[str, dict[str, Any]] = {}
    for raw_entry in bundled_manifest.get("documents", []):
        if not isinstance(raw_entry, dict):
            continue
        doc_id = _entry_doc_id(raw_entry)
        if not doc_id:
            continue
        entry = dict(raw_entry)
        if "knowledge_tier" not in entry:
            entry["knowledge_tier"] = "core-reference"
        if "knowledge_category" not in entry:
            entry["knowledge_category"] = "project-guide"
        bundled_docs[doc_id] = entry

    merged_docs: list[dict[str, Any]] = []
    entry_roots: list[Path] = []
    seen_bundled: set[str] = set()

    for raw_entry in local_manifest.get("documents", []):
        if not isinstance(raw_entry, dict):
            continue
        doc_id = _entry_doc_id(raw_entry)
        if doc_id and doc_id in bundled_docs:
            merged_docs.append(bundled_docs[doc_id])
            entry_roots.append(bundled_dir)
            seen_bundled.add(doc_id)
        else:
            merged_docs.append(raw_entry)
            entry_roots.append(local_dir)

    for doc_id, entry in bundled_docs.items():
        if doc_id not in seen_bundled:
            merged_docs.append(entry)
            entry_roots.append(bundled_dir)

    merged_manifest = dict(local_manifest)
    merged_manifest["documents"] = merged_docs
    return merged_manifest, tuple(entry_roots)


def _get_index(
    knowledge_dir: Path | None = None,
    *,
    include_bundled: bool | None = None,
) -> tuple[_KnowledgeIndex | None, str | None]:
    base_dir = (knowledge_dir or get_knowledge_dir()).resolve()
    manifest_path = base_dir / "manifest.json"
    try:
        st = os.stat(manifest_path)
        if not stat.S_ISREG(st.st_mode):
            return None, f"Knowledge manifest not found at {manifest_path}"
        manifest_sig = (st.st_mtime_ns, st.st_size)
    except OSError:
        return None, f"Knowledge manifest not found at {manifest_path}"

    bundled_dir = _should_merge_bundled(knowledge_dir, base_dir, include_bundled)
    bundled_sig: tuple[int, int] | None = None
    if bundled_dir is not None:
        try:
            bst = os.stat(bundled_dir / "manifest.json")
            if stat.S_ISREG(bst.st_mode):
                bundled_sig = (bst.st_mtime_ns, bst.st_size)
            else:
                bundled_dir = None
        except OSError:
            bundled_dir = None

    with _CACHE_LOCK:
        cached = _INDEX_CACHE.get(base_dir)
        if (
            cached is not None
            and cached.manifest_sig == manifest_sig
            and cached.bundled_dir == bundled_dir
            and cached.bundled_manifest_sig == bundled_sig
        ):
            _INDEX_CACHE.move_to_end(base_dir)
            return cached, None

    manifest, err = load_manifest(base_dir)
    if err or manifest is None:
        return None, err or "manifest unavailable"

    entry_roots: tuple[Path, ...] | None = None
    if bundled_dir is not None:
        bundled_manifest, b_err = load_manifest(bundled_dir)
        if not b_err and bundled_manifest is not None:
            manifest, entry_roots = _merge_manifests(
                manifest, base_dir, bundled_manifest, bundled_dir
            )

    index = _KnowledgeIndex(
        base_dir=base_dir,
        manifest_path=manifest_path,
        manifest_sig=manifest_sig,
        manifest=manifest,
        entry_roots=entry_roots,
        bundled_dir=bundled_dir,
        bundled_manifest_sig=bundled_sig,
    )
    with _CACHE_LOCK:
        _INDEX_CACHE[base_dir] = index
        _INDEX_CACHE.move_to_end(base_dir)
        while len(_INDEX_CACHE) > _MAX_CACHED_ROOTS:
            _INDEX_CACHE.popitem(last=False)
    return index, None


def _extract_headings(text: str) -> tuple[tuple[str, str, int], ...]:
    headings: list[tuple[str, str, int]] = []
    cursor = 0
    for line in text.splitlines(keepends=True):
        m = _HEADING_RE.match(line.strip())
        if m:
            h_text = m.group(2).strip()
            headings.append((h_text, h_text.lower(), cursor))
        cursor += len(line)
    return tuple(headings)


def _sections(text: str) -> tuple[tuple[str, str, int], ...]:
    """Return (heading, paragraph_text, character_offset) tuples."""
    blocks: list[tuple[str, int, int]] = []
    heading = ""
    block_start = 0
    cursor = 0
    for line in text.splitlines(keepends=True):
        line_content = line.rstrip("\r\n")
        match = _HEADING_RE.match(line_content.strip())
        if match:
            if text[block_start:cursor].strip():
                blocks.append((heading, block_start, cursor))
            heading = match.group(2).strip()
            block_start = cursor + len(line)
        cursor += len(line)
    if text[block_start:len(text)].strip():
        blocks.append((heading, block_start, len(text)))

    expanded: list[tuple[str, str, int]] = []
    for section_heading, start, end in blocks:
        section_text = text[start:end]
        paragraph_start = 0
        for separator in _PARAGRAPH_SEPARATOR_RE.finditer(section_text):
            paragraph = section_text[paragraph_start:separator.start()]
            trimmed = paragraph.strip()
            if trimmed:
                leading_ws = len(paragraph) - len(paragraph.lstrip())
                expanded.append(
                    (section_heading, trimmed, start + paragraph_start + leading_ws)
                )
            paragraph_start = separator.end()
        paragraph = section_text[paragraph_start:]
        trimmed = paragraph.strip()
        if trimmed:
            leading_ws = len(paragraph) - len(paragraph.lstrip())
            expanded.append(
                (section_heading, trimmed, start + paragraph_start + leading_ws)
            )
    return tuple(expanded)


def _excerpt(text: str, query: str) -> str:
    compact = " ".join(text.split())
    folded = compact.casefold()
    position = folded.find(query.casefold())
    if position < 0:
        return compact[:_MAX_EXCERPT_CHARS]
    start = max(0, position - 180)
    end = min(len(compact), start + _MAX_EXCERPT_CHARS)
    result = compact[start:end]
    if start:
        result = "..." + result
    if end < len(compact):
        result += "..."
    return result


def _evict_if_needed(index: _KnowledgeIndex) -> None:
    while index.docs and (
        len(index.docs) > _MAX_CACHED_DOCS or index.cached_bytes > _MAX_CACHED_BYTES
    ):
        _, evicted = index.docs.popitem(last=False)
        index.cached_bytes = max(0, index.cached_bytes - evicted.byte_len)


def _load_verified_doc(
    index: _KnowledgeIndex,
    idx: int,
    entry: dict[str, Any],
) -> tuple[_CachedDoc | None, str | None]:
    rel_path = str(entry.get("path", ""))
    doc_root = index.entry_roots[idx] if idx < len(index.entry_roots) else index.base_dir
    doc_path = _safe_resolve(doc_root, rel_path)
    if doc_path is None:
        return None, f"Document file missing for '{_entry_doc_id(entry)}'."
    try:
        st = os.stat(doc_path)
        if not stat.S_ISREG(st.st_mode):
            return None, f"Document file missing for '{_entry_doc_id(entry)}'."
        file_sig = (st.st_mtime_ns, st.st_size)
    except OSError:
        return None, f"Document file missing for '{_entry_doc_id(entry)}'."

    expected_sha = _entry_expected_sha(entry)

    with _CACHE_LOCK:
        cached = index.docs.get(idx)
        if cached is not None and cached.file_sig == file_sig and cached.expected_sha == expected_sha:
            index.docs.move_to_end(idx)
            return cached, None

    try:
        raw = doc_path.read_bytes()
    except OSError:
        return None, f"Document file missing for '{_entry_doc_id(entry)}'."

    if expected_sha and _sha256_bytes(raw) != expected_sha:
        with _CACHE_LOCK:
            old = index.docs.pop(idx, None)
            if old is not None:
                index.cached_bytes = max(0, index.cached_bytes - old.byte_len)
            index.updated_doc_indices.add(idx)
        return None, f"SHA-256 verification failed for '{_entry_doc_id(entry)}'."

    text = raw.decode("utf-8", errors="replace")
    doc_obj = _CachedDoc(
        file_sig=file_sig,
        expected_sha=expected_sha,
        text=text,
        text_lower=text.lower(),
        headings=_extract_headings(text),
        sections=_sections(text),
        byte_len=len(raw),
    )

    with _CACHE_LOCK:
        old = index.docs.pop(idx, None)
        if old is not None:
            index.cached_bytes = max(0, index.cached_bytes - old.byte_len)
        index.docs[idx] = doc_obj
        index.cached_bytes += doc_obj.byte_len
        _evict_if_needed(index)

    return doc_obj, None


def _postings_lookup_locked(
    spans: dict[str, int],
    flat: array,
    shift: int,
    mask: int,
    term: str,
) -> set[int]:
    # Exact hit is O(1)
    packed = spans.get(term)
    if packed is not None:
        start = packed >> shift
        count = packed & mask
        return set(flat[start : start + count])

    # Fallback substring match across tokens only if term not found
    docs: set[int] = set()
    for tok, p in spans.items():
        if term in tok:
            start = p >> shift
            count = p & mask
            docs.update(flat[start : start + count])
    return docs


def _ensure_postings(index: _KnowledgeIndex) -> None:
    with _CACHE_LOCK:
        if index.postings_built:
            return

        typecode = index._posting_typecode
        shift = index._postings_shift
        tokens_map: dict[str, array] = defaultdict(lambda: array(typecode))
        h_tokens_map: dict[str, array] = defaultdict(lambda: array(typecode))

        for idx, entry in enumerate(index.entries):
            doc_obj, err = _load_verified_doc(index, idx, entry)
            if err or doc_obj is None:
                continue

            meta = index.metas[idx]
            combined_tokens = set(_TOKEN_RE.findall(doc_obj.text_lower))
            combined_tokens.update(_TOKEN_RE.findall(meta.title_lower))
            combined_tokens.update(_TOKEN_RE.findall(meta.tags_lower))
            combined_tokens.update(_TOKEN_RE.findall(meta.doc_id.lower()))
            for tok in combined_tokens:
                tokens_map[tok].append(idx)

            h_tokens: set[str] = set()
            for _, h_lower, _ in doc_obj.headings:
                h_tokens.update(_TOKEN_RE.findall(h_lower))
            for tok in h_tokens:
                h_tokens_map[tok].append(idx)

        # Flatten into arrays with bit-packed spans
        flat = array(typecode)
        spans: dict[str, int] = {}
        for tok, arr in tokens_map.items():
            start = len(flat)
            flat.extend(arr)
            spans[tok] = (start << shift) | len(arr)
        index._postings_flat = flat
        index._postings_spans = spans

        h_flat = array(typecode)
        h_spans: dict[str, int] = {}
        for tok, arr in h_tokens_map.items():
            start = len(h_flat)
            h_flat.extend(arr)
            h_spans[tok] = (start << shift) | len(arr)
        index._heading_postings_flat = h_flat
        index._heading_postings_spans = h_spans

        index.postings_built = True


def list_documents(
    collection: str | None = None,
    knowledge_dir: Path | None = None,
    tier: str | None = None,
    include_bundled: bool | None = None,
) -> dict[str, Any]:
    index, err = _get_index(knowledge_dir, include_bundled=include_bundled)
    if err or index is None:
        return {"ok": False, "error": err or "manifest unavailable"}

    norm_col = _normalize_collection(collection)
    norm_tier = tier.strip().lower() if isinstance(tier, str) and tier.strip() else None

    docs = []
    for entry in index.entries:
        entry_col = str(entry.get("collection", "guides")).lower()
        doc_id = _entry_doc_id(entry)
        entry_tags = [str(t).lower() for t in entry.get("tags", [])]
        if norm_col == "quirks":
            if doc_id != "origin_labtalk_quirks" and "quirks" not in entry_tags:
                continue
        elif norm_col and entry_col != norm_col:
            continue
        entry_tier = str(entry.get("knowledge_tier", "")).lower()
        if norm_tier and entry_tier != norm_tier:
            continue

        item: dict[str, Any] = {
            "document_id": _entry_doc_id(entry),
            "title": entry.get("title", ""),
            "collection": entry.get("collection", "guides"),
            "tags": entry.get("tags", []),
            "summary": entry.get("summary", ""),
        }
        if "knowledge_tier" in entry:
            item["knowledge_tier"] = entry["knowledge_tier"]
        if "knowledge_category" in entry:
            item["knowledge_category"] = entry["knowledge_category"]
        docs.append(item)
    return {"ok": True, "count": len(docs), "documents": docs}


def search_knowledge(
    query: str,
    collection: str | None = None,
    limit: int = 8,
    knowledge_dir: Path | None = None,
    tier: str | None = None,
    include_bundled: bool | None = None,
) -> dict[str, Any]:
    """Deterministic heading-aware search across manifest Markdown documents."""
    clean_query = (query or "").strip()
    if not clean_query:
        return {"ok": False, "error": "query must be non-empty."}

    index, err = _get_index(knowledge_dir, include_bundled=include_bundled)
    if err or index is None:
        return {"ok": False, "error": err or "manifest unavailable"}

    limit = max(1, min(int(limit), 25))
    q_tokens = tuple(tok for tok in _TOKEN_RE.findall(clean_query.lower()) if len(tok) >= 2)
    if not q_tokens:
        return {"ok": False, "error": "query must contain alphanumeric search terms."}

    q_lower = clean_query.lower()
    norm_col = _normalize_collection(collection)
    norm_tier = tier.strip().lower() if isinstance(tier, str) and tier.strip() else None

    is_command = bool(_COMMAND_RE.fullmatch(clean_query))
    command_root_match = _COMMAND_ROOT_RE.match(clean_query) if is_command else None
    command_root_folded = command_root_match.group(0).lower() if command_root_match else None
    exact_re = (
        re.compile(r"(?<![A-Za-z0-9_])" + re.escape(clean_query) + r"(?![A-Za-z0-9_])", re.IGNORECASE)
        if is_command
        else None
    )

    _ensure_postings(index)

    # Intersect candidate selection across terms (fast O(1) array slice lookups)
    with _CACHE_LOCK:
        shift = index._postings_shift
        mask = index._postings_mask
        flat = index._postings_flat
        spans = index._postings_spans
        h_flat = index._heading_postings_flat
        h_spans = index._heading_postings_spans

        candidate_indices: set[int] | None = None
        for tok in q_tokens:
            term_docs = _postings_lookup_locked(spans, flat, shift, mask, tok)
            if candidate_indices is None:
                candidate_indices = term_docs
            else:
                candidate_indices.intersection_update(term_docs)
            if not candidate_indices:
                break

        # Fallback to union if intersection was empty (e.g. multi-word terms dispersed)
        if not candidate_indices:
            candidate_indices = set()
            for tok in q_tokens:
                candidate_indices.update(_postings_lookup_locked(spans, flat, shift, mask, tok))

        # Always include updated indices
        if index.updated_doc_indices:
            candidate_indices.update(index.updated_doc_indices)

        # Filter by collection
        if norm_col == "quirks":
            quirk_ids = {
                m.doc_idx
                for m in index.metas
                if m.doc_id == "origin_labtalk_quirks" or "quirks" in m.tags_lower
            }
            candidate_indices.intersection_update(quirk_ids)
        elif norm_col:
            allowed = index._collection_sets.get(norm_col, frozenset())
            candidate_indices.intersection_update(allowed)

        # Filter by tier
        if norm_tier:
            allowed_tier = index._tier_sets.get(norm_tier, frozenset())
            candidate_indices.intersection_update(allowed_tier)

        heading_docs_by_term: dict[str, set[int]] = {}
        for tok in q_tokens:
            heading_docs_by_term[tok] = _postings_lookup_locked(h_spans, h_flat, shift, mask, tok)

    # Upper-bound candidate scoring using in-memory metadata
    max_block_bonus = (120 if exact_re is not None else 0) + 45 + 6 * len(q_tokens)

    scored_candidates: list[tuple[float, float, str, int]] = []
    for doc_idx in candidate_indices:
        meta = index.metas[doc_idx]
        title_lower = meta.title_lower
        doc_id_lower = meta.doc_id.lower()
        title_score = 0.0

        if q_lower == doc_id_lower:
            title_score += 180.0
        elif q_lower in doc_id_lower:
            title_score += 40.0

        if q_lower == title_lower:
            title_score += 160.0
        elif q_lower in title_lower:
            title_score += 60.0

        for tok in q_tokens:
            if tok in title_lower:
                title_score += 6.0
            if tok in meta.tags_lower:
                title_score += 4.0

        if meta.tier == "core-reference":
            title_score += 25.0

        if is_command and command_root_folded:
            if command_root_folded == title_lower:
                title_score += 200.0
            elif command_root_folded in title_lower:
                title_score += 90.0
            if meta.is_command_doc:
                title_score += 130.0
            if meta.is_upgrade_doc:
                title_score -= 250.0

        all_terms_in_heading = True
        heading_term_bonus = 0.0
        for tok in q_tokens:
            if doc_idx in heading_docs_by_term.get(tok, ()):
                heading_term_bonus += 24.0
            else:
                all_terms_in_heading = False
        heading_bonus = (150.0 if all_terms_in_heading else 0.0) + heading_term_bonus

        max_possible = title_score + heading_bonus + max_block_bonus
        if max_possible > 0:
            scored_candidates.append((max_possible, title_score, meta.doc_id, doc_idx))

    # Sort descending by max possible score for early pruning
    scored_candidates.sort(key=lambda item: (-item[0], item[2]))

    top_results: list[dict[str, Any]] = []
    top_scores: list[float] = []

    # Bounded candidate evaluation: scored_candidates is already sorted by max_possible upper bound
    candidate_budget = min(len(scored_candidates), max(limit * 6, 48))
    for max_possible, title_score, doc_id, doc_idx in scored_candidates[:candidate_budget]:
        if len(top_scores) >= limit and max_possible < top_scores[-1]:
            break

        entry = index.entries[doc_idx]
        doc_obj, doc_err = _load_verified_doc(index, doc_idx, entry)
        if doc_err or doc_obj is None:
            continue

        text = doc_obj.text
        text_lower = doc_obj.text_lower
        meta = index.metas[doc_idx]
        title = meta.title
        title_lower = meta.title_lower

        # Evaluate exact sections and paragraphs
        best_heading = ""
        best_offset = 0
        best_block = ""
        best_score = title_score

        # Check headings match
        best_heading_hits = 0
        for h_text, h_lower, h_start in doc_obj.headings:
            h_hits = sum(1 for tok in q_tokens if tok in h_lower)
            if h_hits:
                if h_hits > best_heading_hits or (h_hits == best_heading_hits and not best_heading):
                    best_heading = h_text
                    best_offset = h_start
                    best_heading_hits = h_hits

        # Score paragraph blocks from pre-cached sections
        for sec_heading, block_text, block_offset in doc_obj.sections:
            sec_lower = sec_heading.lower()
            block_lower = block_text.lower()
            b_score = title_score

            if q_lower == sec_lower:
                b_score += 150.0
            elif q_lower in sec_lower:
                b_score += 85.0
            if exact_re is not None and exact_re.search(block_text) is not None:
                b_score += 120.0
            if q_lower in block_lower:
                b_score += 45.0

            for tok in q_tokens:
                if tok in sec_lower:
                    b_score += 12.0 * min(2, sec_lower.count(tok))
                if tok in block_lower:
                    b_score += 3.0 * min(2, block_lower.count(tok))

            if b_score > best_score:
                best_score = b_score
                if not best_heading or best_heading_hits == 0:
                    best_heading = sec_heading
                    best_offset = block_offset
                best_block = block_text

        if not best_block:
            best_block = text[best_offset : best_offset + 500]

        snippet = _excerpt(best_block, clean_query)
        res_item: dict[str, Any] = {
            "document_id": doc_id,
            "title": title,
            "collection": meta.collection,
            "score": round(best_score, 2),
            "matched_heading": best_heading or title,
            "offset": best_offset,
            "snippet": snippet,
        }
        if meta.tier:
            res_item["knowledge_tier"] = meta.tier
        if "knowledge_category" in entry:
            res_item["knowledge_category"] = entry["knowledge_category"]

        top_results.append(res_item)
        top_scores.append(best_score)
        # Keep sorted by score descending
        combined = list(zip(top_scores, top_results))
        combined.sort(key=lambda x: (-x[0], x[1]["document_id"]))
        top_scores = [c[0] for c in combined[:limit]]
        top_results = [c[1] for c in combined[:limit]]

    return {
        "ok": True,
        "query": clean_query,
        "count": len(top_results),
        "results": top_results,
    }


def read_document(
    document_id: str,
    offset: int = 0,
    max_chars: int = _DEFAULT_MAX_CHARS,
    knowledge_dir: Path | None = None,
    include_bundled: bool | None = None,
) -> dict[str, Any]:
    """Read a character-bounded slice of a manifest-verified Markdown document."""
    index, err = _get_index(knowledge_dir, include_bundled=include_bundled)
    if err or index is None:
        return {"ok": False, "error": err or "manifest unavailable"}

    offset = max(0, int(offset))
    max_chars = max(500, min(int(max_chars), _MAX_READ_CHARS))

    target = index.by_id.get(document_id)
    if target is None:
        return {"ok": False, "error": f"Document '{document_id}' not found in manifest."}

    idx = index.idx_by_id[document_id]
    doc_obj, doc_err = _load_verified_doc(index, idx, target)
    if doc_err or doc_obj is None:
        return {"ok": False, "error": doc_err or f"Failed to read '{document_id}'."}

    text = doc_obj.text
    total_chars = len(text)
    chunk = text[offset : offset + max_chars]
    next_offset = offset + len(chunk) if offset + len(chunk) < total_chars else None

    result: dict[str, Any] = {
        "ok": True,
        "document_id": document_id,
        "title": target.get("title", ""),
        "collection": target.get("collection", "guides"),
        "offset": offset,
        "returned_chars": len(chunk),
        "total_chars": total_chars,
        "next_offset": next_offset,
        "content": chunk,
    }
    if "knowledge_tier" in target:
        result["knowledge_tier"] = target["knowledge_tier"]
    if "knowledge_category" in target:
        result["knowledge_category"] = target["knowledge_category"]
    return result


def start_background_warmup(
    knowledge_dir: Path | None = None,
    *,
    include_bundled: bool | None = None,
) -> bool:
    """Spawn a daemon thread to warm up the knowledge index and postings."""
    try:
        base_dir = (knowledge_dir or get_knowledge_dir()).resolve()
    except Exception:
        return False

    with _CACHE_LOCK:
        cached = _INDEX_CACHE.get(base_dir)
        if cached is not None and cached.postings_built:
            return False

    with _WARMUP_LOCK:
        existing = _WARMUP_THREADS.get(base_dir)
        if existing is not None and existing.is_alive():
            return False

        def _worker() -> None:
            try:
                index, err = _get_index(base_dir, include_bundled=include_bundled)
                if err is None and index is not None:
                    _ensure_postings(index)
            except Exception:
                pass

        thread = threading.Thread(
            target=_worker,
            name="originpro-mcp-knowledge-warmup",
            daemon=True,
        )
        _WARMUP_THREADS[base_dir] = thread
        thread.start()
        return True


__all__ = [
    "clear_cache",
    "list_documents",
    "load_manifest",
    "read_document",
    "search_knowledge",
    "start_background_warmup",
]
