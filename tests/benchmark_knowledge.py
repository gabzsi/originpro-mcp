"""Benchmark knowledge indexing and live search against .local/knowledge/."""

from __future__ import annotations

import json
import time
from pathlib import Path

from originpro_mcp import config, knowledge, server


def run_benchmark() -> None:
    kdir = config.repo_root() / ".local" / "knowledge"
    print(f"Corpus directory: {kdir}")

    manifest_file = kdir / "manifest.json"
    assert manifest_file.is_file(), f"Manifest not found at {manifest_file}"
    data = json.loads(manifest_file.read_text(encoding="utf-8"))
    docs = data.get("documents", [])
    total_docs = len(docs)
    total_bytes = sum(f.stat().st_size for f in kdir.rglob("*.md"))
    bundle_meta = data.get("bundle", {})
    bundle_sha = bundle_meta.get("bundle_sha256", "")
    breakdown = bundle_meta.get("manual_breakdown", {})

    print(f"Corpus Stats: {total_docs} docs, {total_bytes / 1024 / 1024:.2f} MB")
    print(f"Bundle SHA-256: {bundle_sha}")
    print(f"Breakdown: {breakdown}")

    # 1. Cold index build time
    knowledge.clear_cache()
    t0 = time.perf_counter()
    cold_res = knowledge.search_knowledge("plotxy", knowledge_dir=kdir)
    cold_time_ms = (time.perf_counter() - t0) * 1000.0
    print(f"\nCold Build + Initial Query ('plotxy'): {cold_time_ms:.2f} ms ({cold_res['count']} results)")

    # 2. Warm query latency across target queries
    test_queries = [
        "plotxy",
        "Gaussian",
        "pe_cd",
        "WBook",
        "set_show",
        "layer -a",
        "Origin C",
    ]

    print("\nWarm Query Benchmark (5 iterations per query):")
    for q in test_queries:
        latencies = []
        for _ in range(5):
            t_start = time.perf_counter()
            r = knowledge.search_knowledge(q, knowledge_dir=kdir)
            latencies.append((time.perf_counter() - t_start) * 1000.0)
        avg_lat = sum(latencies) / len(latencies)
        min_lat = min(latencies)
        max_lat = max(latencies)

        top_hit = r["results"][0] if r.get("results") else None
        if top_hit:
            print(
                f"- '{q}': avg {avg_lat:.2f} ms (min {min_lat:.2f} ms, max {max_lat:.2f} ms) | "
                f"[{top_hit.get('knowledge_tier', 'unknown')}] \"{top_hit['title']}\" "
                f"(id: {top_hit['document_id']}, score: {top_hit['score']}, heading: '{top_hit['matched_heading']}')"
            )
            print(f"  Snippet: {top_hit['snippet'][:140]}...")
        else:
            print(f"- '{q}': avg {avg_lat:.2f} ms | NO RESULTS")

    # 3. Test MCP server query_origin_help and read_origin_document
    print("\nMCP Server Tool Verification:")
    help_res = server.query_origin_help(query="plotxy", limit=3)
    assert help_res["ok"], help_res
    print(f"query_origin_help('plotxy'): count={help_res['count']}, top hit='{help_res['results'][0]['title']}'")

    top_doc = help_res["results"][0]
    top_id = top_doc["document_id"]
    top_offset = top_doc["offset"]
    read_res = server.read_origin_document(document_id=top_id, offset=top_offset, max_chars=800)
    assert read_res["ok"], read_res
    print(f"read_origin_document('{top_id}', offset={top_offset}): returned {read_res['returned_chars']} chars")
    clean_sample = " ".join(read_res["content"][:200].split())
    print(f"Content excerpt: {clean_sample}...")


if __name__ == "__main__":
    run_benchmark()
