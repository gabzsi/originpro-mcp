"""Unit tests for originpro_mcp.knowledge."""

from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from pathlib import Path

from originpro_mcp import knowledge


def _write_doc(base: Path, rel_path: str, content: str) -> tuple[Path, str]:
    target = base / rel_path
    target.parent.mkdir(parents=True, exist_ok=True)
    raw = content.encode("utf-8")
    target.write_bytes(raw)
    sha = hashlib.sha256(raw).hexdigest()
    return target, sha


class TestKnowledge(unittest.TestCase):
    def test_load_manifest_missing_and_invalid(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            manifest, err = knowledge.load_manifest(kdir)
            self.assertIsNone(manifest)
            self.assertIn("not found", err or "")

            (kdir / "manifest.json").write_text("{not-json", encoding="utf-8")
            manifest2, err2 = knowledge.load_manifest(kdir)
            self.assertIsNone(manifest2)
            self.assertIn("Failed to parse", err2 or "")

            (kdir / "manifest.json").write_text('{"documents": "not-a-list"}', encoding="utf-8")
            manifest3, err3 = knowledge.load_manifest(kdir)
            self.assertIsNone(manifest3)
            self.assertIn("Invalid manifest", err3 or "")

    def test_sha256_verification_rejects_tampered_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            doc_path, sha = _write_doc(kdir, "curated/guide.md", "# LabTalk\n\nUse doc -e.\n")
            manifest = {
                "documents": [
                    {
                        "document_id": "guide1",
                        "title": "LabTalk Guide",
                        "collection": "guides",
                        "path": "curated/guide.md",
                        "tags": ["labtalk"],
                        "summary": "Basics",
                        "sha256": sha,
                    }
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            ok_read = knowledge.read_document("guide1", knowledge_dir=kdir)
            self.assertTrue(ok_read["ok"])
            self.assertIn("Use doc -e.", ok_read["content"])

            # Tamper with file without updating manifest hash
            doc_path.write_text("# LabTalk\n\nTampered!\n", encoding="utf-8")
            bad_read = knowledge.read_document("guide1", knowledge_dir=kdir)
            self.assertFalse(bad_read["ok"])
            self.assertIn("SHA-256", bad_read["error"])

            # Search must also skip tampered document
            s_res = knowledge.search_knowledge("LabTalk", knowledge_dir=kdir)
            self.assertTrue(s_res["ok"])
            self.assertEqual(s_res["count"], 0)

    def test_path_traversal_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            kdir = root / "knowledge"
            kdir.mkdir()
            secret = root / "secret.md"
            secret.write_text("# Secret\nDo not read\n", encoding="utf-8")
            sha = hashlib.sha256(secret.read_bytes()).hexdigest()

            manifest = {
                "documents": [
                    {
                        "document_id": "escape1",
                        "title": "Escape",
                        "collection": "guides",
                        "path": "../secret.md",
                        "tags": ["secret"],
                        "summary": "Traversal",
                        "sha256": sha,
                    },
                    {
                        "document_id": "escape2",
                        "title": "Abs",
                        "collection": "guides",
                        "path": "/etc/passwd",
                        "tags": ["abs"],
                        "summary": "Absolute",
                        "sha256": sha,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            self.assertIsNone(knowledge._safe_resolve(kdir, "../secret.md"))
            self.assertIsNone(knowledge._safe_resolve(kdir, "/abs/file.md"))
            self.assertIsNone(knowledge._safe_resolve(kdir, r"\win\file.md"))

            r1 = knowledge.read_document("escape1", knowledge_dir=kdir)
            r2 = knowledge.read_document("escape2", knowledge_dir=kdir)
            self.assertFalse(r1["ok"])
            self.assertFalse(r2["ok"])
            self.assertEqual(knowledge.search_knowledge("Secret", knowledge_dir=kdir)["count"], 0)

    def test_search_ranking_and_collection_filter(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            _, sha_high = _write_doc(
                kdir,
                "curated/high.md",
                "# Graphing and Export\n\n## PNG Export\nUse save_fig for graphing export.\n",
            )
            _, sha_low = _write_doc(
                kdir,
                "curated/low.md",
                "# Miscellaneous\n\nA brief note mentioning graphing once.\n",
            )
            _, sha_other = _write_doc(
                kdir,
                "curated/other.md",
                "# Graphing in Other Collection\n\ngraphing\n",
            )
            manifest = {
                "documents": [
                    {
                        "document_id": "low",
                        "title": "Misc Notes",
                        "collection": "guides",
                        "path": "curated/low.md",
                        "tags": ["misc"],
                        "summary": "Misc",
                        "sha256": sha_low,
                    },
                    {
                        "document_id": "high",
                        "title": "Graphing and Export",
                        "collection": "guides",
                        "path": "curated/high.md",
                        "tags": ["graphing", "export"],
                        "summary": "Graphing guide",
                        "sha256": sha_high,
                    },
                    {
                        "document_id": "other",
                        "title": "Graphing Other",
                        "collection": "reference",
                        "path": "curated/other.md",
                        "tags": ["graphing"],
                        "summary": "Other",
                        "sha256": sha_other,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            self.assertFalse(knowledge.search_knowledge("", knowledge_dir=kdir)["ok"])
            self.assertFalse(knowledge.search_knowledge("!!!", knowledge_dir=kdir)["ok"])

            res = knowledge.search_knowledge("graphing", collection="guides", knowledge_dir=kdir)
            self.assertTrue(res["ok"])
            self.assertEqual([r["document_id"] for r in res["results"]], ["high", "low"])
            self.assertEqual(res["results"][0]["matched_heading"], "Graphing and Export")

    def test_bounded_read_pagination(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            long_text = "A" * 600 + "B" * 600
            _, sha = _write_doc(kdir, "curated/long.md", long_text)
            manifest = {
                "documents": [
                    {
                        "document_id": "longdoc",
                        "title": "Long",
                        "collection": "guides",
                        "path": "curated/long.md",
                        "tags": [],
                        "summary": "",
                        "sha256": sha,
                    }
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            # max_chars is clamped to at least 500
            p1 = knowledge.read_document("longdoc", offset=0, max_chars=500, knowledge_dir=kdir)
            self.assertTrue(p1["ok"])
            self.assertEqual(p1["returned_chars"], 500)
            self.assertEqual(p1["next_offset"], 500)
            self.assertEqual(p1["total_chars"], 1200)

            p2 = knowledge.read_document("longdoc", offset=500, max_chars=500, knowledge_dir=kdir)
            self.assertEqual(p2["returned_chars"], 500)
            self.assertEqual(p2["next_offset"], 1000)

            p3 = knowledge.read_document("longdoc", offset=1000, max_chars=500, knowledge_dir=kdir)
            self.assertEqual(p3["returned_chars"], 200)
            self.assertIsNone(p3["next_offset"])

            missing = knowledge.read_document("does_not_exist", knowledge_dir=kdir)
            self.assertFalse(missing["ok"])

    def test_compact_array_postings_structure_and_lookup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            _, sha1 = _write_doc(kdir, "curated/doc1.md", "# PlotXY Tool\n\nExecute plotxy command.\n")
            _, sha2 = _write_doc(kdir, "curated/doc2.md", "# Gaussian Fit\n\nPerform nonlinear fit.\n")
            manifest = {
                "documents": [
                    {
                        "document_id": "doc1",
                        "title": "PlotXY Tool",
                        "collection": "guides",
                        "knowledge_tier": "core-reference",
                        "path": "curated/doc1.md",
                        "tags": ["plotxy", "graph"],
                        "summary": "PlotXY reference",
                        "sha256": sha1,
                    },
                    {
                        "document_id": "doc2",
                        "title": "Gaussian Fit",
                        "collection": "manuals",
                        "knowledge_tier": "on-demand",
                        "path": "curated/doc2.md",
                        "tags": ["fit", "gaussian"],
                        "summary": "Gaussian fitting",
                        "sha256": sha2,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            index, err = knowledge._get_index(kdir)
            self.assertIsNone(err)
            self.assertIsNotNone(index)
            knowledge._ensure_postings(index)

            self.assertTrue(index.postings_built)
            self.assertIn(index._posting_typecode, ("H", "I"))
            self.assertIsInstance(index._postings_flat, knowledge.array)
            self.assertIsInstance(index._heading_postings_flat, knowledge.array)

            # Test bit-packed spans and postings lookup
            shift = index._postings_shift
            mask = index._postings_mask
            self.assertIn("plotxy", index._postings_spans)
            self.assertIn("gaussian", index._postings_spans)

            packed_plotxy = index._postings_spans["plotxy"]
            start_plotxy = packed_plotxy >> shift
            count_plotxy = packed_plotxy & mask
            self.assertGreaterEqual(count_plotxy, 1)
            self.assertIn(0, index._postings_flat[start_plotxy : start_plotxy + count_plotxy])

            # Postings lookup function
            hits = knowledge._postings_lookup_locked(
                index._postings_spans, index._postings_flat, shift, mask, "plotxy"
            )
            self.assertEqual(hits, {0})

            hits_fit = knowledge._postings_lookup_locked(
                index._postings_spans, index._postings_flat, shift, mask, "gaussian"
            )
            self.assertEqual(hits_fit, {1})

    def test_knowledge_tier_filtering_and_ranking_boost(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            body = "# Spectral Analysis\n\nCompute Fourier transform and peak centers.\n"
            _, sha_core = _write_doc(kdir, "curated/core_spec.md", body)
            _, sha_ondemand = _write_doc(kdir, "manuals/ondemand_spec.md", body)

            manifest = {
                "documents": [
                    {
                        "document_id": "spec_core",
                        "title": "Spectral Analysis Core",
                        "collection": "guides",
                        "knowledge_tier": "core-reference",
                        "path": "curated/core_spec.md",
                        "tags": ["fourier", "spectrum"],
                        "summary": "Core spectral guide",
                        "sha256": sha_core,
                    },
                    {
                        "document_id": "spec_ondemand",
                        "title": "Spectral Analysis OnDemand",
                        "collection": "manuals",
                        "knowledge_tier": "on-demand",
                        "path": "manuals/ondemand_spec.md",
                        "tags": ["fourier", "spectrum"],
                        "summary": "On-demand spectral manual",
                        "sha256": sha_ondemand,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            # list_documents with tier filtering
            core_list = knowledge.list_documents(tier="core-reference", knowledge_dir=kdir)
            self.assertTrue(core_list["ok"])
            self.assertEqual(core_list["count"], 1)
            self.assertEqual(core_list["documents"][0]["document_id"], "spec_core")

            ondemand_list = knowledge.list_documents(tier="on-demand", knowledge_dir=kdir)
            self.assertTrue(ondemand_list["ok"])
            self.assertEqual(ondemand_list["count"], 1)
            self.assertEqual(ondemand_list["documents"][0]["document_id"], "spec_ondemand")

            # search_knowledge with tier filter
            core_search = knowledge.search_knowledge("Fourier", tier="core-reference", knowledge_dir=kdir)
            self.assertTrue(core_search["ok"])
            self.assertEqual([r["document_id"] for r in core_search["results"]], ["spec_core"])

            # search_knowledge unfiltered: core-reference must receive the +25.0 boost
            all_search = knowledge.search_knowledge("Fourier", knowledge_dir=kdir)
            self.assertTrue(all_search["ok"])
            self.assertEqual(len(all_search["results"]), 2)
            self.assertEqual(all_search["results"][0]["document_id"], "spec_core")
            self.assertEqual(all_search["results"][1]["document_id"], "spec_ondemand")
            score_diff = all_search["results"][0]["score"] - all_search["results"][1]["score"]
            self.assertAlmostEqual(score_diff, 25.0, delta=0.5)

    def test_whats_new_changelog_penalty(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            body_ref = "# pe_cd Reference\n\nChange current directory in project explorer.\n"
            body_new = "# What's New in Origin 2024 (pe_cd)\n\nNotes on changes to pe_cd command.\n"
            _, sha_ref = _write_doc(kdir, "manuals/pe_cd_ref.md", body_ref)
            _, sha_new = _write_doc(kdir, "manuals/whats_new_pe_cd.md", body_new)

            manifest = {
                "documents": [
                    {
                        "document_id": "pe_cd_whats_new",
                        "title": "What's New in Origin 2024: pe_cd updates",
                        "collection": "manuals",
                        "knowledge_tier": "core-reference",
                        "path": "manuals/whats_new_pe_cd.md",
                        "tags": ["pe_cd", "whats-new"],
                        "summary": "Changelog for pe_cd",
                        "sha256": sha_new,
                    },
                    {
                        "document_id": "pe_cd_reference",
                        "title": "pe_cd Command Reference",
                        "collection": "manuals",
                        "knowledge_tier": "core-reference",
                        "path": "manuals/pe_cd_ref.md",
                        "tags": ["pe_cd", "reference"],
                        "summary": "Official pe_cd reference",
                        "sha256": sha_ref,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            # Searching for command "pe_cd" triggers command root + reference boost vs what's new penalty
            s_res = knowledge.search_knowledge("pe_cd", knowledge_dir=kdir)
            self.assertTrue(s_res["ok"])
            self.assertEqual(len(s_res["results"]), 2)
            self.assertEqual(s_res["results"][0]["document_id"], "pe_cd_reference")
            self.assertEqual(s_res["results"][1]["document_id"], "pe_cd_whats_new")
            # Score penalty difference should be substantial (>100 points due to -180 penalty and +130 ref boost)
            self.assertGreater(s_res["results"][0]["score"] - s_res["results"][1]["score"], 100)

    def test_exact_command_and_symbol_scoring(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            body_exact = "# Layer Command\n\nTo rescale all axes, use `layer -a` immediately.\n"
            body_scattered = "# General Layers\n\nConfigure layer settings. Option a is available.\n"
            _, sha_exact = _write_doc(kdir, "manuals/layer_exact.md", body_exact)
            _, sha_scattered = _write_doc(kdir, "manuals/layer_scattered.md", body_scattered)

            manifest = {
                "documents": [
                    {
                        "document_id": "layer_scattered",
                        "title": "Layer General",
                        "collection": "manuals",
                        "path": "manuals/layer_scattered.md",
                        "tags": ["layer"],
                        "summary": "Scattered",
                        "sha256": sha_scattered,
                    },
                    {
                        "document_id": "layer_exact",
                        "title": "Layer Command Options",
                        "collection": "manuals",
                        "path": "manuals/layer_exact.md",
                        "tags": ["layer"],
                        "summary": "Exact syntax",
                        "sha256": sha_exact,
                    },
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            res = knowledge.search_knowledge("layer -a", knowledge_dir=kdir)
            self.assertTrue(res["ok"])
            self.assertEqual(res["results"][0]["document_id"], "layer_exact")
            self.assertIn("layer -a", res["results"][0]["snippet"])

    def test_heading_bound_read_offset_and_excerpt(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            content = (
                "# Document Title\n\n"
                "Introduction paragraph with general information.\n\n"
                "## Section Alpha\n\n"
                "First alpha paragraph.\n\n"
                "Second alpha paragraph.\n\n"
                "## Section Beta\n\n"
                "Beta lead paragraph.\n\n"
                "Specialized targeted paragraph discussing Gaussian peak fitting parameters.\n\n"
                "Beta closing notes.\n"
            )
            _, sha = _write_doc(kdir, "curated/doc_sections.md", content)
            manifest = {
                "documents": [
                    {
                        "document_id": "sec_doc",
                        "title": "Document Title",
                        "collection": "guides",
                        "path": "curated/doc_sections.md",
                        "tags": ["sections"],
                        "summary": "Test sections",
                        "sha256": sha,
                    }
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            res = knowledge.search_knowledge("Gaussian peak fitting", knowledge_dir=kdir)
            self.assertTrue(res["ok"])
            self.assertEqual(len(res["results"]), 1)
            hit = res["results"][0]
            self.assertEqual(hit["document_id"], "sec_doc")
            self.assertEqual(hit["matched_heading"], "Section Beta")
            offset = hit["offset"]

            # Content starting at offset must contain the targeted paragraph
            sliced = content[offset:]
            self.assertTrue(sliced.startswith("Specialized targeted paragraph"))

            # Calling read_document with offset starts directly at the matched paragraph
            read_res = knowledge.read_document("sec_doc", offset=offset, knowledge_dir=kdir)
            self.assertTrue(read_res["ok"])
            self.assertTrue(read_res["content"].startswith("Specialized targeted paragraph"))

    def test_bundled_knowledge_manifest_and_guides_verify(self) -> None:
        repo_knowledge = Path(__file__).resolve().parent.parent / "knowledge"
        listed_guides = knowledge.list_documents(collection="guides", knowledge_dir=repo_knowledge)
        self.assertTrue(listed_guides["ok"], listed_guides.get("error"))
        self.assertEqual(listed_guides["count"], 6)

        listed_all = knowledge.list_documents(knowledge_dir=repo_knowledge)
        self.assertTrue(listed_all["ok"], listed_all.get("error"))
        self.assertEqual(listed_all["count"], 6)

        for doc in listed_guides["documents"]:
            read_res = knowledge.read_document(doc["document_id"], knowledge_dir=repo_knowledge)
            self.assertTrue(read_res["ok"], f"{doc['document_id']}: {read_res.get('error')}")
            self.assertGreater(read_res["total_chars"], 100)

    def test_start_background_warmup_is_idempotent_and_safe(self) -> None:
        import time

        with tempfile.TemporaryDirectory() as tmp:
            kdir = Path(tmp)
            doc_path = kdir / "doc.md"
            content = "# Warmup Doc\n\nBackground warmup builds postings cleanly.\n"
            doc_path.write_text(content, encoding="utf-8")
            sha = knowledge._sha256_bytes(content.encode("utf-8"))
            manifest = {
                "documents": [
                    {
                        "document_id": "warmup_doc",
                        "title": "Warmup Doc",
                        "path": "doc.md",
                        "sha256": sha,
                        "collection": "manuals",
                    }
                ]
            }
            (kdir / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

            knowledge.clear_cache()
            started = knowledge.start_background_warmup(kdir)
            self.assertTrue(started)

            resolved = kdir.resolve()
            built = False
            for _ in range(100):
                with knowledge._CACHE_LOCK:
                    idx = knowledge._INDEX_CACHE.get(resolved)
                    if idx is not None and idx.postings_built:
                        built = True
                        break
                time.sleep(0.02)
            self.assertTrue(built)

            # Second call is a no-op once postings are built
            self.assertFalse(knowledge.start_background_warmup(kdir))

            # Missing directory / manifest must not raise
            missing = kdir / "does_not_exist"
            knowledge.start_background_warmup(missing)
            thread = knowledge._WARMUP_THREADS.get(missing.resolve())
            if thread is not None:
                thread.join(timeout=2.0)

    def test_local_knowledge_merges_bundled_curated_quirks(self) -> None:
        import os
        from unittest.mock import patch

        from originpro_mcp import config

        with tempfile.TemporaryDirectory() as tmp:
            local_kdir = Path(tmp)
            manual_path, manual_sha = _write_doc(
                local_kdir,
                "manuals/labtalk_plot.md",
                "# Plot Command\n\nOfficial plot reference manual.\n",
            )
            stale_path, stale_sha = _write_doc(
                local_kdir,
                "curated/labtalk_essentials.md",
                "# Stale Guide\n\nOld local copy without newer updates.\n",
            )
            _ = (manual_path, stale_path)
            local_manifest = {
                "version": 1,
                "documents": [
                    {
                        "document_id": "manual_plot",
                        "title": "Plot Command",
                        "collection": "manuals",
                        "path": "manuals/labtalk_plot.md",
                        "tags": ["plot"],
                        "summary": "Plot manual",
                        "sha256": manual_sha,
                    },
                    {
                        "document_id": "labtalk_essentials",
                        "title": "Stale LabTalk Essentials",
                        "collection": "guides",
                        "path": "curated/labtalk_essentials.md",
                        "tags": ["labtalk"],
                        "summary": "Stale",
                        "sha256": stale_sha,
                    },
                ],
            }
            (local_kdir / "manifest.json").write_text(
                json.dumps(local_manifest), encoding="utf-8"
            )

            knowledge.clear_cache()
            with patch.dict(os.environ, {config.ORIGIN_KNOWLEDGE_DIR_ENV: str(local_kdir)}):
                quirks_list = knowledge.list_documents(collection="quirks")
                self.assertTrue(quirks_list["ok"])
                self.assertGreaterEqual(quirks_list["count"], 1)
                self.assertTrue(
                    any(d["document_id"] == "origin_labtalk_quirks" for d in quirks_list["documents"])
                )

                hit_legend = knowledge.search_knowledge("legend", collection="quirks")
                self.assertTrue(hit_legend["ok"])
                self.assertGreaterEqual(hit_legend["count"], 1)

                hit_mp = knowledge.search_knowledge("Master Page", collection="quirks")
                self.assertTrue(hit_mp["ok"])
                self.assertGreaterEqual(hit_mp["count"], 1)

                # Local manual remains searchable
                hit_manual = knowledge.search_knowledge("Plot Command", collection="manuals")
                self.assertTrue(hit_manual["ok"])
                self.assertGreaterEqual(hit_manual["count"], 1)

                # Bundled guide takes precedence over stale local guide with same document_id
                read_ess = knowledge.read_document("labtalk_essentials")
                self.assertTrue(read_ess["ok"])
                self.assertNotIn("Stale Guide", read_ess["content"])
                self.assertIn("LabTalk", read_ess["content"])

                # Bundled quirks guide reads directly and is searchable by document_id in collection='all'
                read_quirks = knowledge.read_document("origin_labtalk_quirks")
                self.assertTrue(read_quirks["ok"])
                self.assertIn("Master Page", read_quirks["content"])

                hit_by_id = knowledge.search_knowledge("origin_labtalk_quirks", collection="all")
                self.assertTrue(hit_by_id["ok"])
                self.assertGreaterEqual(hit_by_id["count"], 1)
                self.assertEqual(hit_by_id["results"][0]["document_id"], "origin_labtalk_quirks")


if __name__ == "__main__":
    unittest.main()
