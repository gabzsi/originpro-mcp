"""Unit tests for scripts/update_knowledge.py manifest generation and SHA-256 validation."""

from __future__ import annotations

import hashlib
import importlib.util
import json
import tempfile
import unittest
from pathlib import Path

from originpro_mcp import config, knowledge

_SCRIPT_PATH = config.repo_root() / "scripts" / "update_knowledge.py"
_SPEC = importlib.util.spec_from_file_location("update_knowledge", _SCRIPT_PATH)
assert _SPEC is not None and _SPEC.loader is not None
update_knowledge = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(update_knowledge)


class TestUpdateKnowledge(unittest.TestCase):
    def test_build_bundle_and_sha256_validation_in_temp_dir(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fake_origin = root / "Origin2025"
            xf_dir = fake_origin / "X-Functions" / "Fitting"
            xf_dir.mkdir(parents=True)
            (xf_dir / "fitLR.oxf").write_text(
                """<?xml version="1.0" encoding="utf-8"?>
<OriginXF>
  <XFname>fitLR</XFname>
  <xFdescription>Linear regression fitting</xFdescription>
  <category>Fitting</category>
  <subcategory>Linear</subcategory>
  <syntax>fitLR iy:=[Book1]Sheet1!B</syntax>
  <vars>
    <var><name>iy</name><type>XYRange</type><io>0</io><valdata></valdata><description>Input XY data</description></var>
  </vars>
</OriginXF>
""",
                encoding="utf-8",
            )

            fdf_dir = fake_origin / "FitFunc"
            fdf_dir.mkdir(parents=True)
            (fdf_dir / "Gauss.fdf").write_text(
                """[General Information]
Function Name = Gauss
Brief Description = Gaussian peak function
Function Type = User-Defined
Number Of Parameters = 4

[Fitting Parameters]
Names = y0, xc, w, A
Meanings = offset, center, width, area

[Formula]
y = y0 + (A/(w*sqrt(PI/2)))*exp(-2*((x-xc)/w)^2)
""",
                encoding="utf-8",
            )

            (fake_origin / "Scatter.otp").write_text("otp", encoding="utf-8")
            (fake_origin / "Origin.otw").write_text("otw", encoding="utf-8")
            (fake_origin / "Origin.otm").write_text("otm", encoding="utf-8")
            (fake_origin / "template.xml").write_text(
                "<Templates><Category Label='Basic'><Template Name='Scatter.otp'/></Category></Templates>",
                encoding="utf-8",
            )

            fake_pkg = root / "originpro_pkg"
            fake_pkg.mkdir(parents=True)
            (fake_pkg / "sample.py").write_text(
                '''"""Sample originpro module."""

class SampleBook:
    """Represents a sample workbook."""

    def add_sheet(self, name: str = "") -> str:
        """Add a sheet."""
        return name

def attach() -> bool:
    """Attach to Origin."""
    return True
''',
                encoding="utf-8",
            )

            out_dir = root / "bundle_out"
            summary = update_knowledge.build_bundle(
                out_dir,
                origin_dir=fake_origin,
                python_pkg_dir=fake_pkg,
            )

            self.assertEqual(summary["guides"], 6)
            self.assertGreaterEqual(summary["manuals"], 5)
            self.assertEqual(summary["breakdown"]["python_api"], 1)
            self.assertEqual(summary["breakdown"]["xfunctions"], 1)
            self.assertEqual(summary["breakdown"]["fitfunc"], 1)
            self.assertEqual(summary["breakdown"]["templates"], 2)

            manifest_path = out_dir / "manifest.json"
            self.assertTrue(manifest_path.is_file())
            actual_manifest_sha = hashlib.sha256(manifest_path.read_bytes()).hexdigest().upper()
            self.assertEqual(actual_manifest_sha, summary["manifest_sha256"])

            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            self.assertEqual(manifest["bundle"]["bundle_sha256"], summary["bundle_sha256"])

            # Verify every file hash and knowledge.py integration
            for doc in manifest["documents"]:
                fpath = out_dir / doc["path"]
                self.assertTrue(fpath.is_file(), doc["path"])
                self.assertEqual(hashlib.sha256(fpath.read_bytes()).hexdigest(), doc["sha256"])

            knowledge.clear_cache()
            listed = knowledge.list_documents(knowledge_dir=out_dir)
            self.assertTrue(listed["ok"])
            self.assertEqual(listed["count"], summary["guides"] + summary["manuals"])

            search_res = knowledge.search_knowledge("Gauss", collection="manuals", knowledge_dir=out_dir)
            self.assertTrue(search_res["ok"])
            self.assertGreaterEqual(search_res["count"], 1)

            read_res = knowledge.read_document("manual_fitfunc_e_h", knowledge_dir=out_dir)
            self.assertTrue(read_res["ok"])
            self.assertIn("Gaussian peak function", read_res["content"])

    def test_refuses_to_overwrite_curated_knowledge_dir(self) -> None:
        repo = config.repo_root()
        with self.assertRaises(ValueError):
            update_knowledge._ensure_output_safe(repo, repo / "knowledge")
        with self.assertRaises(ValueError):
            update_knowledge._ensure_output_safe(repo, repo)

    def test_html_to_markdown_converter_strips_clutter_and_formats_markdown(self) -> None:
        raw_html = """<!DOCTYPE html>
<html>
<head>
<title>plotxy - OriginLab Documentation</title>
<style>
.toc { color: #333; }
</style>
<script>
window.onload = function() { console.log("init"); };
</script>
</head>
<body>
<div id="doc-nav-data" style="display:none;">{"tree": [1,2,3]}</div>
<h1><span class="mw-headline">Plotxy X-Function</span><span class="mw-editsection">[<a href="/edit">edit</a>]</span></h1>
<div id="toc" class="toc">
  <div id="toctitle"><h2>Contents</h2></div>
  <ul><li><a href="#Syntax">Syntax</a></li></ul>
</div>
<p>The <b>plotxy</b> X-Function creates a 2D line or scatter plot from designated worksheet columns.</p>
<h2>Syntax<span class="mw-editsection">[<a href="/edit">edit</a>]</span></h2>
<pre class="lt">
plotxy iy:=[Book1]Sheet1!(1,2) plot:=200;
layer -a;
</pre>
<p>For Python automation, use <code>originpro</code>:</p>
<pre class="python">
import originpro as op
gl = op.new_graph()
</pre>
<h2>Command Options</h2>
<table>
  <tr><th>Argument</th><th>Type</th><th>Description</th></tr>
  <tr><td>iy</td><td>XYRange</td><td>Input XY range</td></tr>
  <tr><td>plot</td><td>int</td><td>Plot style code</td></tr>
</table>
<ul>
  <li>Use option <code>plot:=200</code> for line plot.</li>
  <li>Use option <code>plot:=201</code> for scatter plot.</li>
</ul>
<div style="display:none">Hidden metadata footer</div>
<p>See also <a href="https://docs.originlab.com/labtalk/en/Script.html">LabTalk Scripting Guide</a>.</p>
</body>
</html>
"""
        parser = update_knowledge.MediaWikiToMarkdown()
        parser.feed(raw_html)
        md = parser.get_markdown()

        # Title verification
        self.assertEqual(parser.title, "Plotxy X-Function")

        # Verify stripped clutter: TOC, mw-editsection, scripts, styles, doc-nav-data, display:none
        self.assertNotIn("Contents", md)
        self.assertNotIn("[edit]", md)
        self.assertNotIn("console.log", md)
        self.assertNotIn("color: #333", md)
        self.assertNotIn("doc-nav-data", md)
        self.assertNotIn('{"tree": [1,2,3]}', md)
        self.assertNotIn("Hidden metadata footer", md)

        # Verify headings
        self.assertIn("# Plotxy X-Function", md)
        self.assertIn("## Syntax", md)
        self.assertIn("## Command Options", md)

        # Verify bold, inline code, and links
        self.assertIn("**plotxy**", md)
        self.assertIn("`originpro`", md)
        self.assertIn("[LabTalk Scripting Guide](https://docs.originlab.com/labtalk/en/Script.html)", md)

        # Verify syntax highlighted code blocks
        self.assertIn("```labtalk\nplotxy iy:=[Book1]Sheet1!(1,2) plot:=200;\nlayer -a;\n```", md)
        self.assertIn("```python\nimport originpro as op\ngl = op.new_graph()\n```", md)

        # Verify table formatting
        self.assertIn("| Argument | Type | Description |", md)
        self.assertIn("| --- | --- | --- |", md)
        self.assertIn("| iy | XYRange | Input XY range |", md)
        self.assertIn("| plot | int | Plot style code |", md)

        # Verify list items
        self.assertIn("- Use option `plot:=200` for line plot.", md)
        self.assertIn("- Use option `plot:=201` for scatter plot.", md)

    def test_offline_only_manifest_build_and_synthetic_book_zip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fake_origin = root / "Origin2025"
            fake_origin.mkdir(parents=True)
            fake_pkg = root / "originpro_pkg"
            fake_pkg.mkdir(parents=True)

            out_dir = root / "offline_bundle"
            cache_dir = root / "cache"
            cache_dir.mkdir(parents=True)

            # 1. Test offline_only=True: resolves books to empty list, performs no network requests
            summary = update_knowledge.build_bundle(
                out_dir,
                origin_dir=fake_origin,
                python_pkg_dir=fake_pkg,
                books=["labtalk", "python"],
                offline_only=True,
                cache_dir=cache_dir,
            )
            self.assertEqual(summary["guides"], 6)
            self.assertEqual(summary["manuals"], 0)
            self.assertEqual(summary["total_documents"], 6)
            manifest_path = out_dir / "manifest.json"
            self.assertTrue(manifest_path.is_file())

            # 2. Test synthetic book zip extraction via _generate_online_book_manuals
            zip_path = cache_dir / "labtalk.zip"
            import io
            import zipfile

            bio = io.BytesIO()
            with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr(
                    "labtalk-main/en/Commands/Plotxy.html",
                    """<h1>Plotxy Command</h1>
<div id="toc">TOC</div>
<p>Syntax: <code>plotxy iy:=(1,2)</code></p>
<pre class="lt">plotxy iy:=(1,2);</pre>
""",
                )
                z.writestr(
                    "labtalk-main/en/Commands/Layer.html",
                    """<h1>Layer Command</h1>
<span class="mw-editsection">[edit]</span>
<p>Syntax: <code>layer -a</code></p>
<pre class="lt">layer -a;</pre>
""",
                )
            zip_path.write_bytes(bio.getvalue())

            stage_dir = root / "stage"
            stage_dir.mkdir(parents=True)
            used_ids: set[str] = set()
            docs = update_knowledge._generate_online_book_manuals(
                "labtalk",
                zip_path,
                stage_dir,
                used_ids,
            )
            self.assertEqual(len(docs), 2)
            doc_titles = [d["title"] for d in docs]
            self.assertIn("Plotxy Command", doc_titles)
            self.assertIn("Layer Command", doc_titles)

            for d in docs:
                self.assertEqual(d["knowledge_tier"], "core-reference")
                self.assertEqual(d["knowledge_category"], "labtalk")
                target_file = stage_dir / d["path"]
                self.assertTrue(target_file.is_file())
                self.assertEqual(hashlib.sha256(target_file.read_bytes()).hexdigest(), d["sha256"])


if __name__ == "__main__":
    unittest.main()
