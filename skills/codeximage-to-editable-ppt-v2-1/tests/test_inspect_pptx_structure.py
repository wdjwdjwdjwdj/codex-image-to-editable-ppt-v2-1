"""Synthetic, offline tests; never use a customer deck or real imagery."""
import base64
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "inspect_pptx_structure.py"
sys.path.insert(0, str(SCRIPT.parent))
from inspect_pptx_structure import DeckError, inspect

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
PX = 10000
PY = 6000
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg==")


def rel(k, typ, target, external=False):
    mode = ' TargetMode="External"' if external else ""
    return f'<Relationship Id="{k}" Type="{R}/{typ}" Target="{target}"{mode}/>'


def rels(*data):
    return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(data) + '</Relationships>'


def slide(body, bg=""):
    return f'<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}" xmlns:c="{C}"><p:cSld>{bg}<p:spTree>{body}</p:spTree></p:cSld></p:sld>'


def xfrm(x, y, w, h, rot=0):
    return f'<a:xfrm rot="{rot}"><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'


def pic(x, y, w, h, rid="im", rot=0, vector=False):
    svg = '<a:extLst><a:ext uri="fixture"><svgBlip xmlns="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="vs"/></a:ext></a:extLst>' if vector else ""
    return f'<p:pic><p:blipFill><a:blip r:embed="{rid}">{svg}</a:blip></p:blipFill><p:spPr>{xfrm(x,y,w,h,rot)}</p:spPr></p:pic>'


def text_shape(value):
    return f'<p:sp><p:txBody><a:p><a:r><a:t>{value}</a:t></a:r></a:p></p:txBody></p:sp>'


class InspectionTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.file = Path(self.tmp.name) / "test.pptx"

    def deck(self, bodies, charts=False, extra=None, slide_rels=None):
        ids = "".join(f'<p:sldId id="{256+i}" r:id="r{i}"/>' for i in range(len(bodies)))
        items = {
            "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/></Types>',
            "_rels/.rels": rels(rel("root", "officeDocument", "ppt/presentation.xml")),
            "ppt/presentation.xml": f'<p:presentation xmlns:p="{P}" xmlns:r="{R}"><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="{PX}" cy="{PY}"/></p:presentation>',
            "ppt/_rels/presentation.xml.rels": rels(*(rel(f"r{i}", "slide", f"slides/slide{90-i}.xml") for i in range(len(bodies)))),
            "ppt/media/img.png": PNG,
        }
        for i, body in enumerate(bodies):
            number = 90-i
            items[f"ppt/slides/slide{number}.xml"] = body
            current = [rel("im", "image", "../media/img.png")]
            if charts:
                current.append(rel("c1", "chart", "../charts/chart1.xml"))
            if slide_rels:
                current += slide_rels
            items[f"ppt/slides/_rels/slide{number}.xml.rels"] = rels(*current)
        if charts:
            items.update({
                "ppt/charts/chart1.xml": f'<c:chartSpace xmlns:c="{C}" xmlns:r="{R}"><c:externalData r:id="data"/></c:chartSpace>',
                "ppt/charts/_rels/chart1.xml.rels": rels(rel("data", "package", "../embeddings/Fictional%20Workbook.xlsx")),
                "ppt/embeddings/Fictional Workbook.xlsx": b"synthetic workbook part; not opened",
            })
        if extra:
            items.update(extra)
        with zipfile.ZipFile(self.file, "w", zipfile.ZIP_DEFLATED) as package:
            for name, value in items.items():
                package.writestr(name, value)

    def test_native_content_counts_and_slide_order(self):
        table = '<p:graphicFrame><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>保密测试文字</a:t></a:r></a:p></a:txBody></a:tc><a:tc/></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
        chart = '<p:graphicFrame><a:graphic><a:graphicData><c:chart r:id="c1"/></a:graphicData></a:graphic></p:graphicFrame>'
        self.deck([slide(text_shape("你好") + text_shape(" ") + table + chart), slide(pic(0, 0, PX, PY))], charts=True)
        report = inspect(self.file)
        s, b = report["slides"]
        self.assertEqual((1, 1, 2, 1, 1, 1), (s["native_text_objects"], s["native_tables"],
                         s["native_table_cells"], s["nonempty_table_cells"], s["native_charts"],
                         s["charts_with_embedded_workbook"]))
        self.assertEqual(2, b["slide"])
        self.assertEqual(1.0, b["raster_geometry"][0]["canvas_box_fraction"])
        self.assertNotIn("保密测试文字", json.dumps(report, ensure_ascii=False))
        self.assertNotIn("你好", json.dumps(report, ensure_ascii=False))

    def test_large_bitmap_is_flagged_even_with_native_title(self):
        self.deck([slide(pic(0, 0, PX, PY) + text_shape("One overlay title"))])
        report = inspect(self.file)
        self.assertEqual(1, report["slides"][0]["native_text_objects"])
        self.assertEqual(["large_raster_requires_review"], report["slides"][0]["review_flags"])
        p = subprocess.run([sys.executable, SCRIPT, self.file, "--fail-on-review"], text=True, capture_output=True)
        self.assertEqual(1, p.returncode, p.stderr)
        self.assertTrue(json.loads(p.stdout)["review_required"])
        p = subprocess.run([sys.executable, SCRIPT, self.file], text=True, capture_output=True)
        self.assertEqual(0, p.returncode, p.stderr)

    def test_two_smaller_rasters_tiling_canvas_are_flagged_for_review(self):
        self.deck([slide(pic(0, 0, PX//2, PY) + pic(PX//2, 0, PX//2, PY) + text_shape("Native title"))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual([.5, .5], [e["canvas_box_fraction"] for e in s["raster_geometry"]])
        self.assertEqual(1.0, s["axis_aligned_raster_union_fraction"])
        self.assertEqual(["raster_mosaic_candidate_requires_review"], s["review_flags"])

    def test_overlapped_bitmap_boxes_are_not_double_counted_as_mosaic(self):
        self.deck([slide(pic(0, 0, PX//2, PY) + pic(0, 0, PX//2, PY))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(.5, s["axis_aligned_raster_union_fraction"])
        self.assertEqual([], s["review_flags"])

    def test_box_union_counts_overlaps_in_two_dimensions(self):
        self.deck([slide(pic(0, 0, PX*3//4, PY*3//4) + pic(PX//4, PY//4, PX*3//4, PY*3//4))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(.875, s["axis_aligned_raster_union_fraction"])
        self.assertEqual([], s["review_flags"])

    def test_rotated_box_not_in_axis_aligned_candidate_union(self):
        self.deck([slide(pic(0, 0, PX//2, PY//2, rot=45*60000))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(0.0, s["axis_aligned_raster_union_fraction"])
        self.assertGreater(s["raster_geometry"][0]["canvas_box_fraction"], .0)

    def test_nested_rotated_tiles_cannot_be_reported_as_fully_checked(self):
        # The 12k square centered on (5000, 3000) rotates to a diamond
        # whose half diagonal is 8485 > 5000 + 3000, covering the whole
        # slide. A line through that center splits visible area in half.
        outer = ('<p:grpSp><p:grpSpPr><a:xfrm rot="2700000" flipH="1">'
                 '<a:off x="-1000" y="-3000"/><a:ext cx="12000" cy="12000"/>'
                 '<a:chOff x="0" y="0"/><a:chExt cx="1200" cy="1200"/>'
                 '</a:xfrm></p:grpSpPr>')
        inner = ('<p:grpSp><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
                 '<a:ext cx="1200" cy="1200"/><a:chOff x="100" y="40"/>'
                 '<a:chExt cx="600" cy="600"/></a:xfrm></p:grpSpPr>')
        self.deck([slide(outer + inner + pic(100, 40, 300, 600) +
                         pic(400, 40, 300, 600) + '</p:grpSp></p:grpSp>')])
        report = inspect(self.file, threshold=1.0)
        s = report["slides"][0]
        self.assertEqual([.5, .5], [r["canvas_box_fraction"] for r in s["raster_geometry"]])
        self.assertEqual(0.0, s["axis_aligned_raster_union_fraction"])
        self.assertTrue(report["review_required"], s)
        self.assertEqual(1.0, s["raster_union_upper_bound_fraction"])
        self.assertEqual(["non_axis_aligned_raster_union_requires_review"], s["review_flags"])
        p = subprocess.run([sys.executable, SCRIPT, self.file, "--fail-on-review", "--large-raster-fraction", "1"],
                           text=True, capture_output=True)
        self.assertEqual(1, p.returncode, p.stderr)

    def test_mixed_axis_and_rotated_tiles_use_bound_not_exact_union(self):
        self.deck([slide(pic(0, 0, PX//2, PY) + pic(0, 0, PX//2, PY, rot=10*60000))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(.5, s["axis_aligned_raster_union_fraction"])
        self.assertGreaterEqual(s["raster_union_upper_bound_fraction"], .95)
        self.assertEqual(["non_axis_aligned_raster_union_requires_review"], s["review_flags"])

    def test_small_rotated_images_cannot_reach_threshold(self):
        self.deck([slide(pic(4000, 2000, 1000, 1000, rot=45*60000) +
                         pic(5000, 3000, 1000, 1000, rot=60*60000))])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(0.0, s["axis_aligned_raster_union_fraction"])
        self.assertAlmostEqual(1/30, s["raster_union_upper_bound_fraction"], places=6)
        self.assertEqual([], s["review_flags"])

    def test_box_limit_explicitly_marks_mosaic_check_incomplete(self):
        n = 257
        self.deck([slide(pic(0, 0, PX//8, PY//8) * n)])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(n, s["raster_objects"])
        self.assertIsNone(s["axis_aligned_raster_union_fraction"])
        self.assertIsNone(s["raster_union_upper_bound_fraction"])
        self.assertEqual(["raster_mosaic_not_checked_over_limit"], s["review_flags"])

    def test_clip_before_raster_coverage(self):
        self.deck([slide(pic(-9000, 0, PX, PY))])
        s = inspect(self.file)["slides"][0]
        self.assertAlmostEqual(.1, s["raster_geometry"][0]["canvas_box_fraction"])
        self.assertEqual([], s["review_flags"])

    def test_rotate_without_mistaking_bounds_for_slide_cover(self):
        self.deck([slide(pic(0, 0, PX, PY, rot=90*60000))])
        self.assertAlmostEqual(.6, inspect(self.file)["slides"][0]["raster_geometry"][0]["canvas_box_fraction"])

    def test_group_child_coordinates_are_scaled(self):
        g = '<p:grpSp><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10000" cy="6000"/><a:chOff x="100" y="40"/><a:chExt cx="1000" cy="600"/></a:xfrm></p:grpSpPr>'
        self.deck([slide(g + pic(100, 40, 1000, 600) + '</p:grpSp>')])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(1.0, s["raster_geometry"][0]["canvas_box_fraction"])

    def test_background_is_detected_and_svg_fallback_is_not_counted_as_raster(self):
        bg = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="im"/></a:blipFill></p:bgPr></p:bg>'
        self.deck([slide(pic(0, 0, PX, PY, vector=True), bg)], extra={"ppt/media/vector.svg": b"<svg/>"},
                  slide_rels=[rel("vs", "image", "../media/vector.svg")])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(1, s["vector_objects"])
        self.assertEqual("slide_background", s["raster_geometry"][0]["object"])
        self.assertEqual(1, s["raster_objects"])

    def test_external_broken_and_unknown_links_are_not_opened(self):
        self.deck([slide(pic(0, 0, PX, PY, rid="ex") + pic(0, 0, PX, PY, rid="unknown"))],
                  extra={"ppt/media/unknown.xyz": b"don't decode"}, slide_rels=[
                      rel("ex", "image", "https://example.invalid/never-fetched.png", True),
                      rel("unknown", "image", "../media/unknown.xyz"),
                  ])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(["unknown_image_reference", "unresolved_image_reference"], s["review_flags"])
        self.assertEqual(0, s["raster_objects"])

    def test_empty_canvas_is_not_claimed_to_have_editable_text(self):
        self.deck([slide("")])
        self.assertFalse(inspect(self.file)["review_required"])
        self.assertEqual(0, inspect(self.file)["slides"][0]["native_text_objects"])

    def test_missing_transform_flags_unknown_geometry(self):
        self.deck([slide('<p:pic><p:blipFill><a:blip r:embed="im"/></p:blipFill></p:pic>')])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(["raster_coverage_unknown"], s["review_flags"])
        self.assertIsNone(s["raster_geometry"][0]["canvas_box_fraction"])
        self.assertIsNone(s["raster_union_upper_bound_fraction"])

    def test_external_rel_is_not_a_chart_and_problems_are_explicit(self):
        chart = '<p:graphicFrame><a:graphic><a:graphicData><c:chart r:id="c1"/></a:graphicData></a:graphic></p:graphicFrame>'
        self.deck([slide(chart)], slide_rels=[rel("c1", "chart", "https://example.invalid/never-fetched.xml", True)])
        s = inspect(self.file)["slides"][0]
        self.assertEqual(0, s["native_charts"])
        self.assertEqual(["unresolved_chart_reference"], s["review_flags"])

    def test_archive_duplicates_are_rejected(self):
        self.deck([slide("")])
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            with zipfile.ZipFile(self.file, "a") as package:
                package.writestr("ppt/presentation.xml", "duplicate")
        with self.assertRaisesRegex(DeckError, "duplicate"):
            inspect(self.file)

    def test_invalid_package_and_cli_failure(self):
        self.file.write_bytes(b"Not a zip file.")
        p = subprocess.run([sys.executable, SCRIPT, self.file], text=True, capture_output=True)
        self.assertEqual(2, p.returncode)
        self.assertEqual("", p.stdout)
        self.assertIn("Cannot inspect presentation", p.stderr)


if __name__ == "__main__":
    unittest.main()
