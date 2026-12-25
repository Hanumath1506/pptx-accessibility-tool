"""Run with: python -m unittest test_tool   (uses a fake Gemini, nothing is sent anywhere)"""
import hashlib, http.server, io, json, os, shutil, subprocess, sys, tempfile, threading, unittest, zipfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import fixes
HERE = Path(__file__).resolve().parent
URL = "https://www.quora.com/What-is-a-good-language"


def png(color, text="x"):
    im = Image.new("RGB", (200, 120), color)
    ImageDraw.Draw(im).text((20, 40), text, fill="black")
    b = io.BytesIO()
    im.save(b, "PNG")
    b.seek(0)
    return b


def textbox(s, text, top, size=None, color=None, left=1.0):
    tb = s.shapes.add_textbox(Inches(left), Inches(top), Inches(4), Inches(.5))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = text
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return tb


def deck():
    p = Presentation()
    blank, only = p.slide_layouts[6], p.slide_layouts[5]
    s = p.slides.add_slide(blank)                                   # 1 heading, links
    textbox(s, "Real heading", .3, 32)
    tb = textbox(s, f"See {URL}, and also ", 2)
    para = tb.text_frame.paragraphs[0]
    for t in ("https://youtu.be/ab", "c123 (video) end"):           # address split over two runs
        para.add_run().text = t
    r = tb.text_frame.add_paragraph().add_run()
    r.text, r.hyperlink.address = "http://old.example.com/x", "https://real.example.com/target"
    r = tb.text_frame.add_paragraph().add_run()
    r.text, r.hyperlink.address = "www.example.com/my-page[08:34]| end", "https://example.com/my-page/"
    for _ in range(2):                                              # 2, 3 repeated titles
        s = p.slides.add_slide(only)
        s.shapes.title.text = "Same"
        s.shapes.title.left, s.shapes.title.top, s.shapes.title.width, s.shapes.title.height = -2000000, 100000, 2600000, 600000
        s.shapes.add_picture(png("red"), Inches(1), Inches(2), Inches(3))
    s = p.slides.add_slide(blank)                                   # 4 no clear heading
    textbox(s, "one", 1); textbox(s, "two", 2)
    s.shapes.add_picture(png("blue"), 0, 0, p.slide_width, p.slide_height)._element.nvPicPr.cNvPr.set("descr", "A real human description")
    s = p.slides.add_slide(only)                                    # 5 table, chart, contrast
    s.shapes.title.text = "Data"
    t = s.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(3), Inches(1)).table
    for i, v in enumerate(("Name", "Score", "Ann", "5")):
        t.cell(i // 2, i % 2).text = v
    t.first_row = False
    cd = CategoryChartData(); cd.categories = ["Q1", "Q2"]; cd.add_series("Sales", (1, 2.5))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(4), Inches(3), Inches(2), cd)
    textbox(s, "pale", 6.6, 12, "CCCCCC")
    s = p.slides.add_slide(p.slide_layouts[1])                      # 6 heading in a text box, bullets sized by the layout
    s.shapes.title._element.getparent().remove(s.shapes.title._element)
    s.placeholders[1].text = "a bullet"
    textbox(s, "Power", .1, 40)
    s = p.slides.add_slide(only)                                    # 7 title disconnected from the layout
    s.shapes.title.text = "Lost title"
    s.shapes.title._element.xpath(".//p:ph")[0].set("idx", "4294967295")
    textbox(s, "bigger text", 3, 60)
    textbox(p.slides.add_slide(blank), "Only text", 4)              # 8
    return p


class Tool(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.app = self.dir / "app"                                 # a copy, so the real library and key are untouched
        self.app.mkdir()
        for f in ("accessible.py", "fixes.py", "gemini.py", "pages.py"):
            shutil.copy(HERE / f, self.app)
        self.src = self.dir / "my decks"
        (self.src / "week 1").mkdir(parents=True)
        deck().save(self.src / "week 1" / "A.pptx")
        self.out = self.dir / "ACC_my decks"

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def go(self, *args, env=None):
        return subprocess.run([sys.executable, str(self.app / "accessible.py"), *map(str, args)], capture_output=True, text=True,
                              encoding="utf-8", stdin=subprocess.DEVNULL, env={**os.environ, "ACC_PAUSE": "0.01", **(env or {})})

    def result(self):
        return Presentation(self.out / "week 1" / "ACC_A.pptx")

    def alts(self, p, n):
        return [e.get("descr") for e in p.slides[n - 1]._element.xpath(".//p:pic/p:nvPicPr/p:cNvPr")]

    def fake(self, handler):
        seen = []

        class H(http.server.BaseHTTPRequestHandler):
            def do_POST(self):
                body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
                seen.append(body)
                code, data = handler(body, len(seen))
                data = json.dumps(data).encode()
                self.send_response(code); self.send_header("Content-Length", str(len(data))); self.end_headers(); self.wfile.write(data)

            def log_message(self, *a):
                pass
        srv = http.server.HTTPServer(("127.0.0.1", 0), H)
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        self.addCleanup(srv.server_close); self.addCleanup(srv.shutdown)
        return seen, {"ACC_GEMINI_URL": f"http://127.0.0.1:{srv.server_port}/", "GEMINI_API_KEY": "fake"}

    @staticmethod
    def good(body, _):
        n = sum(x["type"] == "image" for x in body["input"])
        pics = [dict(id=f"p{i + 1}", alt_text=f"Draft {i + 1} </script>", decorative=False, unsure=True) for i in range(n)]
        return 200, {"steps": [{"type": "thought"}, {"type": "model_output", "content": [{"type": "text", "text": json.dumps({"pictures": pics})}]}]}

    def test_fixes_and_original_untouched(self):
        f = self.src / "week 1" / "A.pptx"
        before = hashlib.sha256(f.read_bytes()).hexdigest()
        r = self.go(self.src)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(before, hashlib.sha256(f.read_bytes()).hexdigest())
        p = self.result()
        self.assertEqual(p.slides[0].shapes.title.text_frame.text, "Real heading")
        links = [(x.text, x.hyperlink.address) for s in p.slides[0].shapes for q in s.text_frame.paragraphs for x in q.runs if x.hyperlink.address]
        self.assertEqual(links, [("What is a good language (quora.com)", URL), ("YouTube video", "https://youtu.be/abc123"),
                                 ("http://old.example.com/x", "https://real.example.com/target"),
                                 ("My page (example.com)\u00a0", "https://example.com/my-page/"), ("[08:34]| end", "https://example.com/my-page/")])
        self.assertIn("the link goes to https://real.example.com/target", (self.out / "report.html").read_text(encoding="utf-8"))
        self.assertIn(", and also ", p.slides[0].shapes[1].text_frame.text)
        self.assertIn(" (video) end", p.slides[0].shapes[1].text_frame.text)
        self.assertEqual([p.slides[i].shapes.title.text_frame.text for i in (1, 2)], ["Same (1 of 2)", "Same (2 of 2)"])
        self.assertGreater(p.slides[1].shapes.title.left, 0)                   # a longer title stays on the slide
        self.assertIsNone(p.slides[3].shapes.title)
        self.assertEqual([p.slides[i].shapes.title.text_frame.text for i in (5, 6, 7)], ["Power", "Lost title", "Only text"])
        self.assertEqual(self.alts(p, 4), ["A real human description"])        # full-slide picture keeps its text
        self.assertEqual(self.alts(p, 2), [None])                              # never filled with filler
        d = [e.get("descr") for e in p.slides[4]._element.xpath(".//p:graphicFrame/p:nvGraphicFramePr/p:cNvPr")]
        self.assertTrue(any("Columns: Name, Score" in x for x in d) and any("Sales: Q1 1, Q2 2.5" in x for x in d), d)
        run = [x for s in p.slides[4].shapes if s.has_text_frame for q in s.text_frame.paragraphs for x in q.runs if x.text == "pale"][0]
        self.assertGreaterEqual(fixes.ratio([v / 255 for v in run.font.color.rgb], (1, 1, 1)), 4.5)
        report = (self.out / "report.html").read_text(encoding="utf-8")
        self.assertIn("Needs a person", report)

    def test_ai_then_approve(self):
        seen, env = self.fake(self.good)
        r = self.go(self.src, "--ai", env=env)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(len(seen), 0)                                         # nothing is sent without a yes
        r = self.go(self.src, "--ai", "--yes", env=env)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(sum(x["type"] == "image" for x in seen[0]["input"]), 1)   # repeated picture sent once
        self.assertIs(seen[0]["store"], False)
        self.assertEqual(self.alts(self.result(), 2), [None])                  # a draft is not used until approved
        self.go(self.src, "--ai", "--yes", env=env)
        self.assertEqual(len(seen), 1)                                         # drafts are remembered
        page = (self.out / "review.html").read_text(encoding="utf-8")
        data = json.loads(page.split("id=data>")[1].split("</script>")[0])
        ans = {i["key"]: dict(alt="Approved text", decorative=False) for i in data["items"]}
        self.assertEqual(len(ans), 2)                                          # one picture, one title
        f = self.dir / "answers.json"
        f.write_text(json.dumps({"answers": ans}), encoding="utf-8")
        empty = self.dir / "empty.json"
        empty.write_text('{"answers": {}}', encoding="utf-8")
        r = self.go(self.src, "--apply", empty)
        self.assertEqual(r.returncode, 1); self.assertIn("no approved answers", r.stderr)
        r = self.go(self.src, "--apply", f)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        p = self.result()
        self.assertEqual(self.alts(p, 2) + self.alts(p, 3), ["Approved text"] * 2)
        self.assertEqual(p.slides[3].shapes.title.text_frame.text, "Approved text")
        self.assertFalse((self.out / "review.html").exists())
        self.assertNotIn("Approve all", (self.out / "report.html").read_text(encoding="utf-8"))
        title = next(k for k in ans if k.startswith("title:"))
        f.write_text(json.dumps({"answers": {title: dict(alt="ONE", decorative=False, bulk=True)}}), encoding="utf-8")
        self.go(self.src, "--apply", f)
        self.assertIn("approved with Approve all", (self.out / "report.html").read_text(encoding="utf-8"))
        s = self.result().slides[3]                                            # text already on the slide becomes the title
        self.assertEqual(s.shapes.title.text_frame.text, "one")
        self.assertEqual([x.text_frame.text for x in s.shapes if x.has_text_frame].count("one"), 1)

    def test_limits_and_bad_key(self):
        limit = {"error": {"message": "Quota exceeded", "details": [{"quotaId": "GenerateRequestsPerDayPerProject-FreeTier"}]}}
        seen, env = self.fake(lambda b, n: (429, limit) if b["model"] == "gemini-3.8-flash" else self.good(b, n))
        self.assertEqual(self.go(self.src, "--ai", "--yes", env=env).returncode, 0)
        self.assertEqual([b["model"] for b in seen], ["gemini-3.8-flash", "gemini-3.5-flash-lite"])
        (self.app / "alt_text_library.json").unlink()
        _, env = self.fake(lambda b, n: (429, limit))
        r = self.go(self.src, "--ai", "--yes", env=env)
        self.assertEqual(r.returncode, 2); self.assertIn("limit is used up", r.stdout)
        _, env = self.fake(lambda b, n: (400, {"error": {"message": "API key not valid"}}))
        r = self.go(self.src, "--ai", "--yes", env=env)
        self.assertEqual(r.returncode, 2); self.assertIn("API key not valid", r.stdout)
        _, env = self.fake(lambda b, n: (503, {}))
        r = self.go(self.src, "--ai", "--yes", env=env)
        self.assertEqual(r.returncode, 2); self.assertIn("busy right now", r.stdout)
        seen, env = self.fake(lambda b, n: (503, {}) if b["model"] == "gemini-3.8-flash" else self.good(b, n))
        self.assertEqual(self.go(self.src, "--ai", "--yes", env=env).returncode, 0)
        self.assertEqual([b["model"] for b in seen], ["gemini-3.8-flash"] * 3 + ["gemini-3.5-flash-lite"])
        (self.app / "alt_text_library.json").unlink()
        _, env = self.fake(lambda b, n: (503, {}) if n < 3 else self.good(b, n))
        self.assertEqual(self.go(self.src, "--ai", "--yes", env=env).returncode, 0)

    def test_fresh_start_forgets_old_review(self):
        def page_id():
            self.go(self.src)
            return json.loads((self.out / "review.html").read_text(encoding="utf-8").split("id=data>")[1].split("</script>")[0])["id"]
        first = page_id()
        self.assertEqual(first, page_id())
        shutil.rmtree(self.out)
        self.assertNotEqual(first, page_id())

    def test_finds_the_right_answers(self):
        other = self.dir / "other decks"
        shutil.copytree(self.src, other)
        down = self.dir / "Downloads"
        down.mkdir()
        env = {"ACC_DOWNLOADS": str(down)}

        def save(out, name, text, age):
            d = json.loads((out / "review.html").read_text(encoding="utf-8").split("id=data>")[1].split("</script>")[0])
            f = down / name
            f.write_text(json.dumps({"review": d["id"], "answers": {i["key"]: dict(alt=text) for i in d["items"]}}), encoding="utf-8")
            t = f.stat().st_mtime - age
            os.utime(f, (t, t))
        self.go(self.src)
        self.assertIn("Can't find saved answers", self.go(self.src, "--apply", env=env).stderr)
        self.go(other)
        save(self.out, "alt_text_answers.json", "old", 30)
        save(self.out, "alt_text_answers (1).json", "mine", 20)
        save(self.dir / "ACC_other decks", "alt_text_answers (2).json", "theirs", 0)
        (down / "alt_text_answers (3).json").write_text("broken")
        r = self.go(self.src, "--apply", env=env)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("(1).json", r.stdout)
        self.assertEqual(self.alts(self.result(), 2), ["mine"])
        self.assertIn("(2).json", self.go(other, "--apply", env=env).stdout)

    def test_edited_copy_is_kept(self):
        self.go(self.src)
        t = self.out / "week 1" / "ACC_A.pptx"
        p = Presentation(t); p.core_properties.author = "edited"; p.save(t)
        h = t.read_bytes()
        r = self.go(self.src)
        self.assertEqual(r.returncode, 2); self.assertEqual(h, t.read_bytes())
        self.assertEqual(self.go(self.src, "--overwrite").returncode, 0); self.assertNotEqual(h, t.read_bytes())

    def test_zip_and_single_file(self):
        z = self.dir / "all.zip"
        data = (self.src / "week 1" / "A.pptx").read_bytes()
        with zipfile.ZipFile(z, "w") as f:
            for n in ("w/A.pptx", "../evil.pptx", "__MACOSX/w/._A.pptx", "w/ACC_B.pptx", "bad.pptx"):
                f.writestr(n, b"no" if n == "bad.pptx" else data)
        r = self.go(z)
        self.assertEqual(r.returncode, 2)
        self.assertEqual([x.name for x in (self.dir / "ACC_all").rglob("*.pptx")], ["ACC_A.pptx"])
        self.assertFalse((self.dir / "ACC_evil.pptx").exists())
        self.assertEqual(self.go(self.src / "week 1" / "A.pptx").returncode, 0)
        self.assertTrue((self.src / "week 1" / "ACC_A" / "ACC_A.pptx").exists())


if __name__ == "__main__":
    unittest.main()
