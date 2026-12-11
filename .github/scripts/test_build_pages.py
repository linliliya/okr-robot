"""Exercise the portal publisher against isolated AI schedule snapshots."""

import importlib.util
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch


spec = importlib.util.spec_from_file_location("build_pages", Path(__file__).with_name("build-pages.py"))
publisher = importlib.util.module_from_spec(spec)
spec.loader.exec_module(publisher)

BASE = {"index.html", "data.js", "config.js", "cloud.js"}
EXTRA = ("task-scripts-data.js", "task-scripts.js", "prompt-library.js")


class PublishScheduleTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "ai-camp-schedule"
        self.site = self.root / "_site"
        self.output = self.site / self.source.name
        self.source.mkdir()
        self.video = self.root / "video-production"
        self.video.mkdir()
        (self.video / "index.html").write_text('<html lang="zh-CN"><head><!-- production-cloud --></head></html>')
        for name in publisher.VIDEO_ASSETS:
            (self.video / name).write_text(name)

        for name in BASE:
            (self.source / name).write_text("<head></head>" if name == "index.html" else name)

    def add_scripts(self):
        tags = "".join(f'<script src="{name}"></script>' for name in EXTRA)
        (self.source / "index.html").write_text("<head></head>" + tags)
        for name in EXTRA:
            (self.source / name).write_text(name)

    def assemble(self):
        with patch.multiple(publisher, ROOT=self.root, SITE=self.site), \
             patch.dict(os.environ, {"FORCE_PUBLISH": "true", "GITHUB_OUTPUT": ""}), \
             patch.object(publisher, "git", return_value="test-revision"), \
             patch.object(publisher.subprocess, "check_output", return_value=b"ai-camp-schedule\0"):
            publisher.assemble()

    def published_files(self):
        return {p.relative_to(self.output).as_posix() for p in self.output.rglob("*") if p.is_file()}

    def test_video_board_publishes_gated_cloud_entry_and_browser_assets(self):
        for name in ("server.py", "启动制作看板.command", "videos.sqlite3"):
            (self.video / name).write_text("local only")
        self.assemble()
        output = self.site / "video-production"
        self.assertEqual({p.name for p in output.iterdir()}, {"index.html", *publisher.VIDEO_ASSETS})
        html = (output / "index.html").read_text()
        self.assertIn('data-access="pending" data-storage="cloud"', html)
        self.assertIn('src="/access/gate.js" data-app="video-production"', html)
        self.assertRegex(html, r'src="cloud\.js\?v=[0-9a-f]{12}"')
        self.assertNotIn("production-cloud", html)

    def test_existing_four_file_schedule(self):
        self.assemble()
        self.assertEqual(self.published_files(), BASE)

    def test_new_schedule_includes_all_referenced_scripts(self):
        self.add_scripts()
        self.assemble()
        self.assertEqual(self.published_files(), BASE.union(EXTRA))
        for name in EXTRA:
            self.assertEqual((self.output / name).read_bytes(), (self.source / name).read_bytes())
            self.assertIn(f'src="{name}"', (self.output / "index.html").read_text())

    def test_missing_referenced_script_stops_publication(self):
        for name in EXTRA:
            with self.subTest(missing=name):
                self.add_scripts()
                (self.source / name).unlink()
                with self.assertRaises(ValueError):
                    self.assemble()

    def test_local_issue_tools_sql_and_originals_stay_out_of_site(self):
        self.add_scripts()
        index = self.source / "index.html"
        original = index.read_text() + '<a href="issue-intake.html">Issue</a>'
        index.write_text(original)
        for name in ("issue-intake.html", "issue-intake.js", "setup.sql",
                     ".prompt-library/seed.sql", ".prompt-library/prompt-library.json",
                     "AI编程SOP/原文.md"):
            path = self.source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("local only")
        self.assemble()
        self.assertEqual(self.published_files(), BASE.union(EXTRA))
        published = (self.output / "index.html").read_text()
        self.assertIn('a[href^="issue-intake.html"]', published)
        self.assertIn('button[onclick^="noteFromTask("]', published)
        self.assertEqual(index.read_text(), original)


if __name__ == "__main__":
    unittest.main()
