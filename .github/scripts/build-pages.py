"""Assemble the existing site and the separately maintained AI schedule."""

from html.parser import HTMLParser
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import time
import urllib.error
import urllib.request


ROOT = Path(__file__).resolve().parents[2]
SITE = ROOT / "_site"


def git(*args, cwd=ROOT):
    return subprocess.check_output(["git", *args], cwd=cwd).decode().strip()


class ScheduleScripts(HTMLParser):
    def __init__(self):
        super().__init__()
        self.sources = set()

    def handle_starttag(self, tag, attrs):
        src = dict(attrs).get("src")
        if tag == "script" and src:
            self.sources.add(src.split("?", 1)[0].removeprefix("./"))


def publish_schedule():
    source = ROOT / "ai-camp-schedule"
    destination = SITE / "ai-camp-schedule"
    destination.mkdir(parents=True, exist_ok=True)

    def checked(name):
        path = source / name
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"Expected an AI schedule static file: {name}")
        return path

    html = checked("index.html").read_text(encoding="utf-8")
    scripts = ScheduleScripts()
    scripts.feed(html)
    # Keep an explicit allowlist. Never run contributor build scripts or publish
    # the local Issue service, its drafts, or the private prompt import files.
    assets = ["data.js"]
    cloud = ("config.js", "cloud.js")
    if any((source / name).exists() or name in scripts.sources for name in cloud):
        assets.extend(cloud)
    for name in ("task-scripts-data.js", "task-scripts.js", "prompt-library.js"):
        if name in scripts.sources:
            assets.append(name)
    for name in assets:
        shutil.copy2(checked(name), destination / name)

    # GitHub Pages cannot run the local notebook service. Scope this to the
    # published copy so the contributor's local controls continue to work.
    if "issue-intake.html" in html:
        if "</head>" not in html:
            raise ValueError("Expected a closing head tag in the AI schedule")
        style = """<style>
a[href^="issue-intake.html"], a[href^="issue-intake.html"] + br,
button[onclick^="noteFromTask("] { display: none !important; }
</style>
"""
        html = html.replace("</head>", style + "</head>", 1)
    (destination / "index.html").write_text(html, encoding="utf-8")


VIDEO_ASSETS = ("milestones.js", "app.js", "app.css", "editor.js", "editor.css", "calendar.js", "calendar.css", "cloud.js")
VIDEO_CLOUD_HEAD = """<link rel="stylesheet" href="/access/access.css">
  <script src="https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.118.0/dist/umd/supabase.min.js"></script>
  <script src="/access/config.js"></script>
  <script src="/access/common.js"></script>
  <script src="/access/gate.js" data-app="video-production"></script>
  <script defer src="cloud.js"></script>"""


def publish_video_production():
    source = ROOT / "video-production"
    destination = SITE / "video-production"
    destination.mkdir()
    for name in ("index.html", *VIDEO_ASSETS):
        path = source / name
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"Missing short-video board asset: {name}")
        if name == "index.html":
            html = path.read_text(encoding="utf-8")
            html_tag = '<html lang="zh-CN">'
            marker = "<!-- production-cloud -->"
            if html.count(html_tag) != 1 or html.count(marker) != 1:
                raise ValueError("Missing cloud entry point in short-video board")
            html = html.replace(html_tag, '<html lang="zh-CN" data-access="pending" data-storage="cloud">')
            html = html.replace(marker, VIDEO_CLOUD_HEAD)
            for asset in VIDEO_ASSETS:
                digest = hashlib.sha256((source / asset).read_bytes()).hexdigest()[:12]
                html = html.replace(f'"{asset}"', f'"{asset}?v={digest}"')
            (destination / name).write_text(html, encoding="utf-8")
        else:
            shutil.copy2(path, destination / name)


def assemble():
    versions = {
        "portal": git("rev-parse", "HEAD"),
        "ai-camp-schedule": git("rev-parse", "HEAD", cwd=ROOT / "ai-camp-schedule"),
    }
    deployed = None
    if os.environ.get("FORCE_PUBLISH") != "true":
        url = f"https://internal.aurange.cn/deployment.json?check={time.time_ns()}"
        try:
            with urllib.request.urlopen(url, timeout=20) as response:
                deployed = json.load(response)
        except (urllib.error.URLError, TimeoutError, ValueError):
            # A failed previous deployment must be retried, even if the gitlink
            # was already updated by that run.
            pass

    publish = deployed != versions
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as output:
            output.write(f"publish={str(publish).lower()}\n")
    if not publish:
        print("Published versions are current; no deployment needed.")
        return

    if SITE.exists():
        shutil.rmtree(SITE)
    SITE.mkdir()
    excluded = {".github", ".gitignore", ".gitmodules", "DEPLOYMENT.md", "ai-camp-schedule", "video-production"}
    tracked = subprocess.check_output(["git", "ls-files", "-z"], cwd=ROOT).decode().split("\0")
    for name in filter(None, tracked):
        relative = Path(name)
        if relative.parts[0] in excluded:
            continue
        if relative.parts[0] == "camp-schedule" and (
            "tests" in relative.parts or relative.name in {"setup.sql", "package.json", "package-lock.json"}
        ):
            continue
        if relative.parts[0] == "access" and ("tests" in relative.parts or relative.name.endswith(".sql") or relative.name.endswith(".md")):
            continue
        source = ROOT / relative
        if source.is_symlink() or not source.is_file():
            raise ValueError(f"Expected a regular published file: {name}")
        destination = SITE / relative
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, destination)

    publish_schedule()
    publish_video_production()
    (SITE / ".nojekyll").touch()
    (SITE / "deployment.json").write_text(json.dumps(versions) + "\n")
    print(json.dumps(versions))


if __name__ == "__main__":
    assemble()
