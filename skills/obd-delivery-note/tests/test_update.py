#!/usr/bin/env python3
"""Exercise the release updater with local files and mocked HTTP responses."""

import hashlib
import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import update


def skill_files(version):
    templates = {"采购": "采购模板.xlsx", "寄售": "寄售模板.xlsx"}
    files = {
        "VERSION": version + "\n",
        "SKILL.md": "# 进货单生成\n",
        "config.json": json.dumps({"templates": templates}, ensure_ascii=False),
        "scripts/run.sh": "#!/usr/bin/env bash\n",
        "scripts/update.py": "",
        "scripts/delivery_note.py": "",
        "scripts/deposit.py": "",
        "scripts/intent.py": "",
        "scripts/partner.py": "",
        "scripts/preview.py": "",
    }
    for name in templates.values():
        files[f"assets/templates/{name}"] = "template"
    return files


def release_archive(version, extra_files=None):
    files = skill_files(version)
    files.update(extra_files or {})
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return output.getvalue()


def mocked_release(version, archive, digest=None):
    url = (
        "https://github.com/WangDongQaQ/obd-delivery-note/releases/download/"
        f"{version}/{update.ASSET_NAME}"
    )
    info = {
        "version": version,
        "sha256": digest if digest is not None else hashlib.sha256(archive).hexdigest(),
    }
    contents = {update.MANIFEST_URL: json.dumps(info).encode(), url: archive}
    return patch.object(update, "read_url", side_effect=lambda url, max_bytes: contents[url])


class ReleaseUpdateTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        root = Path(folder.name).resolve()
        self.source = root / "source"
        self.data = root / "update-data"
        for name, content in skill_files("v1.0.0").items():
            path = self.source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(content, encoding="utf-8")
        stderr = patch("sys.stderr", new_callable=io.StringIO)
        stderr.start()
        self.addCleanup(stderr.stop)

    def test_update_activates_new_release_and_skips_further_checks_today(self):
        new_version = "v1.2.3"
        expected = self.data / "releases" / new_version
        with mocked_release(new_version, release_archive(new_version)) as request:
            self.assertEqual(update.select_skill(self.source, self.data), expected)
            self.assertEqual(update.select_skill(self.source, self.data), expected)
        self.assertEqual(request.call_count, 2)
        self.assertEqual((self.data / "current").resolve(), expected)
        self.assertTrue((self.data / "last-check").is_file())
        self.assertEqual((self.source / "VERSION").read_text().strip(), "v1.0.0")

    def test_next_day_can_activate_a_newer_release(self):
        first = "v1.2.3"
        with mocked_release(first, release_archive(first)):
            previous = update.select_skill(self.source, self.data)
        (self.data / "last-check").write_text("2000-01-01", encoding="utf-8")

        latest = "v1.3.0"
        expected = self.data / "releases" / latest
        with mocked_release(latest, release_archive(latest)):
            self.assertEqual(update.select_skill(self.source, self.data), expected)
        self.assertEqual((self.data / "current").resolve(), expected)
        self.assertTrue(previous.is_dir())

    def test_unreachable_github_retains_previously_activated_release(self):
        current = self.data / "releases" / "v1.1.0"
        for name, content in skill_files("v1.1.0").items():
            path = current / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(content, encoding="utf-8")
        (self.data / "current").symlink_to(current, target_is_directory=True)

        with patch.object(update, "read_url", side_effect=TimeoutError) as request:
            self.assertEqual(update.select_skill(self.source, self.data), current)
            self.assertEqual(update.select_skill(self.source, self.data), current)
        request.assert_called_once()
        self.assertEqual((self.data / "current").resolve(), current)

    def test_same_or_older_releases_do_not_download_an_asset(self):
        for version in ("v1.0.0", "v0.9.9"):
            with self.subTest(version=version):
                data = self.data / version
                with mocked_release(version, release_archive(version)) as request:
                    self.assertEqual(update.select_skill(self.source, data), self.source)
                request.assert_called_once()
                self.assertFalse((data / "current").exists())

    def test_incorrect_digest_leaves_source_active(self):
        version = "v1.2.3"
        digest = "0" * 64
        with mocked_release(version, release_archive(version), digest):
            self.assertEqual(update.select_skill(self.source, self.data), self.source)
        self.assertFalse((self.data / "current").exists())
        self.assertFalse((self.data / "releases" / version).exists())

    def test_malformed_manifest_digest_does_not_download_an_asset(self):
        version = "v1.2.3"
        with mocked_release(version, release_archive(version), "not-a-digest") as request:
            self.assertEqual(update.select_skill(self.source, self.data), self.source)
        request.assert_called_once()
        self.assertFalse((self.data / "current").exists())

    def test_path_traversal_in_verified_archive_leaves_source_active(self):
        version = "v1.2.3"
        archive = release_archive(version, {"../escaped.txt": "outside the release"})
        with mocked_release(version, archive):
            self.assertEqual(update.select_skill(self.source, self.data), self.source)
        self.assertFalse((self.data / "current").exists())
        self.assertFalse((self.data / "releases" / version).exists())
        self.assertFalse(any(self.data.parent.rglob("escaped.txt")))


if __name__ == "__main__":
    unittest.main(verbosity=2)
