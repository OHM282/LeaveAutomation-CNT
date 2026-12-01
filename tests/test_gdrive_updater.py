import json
import os
import sys
import tempfile
import hashlib
import unittest
from unittest.mock import MagicMock, patch

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from auto_updater import (
    DEFAULT_GDRIVE_FOLDER_ID,
    DEFAULT_GDRIVE_SOURCE,
    DEFAULT_GITHUB_REPO,
    parse_gdrive_source,
    parse_github_repo,
    parse_embedded_folder_html,
    parse_drive_folder_ivd_html,
    extract_version_from_filename,
    is_newer_version,
    check_gdrive_update,
    check_github_update,
    check_dual_source_update,
    download_gdrive_file_with_progress,
    _parse_virus_warning_form,
    generate_version_manifest,
)


class TestGoogleDriveAutoUpdater(unittest.TestCase):
    def test_parse_gdrive_source_variants(self):
        fid = "1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8"
        self.assertEqual(fid, DEFAULT_GDRIVE_FOLDER_ID)

        p1 = parse_gdrive_source(f"https://drive.google.com/drive/u/0/folders/{fid}?usp=sharing")
        self.assertEqual(p1["kind"], "folder")
        self.assertEqual(p1["id"], fid)

        p2 = parse_gdrive_source(f"https://drive.google.com/drive/folders/{fid}")
        self.assertEqual(p2["kind"], "folder")
        self.assertEqual(p2["id"], fid)

        p3 = parse_gdrive_source("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUvWxYz012345/view?usp=sharing")
        self.assertEqual(p3["kind"], "file")
        self.assertEqual(p3["id"], "1AbCdEfGhIjKlMnOpQrStUvWxYz012345")

        p4 = parse_gdrive_source(fid)
        self.assertEqual(p4["kind"], "unknown_id")
        self.assertEqual(p4["id"], fid)

        p5 = parse_gdrive_source("invalid")
        self.assertEqual(p5["kind"], "invalid")

    def test_parse_embedded_folder_html_and_version_extraction(self):
        sample_html = '''
        <div class="flip-entries">
          <div class="flip-entry" id="entry-1ABCManifestJsonFileId123456">
            <div class="flip-entry-info">
              <a href="https://drive.google.com/file/d/1ABCManifestJsonFileId123456/view?usp=drivesdk">
                <div class="flip-entry-title">version.json</div>
              </a>
            </div>
          </div>
          <div class="flip-entry" id="entry-1XYZBinaryZipFileId98765432">
            <div class="flip-entry-info">
              <a href="https://drive.google.com/file/d/1XYZBinaryZipFileId98765432/view?usp=drivesdk">
                <div class="flip-entry-title">LeaveAutomation_v1.4.7.zip</div>
              </a>
            </div>
          </div>
        </div>
        '''
        items = parse_embedded_folder_html(sample_html)
        self.assertEqual(len(items), 2)
        self.assertEqual(items[0]["name"], "version.json")
        self.assertEqual(items[1]["id"], "1XYZBinaryZipFileId98765432")
        self.assertEqual(extract_version_from_filename("LeaveAutomation_v1.4.7.zip"), "1.4.7")
        self.assertTrue(is_newer_version("v1.4.7", "1.4.6"))
        self.assertFalse(is_newer_version("1.4.6", "1.4.6"))

    def test_parse_virus_warning_form(self):
        warn_html = '''
        <form id="download-form" action="https://drive.usercontent.google.com/download" method="get">
          <input type="hidden" name="id" value="1XYZBinaryId1234567890">
          <input type="hidden" name="export" value="download">
          <input type="hidden" name="confirm" value="t">
          <input type="hidden" name="uuid" value="abcd-1234-efgh">
        </form>
        <span class="uc-name-size"><a href="/open?id=1XYZBinaryId1234567890">LeaveAutomation.exe</a> (131M)</span>
        '''
        action, params, name, sz = _parse_virus_warning_form(warn_html)
        self.assertEqual(action, "https://drive.usercontent.google.com/download")
        self.assertEqual(params["uuid"], "abcd-1234-efgh")
        self.assertEqual(params["confirm"], "t")
        self.assertEqual(name, "LeaveAutomation.exe")
        self.assertEqual(sz, 131 * 1024 * 1024)

    def test_check_gdrive_update_unauthorized_returns_actionable_code(self):
        mock_sess = MagicMock()
        mock_resp = MagicMock()
        mock_resp.status_code = 401
        mock_resp.url = "https://accounts.google.com/ServiceLogin"
        mock_resp.text = "Unauthorized"
        mock_sess.get.return_value = mock_resp

        with patch("auto_updater._ensure_requests", return_value=mock_sess):
            res = check_gdrive_update(DEFAULT_GDRIVE_SOURCE, "1.4.6")
        self.assertFalse(res["success"])
        self.assertEqual(res["error_code"], "unauthorized")
        self.assertIn("ทุกคนที่มีลิงก์", res["error_msg"])

    def test_check_gdrive_update_folder_with_manifest(self):
        folder_html = '''
        <div class="flip-entry" id="entry-1ManifestJsonId1234567890">
          <div class="flip-entry-title">version.json</div>
        </div>
        <div class="flip-entry" id="entry-1ZipAssetId0987654321abcd">
          <div class="flip-entry-title">LeaveAutomation.zip</div>
        </div>
        '''
        manifest_payload = json.dumps({
            "version": "1.5.0",
            "changelog": "- Google Drive Auto-Update",
            "published_at": "2026-11-18",
            "file_size": 140000000
        }).encode("utf-8")

        def _fake_get(url, **kwargs):
            r = MagicMock()
            r.status_code = 200
            r.url = url
            if "embeddedfolderview" in url:
                r.text = folder_html
                r.headers = {"Content-Type": "text/html"}
            else:
                r.headers = {"Content-Type": "application/json", "Content-Disposition": 'attachment; filename="version.json"'}
                r.content = manifest_payload
                r.text = manifest_payload.decode("utf-8")
            return r

        mock_sess = MagicMock()
        mock_sess.get.side_effect = _fake_get

        with patch("auto_updater._ensure_requests", return_value=mock_sess):
            res = check_gdrive_update(DEFAULT_GDRIVE_SOURCE, "1.4.6")

        self.assertTrue(res["success"])
        self.assertTrue(res["update_available"])
        self.assertEqual(res["tag_name"], "v1.5.0")
        self.assertEqual(res["file_id"], "1ZipAssetId0987654321abcd")
        self.assertEqual(res["asset_name"], "LeaveAutomation.zip")
        self.assertEqual(res["asset_size"], 140000000)

    def test_download_gdrive_file_with_virus_form_and_sha256(self):
        payload = b"PK\x03\x04" + (b"X" * 2048)
        expected_sha = hashlib.sha256(payload).hexdigest()

        warn_html = '''
        <form id="download-form" action="https://drive.usercontent.google.com/download" method="get">
          <input type="hidden" name="id" value="1FakeZipFileId1234567890">
          <input type="hidden" name="confirm" value="t">
          <input type="hidden" name="uuid" value="tok-999">
        </form>
        '''

        call_count = {"n": 0}

        def _fake_get(url, **kwargs):
            call_count["n"] += 1
            r = MagicMock()
            r.status_code = 200
            r.url = url
            if call_count["n"] == 1:
                r.headers = {"Content-Type": "text/html"}
                r.text = warn_html
            else:
                r.headers = {"Content-Type": "application/zip", "Content-Length": str(len(payload))}
                r.iter_content.return_value = [payload]
            return r

        mock_sess = MagicMock()
        mock_sess.get.side_effect = _fake_get

        with tempfile.NamedTemporaryFile(delete=False, suffix=".zip") as tf:
            dest_path = tf.name

        try:
            with patch("auto_updater._ensure_requests", return_value=mock_sess):
                ok, msg = download_gdrive_file_with_progress(
                    "gdrive:1FakeZipFileId1234567890",
                    dest_path,
                    expected_sha256=expected_sha
                )
            self.assertTrue(ok, msg)
            with open(dest_path, "rb") as f:
                self.assertEqual(f.read(), payload)

            manifest = generate_version_manifest(dest_path, "1.4.6", changelog="- Test")
            self.assertEqual(manifest["sha256"], expected_sha)
            self.assertEqual(manifest["version"], "1.4.6")
        finally:
            if os.path.exists(dest_path):
                os.remove(dest_path)

    def test_parse_github_repo_variants(self):
        self.assertEqual(parse_github_repo("OHM282/LeaveAutomation-CNT"), "OHM282/LeaveAutomation-CNT")
        self.assertEqual(parse_github_repo("https://github.com/OHM282/LeaveAutomation-CNT"), "OHM282/LeaveAutomation-CNT")
        self.assertEqual(parse_github_repo("https://github.com/OHM282/LeaveAutomation-CNT.git"), "OHM282/LeaveAutomation-CNT")
        self.assertEqual(parse_github_repo("https://github.com/OHM282/LeaveAutomation-CNT/releases"), "OHM282/LeaveAutomation-CNT")
        self.assertEqual(parse_github_repo("invalid-repo"), "")

    def test_check_github_update_picks_zip_asset(self):
        r = MagicMock()
        r.status_code = 200
        r.json.return_value = {
            "tag_name": "v1.5.0",
            "name": "Release v1.5.0",
            "published_at": "2026-11-28T08:00:00Z",
            "body": "- Added dual updater",
            "assets": [
                {
                    "name": "LeaveAutomation.exe",
                    "size": 142000000,
                    "browser_download_url": "https://github.com/OHM282/LeaveAutomation-CNT/releases/download/v1.5.0/LeaveAutomation.exe",
                },
                {
                    "name": "LeaveAutomation.zip",
                    "size": 141000000,
                    "digest": "sha256:abcdef1234567890",
                    "browser_download_url": "https://github.com/OHM282/LeaveAutomation-CNT/releases/download/v1.5.0/LeaveAutomation.zip",
                },
            ],
        }
        mock_sess = MagicMock()
        mock_sess.get.return_value = r

        with patch("auto_updater._ensure_requests", return_value=mock_sess):
            res = check_github_update(DEFAULT_GITHUB_REPO, "1.4.9")

        self.assertTrue(res["success"])
        self.assertTrue(res["update_available"])
        self.assertEqual(res["channel"], "github")
        self.assertEqual(res["tag_name"], "v1.5.0")
        self.assertEqual(res["asset_name"], "LeaveAutomation.zip")
        self.assertEqual(res["sha256"], "abcdef1234567890")

    def test_check_dual_source_update_prefers_newer_and_falls_back(self):
        gh_145 = {
            "success": True, "channel": "github", "channel_label": "GitHub",
            "tag_name": "v1.4.5", "version": "1.4.5", "update_available": False,
            "asset_url": "https://github.com/x/y/releases/download/v1.4.5/LeaveAutomation.zip",
            "asset_name": "LeaveAutomation.zip", "asset_size": 100, "sha256": ""
        }
        gd_149 = {
            "success": True, "channel": "gdrive", "channel_label": "Google Drive",
            "tag_name": "v1.4.9", "version": "1.4.9", "update_available": True,
            "asset_url": "gdrive:123", "asset_name": "LeaveAutomation.zip", "asset_size": 100, "sha256": ""
        }
        gh_149 = dict(gh_145, tag_name="v1.4.9", version="1.4.9", update_available=True)
        gh_fail = {"success": False, "channel": "github", "error_code": "network_error", "error_msg": "blocked"}

        # 1. Google Drive ใหม่กว่า GitHub -> เลือก Google Drive
        with patch("auto_updater.check_github_update", return_value=gh_145), \
             patch("auto_updater.check_gdrive_update", return_value=gd_149):
            res = check_dual_source_update("1.4.8", preferred_channel="auto")
        self.assertTrue(res["success"])
        self.assertEqual(res["channel"], "gdrive")
        self.assertEqual(res["tag_name"], "v1.4.9")
        self.assertEqual(res["fallback"]["channel"], "github")

        # 2. เวอร์ชันเท่ากัน -> เลือก GitHub ก่อนและแนบ Google Drive เป็น fallback
        with patch("auto_updater.check_github_update", return_value=gh_149), \
             patch("auto_updater.check_gdrive_update", return_value=gd_149):
            res_eq = check_dual_source_update("1.4.8", preferred_channel="auto")
        self.assertEqual(res_eq["channel"], "github")
        self.assertEqual(res_eq["fallback"]["channel"], "gdrive")

        # 3. GitHub ถูกบล็อก -> สลับไป Google Drive อัตโนมัติ
        with patch("auto_updater.check_github_update", return_value=gh_fail), \
             patch("auto_updater.check_gdrive_update", return_value=gd_149):
            res_fb = check_dual_source_update("1.4.8", preferred_channel="auto")
        self.assertTrue(res_fb["success"])
        self.assertEqual(res_fb["channel"], "gdrive")

        # 4. เลือกเฉพาะช่องทาง GitHub
        with patch("auto_updater.check_github_update", return_value=gh_fail) as m_gh, \
             patch("auto_updater.check_gdrive_update", return_value=gd_149) as m_gd:
            res_only = check_dual_source_update("1.4.8", preferred_channel="github")
        self.assertFalse(res_only["success"])
        m_gh.assert_called_once()
        m_gd.assert_not_called()


if __name__ == "__main__":
    unittest.main()
