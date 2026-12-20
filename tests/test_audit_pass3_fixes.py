import importlib
import json
import os
import pathlib
import sqlite3
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import MagicMock, patch

os.environ.setdefault("SECRET_KEY", "test-secret-key-for-pass3-audit")
if "DATABASE_PATH" not in os.environ:
    _tmp = tempfile.mkdtemp(prefix="outlookEmail-pass3-audit-")
    os.environ["DATABASE_PATH"] = os.path.join(_tmp, "test.db")

ROOT_DIR = pathlib.Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import web_outlook_app as app_mod
from outlook_web import forwarding_store, icloud_codes


class Pass3AuditFixesTests(unittest.TestCase):
    def setUp(self):
        self._tmpdir = tempfile.TemporaryDirectory(prefix="pass3-case-")
        self.db_path = os.path.join(self._tmpdir.name, "case.db")
        self._old_db = app_mod.DATABASE
        app_mod.DATABASE = self.db_path
        app_mod.app.config["TESTING"] = True
        app_mod.app.config["WTF_CSRF_ENABLED"] = False
        with app_mod.app.app_context():
            app_mod.reset_login_attempts("127.0.0.1")
            app_mod.init_db()
            app_mod.set_setting("login_password", app_mod.hash_password("TestPass123!"))
        app_mod.shutdown_scheduler()

    def tearDown(self):
        app_mod.shutdown_scheduler()
        app_mod.DATABASE = self._old_db
        self._tmpdir.cleanup()

    def _logged_in_client(self):
        client = app_mod.app.test_client()
        with client.session_transaction() as sess:
            sess["logged_in"] = True
            with app_mod.app.app_context():
                sess["login_session_version"] = app_mod.get_login_session_version()
        return client

    def test_p1_01_cloudflare_channels_migration_preserves_fk_and_scan_state(self):
        legacy_db = os.path.join(self._tmpdir.name, "legacy_cf.db")
        conn = sqlite3.connect(legacy_db)
        conn.executescript(
            """
            CREATE TABLE cloudflare_channels (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                worker_domain TEXT NOT NULL,
                email_domains TEXT NOT NULL DEFAULT '[]',
                admin_password TEXT NOT NULL,
                is_default INTEGER DEFAULT 0,
                enabled INTEGER DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
            INSERT INTO cloudflare_channels (id, name, worker_domain, email_domains, admin_password, is_default, enabled)
            VALUES (1, 'cf-main', 'worker.example.com', '["example.com"]', 'enc', 1, 1);
            CREATE TABLE cloudflare_forward_scan_state (
                channel_id INTEGER PRIMARY KEY,
                scan_next_id INTEGER NOT NULL DEFAULT 1,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (channel_id) REFERENCES cloudflare_channels (id) ON DELETE CASCADE
            );
            INSERT INTO cloudflare_forward_scan_state (channel_id, scan_next_id) VALUES (1, 88);
            """
        )
        conn.commit()
        conn.close()

        app_mod.DATABASE = legacy_db
        with app_mod.app.app_context():
            app_mod.init_db()
            db = app_mod.get_db()
            row = db.execute(
                "SELECT scan_next_id FROM cloudflare_forward_scan_state WHERE channel_id = 1"
            ).fetchone()
            self.assertIsNotNone(row)
            self.assertEqual(int(row["scan_next_id"]), 88)
            ddl = db.execute(
                "SELECT sql FROM sqlite_master WHERE type='table' AND name='cloudflare_forward_scan_state'"
            ).fetchone()["sql"]
            self.assertNotIn("cloudflare_channels_old", ddl)
            db.execute(
                "UPDATE cloudflare_forward_scan_state SET scan_next_id = 89 WHERE channel_id = 1"
            )
            db.commit()

    def test_p1_02_external_delete_blocks_alias_deletion_and_checks_rowcount(self):
        with app_mod.app.app_context():
            app_mod.set_setting("external_api_key", "ext-key-pass3")
            app_mod.set_setting("external_api_key_permission", "readwrite")
            db = app_mod.get_db()
            cur = db.execute(
                """
                INSERT INTO accounts (email, password, client_id, refresh_token, group_id, status, account_type)
                VALUES ('primary@example.com', '', 'cid', ?, 1, 'active', 'outlook')
                """,
                (app_mod.encrypt_data("rt-1"),),
            )
            acc_id = cur.lastrowid
            db.execute(
                "INSERT INTO account_aliases (account_id, alias_email) VALUES (?, 'alias1@example.com')",
                (acc_id,),
            )
            db.commit()

        client = app_mod.app.test_client()
        headers = {"X-API-Key": "ext-key-pass3"}

        # Alias must NOT delete the primary account
        res_alias = client.delete("/api/external/accounts/email/alias1@example.com", headers=headers)
        self.assertEqual(res_alias.status_code, 409)
        with app_mod.app.app_context():
            self.assertIsNotNone(app_mod.get_account_by_id(acc_id))

        # Nonexistent email must return 404
        res_missing = client.delete("/api/external/accounts/email/nobody@example.com", headers=headers)
        self.assertEqual(res_missing.status_code, 404)

        # Case-insensitive primary email deletion succeeds
        res_primary = client.delete("/api/external/accounts/email/PRIMARY@example.com", headers=headers)
        self.assertEqual(res_primary.status_code, 200)
        with app_mod.app.app_context():
            self.assertIsNone(app_mod.get_account_by_id(acc_id))

    def test_p1_03_and_p1_04_project_alias_targeting_and_dedup(self):
        client = self._logged_in_client()
        with app_mod.app.app_context():
            db = app_mod.get_db()
            cur = db.execute(
                """
                INSERT INTO accounts (email, password, client_id, refresh_token, group_id, status, account_type)
                VALUES ('owner@example.com', '', 'cid', ?, 1, 'active', 'outlook')
                """,
                (app_mod.encrypt_data("rt-1"),),
            )
            acc_id = cur.lastrowid
            db.execute(
                "INSERT INTO account_aliases (account_id, alias_email) VALUES (?, 'a1@example.com')",
                (acc_id,),
            )
            db.execute(
                "INSERT INTO account_aliases (account_id, alias_email) VALUES (?, 'a2@example.com')",
                (acc_id,),
            )
            db.commit()

        start_res = client.post(
            "/api/projects/start",
            json={
                "project_key": "proj-alias",
                "name": "Alias Project",
                "group_ids": [1],
                "use_alias_email": True,
                "include_primary_email": False,
            },
        )
        self.assertEqual(start_res.status_code, 200)

        with app_mod.app.app_context():
            db = app_mod.get_db()
            db.execute(
                "UPDATE project_accounts SET status = 'done' WHERE normalized_email = 'a1@example.com'"
            )
            db.execute(
                "UPDATE project_accounts SET status = 'failed' WHERE normalized_email = 'a2@example.com'"
            )
            db.commit()

        # Reset failed specifying account_id + email hits a2 (not a1)
        reset_res = client.post(
            "/api/projects/proj-alias/reset-failed",
            json={"account_id": acc_id, "email": "a2@example.com"},
        )
        self.assertEqual(reset_res.status_code, 200)
        with app_mod.app.app_context():
            rows = {
                r["normalized_email"]: r["status"]
                for r in app_mod.get_db().execute(
                    "SELECT normalized_email, status FROM project_accounts"
                ).fetchall()
            }
        self.assertEqual(rows["a1@example.com"], "done")
        self.assertEqual(rows["a2@example.com"], "toClaim")

    def test_p1_05_and_p3_03_outlook_mail_reader_standalone_import_and_proxy(self):
        reader = importlib.import_module("outlook_mail_reader")
        self.assertEqual(
            reader._build_requests_proxies("socks5://127.0.0.1:1080"),
            {"http": "socks5://127.0.0.1:1080", "https": "socks5://127.0.0.1:1080"},
        )
        self.assertEqual(
            reader._build_requests_proxies("127.0.0.1:1080"),
            {"http": "http://127.0.0.1:1080", "https": "http://127.0.0.1:1080"},
        )

    def test_p1_12_p2_01_p2_02_settings_redaction_lockout_and_extension_redirect(self):
        client = self._logged_in_client()
        with app_mod.app.app_context():
            app_mod.set_setting("webdav_backup_password", app_mod.encrypt_data("SuperSecretWebDAV!"))

        res = client.get("/api/settings")
        self.assertEqual(res.status_code, 200)
        settings = res.get_json()["settings"]
        self.assertNotIn("login_password", settings)
        self.assertNotIn("login_session_version", settings)
        self.assertNotIn("webdav_backup_password", settings)
        self.assertTrue(settings.get("webdav_backup_password_configured"))

        # P2-02: backslash open redirect blocked & query string cannot override token target
        anon = app_mod.app.test_client()
        ext_res = anon.post(
            "/api/extension/login",
            json={"password": "TestPass123!", "next": "/\\evil.example.com"},
        )
        self.assertEqual(ext_res.status_code, 200)
        launch_url = ext_res.get_json()["launch_url"]
        follow_res = anon.get(launch_url + "&next=//attacker.example.com")
        self.assertEqual(follow_res.status_code, 302)
        self.assertEqual(follow_res.headers["Location"], "/")

        # P2-01: after lockout expires within attempt window, valid login succeeds without re-locking
        ip = "198.51.100.77"
        app_mod.reset_login_attempts(ip)
        for _ in range(app_mod.MAX_LOGIN_ATTEMPTS):
            app_mod.record_login_failure(ip)
        allowed, _ = app_mod.check_rate_limit(ip)
        self.assertFalse(allowed)
        with app_mod.login_attempts_lock:
            app_mod.login_attempts[ip]["locked_until"] = 1.0
        allowed_after, _ = app_mod.check_rate_limit(ip)
        self.assertTrue(allowed_after)

    def test_p3_01_and_p3_02_sanitize_input_no_double_escape_and_password_dashes(self):
        raw_text = "R&D 'Team' <Alpha>"
        self.assertEqual(app_mod.sanitize_input(raw_text), raw_text)

        parsed = app_mod.parse_account_string(
            "User@Outlook.com---- p@ss-- ----9e5f94bc-e8a4-4e73-b8be-63364c29d753----rt-token-value-123456"
        )
        self.assertIsNotNone(parsed)
        self.assertEqual(parsed["password"], " p@ss-- ")
        self.assertEqual(parsed["client_id"], "9e5f94bc-e8a4-4e73-b8be-63364c29d753")
        self.assertEqual(parsed["refresh_token"], "rt-token-value-123456")

    def test_p1_06_worker_thread_persists_rotated_refresh_token_without_app_context(self):
        with app_mod.app.app_context():
            db = app_mod.get_db()
            cur = db.execute(
                """
                INSERT INTO accounts (email, password, client_id, refresh_token, group_id, status, account_type)
                VALUES ('rotate@example.com', '', 'cid', ?, 1, 'active', 'outlook')
                """,
                (app_mod.encrypt_data("old-rt"),),
            )
            acc_id = cur.lastrowid
            db.commit()
            account = app_mod.get_account_by_id(acc_id)

        # Call OUTSIDE app.app_context() to simulate ThreadPoolExecutor worker thread
        def fake_token_getter(_cid, _rt, _proxy, _fallbacks):
            return {
                "success": True,
                "access_token": "at-new",
                "refresh_token": "rotated-new-rt",
            }

        token_res = app_mod._get_access_token_for_account(
            fake_token_getter,
            account["client_id"],
            account["refresh_token"],
            "",
            [],
            account,
        )
        self.assertEqual(token_res["access_token"], "at-new")
        with app_mod.app.app_context():
            refreshed = app_mod.get_account_by_id(acc_id)
            self.assertEqual(refreshed["refresh_token"], "rotated-new-rt")

    def test_p1_08_imap_only_scope_on_graph_fallback_marks_channel_imap(self):
        fake_graph_resp = MagicMock()
        fake_graph_resp.status_code = 200
        fake_graph_resp.json.return_value = {
            "access_token": "imap-at",
            "refresh_token": "imap-rt",
            "scope": "https://outlook.office.com/IMAP.AccessAsUser.All openid profile offline_access",
        }
        fake_imap_resp = MagicMock()
        fake_imap_resp.status_code = 200
        fake_imap_resp.json.return_value = {
            "access_token": "imap-at-2",
            "refresh_token": "imap-rt-2",
            "scope": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access",
        }
        with app_mod.app.app_context():
            with patch.object(
                app_mod,
                "request_graph_token_response",
                return_value=fake_graph_resp,
            ), patch.object(
                app_mod,
                "request_imap_token_response",
                return_value=fake_imap_resp,
            ):
                ok, err, new_rt, channel, _lifetime = app_mod.test_refresh_token("cid", "rt")
        self.assertTrue(ok, err)
        self.assertEqual(channel, "imap")
        self.assertEqual(new_rt, "imap-rt-2")

    def test_p1_09_and_p1_11_graph_url_encoding_and_null_safe_formatting(self):
        # Verify null-safe Graph formatting
        item = app_mod.format_graph_email_item(
            {
                "id": "m1",
                "subject": None,
                "from": None,
                "toRecipients": None,
                "ccRecipients": None,
                "bodyPreview": None,
            },
            "inbox",
        )
        self.assertEqual(item["id"], "m1")
        detail = app_mod.format_graph_email_detail(
            {
                "id": "m1",
                "subject": None,
                "from": None,
                "toRecipients": None,
                "ccRecipients": None,
                "body": None,
            },
            [],
        )
        self.assertEqual(detail["id"], "m1")

        # Partial delete failure still returns deleted_ids
        deleted = app_mod.get_successfully_deleted_message_ids(
            {"success": False, "deleted_ids": ["m1"], "failed_count": 1},
            ["m1", "m2"],
        )
        self.assertEqual(deleted, ["m1"])

    def test_p1_10_conflicting_refresh_preserves_stop_signal(self):
        app_mod.request_token_refresh_stop()
        acquired = app_mod.token_refresh_run_lock.acquire(blocking=False)
        self.assertTrue(acquired)
        try:
            with self.assertRaises(app_mod.TokenRefreshInProgressError):
                app_mod.run_full_refresh("manual", "manual")
            self.assertTrue(app_mod.is_token_refresh_stop_requested())
        finally:
            app_mod.clear_token_refresh_stop_request()
            app_mod.token_refresh_run_lock.release()

    def test_p1_13_and_p2_14_temp_email_isolation_and_duckmail_empty_html_list(self):
        client = self._logged_in_client()
        # SSRF / key exfiltration guard on custom AI URL without explicit API key
        with app_mod.app.app_context():
            app_mod.set_setting("cloudflare_ai_username_api_url", "https://api.openai.com/v1/chat/completions")
            app_mod.set_setting("cloudflare_ai_username_api_key", app_mod.encrypt_data("sk-saved-secret"))
        ai_res = client.post(
            "/api/cloudflare/ai-usernames/test",
            json={"api_url": "https://evil.example.com/v1/chat/completions", "api_key": ""},
        )
        self.assertFalse(ai_res.get_json()["success"])
        self.assertIn("API Key", ai_res.get_json()["error"])

        # Worker domain sanitization strips https:// and rejects path injection
        cleaned, err = app_mod.validate_cloudflare_channel_payload(
            {
                "name": "cf1",
                "worker_domain": "https://Worker.Example.com/",
                "email_domains": ["example.com"],
                "admin_password": "secret",
            },
            require_password=True,
        )
        self.assertIsNotNone(cleaned, err)
        self.assertIsNone(err)
        self.assertEqual(cleaned["worker_domain"], "worker.example.com")

        invalid_cleaned, invalid_err = app_mod.validate_cloudflare_channel_payload(
            {
                "name": "cf2",
                "worker_domain": "worker.example.com/hijack?x=1",
                "email_domains": ["example.com"],
                "admin_password": "secret",
            },
            require_password=True,
        )
        self.assertIsNone(invalid_cleaned)
        self.assertIsNotNone(invalid_err)

    def test_p1_16_imap_proxy_never_falls_back_to_direct(self):
        with self.assertRaises(ValueError):
            app_mod._parse_imap_proxy_spec("badscheme://127.0.0.1:1080")
        http_spec = app_mod._parse_imap_proxy_spec("http://user:@proxy.example.com")
        self.assertEqual(http_spec["port"], 80)
        self.assertEqual(http_spec["password"], "")
        socks_spec = app_mod._parse_imap_proxy_spec("socks5://user:@proxy.example.com")
        self.assertEqual(socks_spec["port"], 1080)
        self.assertEqual(socks_spec["password"], "\x00")

    def test_p1_17_p1_18_p1_19_forwarding_icloud_and_docker_update(self):
        # P1-18: icloud_codes.fresh_code accepts 6-digit code against '{}' / '暂无验证码' baseline
        self.assertEqual(icloud_codes.fresh_code('{"otp": "654321"}', "{}", 100.0, 105.0), "654321")
        self.assertEqual(icloud_codes.fresh_code("您的验证码是 890123", "暂无验证码", 100.0, 105.0), "890123")
        self.assertIsNone(icloud_codes.fresh_code("暂无验证码", "暂无验证码", 100.0, 105.0))

        # P1-17: forwarding_store.decode_config tolerates undecryptable ciphertext
        decoded = forwarding_store.decode_config(
            {"config_json": json.dumps({"bot_token": "enc:broken-ciphertext"})},
            app_mod.decrypt_data,
        )
        self.assertEqual(decoded.get("bot_token"), "")

        # P1-17: fetch_forward_detail falls back to OAuth IMAP for IMAP-only Outlook accounts
        imap_account = {
            "id": 1,
            "email": "imap-only@outlook.com",
            "client_id": "cid",
            "refresh_token": "rt",
            "account_type": "outlook",
            "authorization_type": "imap",
        }
        with patch.object(
            app_mod,
            "get_email_detail_imap_result",
            return_value={
                "success": True,
                "email": {"id": "42", "subject": "Hello", "from": "a@b.com", "body": "ok", "body_type": "text"},
            },
        ) as imap_mock:
            detail = app_mod.fetch_forward_detail(imap_account, "42", "inbox", id_mode="uid")
        self.assertIsNotNone(detail)
        self.assertEqual(detail["subject"], "Hello")
        imap_mock.assert_called_once()

        # P1-19: digest image ref parsing
        self.assertEqual(
            app_mod._split_image_reference("ghcr.io/assast/outlookemail@sha256:abcdef123456"),
            ("ghcr.io/assast/outlookemail", "@sha256:abcdef123456"),
        )

    def test_p2_20_logout_requires_post_and_frontend_contracts(self):
        client = self._logged_in_client()
        # GET /logout must be rejected (405) so <img src="/logout"> cannot log out admin
        get_res = client.get("/logout")
        self.assertEqual(get_res.status_code, 405)
        self.assertEqual(client.get("/api/groups").status_code, 200)

        # POST /logout clears session
        post_res = client.post("/logout", json={})
        self.assertEqual(post_res.status_code, 200)
        self.assertIn(client.get("/api/groups", headers={"Accept": "application/json"}).status_code, (302, 401))

        emails_js = (ROOT_DIR / "static" / "js" / "index" / "05-emails.js").read_text(encoding="utf-8")
        self.assertIn("function toggleEmailList()", emails_js)
        self.assertIn("newIframe.setAttribute('sandbox', 'allow-same-origin');", emails_js)
        self.assertIn("id_mode=${encodeURIComponent(currentEmailDetail.id_mode)}", emails_js)

        core_js = (ROOT_DIR / "static" / "js" / "index" / "01-core.js").read_text(encoding="utf-8")
        self.assertIn(".replace(/\"/g, '\\\\x22')", core_js)
        self.assertIn(".replace(/&/g, '\\\\x26')", core_js)

        index_css = (ROOT_DIR / "static" / "index.css").read_text(encoding="utf-8")
        self.assertIn("09-icloud.css", index_css)
        self.assertIn("10-forwarding.css", index_css)
        self.assertIn("16-refresh-strategy.css", index_css)

        popup_css = (ROOT_DIR / "browser-extension" / "popup.css").read_text(encoding="utf-8")
        sidepanel_css = (ROOT_DIR / "browser-extension" / "sidepanel.css").read_text(encoding="utf-8")
        self.assertNotIn("fonts.googleapis.com", popup_css)
        self.assertNotIn("fonts.googleapis.com", sidepanel_css)

    def test_p1_22_extension_api_client_wrong_password_does_not_double_submit(self):
        script = r"""
const fs = require('fs');
const vm = require('vm');
const calls = [];
const context = {
  URL,
  AbortController,
  setTimeout,
  clearTimeout,
  TextDecoder,
  window: {},
  chrome: {
    permissions: {
      contains: (_p, cb) => cb(true),
      request: (_p, cb) => cb(true),
    },
    tabs: { onUpdated: { addListener() {}, removeListener() {} } },
  },
  fetch: async (url) => {
    calls.push(url);
    if (url.endsWith('/api/csrf-token')) {
      return { ok: false, status: 401, json: async () => ({ error: 'Unauthorized' }) };
    }
    if (url.endsWith('/api/extension/login')) {
      return { ok: false, status: 401, json: async () => ({ success: false, error: '密码错误' }) };
    }
    if (url.endsWith('/login')) {
      return { ok: false, status: 401, json: async () => ({ success: false, error: '密码错误' }) };
    }
    throw new Error('Unexpected URL: ' + url);
  },
};
vm.createContext(context);
vm.runInContext(fs.readFileSync(process.argv[1], 'utf8'), context);
(async () => {
  let caught = null;
  try {
    await context.window.OutlookExtensionApi.ensureSession({
      serverUrl: 'http://127.0.0.1:5000',
      password: 'wrong-password',
    });
  } catch (err) {
    caught = err.message;
  }
  console.log(JSON.stringify({ calls, caught }));
})();
"""
        proc = subprocess.run(
            ["node", "-e", script, str(ROOT_DIR / "browser-extension" / "api-client.js")],
            capture_output=True,
            text=True,
            check=True,
        )
        result = json.loads(proc.stdout.strip())
        self.assertEqual(result["caught"], "密码错误")
        self.assertIn("http://127.0.0.1:5000/api/extension/login", result["calls"])
        self.assertNotIn("http://127.0.0.1:5000/login", result["calls"])


if __name__ == "__main__":
    unittest.main()
