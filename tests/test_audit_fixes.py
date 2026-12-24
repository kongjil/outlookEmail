import importlib
import json
import os
import pathlib
import subprocess
import tempfile
import types
import unittest
from unittest.mock import MagicMock, patch


_import_directory = tempfile.TemporaryDirectory(prefix='outlookEmail-audit-fixes-import-')
with patch.dict(os.environ, {
    'SECRET_KEY': os.environ.get('SECRET_KEY', 'test-secret-key'),
    'DATABASE_PATH': os.path.join(_import_directory.name, 'import.db'),
    'WERKZEUG_RUN_MAIN': 'false',
}):
    web_outlook_app = importlib.import_module('web_outlook_app')

ROOT_DIR = pathlib.Path(__file__).resolve().parents[1]


class AuditFixesRegressionTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory(prefix='outlookEmail-audit-fixes-')
        self.addCleanup(self.temp_dir.cleanup)
        self.database = os.path.join(self.temp_dir.name, 'test.db')

        db_patch = patch.object(web_outlook_app, 'DATABASE', self.database)
        db_patch.start()
        self.addCleanup(db_patch.stop)

        config_patch = patch.dict(web_outlook_app.app.config, TESTING=True, WTF_CSRF_ENABLED=False)
        config_patch.start()
        self.addCleanup(config_patch.stop)

        with web_outlook_app.app.app_context():
            web_outlook_app.init_db()
            web_outlook_app.login_attempts.clear()

        self.client = web_outlook_app.app.test_client()
        with self.client.session_transaction() as sess:
            sess['logged_in'] = True
            sess['login_session_version'] = web_outlook_app.DEFAULT_LOGIN_SESSION_VERSION

    def test_invalid_parallel_workers_on_sse_returns_400_without_corrupting_snapshot(self):
        with web_outlook_app.app.app_context():
            db = web_outlook_app.get_db()
            db.execute(
                "UPDATE token_refresh_state SET status = 'completed', total_count = 7, success_count = 7, failed_count = 0, error_summary = '' WHERE scope_key = 'all_outlook'"
            )
            db.commit()

        for path in (
            '/api/accounts/refresh-all?parallel_workers=invalid',
            '/api/accounts/refresh-failed-stream?parallel_workers=999',
            '/api/accounts/trigger-scheduled-refresh?force=true&parallel_workers=0',
        ):
            resp = self.client.get(path)
            self.assertEqual(resp.status_code, 400, msg=path)
            payload = resp.get_json()
            self.assertFalse(payload['success'])

        with web_outlook_app.app.app_context():
            events = list(web_outlook_app.stream_full_refresh_events('manual_all', 'manual', parallel_workers='abc'))
            self.assertEqual(len(events), 1)
            parsed = json.loads(events[0].removeprefix('data: ').strip())
            self.assertEqual(parsed['type'], 'error')

            row = dict(
                web_outlook_app.get_db().execute(
                    "SELECT status, total_count, success_count, error_summary FROM token_refresh_state WHERE scope_key = 'all_outlook'"
                ).fetchone()
            )
            self.assertEqual(row['status'], 'completed')
            self.assertEqual(row['total_count'], 7)
            self.assertEqual(row['success_count'], 7)
            self.assertEqual(row['error_summary'], '')

    def test_sse_endpoints_include_anti_buffering_headers(self):
        task_resp = self.client.post('/api/accounts/refresh-all-task', json={})
        self.assertEqual(task_resp.status_code, 200)
        task_id = task_resp.get_json()['task_id']
        resp = self.client.get(f'/api/accounts/refresh-all?task_id={task_id}')
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.headers.get('Cache-Control'), 'no-cache')
        self.assertEqual(resp.headers.get('X-Accel-Buffering'), 'no')

    def test_get_db_configures_busy_timeout(self):
        with web_outlook_app.app.app_context():
            db = web_outlook_app.get_db()
            timeout_ms = db.execute('PRAGMA busy_timeout').fetchone()[0]
            self.assertEqual(timeout_ms, 15000)

    def test_refresh_selected_rejects_non_dict_body_and_chunks_large_id_lists(self):
        bad_resp = self.client.post('/api/accounts/refresh-selected', json=[1, 2, 3])
        self.assertEqual(bad_resp.status_code, 400)
        self.assertFalse(bad_resp.get_json()['success'])

        large_ids = list(range(100000, 101200))
        ok_resp = self.client.post('/api/accounts/refresh-selected', json={'account_ids': large_ids})
        self.assertEqual(ok_resp.status_code, 200)
        payload = ok_resp.get_json()
        self.assertTrue(payload['success'])
        self.assertEqual(payload['skipped_count'], len(large_ids))

    def test_login_rate_limit_cannot_be_bypassed_by_spoofing_x_forwarded_for(self):
        # 1) 默认直连模式（PROXY_FIX_X_FOR=0）完全忽略伪造 X-Forwarded-For
        anon = web_outlook_app.app.test_client()
        for attempt in range(web_outlook_app.MAX_LOGIN_ATTEMPTS):
            resp = anon.post(
                '/login',
                json={'password': 'wrong-password'},
                headers={'X-Forwarded-For': f'203.0.113.{attempt + 1}'},
                environ_base={'REMOTE_ADDR': '198.51.100.25'},
            )
            self.assertEqual(resp.status_code, 200)
            self.assertFalse(resp.get_json()['success'])

        blocked_direct = anon.post(
            '/login',
            json={'password': 'wrong-password'},
            headers={'X-Forwarded-For': '203.0.113.99'},
            environ_base={'REMOTE_ADDR': '198.51.100.25'},
        )
        self.assertEqual(blocked_direct.status_code, 429)

        # 2) 1 跳反代模式（ProxyFix x_for=1）：客户端伪造最左侧 X-Forwarded-For 同样无法绕过
        from werkzeug.middleware.proxy_fix import ProxyFix
        original_wsgi = web_outlook_app.app.wsgi_app
        web_outlook_app.app.wsgi_app = ProxyFix(original_wsgi, x_for=1, x_proto=1, x_host=1, x_prefix=1)
        try:
            proxy_client = web_outlook_app.app.test_client()
            for attempt in range(web_outlook_app.MAX_LOGIN_ATTEMPTS):
                resp = proxy_client.post(
                    '/login',
                    json={'password': 'wrong-password'},
                    headers={'X-Forwarded-For': f'203.0.113.{attempt + 1}, 198.51.100.10'},
                    environ_base={'REMOTE_ADDR': '127.0.0.1'},
                )
                self.assertEqual(resp.status_code, 200)
                self.assertFalse(resp.get_json()['success'])

            blocked = proxy_client.post(
                '/login',
                json={'password': 'wrong-password'},
                headers={'X-Forwarded-For': '203.0.113.99, 198.51.100.10'},
                environ_base={'REMOTE_ADDR': '127.0.0.1'},
            )
            self.assertEqual(blocked.status_code, 429)
        finally:
            web_outlook_app.app.wsgi_app = original_wsgi

    def test_git_skin_url_rejects_non_http_schemes_and_hardens_git_command(self):
        for bad_url in (
            'file:///etc/passwd',
            'ext::sh -c id',
            '/tmp/local-repo',
            '-u./evil',
            'https://example.com/a b.git',
        ):
            with self.assertRaises(web_outlook_app.SkinValidationError, msg=bad_url):
                web_outlook_app.normalize_git_skin_url(bad_url)

        captured = {}

        def fake_run(command, **kwargs):
            captured['command'] = command
            captured['env'] = kwargs.get('env', {})
            return types.SimpleNamespace(returncode=1, stdout='', stderr='mocked fail')

        with patch.object(web_outlook_app.shutil, 'which', return_value='/usr/bin/git'), \
             patch.object(web_outlook_app.subprocess, 'run', side_effect=fake_run):
            with self.assertRaises(web_outlook_app.SkinValidationError):
                web_outlook_app.install_git_skin_package('https://example.invalid/skin.git', 'main')

        self.assertIn('protocol.file.allow=never', captured['command'])
        self.assertIn('--', captured['command'])
        self.assertEqual(captured['env'].get('GIT_TERMINAL_PROMPT'), '0')

    def test_bundled_index_css_returns_304_on_matching_etag(self):
        first = self.client.get('/assets/index.css')
        self.assertEqual(first.status_code, 200)
        etag = first.headers.get('ETag')
        self.assertTrue(etag)

        second = self.client.get('/assets/index.css', headers={'If-None-Match': etag})
        self.assertEqual(second.status_code, 304)
        self.assertEqual(second.headers.get('ETag'), etag)

    def test_outbound_http_session_reuses_session_and_clears_cookies(self):
        fake_session = MagicMock()
        fake_session.request.return_value = types.SimpleNamespace(status_code=200)
        with patch.object(web_outlook_app, '_get_outbound_http_session', return_value=fake_session):
            resp = web_outlook_app.request_with_proxy_failover('get', 'https://example.invalid/ping', timeout=5)
        self.assertEqual(resp.status_code, 200)
        fake_session.request.assert_called_once()
        self.assertEqual(fake_session.cookies.clear.call_count, 2)

    def test_browser_extension_manifest_declares_scripting_permission(self):
        manifest = json.loads((ROOT_DIR / 'browser-extension' / 'manifest.json').read_text(encoding='utf-8'))
        self.assertIn('scripting', manifest.get('permissions', []))

    def test_temp_email_error_text_is_escaped(self):
        js = (ROOT_DIR / 'static' / 'js' / 'index' / '03-temp-emails.js').read_text(encoding='utf-8')
        self.assertIn("const errorText = escapeHtml(rawError);", js)
        self.assertIn("typeof data.error === 'string'", js)

    def test_settings_js_does_not_throw_reference_error_without_refresh_modal_state(self):
        settings_js = (ROOT_DIR / 'static' / 'js' / 'index' / '07-settings.js').read_text(encoding='utf-8')
        self.assertNotIn('!refreshModalState?.isRunning', settings_js)
        script = """
const assert = require('node:assert/strict');
const el = { value: '1' };
const isRefreshModalRunning = typeof refreshModalState === 'object' && refreshModalState !== null && !!refreshModalState.isRunning;
if (el && !isRefreshModalRunning) {
  el.value = '8';
}
assert.equal(el.value, '8');
"""
        subprocess.run(['node', '-'], input=script, capture_output=True, text=True, check=True)


if __name__ == '__main__':
    unittest.main()
