import os
import pathlib
import re
import tempfile
import unittest
from unittest.mock import patch

if 'DATABASE_PATH' not in os.environ:
    _temp_dir = tempfile.mkdtemp(prefix='outlookEmail-v38-audit-')
    os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')
if 'SECRET_KEY' not in os.environ:
    os.environ['SECRET_KEY'] = 'test-v38-audit-secret-key'

import web_outlook_app
from outlook_web import forwarding_store, icloud_store
from scripts import reset_login_password as reset_cli

ROOT_DIR = pathlib.Path(__file__).resolve().parents[1]


class V38MergeAuditRegressionTestCase(unittest.TestCase):
    """v3.0.38 深度审查检出缺陷的专项回归测试。"""

    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()
        with self.client.session_transaction() as sess:
            sess['logged_in'] = True
        with self.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute('DELETE FROM temp_email_messages')
            db.execute('DELETE FROM temp_email_tags')
            db.execute('DELETE FROM temp_emails')
            db.commit()

    def test_no_raw_insert_or_replace_outside_forwarding_triggers(self):
        """设置保存等业务 SQL 不得残留 PostgreSQL 不支持的 INSERT OR REPLACE。"""
        settings_seg = (ROOT_DIR / 'outlook_web' / 'segments' / '07_routes_oauth_settings_external.py').read_text(encoding='utf-8')
        self.assertNotIn('INSERT OR REPLACE', settings_seg)
        temp_seg = (ROOT_DIR / 'outlook_web' / 'segments' / '06_routes_temp_email.py').read_text(encoding='utf-8')
        self.assertNotIn('INSERT OR REPLACE', temp_seg)

        # 验证 PUT /api/settings 通过 SETTING_UPSERT_SQL 正常更新
        resp = self.client.put('/api/settings', json={'refresh_delay_seconds': 3})
        self.assertEqual(resp.status_code, 200)
        self.assertTrue(resp.get_json()['success'])

    def test_postgres_bootstrap_syncs_groups_sequence_and_guards_pragmas(self):
        """PostgreSQL 初始化时需先对齐 groups 序列再插入临时邮箱分组，且不得在 PG 下执行 PRAGMA。"""
        bootstrap_src = (ROOT_DIR / 'outlook_web' / 'segments' / '01_bootstrap.py').read_text(encoding='utf-8')
        seq_pos = bootstrap_src.find("pg_get_serial_sequence('groups', 'id')")
        default_group_pos = bootstrap_src.find("VALUES (1, '默认分组'")
        temp_group_pos = bootstrap_src.find("VALUES ('临时邮箱'")
        self.assertGreater(default_group_pos, 0)
        self.assertGreater(seq_pos, default_group_pos)
        self.assertGreater(temp_group_pos, seq_pos)
        self.assertIn('ALTER TABLE cloudflare_channels ALTER COLUMN email_domains DROP NOT NULL', bootstrap_src)

    def test_icloud_and_forwarding_case_insensitive_sql_queries(self):
        """PostgreSQL 剥离 COLLATE NOCASE 后，iCloud HME 地址与通知渠道查重仍需大小写无关。"""
        icloud_src = (ROOT_DIR / 'outlook_web' / 'icloud_store.py').read_text(encoding='utf-8')
        self.assertIn('LOWER(address)=LOWER(TRIM(NEW.email))', icloud_src)
        self.assertIn('WHERE LOWER(address)=LOWER(?)', icloud_src)
        self.assertIn('idx_icloud_hme_address_ci', icloud_src)

        forwarding_src = (ROOT_DIR / 'outlook_web' / 'forwarding_store.py').read_text(encoding='utf-8')
        self.assertIn('WHERE LOWER(name)=LOWER(?)', forwarding_src)

        with self.app.app_context():
            db = web_outlook_app.get_db()
            store = icloud_store.ICloudStore(db, web_outlook_app.get_cipher())
            db.execute("DELETE FROM icloud_hme_aliases WHERE LOWER(address) = 'mixedcase@icloud.com'")
            db.execute("DELETE FROM icloud_accounts WHERE LOWER(apple_id) = 'casecheck@example.test'")
            db.commit()
            acc = store.save_account({'apple_id': 'casecheck@example.test', 'region': 'global', 'enabled': False})
            db.execute(
                "INSERT INTO icloud_hme_aliases(account_id, remote_id, address, state) VALUES (?, 'r-case', 'MixedCase@iCloud.com', 'active')",
                (acc['id'],),
            )
            db.commit()
            with self.assertRaises(icloud_store.ManagedAddressUnavailable):
                store.resolve('mixedcase@icloud.com')
            store.delete(acc['id'])
            db.execute("DELETE FROM icloud_hme_aliases WHERE LOWER(address) = 'mixedcase@icloud.com'")
            db.commit()

    def test_gptmail_namespaced_message_id_strips_prefix_on_upstream_refetch(self):
        """两个 GPTMail 邮箱出现相同 message_id 触发命名空间隔离后，详情回源应去掉邮箱前缀再请求上游 API。"""
        email_a = 'alpha-ns@example.com'
        email_b = 'beta-ns@example.com'
        with self.app.app_context():
            self.assertTrue(web_outlook_app.add_temp_email(email_a, 'gptmail'))
            self.assertTrue(web_outlook_app.add_temp_email(email_b, 'gptmail'))
            web_outlook_app.save_temp_email_messages(email_a, [{
                'id': 'dup-1',
                'from_address': 'a@sender.test',
                'subject': 'Mail A',
                'content': 'Body A',
                'html_content': '',
                'has_html': True,
                'timestamp': 1730000100,
            }])
            msg_b = {
                'id': 'dup-1',
                'from_address': 'b@sender.test',
                'subject': 'Mail B',
                'content': 'Body B',
                'html_content': '',
                'has_html': True,
                'timestamp': 1730000200,
            }
            web_outlook_app.save_temp_email_messages(email_b, [msg_b])
            self.assertEqual(msg_b['id'], f'{email_b}:dup-1')

        detail_b = {
            'id': 'dup-1',
            'from_address': 'b@sender.test',
            'subject': 'Mail B',
            'content': 'Body B',
            'html_content': '<p>HTML B</p>',
            'has_html': True,
            'timestamp': 1730000200,
        }
        with patch('web_outlook_app.get_temp_email_detail_from_api', return_value=detail_b) as mock_api:
            resp = self.client.get(f'/api/temp-emails/{email_b}/messages/{email_b}:dup-1')

        mock_api.assert_called_once_with('dup-1', email_b)
        payload = resp.get_json()
        self.assertTrue(payload['success'])
        self.assertEqual(payload['email']['body'], '<p>HTML B</p>')
        self.assertEqual(payload['email']['body_type'], 'html')

    def test_temp_email_update_and_delete_rollback_on_failure(self):
        """临时邮件更新/删除异常时必须回滚事务，避免 PostgreSQL 连接进入 aborted 状态。"""
        class FailingDb:
            def __init__(self):
                self.rolled_back = 0

            def execute(self, *args, **kwargs):
                raise RuntimeError('simulated db failure')

            def commit(self):
                raise AssertionError('commit should not be called on failure')

            def rollback(self):
                self.rolled_back += 1

        fake_db = FailingDb()
        with self.app.app_context(), patch.object(web_outlook_app, 'get_db', return_value=fake_db):
            web_outlook_app.update_temp_email_html_content('m-err', '<p>x</p>')
            self.assertEqual(fake_db.rolled_back, 1)
            self.assertFalse(web_outlook_app.delete_temp_email_message('m-err'))
            self.assertEqual(fake_db.rolled_back, 2)

    def test_reset_login_password_audit_failure_isolated_and_non_sqlite_error_wrapped(self):
        """reset_login_password 写审计日志失败不得中断改密提交，且非 sqlite3 异常能正确回滚并转为 ResetError。"""
        class FakeConn:
            def __init__(self, fail_audit=False, fail_settings=False):
                self.fail_audit = fail_audit
                self.fail_settings = fail_settings
                self.committed = False
                self.rolled_back = False
                self.closed = False

            def execute(self, query, params=()):
                if self.fail_audit and 'INSERT INTO audit_logs' in query:
                    raise RuntimeError('audit insert broken')
                if self.fail_settings and 'INSERT INTO settings' in query:
                    raise RuntimeError('pg write broken')
                return self

            def fetchall(self):
                return [(0, 'key', 'text', 1)]

            def commit(self):
                self.committed = True

            def rollback(self):
                self.rolled_back = True

            def close(self):
                self.closed = True

        conn_audit_fail = FakeConn(fail_audit=True)
        with patch.object(reset_cli, 'postgres_configured', return_value=True), \
             patch.object(reset_cli, 'connect_database', return_value=conn_audit_fail), \
             patch.object(reset_cli, '_table_exists', return_value=True):
            hashed, session_ver = reset_cli.reset_login_password(pathlib.Path('unused.db'), 'StrongPass123!')
            self.assertTrue(hashed and session_ver)
            self.assertTrue(conn_audit_fail.committed)
            self.assertTrue(conn_audit_fail.closed)

        conn_write_fail = FakeConn(fail_settings=True)
        with patch.object(reset_cli, 'postgres_configured', return_value=True), \
             patch.object(reset_cli, 'connect_database', return_value=conn_write_fail), \
             patch.object(reset_cli, '_table_exists', return_value=True):
            with self.assertRaises(reset_cli.ResetError):
                reset_cli.reset_login_password(pathlib.Path('unused.db'), 'StrongPass123!')
            self.assertTrue(conn_write_fail.rolled_back)
            self.assertTrue(conn_write_fail.closed)

    def test_email_share_template_cache_busting_and_policy_fail_closed(self):
        """分享页静态资源需携带版本哈希，且远程图片策略缺失时默认安全兜底不抛异常。"""
        resp = self.client.get('/share/email/nonexistent-token-for-asset-check')
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self.assertRegex(html, r'/static/css/email-share\.css\?v=[0-9a-f]{16}')
        self.assertRegex(html, r'/static/js/remote-content-policy\.js\?v=[0-9a-f]{16}')
        self.assertRegex(html, r'/static/js/email-share\.js\?v=[0-9a-f]{16}')

        share_js = (ROOT_DIR / 'static' / 'js' / 'email-share.js').read_text(encoding='utf-8')
        self.assertIn('if (window.DOMPurify && blockRemote && window.RemoteContentPolicy)', share_js)
        self.assertIn('else if (window.DOMPurify && !blockRemote)', share_js)

    def test_frontend_trusted_mode_preserves_style_and_temp_mail_resets_state(self):
        """信任模式需开启 FORCE_BODY 保留 <style>，切换临时邮件需重置信任模式与源码按钮状态。"""
        emails_js = (ROOT_DIR / 'static' / 'js' / 'index' / '05-emails.js').read_text(encoding='utf-8')
        self.assertIn('FORCE_BODY: true', emails_js)
        self.assertIn('function resetTrustModeState()', emails_js)
        self.assertIn('rerenderRemoteImagesEmail();', emails_js)

        temp_js = (ROOT_DIR / 'static' / 'js' / 'index' / '03-temp-emails.js').read_text(encoding='utf-8')
        self.assertGreaterEqual(temp_js.count('resetTrustModeState();'), 2)
        self.assertGreaterEqual(temp_js.count("querySelector('#emailDetailToolbar .raw-email-btn')"), 2)
        self.assertIn('if (currentAccount !== requestAccount || currentEmailId !== messageId)', temp_js)

    def test_icloud_pending_verification_accepts_http_202(self):
        """Apple PUT /verify/trusteddevice/securitycode 返回 HTTP 202 Accepted 时应正常进入等待验证码状态。"""
        import requests as _requests
        from outlook_web.icloud_client import ICloudClient

        class StubResp:
            status_code = 202
            headers = {'scnt': 'scnt-202', 'X-Apple-ID-Session-Id': 'sid-202'}

            def iter_content(self, _chunk_size):
                yield b'{"trustedDeviceCount": 1}'

            def close(self):
                pass

        class StubHttp:
            def __init__(self):
                self.cookies = _requests.cookies.RequestsCookieJar()
                self.calls = []

            def request(self, method, url, **_kwargs):
                self.calls.append((method, url))
                return StubResp()

            def close(self):
                pass

        stub = StubHttp()
        client = ICloudClient('user@example.com', 'global', 'web', http_factory=lambda: stub)
        snap = client._pending_verification()
        self.assertEqual(snap['state'], 'verification_required')
        self.assertEqual(stub.calls[0][0], 'PUT')
        self.assertTrue(stub.calls[0][1].endswith('/verify/trusteddevice/securitycode'))

    def test_icloud_frontend_shows_toast_and_refreshes_session_on_verify_error(self):
        """iCloud verify 返回 account_action_required 时需弹出可读中文 Toast、滚动提示并刷新会话卡片。"""
        import json as _json
        import subprocess as _subprocess

        script = r'''
const fs = require('fs'), vm = require('vm');
const elements = new Map(), buttons = [{disabled: false}], requests = [], toasts = [];
let scrolled = false;
function element(id) {
    if (!elements.has(id)) {
        elements.set(id, {
            value: '', checked: false, hidden: false, dataset: {},
            innerHTML: '', textContent: '',
            querySelectorAll: () => buttons,
            addEventListener() {},
            scrollIntoView() { if (id === 'icloudMessage') scrolled = true; },
        });
    }
    return elements.get(id);
}
const updatedAccount = {
    id: 2, apple_id: 'user@example.com', region: 'global', enabled: 1, auto_login: false,
    mailbox_account_id: null,
    sessions: [{channel: 'web', state: 'manual_required', failures: 2, last_error: 'account_action_required'}],
    aliases: [],
};
const context = {
    console, Date, Set,
    document: {getElementById: element, addEventListener() {}},
    escapeHtml: v => String(v ?? '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;'),
    showModal() {}, hideModal() {}, showConfirmModal: async () => true,
    showToast(msg, type) { toasts.push({msg, type}); },
    fetch: async (url, options) => {
        requests.push({url, method: options.method});
        if (options.method === 'POST') {
            return {
                ok: false,
                json: async () => ({
                    success: false,
                    code: 'account_action_required',
                    error: 'Apple web_validate: account_action_required (HTTP 412)',
                }),
            };
        }
        return {ok: true, json: async () => ({success: true, accounts: [updatedAccount], mailboxes: []})};
    },
    requests, element, toasts, updatedAccount,
};
vm.createContext(context);
vm.runInContext(fs.readFileSync('static/js/index/14-icloud.js', 'utf8'), context);
(async () => {
    await vm.runInContext(`(async () => {
        icloudUI.accounts = [updatedAccount];
        icloudUI.selected = 2;
        element('icChannel').value = 'web';
        element('icCode').value = '123456';
        await icAction('verify');
    })()`, context);
    console.log(JSON.stringify({
        requests,
        toasts,
        scrolled,
        message: element('icloudMessage').textContent,
        sessionsHtml: element('icloudSessions').innerHTML,
    }));
})().catch(e => { console.error(e); process.exitCode = 1; });
'''
        res = _subprocess.run(['node', '-e', script], cwd=ROOT_DIR, capture_output=True, text=True)
        self.assertEqual(res.returncode, 0, res.stderr)
        out = _json.loads(res.stdout)
        self.assertEqual(out['requests'], [
            {'url': '/api/icloud/accounts/2/verify', 'method': 'POST'},
            {'url': '/api/icloud/accounts', 'method': 'GET'},
        ])
        self.assertTrue(out['scrolled'])
        self.assertEqual(len(out['toasts']), 1)
        self.assertEqual(out['toasts'][0]['type'], 'error')
        self.assertIn('icloud.com', out['toasts'][0]['msg'])
        self.assertIn('需要人工处理', out['sessionsHtml'])
        self.assertIn('icloud.com', out['sessionsHtml'])


if __name__ == '__main__':
    unittest.main()
