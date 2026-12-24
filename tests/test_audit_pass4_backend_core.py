import importlib
import json
import os
import pathlib
import socket
import sqlite3
import ssl
import sys
import tempfile
import threading
import time
from concurrent.futures import Future
from unittest.mock import Mock

import pytest

os.environ.setdefault('SECRET_KEY', 'test-pass4-backend-core-secret')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='pass4-bc-'), 'app.db'))
web = importlib.import_module('web_outlook_app')

from outlook_web import database as dbmod
from outlook_web.icloud_protocol import DirectorySnapshot, HiddenAddress

ROOT = pathlib.Path(__file__).resolve().parents[1]
CLIENT_ID = '3f2504e0-4f89-11d3-9a0c-0305e82c3301'
ADMIN_PW = 'Pass4Admin!2026'
API_KEY = 'pass4-main-api-key-12345678'


@pytest.fixture
def env(tmp_path, monkeypatch):
    database = str(tmp_path / 'pass4.db')
    monkeypatch.setattr(web, 'DATABASE', database)
    monkeypatch.setattr(web.icloud_manager, 'database', database)
    monkeypatch.setattr(web, 'icloud_wake', lambda _: None)
    monkeypatch.setattr(web.icloud_manager, 'schedule', lambda _: False)
    monkeypatch.setitem(web.app.config, 'TESTING', True)
    monkeypatch.setitem(web.app.config, 'WTF_CSRF_ENABLED', False)

    with web.app.app_context():
        web.init_db()
        web.set_setting('login_password', web.hash_password(ADMIN_PW))
        web.set_setting_encrypted('external_api_key', API_KEY)
        web.set_setting('external_api_key_permission', 'readwrite')
        web.set_setting('external_api_restrict_groups', 'false')
        web.set_setting('external_api_allowed_group_ids', '[]')
        web.set_setting('external_api_allowed_suffixes', '')
        web.login_attempts.clear()

        db = web.get_db()
        g_parent = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('父分组A', '', '#2563eb', NULL, 1)"
        ).lastrowid
        g_child = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('子分组A1', '', '#1d4ed8', ?, 2)",
            (g_parent,),
        ).lastrowid
        g_priv = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('私有分组B', '', '#dc2626', NULL, 1)"
        ).lastrowid
        db.commit()

        assert web.add_account('parent@outlook.uk', 'p', CLIENT_ID, 'rt', group_id=g_parent)
        assert web.add_account('child@outlook.uk', 'p', CLIENT_ID, 'rt', group_id=g_child)
        assert web.add_account('priv@outlook.com', 'p', CLIENT_ID, 'rt', group_id=g_priv)
        assert web.add_account('victim@gmail.com', '', '', '', group_id=g_parent, account_type='imap', provider='gmail', imap_password='ap')
        assert web.add_account('box@icloud.com', '', '', '', group_id=g_child, account_type='imap', provider='icloud', imap_password='ap')

        ic_box = web.get_account_by_email('box@icloud.com')
        store = web.icloud_store()
        ic_main = store.save_account({'apple_id': 'ic@example.com', 'region': 'global', 'mailbox_account_id': ic_box['id']})
        store.sync(ic_main['id'], DirectorySnapshot('web', (
            HiddenAddress('h1', 'hme1@icloud.com', 'box@icloud.com', True, 'H1', ''),
            HiddenAddress('h2', 'hme2@icloud.com', 'box@icloud.com', True, 'H2', ''),
        ), True))

        session_ver = web.get_login_session_version()

    client = web.app.test_client()
    with client.session_transaction() as sess:
        sess['logged_in'] = True
        sess['login_session_version'] = session_ver
    client.database = database
    client.g_parent = g_parent
    client.g_child = g_child
    client.g_priv = g_priv
    client.ext_headers = {'X-API-Key': API_KEY}
    return client


def test_p1_02_external_project_api_scope_isolation_and_locator_atomicity(env):
    with web.app.app_context():
        web.start_project('all-pool')
        web.start_project('priv-pool', group_ids=[env.g_priv], group_ids_provided=True)
        # Add an allowed-suffix manual alias + forbidden-suffix primary row under same account_id
        acc_parent = web.get_account_by_email('parent@outlook.uk')
        web.replace_account_aliases(acc_parent['id'], acc_parent['email'], ['alias@allowed.uk', 'alias@blocked.com'])
        web.get_db().commit()
        web.start_project('alias-pool', group_ids=[env.g_parent], group_ids_provided=True, use_alias_email=True, use_alias_email_provided=True)
        db = web.get_db()
        db.execute("UPDATE project_accounts SET status = 'done' WHERE normalized_email = 'alias@allowed.uk'")
        db.execute("UPDATE project_accounts SET status = 'failed' WHERE normalized_email = 'alias@blocked.com'")
        db.commit()

    # Restrict key to g_parent only (NOT g_child, NOT g_priv), suffixes outlook.uk + allowed.uk
    env.put('/api/settings', json={
        'external_api_restrict_groups': True,
        'external_api_allowed_group_ids': [env.g_parent],
        'external_api_allowed_suffixes': 'outlook.uk, allowed.uk',
    })

    # 1. GET /api/external/projects hides all-pool and priv-pool
    r_list = env.get('/api/external/projects', headers=env.ext_headers)
    assert r_list.status_code == 200
    keys = {p['project_key'] for p in r_list.get_json()['data']['projects']}
    assert 'all-pool' not in keys
    assert 'priv-pool' not in keys

    # 2. Detail / archive / restore / delete denied on priv-pool and all-pool
    for method, path in (
        ('get', '/api/external/projects/priv-pool'),
        ('get', '/api/external/projects/all-pool'),
        ('post', '/api/external/projects/priv-pool/archive'),
        ('post', '/api/external/projects/priv-pool/restore'),
        ('delete', '/api/external/projects/priv-pool'),
        ('delete', '/api/external/projects/all-pool'),
    ):
        resp = getattr(env, method)(path, headers=env.ext_headers)
        assert resp.status_code == 403, (method, path, resp.get_json())
        assert resp.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    # 3. Start cannot hijack existing all-pool or priv-pool
    for target_key in ('all-pool', 'priv-pool'):
        r_hijack = env.post('/api/external/projects/start', headers=env.ext_headers, json={'project_key': target_key})
        assert r_hijack.status_code == 403
        assert r_hijack.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    # 4. Starting new project on allowed parent does NOT pull unauthorized child group accounts
    r_new = env.post('/api/external/projects/start', headers=env.ext_headers, json={
        'project_key': 'parent-only-pool',
        'group_ids': [env.g_parent],
    })
    assert r_new.status_code == 200
    r_new_acc = env.get('/api/external/projects/parent-only-pool/accounts', headers=env.ext_headers)
    assert r_new_acc.status_code == 200
    emails = {item['email'] for item in r_new_acc.get_json()['data']['accounts']}
    assert 'child@outlook.uk' not in emails
    assert 'parent@outlook.uk' in emails

    # 5. GET /accounts denies disjoint priv-pool, filters all-pool & alias-pool, and recomputes project summary
    r_priv_acc = env.get('/api/external/projects/priv-pool/accounts', headers=env.ext_headers)
    assert r_priv_acc.status_code == 403
    assert r_priv_acc.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    r_all_acc = env.get('/api/external/projects/all-pool/accounts', headers=env.ext_headers)
    assert r_all_acc.status_code == 200
    all_payload = r_all_acc.get_json()['data']
    all_emails = {item['email'] for item in all_payload['accounts']}
    assert 'parent@outlook.uk' in all_emails
    assert 'priv@outlook.com' not in all_emails
    assert 'child@outlook.uk' not in all_emails
    assert all_payload['project']['total_count'] == len(all_payload['accounts'])
    assert env.g_priv not in all_payload['project']['group_ids']

    r_alias_acc = env.get('/api/external/projects/alias-pool/accounts', headers=env.ext_headers)
    assert r_alias_acc.status_code == 200
    payload = r_alias_acc.get_json()['data']
    visible_alias_emails = {item['email'] for item in payload['accounts']}
    assert 'alias@allowed.uk' in visible_alias_emails
    assert 'alias@blocked.com' not in visible_alias_emails
    assert payload['project']['total_count'] == len(payload['accounts'])
    assert env.g_priv not in payload['project']['group_ids']

    # 6. Passing ONLY account_id to reset-failed cannot mutate forbidden-suffix failed row
    with web.app.app_context():
        acc_parent_id = web.get_account_by_email('parent@outlook.uk')['id']
    r_drift = env.post('/api/external/projects/alias-pool/reset-failed', headers=env.ext_headers, json={
        'account_id': acc_parent_id,
    })
    assert r_drift.status_code == 403
    assert r_drift.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'


def test_p1_03_and_p3_02_email_share_alias_isolation_and_persisted_junk_floor(env, monkeypatch):
    # 1. Create share for iCloud HME alias preserves target_email & restores icloud_address
    r_create = env.post('/api/email-shares', json={'email': 'hme1@icloud.com', 'never_expires': True})
    assert r_create.status_code == 200
    share = r_create.get_json()['share']
    assert share['email'] == 'hme1@icloud.com'
    token = share['share_url'].rsplit('/', 1)[-1]

    with web.app.app_context():
        _sh, resolved_acc, status = web.resolve_active_email_share(token)
        assert status == web.EMAIL_SHARE_STATUS_ACTIVE
        assert resolved_acc.get('icloud_address') == 'hme1@icloud.com'

    # Status endpoint reports HME alias, not parent mailbox
    r_st = env.get(f'/api/share/email/{token}/status')
    assert r_st.status_code == 200
    assert r_st.get_json()['email'] == 'hme1@icloud.com'

    # Deactivating HME fails closed (invalidates share instead of leaking parent mailbox)
    with web.app.app_context():
        db = web.get_db()
        db.execute("UPDATE icloud_hme_aliases SET state = 'inactive' WHERE address = 'hme1@icloud.com'")
        db.commit()
    assert env.get(f'/api/share/email/{token}/status').status_code == 404

    # 2. Catch-All virtual account (id=None) rejected with HTTP 400
    monkeypatch.setattr(web, 'get_account_by_email', lambda addr: {'id': None, 'email': addr, 'account_type': 'freemail'})
    r_catchall = env.post('/api/email-shares', json={'email': 'virtual@catchall.test'})
    assert r_catchall.status_code == 400

    # 3. Persisted junk floor survives in-memory cache clear (restart simulation)
    with web.app.app_context():
        parent_id = web.get_db().execute("SELECT id FROM accounts WHERE email = 'parent@outlook.uk'").fetchone()['id']
    r_lim = env.post('/api/email-shares', json={'account_id': parent_id, 'max_email_count': 2, 'allow_actions': True})
    assert r_lim.status_code == 200
    share_id = r_lim.get_json()['share']['id']

    sample_junk = [
        {'id': 'm1', 'folder': 'junkemail', 'date': '2026-12-24T10:00:00Z'},
        {'id': 'm2', 'folder': 'junkemail', 'date': '2026-12-23T10:00:00Z'},
        {'id': 'm3', 'folder': 'junkemail', 'date': '2026-12-22T10:00:00Z'},
    ]
    with web.app.app_context():
        web._record_share_junk_floor(share_id, sample_junk[:2], 2)
        web._email_share_junk_floors.clear()  # Simulate process restart
        filtered = web._filter_by_share_junk_floor(share_id, sample_junk)
        assert [item['id'] for item in filtered] == ['m1', 'm2']


def test_p1_05_gmail_googlemail_fallback_suffix_bypass_blocked(env, monkeypatch):
    fetch_mock = Mock(return_value={'success': True, 'emails': []})
    monkeypatch.setattr(web, 'fetch_account_emails', fetch_mock)
    env.put('/api/settings', json={'external_api_allowed_suffixes': 'googlemail.com'})

    r_bypass = env.get('/api/external/emails?email=victim@googlemail.com', headers=env.ext_headers)
    assert r_bypass.status_code == 403
    assert r_bypass.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'
    assert fetch_mock.call_count == 0


def test_p1_06_ssrf_dns_nonstandard_ip_imap_and_settings_validation(env, monkeypatch):
    # Non-standard IPv4 encodings & literal RFC 2544 benchmarking IPs blocked
    for host in ('127.1', '2130706433', '0x7f000001', '0177.0.0.1', '::ffff:127.0.0.1', '169.254.169.254', '198.18.0.1'):
        assert web.is_disallowed_ssrf_host(host) is True, host

    # DNS resolution returning private / loopback / metadata IP blocked
    for private_ip in ('169.254.169.254', '127.0.0.1', '10.0.0.1', '192.168.1.10', '100.64.0.1'):
        monkeypatch.setattr(socket, 'getaddrinfo', lambda h, p, ip=private_ip: [(socket.AF_INET, socket.SOCK_STREAM, 6, '', (ip, 0))])
        assert web.is_disallowed_ssrf_host('rebind.attacker.example') is True, private_ip

    # Transparent proxy TUN Fake-IP (198.18.0.0/15) returned for a domain name is allowed
    monkeypatch.setattr(socket, 'getaddrinfo', lambda h, p: [(socket.AF_INET, socket.SOCK_STREAM, 6, '', ('198.18.0.24', 0))])
    assert web.is_disallowed_ssrf_host('github.com') is False

    # Offline / virtual domain raising gaierror NOT falsely blocked
    def _raise_gai(h, p):
        raise socket.gaierror('not found')
    monkeypatch.setattr(socket, 'getaddrinfo', _raise_gai)
    assert web.is_disallowed_ssrf_host('freemail.test') is False

    # OUTLOOK_ALLOW_PRIVATE_URLS=1 explicitly permits private hosts
    monkeypatch.setenv('OUTLOOK_ALLOW_PRIVATE_URLS', '1')
    assert web.is_disallowed_ssrf_host('127.0.0.1') is False
    monkeypatch.delenv('OUTLOOK_ALLOW_PRIVATE_URLS', raising=False)

    # parse_imap_account_string rejects invalid port and private host
    assert web.parse_imap_account_string('u@x.com----pw----imap.example.com----99999', 'custom') is None
    assert web.parse_imap_account_string('u@x.com----pw----127.0.0.1----993', 'custom') is None

    # External import rejects private imap_host
    r_ext_imp = env.post('/api/external/accounts', headers=env.ext_headers, json={
        'group_id': env.g_parent,
        'provider': 'custom',
        'imap_host': '127.0.0.1',
        'imap_port': 993,
        'accounts': ['u@x.com----pw'],
    })
    assert r_ext_imp.status_code == 400

    # Settings rejects private DuckMail / WebDAV / non-official WeCom URL
    r_duck = env.put('/api/settings', json={'duckmail_base_url': 'http://127.0.0.1:8080'})
    assert r_duck.get_json()['success'] is False
    r_wecom = env.put('/api/settings', json={'wecom_webhook_url': 'https://evil.example/hook'})
    assert r_wecom.get_json()['success'] is False
    r_wecom_ok = env.put('/api/settings', json={'wecom_webhook_url': 'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=abc'})
    assert r_wecom_ok.get_json()['success'] is True


def test_p1_08_and_p2_17_freemail_dispatch_and_catchall_retention(env, monkeypatch):
    fake_fm = {'id': 999, 'email': 'fm@domain.test', 'account_type': 'freemail', 'provider': 'freemail'}
    monkeypatch.setattr(web, 'fetch_freemail_account_emails', lambda acc, folder, skip, top: {
        'success': True,
        'emails': [{'id': 'fm1', 'subject': 'hi', 'from': 'a@b.com', 'date': '2026-12-24T00:00:00Z'}],
        'method': 'Freemail',
        'has_more': False,
    })
    with web.app.app_context():
        res = web.fetch_account_folder_emails(fake_fm, 'inbox', 0, 20)
        assert res['success'] is True
        assert res['request_method'] == 'freemail'

        # Catch-All id=None does not raise TypeError in local retention
        ret = web.fetch_retained_normal_mail_list({'id': None, 'email': 'v@domain.test', 'account_type': 'freemail'}, 'inbox', 0, 20)
        assert ret['success'] is True
        assert ret['emails'] == []

        # move / attachments reject freemail with 400 payload
        mv = web.move_account_emails_to_folder(fake_fm, [{'id': 'fm1', 'folder': 'junkemail'}])
        assert mv['success'] is False
        assert mv['error']['status'] == 400

        att = web.download_email_attachment_for_account(fake_fm, 'graph', 'fm1', 'a1', 'inbox', '', [])
        assert att['success'] is False
        assert att['error']['status'] == 400

        # Limited share candidate collector accepts request_method='freemail'
        state = {'skip': 0, 'fetched_count': 0, 'has_more': False, 'oldest_date': None, 'request_method': None}
        cands, methods, seen = [], [], set()
        err = web.collect_email_share_candidate_page(res, 'inbox', state, 20, cands, seen, methods)
        assert err is None
        assert len(cands) == 1
        assert cands[0]['id_mode'] == 'freemail'


def test_p1_11_and_p2_06_postgres_regex_adapter_and_sqlite_wal(env):
    # PG regex flags must not contain invalid 's'
    sql, _params = web.build_retained_mail_filter_sql(keyword='otp', postgres=True)
    assert "'gis'" not in sql
    assert "'gs'" not in sql
    assert "'gi'" in sql
    assert "'g'" in sql

    # _PostgresConnection.in_transaction and _translate_pg_error
    class FakeDriver:
        class Error(Exception):
            pass
        class DatabaseError(Error):
            pass
        class IntegrityError(DatabaseError):
            pass
        class OperationalError(DatabaseError):
            pass
        class ProgrammingError(DatabaseError):
            pass

    class FakeInfo:
        transaction_status = 2  # INTRANS

    class FakeRawConn:
        info = FakeInfo()

    pg_conn = dbmod._PostgresConnection(FakeRawConn(), FakeDriver, True)
    assert pg_conn.in_transaction is True
    FakeInfo.transaction_status = 0
    assert pg_conn.in_transaction is False

    undef_exc = FakeDriver.ProgrammingError('relation missing')
    undef_exc.sqlstate = '42P01'
    assert isinstance(dbmod._translate_pg_error(FakeDriver, undef_exc), sqlite3.OperationalError)
    assert isinstance(dbmod._translate_pg_error(FakeDriver, FakeDriver.OperationalError('locked')), sqlite3.OperationalError)

    # SQLite WAL + busy_timeout
    conn = dbmod.connect_database(env.database)
    try:
        mode = conn.execute('PRAGMA journal_mode').fetchone()[0].lower()
        busy = conn.execute('PRAGMA busy_timeout').fetchone()[0]
        assert mode == 'wal'
        assert busy == 15000
    finally:
        conn.close()


def test_p1_13_p2_07_p3_03_p3_04_imap_failover_shutdown_and_graph_dedup(monkeypatch):
    # IMAP failover retries on TimeoutError / ConnectionRefusedError / ssl.SSLError
    assert web.should_retry_next_proxy(TimeoutError('timed out'), 'socks5://p1:1080') is True
    assert web.should_retry_next_proxy(ConnectionRefusedError('refused'), 'socks5://p1:1080') is True
    assert web.should_retry_next_proxy(ssl.SSLError('handshake'), 'socks5://p1:1080') is True

    calls = []
    def fake_single(host, port, proxy_url='', timeout=30):
        calls.append(proxy_url)
        if len(calls) == 1:
            raise TimeoutError('primary down')
        return 'OK_CONN'

    monkeypatch.setattr(web, '_open_single_imap_ssl_connection', fake_single)
    conn = web.open_imap_ssl_connection('imap.example.com', 993, proxy_url='socks5://p1:1080', fallback_proxy_urls=['socks5://p2:1080'])
    assert conn == 'OK_CONN'
    assert calls == ['socks5://p1:1080', 'socks5://p2:1080']

    # close_imap_connection always invokes shutdown() even when logout() raises
    shutdown_called = []
    class FakeMail:
        sock = None
        def logout(self):
            raise OSError('broken pipe')
        def shutdown(self):
            shutdown_called.append(True)

    web.close_imap_connection(FakeMail())
    assert shutdown_called == [True]

    # get_raw_email_imap_generic sends IMAP ID and calls shutdown
    id_sent = []
    raw_shutdown = []
    class FakeRawMail:
        def login(self, u, p):
            return ('OK', [b'logged in'])
        def logout(self):
            raise RuntimeError('logout boom')
        def shutdown(self):
            raw_shutdown.append(True)

    monkeypatch.setattr(web, 'create_imap_connection', lambda *a, **k: FakeRawMail())
    monkeypatch.setattr(web, 'send_imap_id', lambda c, prov, host: id_sent.append((prov, host)))
    monkeypatch.setattr(web, 'resolve_imap_folder', lambda *a, **k: ('INBOX', {}))
    monkeypatch.setattr(web, 'fetch_imap_message', lambda *a, **k: ('OK', [(b'1 (RFC822 {4})', b'TEST')], 'uid', []))
    raw = web.get_raw_email_imap_generic('u@163.com', 'pw', 'imap.163.com', 993, '1', provider='163')
    assert raw == b'TEST'
    assert id_sent == [('163', 'imap.163.com')]
    assert raw_shutdown == [True]

    # mark_emails_read_graph_result does not duplicate error for invalid message_id
    monkeypatch.setattr(web, 'get_access_token_graph_result', lambda *a, **k: {'success': True, 'access_token': 'tok'})
    fake_resp = Mock(status_code=200)
    fake_resp.json.return_value = {'responses': [{'id': '1', 'status': 200}]}
    monkeypatch.setattr(web, 'request_with_proxy_failover', lambda *a, **k: fake_resp)
    res = web.mark_emails_read_graph_result('cid', 'rt', ['..', 'valid-id-1'])
    assert res['success_count'] == 1
    assert res['failed_count'] == 1
    assert len(res['errors']) == 1
    assert res['errors'][0]['error']['code'] == 'EMAIL_MARK_READ_INVALID'


def test_p2_01_p2_02_p2_03_p2_04_p2_05_p2_08_security_and_contracts(env, monkeypatch):
    # P2-01: Upload endpoint enforces group restriction
    env.put('/api/settings', json={'external_api_restrict_groups': True, 'external_api_allowed_group_ids': [env.g_parent]})
    r_up = env.post('/api/external/outlook/upload', headers=env.ext_headers, json={'email': 'u@outlook.com', 'password': 'pw'})
    assert r_up.status_code == 403
    assert r_up.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    # P2-02: GET SSE endpoints reject missing task_id; POST task ticket works once
    for sse_path in ('/api/accounts/refresh-all', '/api/accounts/refresh-failed-stream', '/api/accounts/trigger-scheduled-refresh'):
        assert env.get(sse_path).status_code == 400
    r_t = env.post('/api/accounts/refresh-all-task', json={'parallel_workers': 2})
    assert r_t.status_code == 200
    tid = r_t.get_json()['task_id']
    assert tid
    # Reusing invalid/consumed task_id fails
    assert web.consume_sse_refresh_task(tid, 'refresh_all') is not None
    assert web.consume_sse_refresh_task(tid, 'refresh_all') is None

    # P2-03: GET /api/settings returns no-store + masked secrets; PUT '' preserves, clear_<k> clears
    env.put('/api/settings', json={'smtp_password': 'secret-smtp-pw', 'gptmail_api_key': 'gpt-key-123'})
    r_get = env.get('/api/settings')
    assert 'no-store' in r_get.headers.get('Cache-Control', '')
    st = r_get.get_json()['settings']
    assert st['smtp_password'] == ''
    assert st['smtp_password_configured'] is True
    assert st['smtp_password_masked'] == '********'
    assert st['external_api_key'] == ''
    assert st['external_api_key_configured'] is True

    # Sending empty string preserves existing smtp_password
    env.put('/api/settings', json={'smtp_password': ''})
    with web.app.app_context():
        assert web.get_setting_decrypted('smtp_password') == 'secret-smtp-pw'
        raw_db_val = web.get_setting('smtp_password')
        assert raw_db_val.startswith('enc:')
        # Corrupted enc: returns '' instead of raw ciphertext
        web.set_setting('smtp_password', 'enc:corrupted-ciphertext')
        assert web.get_setting_decrypted('smtp_password') == ''

    # Explicit clear clears secret
    env.put('/api/settings', json={'clear_gptmail_api_key': True})
    with web.app.app_context():
        assert web.get_setting_decrypted('gptmail_api_key') == ''

    # P2-04: Export rejects GET query verify_token, accepts POST body & enforces session binding
    r_ver = env.post('/api/export/verify', json={'password': ADMIN_PW})
    assert r_ver.status_code == 200
    vtok = r_ver.get_json()['verify_token']
    assert env.get(f'/api/accounts/export?verify_token={vtok}').status_code == 400

    # Different session cannot consume token
    other_client = web.app.test_client()
    with other_client.session_transaction() as sess:
        sess['logged_in'] = True
    assert other_client.post('/api/accounts/export', json={'verify_token': vtok}).status_code == 403

    # Original session POST consumes token cleanly
    r_exp = env.post('/api/accounts/export', json={'verify_token': vtok})
    assert r_exp.status_code == 200

    # Extension login sets Referrer-Policy: no-referrer & supports POST /extension-login
    r_ext = env.post('/api/extension/login', json={'password': ADMIN_PW, 'next': '/'})
    assert r_ext.status_code == 200
    ext_token = r_ext.get_json()['token']
    r_ext_post = env.post('/extension-login', json={'token': ext_token})
    assert r_ext_post.status_code == 200
    assert r_ext_post.headers.get('Referrer-Policy') == 'no-referrer'

    # P2-05: Pagination cap on folder=all and single folder
    with web.app.app_context():
        acc = web.get_account_by_email('parent@outlook.uk')
        res_all = web.fetch_account_emails(acc, 'all', 500, 20)
        assert res_all['success'] is False
        assert res_all['code'] == 'PAGINATION_LIMIT_EXCEEDED'
        res_single = web.fetch_account_emails(acc, 'inbox', 6000, 20)
        assert res_single['success'] is False
        assert res_single['code'] == 'PAGINATION_LIMIT_EXCEEDED'

    # P2-08: Graph OAuth redirect loop detection
    class LoopSession:
        def __init__(self):
            self.proxies = {}
            self.headers = {}
            self.trust_env = True
            self.gets = 0
        def get(self, url, **kw):
            self.gets += 1
            if self.gets == 1:
                return type('R', (), {'status_code': 200, 'url': url, 'text': '"sFTTag":"<input name=PPFT value=tok1>"', 'headers': {}})()
            return type('R', (), {'status_code': 302, 'url': url, 'text': '', 'headers': {'Location': 'https://login.live.com/loop'}})()
        def post(self, url, **kw):
            return type('R', (), {'status_code': 302, 'url': url, 'text': '', 'headers': {'Location': 'https://login.live.com/loop'}})()
        def close(self):
            pass

    loop_res = web.extract_graph_refresh_token('a@outlook.com', 'pw', session_factory=LoopSession)
    assert loop_res['success'] is False
    assert '重定向' in loop_res['error']


def test_p3_and_int21_misc_fixes(env, monkeypatch):
    # INT-21: Parent group icloud_managed_count recursively sums child group
    groups = env.get('/api/groups').get_json()['groups']
    parent_row = next(g for g in groups if g['id'] == env.g_parent)
    child_row = next(g for g in groups if g['id'] == env.g_child)
    assert child_row['icloud_managed_count'] == 2
    assert parent_row['icloud_managed_count'] == 2

    # P3-1: Manual OAuth state mandatory when session holds expected state
    with web.app.test_request_context('/'):
        web.session['oauth_manual_state'] = 'expected-state-xyz'
        res = web.exchange_oauth_code_for_tokens('http://localhost:8080/?code=abc123')
        assert res['success'] is False
        assert 'state' in res['error'].lower()

    # P3-5: api_batch_manage_tags validates list & action enum
    assert env.post('/api/accounts/tags', json={'account_ids': '123', 'tag_id': 1, 'action': 'add'}).status_code == 400
    assert env.post('/api/accounts/tags', json={'account_ids': [1], 'tag_id': 1, 'action': 'drop'}).status_code == 400

    # P3-6: reset_login_password honors OUTLOOK_EMAIL_HOME
    sys.path.insert(0, str(ROOT / 'scripts'))
    import reset_login_password as rlp
    monkeypatch.delenv('DATABASE_PATH', raising=False)
    monkeypatch.setenv('OUTLOOK_EMAIL_HOME', str(ROOT / '.tmp_home_check'))
    assert rlp.resolve_database_path() == (ROOT / '.tmp_home_check' / 'data' / 'outlook_accounts.db').resolve()

    # P3-7: Dockerfile uses non-root USER; docker-compose.yml has no admin123 default
    dockerfile_text = (ROOT / 'Dockerfile').read_text(encoding='utf-8')
    compose_text = (ROOT / 'docker-compose.yml').read_text(encoding='utf-8')
    assert '\nUSER appuser' in dockerfile_text
    assert 'admin123' not in compose_text
