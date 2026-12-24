"""Regression tests for Pass-4 integration module audit fixes (Freemail, iCloud, Temp Email, Forwarding & Scheduler)."""

import importlib
import os
import sqlite3
import tempfile
import threading
import time
from datetime import datetime
from unittest.mock import Mock, patch
from zoneinfo import ZoneInfo

import pytest
from cryptography.fernet import Fernet

os.environ.setdefault('SECRET_KEY', 'test-pass4-integrations-secret')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='pass4-int-'), 'import.db'))
os.environ.setdefault('WERKZEUG_RUN_MAIN', 'false')
web = importlib.import_module('web_outlook_app')

from outlook_web import forwarding_store
from outlook_web import icloud_manager as icloud_manager_mod
from outlook_web.freemail_client import FreemailApiError, FreemailClient
from outlook_web.freemail_store import FreemailStore, normalize_domain_list, normalize_root_zone, normalize_single_domain
from outlook_web.icloud_codes import CodeFetchError
from outlook_web.icloud_manager import ICloudManager
from outlook_web.icloud_store import init_icloud_schema


@pytest.fixture
def env(tmp_path, monkeypatch):
    database = str(tmp_path / 'pass4.db')
    monkeypatch.setattr(web, 'DATABASE', database)
    monkeypatch.setattr(web.icloud_manager, 'database', database)
    monkeypatch.setattr(web, 'icloud_wake', lambda _: None)
    monkeypatch.setattr(web.icloud_manager, 'schedule', lambda _: False)
    # 避免本机代理 Fake-IP DNS (如 198.18.x.x) 干扰纯虚拟测试域名解析
    monkeypatch.setattr(
        web.socket,
        'getaddrinfo',
        lambda host, port, *a, **kw: [(web.socket.AF_INET, web.socket.SOCK_STREAM, 6, '', ('93.184.216.34', 0))],
    )
    monkeypatch.setitem(web.app.config, 'TESTING', True)
    monkeypatch.setitem(web.app.config, 'WTF_CSRF_ENABLED', False)
    with web.app.app_context():
        web.init_db()
        db = web.get_db()
        g_a = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('分组A', '', '#111111', 1, 1)"
        ).lastrowid
        g_b = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('分组B', '', '#222222', 1, 1)"
        ).lastrowid
        db.commit()
    client = web.app.test_client()
    with client.session_transaction() as sess:
        sess['logged_in'] = True
    client.g_a = g_a
    client.g_b = g_b
    client.database = database
    return client


# ==================== 1. Freemail P0 / P1 / P2 ====================

def test_freemail_client_rejects_path_traversal_and_disables_redirects():
    client = FreemailClient('https://fm.example.com', 'secret-token')
    for bad_id in ('../sent/1', '1/download', '..', '.', '1?x=1', '1#frag', 'a b'):
        with pytest.raises(FreemailApiError) as exc:
            client.get_email_detail(bad_id)
        assert exc.value.status_code == 400
        with pytest.raises(FreemailApiError):
            client.download_raw_email(bad_id)
        with pytest.raises(FreemailApiError):
            client.delete_email(bad_id)
        with pytest.raises(FreemailApiError):
            client.get_sent_email_detail(bad_id)
        with pytest.raises(FreemailApiError):
            client.delete_sent_email(bad_id)

    redirect_resp = Mock(status_code=302, text='')
    with patch('outlook_web.freemail_client.requests.request', return_value=redirect_resp) as req_mock:
        with pytest.raises(FreemailApiError, match='重定向'):
            client.get_email_detail('123')
        assert req_mock.call_args.kwargs['allow_redirects'] is False

    with patch('outlook_web.freemail_client.requests.get', return_value=redirect_resp) as get_mock:
        with pytest.raises(FreemailApiError, match='重定向'):
            client.download_raw_email('123')
        assert get_mock.call_args.kwargs['allow_redirects'] is False


def test_freemail_ownership_check_on_detail_raw_and_delete(env, monkeypatch):
    deleted = []
    downloaded = []

    class StubClient:
        def __init__(self, *args, **kwargs):
            pass

        def get_email_detail(self, message_id):
            if str(message_id) == '10':
                return {'id': '10', 'to_addrs': 'Victim <victim@dom.test>', 'subject': 'Private', 'content': 'SECRET'}
            return {'id': str(message_id), 'to_addrs': 'Alice <alice@dom.test>; other@dom.test', 'subject': 'Mine', 'content': 'OK'}

        def download_raw_email(self, message_id):
            downloaded.append(str(message_id))
            return f'RAW-{message_id}'

        def delete_email(self, message_id):
            deleted.append(str(message_id))
            return {'success': True}

    monkeypatch.setattr(web, 'FreemailClient', StubClient)
    r = env.post('/api/freemail/instances', json={
        'name': 'FM', 'base_url': 'https://fm.dom.test', 'admin_token': 'tok',
        'group_id': env.g_a, 'domains': ['dom.test'],
    })
    inst_id = r.get_json()['instance']['id']
    with web.app.app_context():
        acc = {'email': 'alice@dom.test', 'account_type': 'freemail', 'freemail_instance_id': inst_id}
        # Victim email must be blocked in detail, raw, and delete
        bad_detail = web.fetch_freemail_account_email_detail(acc, '10')
        assert bad_detail['success'] is False
        assert 'SECRET' not in str(bad_detail)
        assert web.fetch_freemail_raw_email(acc, '10') is None
        assert downloaded == []
        del_bad = web.delete_freemail_account_emails(acc, [{'id': '10'}])
        assert del_bad['success'] is False and del_bad['failed_ids'] == ['10']
        assert deleted == []

        # Owned email (with display name & semicolon list) succeeds
        ok_detail = web.fetch_freemail_account_email_detail(acc, '20')
        assert ok_detail['success'] is True and ok_detail['email']['body'] == 'OK'
        assert web.fetch_freemail_raw_email(acc, '20') == 'RAW-20'
        del_ok = web.delete_freemail_account_emails(acc, [{'id': '20'}])
        assert del_ok['success'] is True and deleted == ['20']


def test_freemail_domain_sanitization_and_root_zone_validation(env, monkeypatch):
    cleaned = normalize_domain_list([
        'good.example.com',
        "evil'onclick=alert(1).com",
        '<script>.example.com',
        '*.wild.example.com',
        'sub-1.example.org.',
    ])
    assert cleaned == ['good.example.com', 'sub-1.example.org']
    assert normalize_single_domain('*.wild.example.com', allow_wildcard=True) == '*.wild.example.com'
    assert normalize_root_zone(' .Example.COM. ', strict=True) == 'example.com'
    with pytest.raises(ValueError):
        normalize_root_zone('com', strict=True)
    with pytest.raises(ValueError):
        normalize_root_zone("bad'zone.com", strict=True)

    class DirtyDomainsClient:
        def __init__(self, *args, **kwargs):
            pass

        def list_mail_domains(self):
            return {
                'rootZone': 'ok.example.com.',
                'items': [
                    {'domain': 's1.ok.example.com', 'status': 'active'},
                    {'domain': "x'><img src=x>.ok.example.com", 'status': 'active'},
                ],
            }

    monkeypatch.setattr(web, 'FreemailClient', DirtyDomainsClient)
    r = env.post('/api/freemail/instances', json={
        'name': 'FM', 'base_url': 'https://fm.dom.test', 'admin_token': 'tok', 'group_id': env.g_a,
    })
    inst_id = r.get_json()['instance']['id']
    res = env.get(f'/api/freemail/instances/{inst_id}/mail-domains')
    assert res.status_code == 200
    items = res.get_json()['items']
    assert [it['domain'] for it in items] == ['s1.ok.example.com']
    assert res.get_json()['root_zone'] == 'ok.example.com'


def test_freemail_external_generate_enforces_instance_group_scope_and_validation(env, monkeypatch):
    call_counter = {'n': 0}

    class GenClient:
        def __init__(self, *args, **kwargs):
            pass

        def get_domains(self):
            return ['allowed.test', 'other.test']

        def generate_random_mailbox(self, *, domain_index=0, length=0):
            call_counter['n'] += 1
            if call_counter['n'] == 2 and getattr(GenClient, 'fail_on_second', False):
                raise FreemailApiError('rate limit', 429)
            if getattr(GenClient, 'return_wrong_suffix', False):
                return {'email': 'sneaky@forbidden.test'}
            return {'email': f'u{call_counter["n"]}@allowed.test'}

    monkeypatch.setattr(web, 'FreemailClient', GenClient)
    inst_a = env.post('/api/freemail/instances', json={
        'name': 'InstA', 'base_url': 'https://a.fm.test', 'admin_token': 'tok-a',
        'group_id': env.g_a, 'domains': ['allowed.test'],
    }).get_json()['instance']['id']
    inst_b = env.post('/api/freemail/instances', json={
        'name': 'InstB', 'base_url': 'https://b.fm.test', 'admin_token': 'tok-b',
        'group_id': env.g_b, 'domains': ['allowed.test'],
    }).get_json()['instance']['id']

    key_b = env.post('/api/external-api-keys', json={
        'name': 'OnlyB', 'permission': 'readwrite',
        'restrict_groups': True, 'allowed_group_ids': [env.g_b],
        'allowed_suffixes': 'allowed.test',
    }).get_json()['key']['api_key']

    # Restricted key for group B MUST NOT hijack group A's instance_id
    r_hijack = env.post('/api/external/freemail/generate', headers={'X-API-Key': key_b}, json={
        'instance_id': inst_a, 'group_id': env.g_b, 'domain': 'allowed.test',
    })
    assert r_hijack.status_code == 403
    assert r_hijack.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    # Invalid non-int / system / non-existent group_id and out-of-range length rejected cleanly (400)
    assert env.post('/api/external/freemail/generate', headers={'X-API-Key': key_b}, json={
        'instance_id': inst_b, 'group_id': 'not-an-int',
    }).status_code == 400
    assert env.post('/api/external/freemail/generate', headers={'X-API-Key': key_b}, json={
        'instance_id': inst_b, 'group_id': env.g_b, 'length': 999,
    }).status_code == 400

    # Remote returning unexpected suffix must be rejected without saving locally
    GenClient.return_wrong_suffix = True
    r_wrong = env.post('/api/external/freemail/generate', headers={'X-API-Key': key_b}, json={
        'instance_id': inst_b, 'group_id': env.g_b, 'domain': 'allowed.test',
    })
    GenClient.return_wrong_suffix = False
    assert r_wrong.status_code == 403
    with web.app.app_context():
        assert web.get_account_by_email('sneaky@forbidden.test') is None

    # Mid-batch failure still persists already-created emails
    call_counter['n'] = 0
    GenClient.fail_on_second = True
    r_partial = env.post('/api/external/freemail/generate', headers={'X-API-Key': key_b}, json={
        'instance_id': inst_b, 'group_id': env.g_b, 'domain': 'allowed.test', 'count': 3,
    })
    GenClient.fail_on_second = False
    assert r_partial.status_code == 429
    assert r_partial.get_json()['emails'] == ['u1@allowed.test']
    with web.app.app_context():
        assert web.get_account_by_email('u1@allowed.test') is not None


def test_freemail_corrupt_token_isolation_disabled_no_fallback_and_sync_protections(env, monkeypatch):
    r1 = env.post('/api/freemail/instances', json={
        'name': 'BadEnc', 'base_url': 'https://bad.fm.test', 'admin_token': 'tok1',
        'group_id': env.g_a, 'domains': ['bad.test'], 'catch_all_enabled': True,
    })
    inst1_id = r1.get_json()['instance']['id']
    r2 = env.post('/api/freemail/instances', json={
        'name': 'GoodInst', 'base_url': 'https://good.fm.test', 'admin_token': 'tok2',
        'group_id': env.g_b, 'domains': ['shared.test'], 'catch_all_enabled': True,
    })
    inst2_id = r2.get_json()['instance']['id']

    with web.app.app_context():
        db = web.get_db()
        # Corrupt inst1 ciphertext
        db.execute("UPDATE freemail_instances SET admin_token_enc = 'enc:corrupted' WHERE id = ?", (inst1_id,))
        db.commit()
        store = web.freemail_store()
        # Unknown email and healthy instance Catch-All MUST NOT raise 500
        assert store.resolve_catchall_account('nobody@unknown.test') is None
        assert store.resolve_catchall_account('x@bad.test') is None
        healthy = store.resolve_catchall_account('ok@shared.test')
        assert healthy is not None and healthy['freemail_instance_id'] == inst2_id

        # Disabled bound instance must NOT fall back to another instance sharing the domain
        r3 = env.post('/api/freemail/instances', json={
            'name': 'DisabledShared', 'base_url': 'https://dis.fm.test', 'admin_token': 'tok3',
            'group_id': env.g_a, 'domains': ['shared.test'], 'enabled': False,
        })
        inst3_id = r3.get_json()['instance']['id']
        bound_disabled_acc = {'email': 'pinned@shared.test', 'account_type': 'freemail', 'freemail_instance_id': inst3_id}
        assert store.resolve_instance_for_account(bound_disabled_acc) is None

        # _freemail_resolve_instance_for_address must NOT blindly fall back for unrelated domains
        with pytest.raises(ValueError):
            web._freemail_resolve_instance_for_address('unmatched@unrelated.invalid')

        # upsert_synced_mailboxes skips manual aliases & temp_emails and preserves inactive status
        db.execute(
            "INSERT INTO accounts (email, account_type, provider, group_id, status) VALUES ('owner@outlook.com', 'outlook', 'outlook', ?, 'active')",
            (env.g_a,),
        )
        owner_id = db.execute("SELECT id FROM accounts WHERE email='owner@outlook.com'").fetchone()['id']
        db.execute("INSERT INTO account_aliases (account_id, alias_email) VALUES (?, 'manual-alias@shared.test')", (owner_id,))
        db.execute("INSERT INTO temp_emails (email, provider) VALUES ('temp-dup@shared.test', 'gptmail')")
        db.execute(
            "INSERT INTO accounts (email, account_type, provider, authorization_type, group_id, status, freemail_instance_id) "
            "VALUES ('stopped@shared.test', 'freemail', 'freemail', 'freemail', ?, 'inactive', ?)",
            (env.g_b, inst2_id),
        )
        db.commit()
        inst2 = store.require_instance(inst2_id)
        summary = store.upsert_synced_mailboxes(inst2, [
            'manual-alias@shared.test',
            'temp-dup@shared.test',
            'stopped@shared.test',
            'brandnew@shared.test',
        ])
        assert summary['added'] == 1
        assert summary['skipped'] == 3
        assert db.execute("SELECT status FROM accounts WHERE email='stopped@shared.test'").fetchone()['status'] == 'inactive'


def test_freemail_delete_mailboxes_respects_enabled_limit_and_partial_remote_failure(env, monkeypatch):
    class PartialFailDeleteClient:
        def __init__(self, *args, **kwargs):
            pass

        def batch_delete_mailboxes(self, addresses):
            return {
                'success': True,
                'success_count': 1,
                'fail_count': 1,
                'results': [
                    {'address': 'ok@del.test', 'success': True},
                    {'address': 'keep@del.test', 'success': False, 'error': 'upstream locked'},
                ],
            }

    monkeypatch.setattr(web, 'FreemailClient', PartialFailDeleteClient)
    inst_id = env.post('/api/freemail/instances', json={
        'name': 'DelInst', 'base_url': 'https://del.fm.test', 'admin_token': 'tok',
        'group_id': env.g_a, 'domains': ['del.test'],
    }).get_json()['instance']['id']

    with web.app.app_context():
        store = web.freemail_store()
        store.upsert_synced_mailboxes(store.require_instance(inst_id), ['ok@del.test', 'keep@del.test'])

    res = env.post(f'/api/freemail/instances/{inst_id}/mailboxes/delete', json={
        'addresses': ['ok@del.test', 'keep@del.test'], 'delete_remote': True,
    })
    assert res.status_code == 200
    body = res.get_json()
    assert body['local_removed'] == 1 and body['remote_failed'] == 1
    with web.app.app_context():
        db = web.get_db()
        assert db.execute("SELECT id FROM accounts WHERE email='ok@del.test'").fetchone() is None
        assert db.execute("SELECT id FROM accounts WHERE email='keep@del.test'").fetchone() is not None

    # Disabled instance rejected on delete & mail-domains action
    env.put(f'/api/freemail/instances/{inst_id}', json={'enabled': False})
    assert env.post(f'/api/freemail/instances/{inst_id}/mailboxes/delete', json={'addresses': ['keep@del.test']}).status_code == 400
    assert env.post(f'/api/freemail/instances/{inst_id}/mail-domains/rotate-random', json={}).status_code == 400


# ==================== 2. Temp Email & Outbound Protections ====================

def test_temp_emails_hides_secrets_normalizes_case_and_handles_edge_inputs(env, monkeypatch):
    with web.app.app_context():
        assert web.add_temp_email(
            'MixedCase@Duck.Test',
            provider='duckmail',
            duckmail_token='secret-dm-token',
            duckmail_account_id='dm-1',
            duckmail_password='secret-dm-password',
        )
        # Saved normalized lowercase
        row = web.get_temp_email_by_address('mixedcase@duck.test')
        assert row is not None and row['email'] == 'mixedcase@duck.test'

        # Message save satisfies case-sensitive FK even when called with uppercase address
        saved = web.save_temp_email_messages('MIXEDCASE@DUCK.TEST', [{
            'id': 'm1', 'from_address': 'a@b.test', 'subject': 'Hi', 'content': 'hello', 'timestamp': 100,
        }])
        assert saved == 1

    # GET /api/temp-emails must NOT expose secret columns
    resp = env.get('/api/temp-emails')
    assert resp.status_code == 200
    item = resp.get_json()['emails'][0]
    assert 'duckmail_token' not in item
    assert 'duckmail_password' not in item
    assert 'cloudflare_jwt' not in item
    assert item['duckmail_password_configured'] is True
    assert item['duckmail_token_configured'] is True

    # include_secret=True keeps secrets for export
    with web.app.app_context():
        secret_items = web.load_temp_emails(include_secret=True)
        assert secret_items[0]['duckmail_password']

    # upsert_cloudflare_temp_email updates mixed-case existing row by id and clears DuckMail secrets
    with web.app.app_context():
        db = web.get_db()
        db.execute("INSERT INTO temp_emails (email, provider, duckmail_password) VALUES ('LegacyUpper@CF.Test', 'duckmail', 'enc:old')")
        db.commit()
        ch_id, err = web.create_cloudflare_channel('cf-test', 'w.example.workers.dev', 'cf.test', 'pwd')
        assert not err
        ch = web.get_cloudflare_channel_by_id(ch_id)
        status, tid = web.upsert_cloudflare_temp_email('legacyupper@cf.test', ch, 'addr-99')
        assert status == 'updated' and tid is not None
        updated = web.get_temp_email_by_id(tid)
        assert updated['provider'] == 'cloudflare'
        assert updated['duckmail_password'] is None

    # Invalid inputs rejected gracefully (no 500)
    assert env.post('/api/temp-emails/tags', json={'temp_email_ids': '123', 'tag_id': 1, 'action': 'add'}).status_code == 400
    assert env.post('/api/temp-emails/batch-delete', json={'temp_email_ids': '123'}).status_code == 400
    assert env.post('/api/temp-emails/import', json={'provider': 'unknown', 'account_string': 'a@b.test'}).status_code == 400
    assert env.post('/api/temp-emails/generate', json={'provider': 'cloudflare', 'domain': None, 'username': None}).status_code == 200

    # DuckMail base URL SSRF guard & redirect rejection
    with web.app.app_context():
        web.set_setting('duckmail_base_url', 'http://127.0.0.1:9999')
        dm_res = web.duckmail_request('GET', '/domains')
        assert dm_res['success'] is False and '内网' in dm_res['error']

        web.set_setting('duckmail_base_url', 'https://api.duckmail.sbs')
        redir = Mock(status_code=302)
        with patch.object(web.requests, 'get', return_value=redir) as mock_get:
            dm_redir = web.duckmail_request('GET', '/domains')
            assert dm_redir['success'] is False and '重定向' in dm_redir['error']
            assert mock_get.call_args.kwargs['allow_redirects'] is False

    # DuckMail detail strips {email}: namespace prefix & parses malformed createdAt safely
    captured_ids = []
    def fake_dm_detail(_token, mid):
        captured_ids.append(mid)
        return {'id': mid, 'from': {'address': 'x@y.test'}, 'subject': 'S', 'text': 'Body', 'html': [], 'createdAt': 'not-a-date'}

    monkeypatch.setattr(web, 'get_duckmail_token_for_email', lambda _e: 'tok')
    monkeypatch.setattr(web, 'duckmail_get_message_detail', fake_dm_detail)
    r_det = env.get('/api/temp-emails/mixedcase@duck.test/messages/mixedcase@duck.test:raw-99')
    assert r_det.status_code == 200
    assert r_det.get_json()['success'] is True
    assert captured_ids == ['raw-99']
    assert r_det.get_json()['email']['timestamp'] == 0


# ==================== 3. iCloud Manager / Store / Routes ====================

def test_icloud_auto_login_retries_transient_code_errors_and_resets_deadline(tmp_path, monkeypatch):
    path = str(tmp_path / 'ic.db')
    db = sqlite3.connect(path)
    db.executescript('''CREATE TABLE accounts(id INTEGER PRIMARY KEY,email TEXT,status TEXT,proxy_url TEXT);
        CREATE TABLE account_aliases(id INTEGER PRIMARY KEY,account_id INTEGER,alias_email TEXT UNIQUE);
        CREATE TABLE temp_emails(id INTEGER PRIMARY KEY,email TEXT);
        INSERT INTO accounts VALUES(1,'r@example.com','active','');''')
    init_icloud_schema(db)
    db.commit()
    db.close()

    deadlines_at_login = []

    class StubICloudClient:
        def __init__(self, apple_id, region, channel, snapshot=None, proxy='', cancelled=lambda: False):
            self.cancelled = cancelled
            self.state = 'signed_out'
            self.expires_at = None
            self.deadline = time.monotonic() - 100  # Simulate stale deadline before lock

        def check(self):
            if self.cancelled():
                raise icloud_manager_mod.AppleProtocolError('cancelled')

        def snapshot(self):
            return {'state': self.state}

        def login(self, password):
            deadlines_at_login.append(self.deadline - time.monotonic())
            self.state = 'verification_required'

        def verify(self, code):
            assert code == '778899'
            self.state = 'connected'

        def close(self):
            pass

    cipher = Fernet(Fernet.generate_key())
    mgr = ICloudManager(path, lambda: cipher, StubICloudClient, clock=lambda: 2000)
    try:
        with mgr.store() as store:
            acc = store.save_account({
                'apple_id': 'a@example.com', 'region': 'global', 'mailbox_account_id': 1,
                'password': 'pw', 'code_url': 'https://code.example/otp', 'auto_login': True,
            })
        seq = iter(['', CodeFetchError(0), ValueError('接码读取超时'), '{"otp":"778899"}'])

        def fake_fetch(_url):
            nxt = next(seq)
            if isinstance(nxt, Exception):
                raise nxt
            return nxt

        monkeypatch.setattr(icloud_manager_mod, 'fetch_code_response', fake_fetch)
        monkeypatch.setattr(mgr.stopped, 'wait', lambda _s: False)
        mgr.auto_login(acc['id'], 'web')
        assert deadlines_at_login and deadlines_at_login[0] > 10
        with mgr.store() as store:
            assert store.session(acc['id'], 'web')['state'] == 'connected'

        # update_auto_create_runtime must NOT clobber user config columns
        with mgr.store() as store:
            store.save_auto_create_config(acc['id'], {'batch_size': 12, 'label_template': 'custom-{seq}'})
            store.update_auto_create_runtime(acc['id'], next_seq=9, last_status='completed')
            cfg = store.auto_create_config(acc['id'])
            assert cfg['batch_size'] == 12
            assert cfg['label_template'] == 'custom-{seq}'
            assert cfg['next_seq'] == 9
            assert cfg['last_status'] == 'completed'
    finally:
        mgr.stop()


def test_icloud_delete_stops_running_batch_and_after_request_skips_non_mutation(env, monkeypatch):
    with web.app.app_context():
        store = web.icloud_store()
        acc = store.save_account({'apple_id': 'del@example.com', 'region': 'global'})
        acc_id = acc['id']

    stop_calls = []
    monkeypatch.setattr(web.icloud_manager, 'stop_auto_create_batch', lambda aid: stop_calls.append(aid) or True)
    r_del = env.delete(f'/api/icloud/accounts/{acc_id}', json={'confirm': True})
    assert r_del.status_code == 200 and stop_calls == [acc_id]

    # Non-mutation POST like /api/accounts/trigger-forwarding-check must NOT run icloud_store().project()
    monkeypatch.setattr(web, 'process_forwarding_job', lambda: {'success': True, 'skipped': False})
    proj_called = []
    monkeypatch.setattr(web, 'icloud_store', lambda: proj_called.append(1) or Mock())
    r_trig = env.post('/api/accounts/trigger-forwarding-check')
    assert r_trig.status_code == 200
    assert proj_called == []


# ==================== 4. Forwarding & Scheduler Fixes ====================

def test_cron_from_crontab_sunday_zero_and_seven_and_scheduler_isolation(env, monkeypatch):
    from apscheduler.triggers.cron import CronTrigger

    tz = ZoneInfo('Asia/Shanghai')
    # 2026-04-12 is Sunday
    base = datetime(2026, 4, 12, 0, 0, tzinfo=tz)
    t0 = web._build_five_field_cron_trigger(CronTrigger, '0 3 * * 0', tz)
    t7 = web._build_five_field_cron_trigger(CronTrigger, '0 3 * * 7', tz)
    assert t0.get_next_fire_time(None, base).weekday() == 6  # Sunday
    assert t7.get_next_fire_time(None, base).weekday() == 6  # Sunday
    t_mon = web._build_five_field_cron_trigger(CronTrigger, '0 3 * * 1', tz)
    assert t_mon.get_next_fire_time(None, base).weekday() == 0  # Monday
    t_57 = web._build_five_field_cron_trigger(CronTrigger, '0 3 * * 5-7', tz)
    assert t_57.get_next_fire_time(None, base).weekday() == 6  # Sunday (2026-04-12 03:00)
    t_05 = web._build_five_field_cron_trigger(CronTrigger, '0 3 * * 0-5', tz)
    assert t_05.get_next_fire_time(None, base).weekday() == 6  # Sunday (no start>end crash)

    # add_webdav_backup_job passes max_instances=1 and coalesce=True
    added = {}

    class StubSched:
        def add_job(self, **kwargs):
            added[kwargs['id']] = kwargs

    with web.app.app_context():
        web.set_setting('webdav_backup_enabled', 'true')
        web.set_setting('webdav_backup_cron', '0 3 * * 7')
        ok = web.add_webdav_backup_job(StubSched(), CronTrigger, tz)
        assert ok is True
        assert added['webdav_backup']['max_instances'] == 1
        assert added['webdav_backup']['coalesce'] is True


def test_wecom_validation_smtp_crlf_sanitization_and_test_channel_error_masking(env, monkeypatch):
    # WeCom URL pinning
    assert forwarding_store.normalize_wecom_url(
        'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=abc_123-XYZ'
    ) == 'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=abc_123-XYZ'
    for bad in (
        'https://example.com/hook',
        'http://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=abc',
        'https://qyapi.weixin.qq.com/cgi-bin/webhook/send',
        'https://127.0.0.1/cgi-bin/webhook/send?key=abc',
    ):
        with pytest.raises(ValueError):
            forwarding_store.normalize_wecom_url(bad)

    # SMTP CRLF sanitization prevents EmailMessage ValueError
    sent_messages = []

    class FakeSMTP:
        def __init__(self, *args, **kwargs):
            pass

        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def ehlo(self):
            pass

        def login(self, *args):
            pass

        def send_message(self, msg):
            sent_messages.append(msg)

    monkeypatch.setattr(web.smtplib, 'SMTP_SSL', FakeSMTP)
    with web.app.app_context():
        ok = web.send_forward_email_with_config(
            {'recipient': 'to@example.com\r\nBcc:x@y.com', 'host': 'smtp.example.com', 'port': 465, 'from_email': 'from@example.com', 'use_ssl': True},
            '[邮件转发] Line1\r\nInjected: yes',
            'plain body',
        )
        assert ok is True and len(sent_messages) == 1
        assert '\r' not in sent_messages[0]['Subject'] and '\n' not in sent_messages[0]['Subject']

    # Legacy test-forward-channel masks secrets & URLs in error responses
    secret_url = 'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=SUPER_SECRET_KEY_999'
    monkeypatch.setattr(web, 'send_forward_wecom_with_config', Mock(side_effect=RuntimeError(f'failed calling {secret_url}')))
    r_test = env.post('/api/settings/test-forward-channel', json={
        'channel': 'wecom',
        'config': {'wecom': {'webhook_url': secret_url}},
    })
    assert r_test.status_code == 200
    err_text = r_test.get_json()['error']
    assert 'SUPER_SECRET_KEY_999' not in err_text
    assert 'qyapi.weixin.qq.com' not in err_text


def test_test_forward_channel_saved_secret_fallback_and_anti_leak_guards(env, monkeypatch):
    saved_wecom_url = 'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=SAVED_WECOM_KEY_777'
    with web.app.app_context():
        web.set_setting('smtp_host', 'smtp.saved.test')
        web.set_setting('smtp_username', 'saved-user@saved.test')
        web.set_setting_encrypted('smtp_password', 'SAVED_SMTP_PASS_123')
        web.set_setting_encrypted('telegram_bot_token', '999999:SAVED_TG_TOKEN_456')
        web.set_setting('telegram_proxy_url', 'http://proxy.saved.test:8080')
        web.set_setting_encrypted('wecom_webhook_url', saved_wecom_url)

    captured_smtp = []
    monkeypatch.setattr(
        web,
        'send_forward_email_with_config',
        lambda cfg, *_a, **_kw: captured_smtp.append(dict(cfg)) or True,
    )
    # 1a. SMTP 留空密码且 host/username 与已存一致 -> 自动回退已存密码
    r_smtp_ok = env.post('/api/settings/test-forward-channel', json={
        'channel': 'smtp',
        'config': {'smtp': {
            'host': 'SMTP.SAVED.TEST', 'port': 465, 'username': 'saved-user@saved.test',
            'password': '', 'recipient': 'to@example.com', 'use_ssl': True,
        }},
    })
    assert r_smtp_ok.status_code == 200 and r_smtp_ok.get_json()['success'] is True
    assert captured_smtp[-1]['password'] == 'SAVED_SMTP_PASS_123'

    # 1b. SMTP 负向防泄漏：修改 host 或 username 时不得回退已存密码
    env.post('/api/settings/test-forward-channel', json={
        'channel': 'smtp',
        'config': {'smtp': {
            'host': 'evil.attacker.test', 'port': 465, 'username': 'saved-user@saved.test',
            'password': '', 'recipient': 'to@example.com', 'use_ssl': True,
        }},
    })
    assert captured_smtp[-1]['password'] == ''

    env.post('/api/settings/test-forward-channel', json={
        'channel': 'smtp',
        'config': {'smtp': {
            'host': 'smtp.saved.test', 'port': 465, 'username': 'other-user@saved.test',
            'password': '', 'recipient': 'to@example.com', 'use_ssl': True,
        }},
    })
    assert captured_smtp[-1]['password'] == ''

    # 2a. Telegram 留空 bot_token 且 proxy_url 一致 -> 回退已存令牌
    captured_tg = []
    monkeypatch.setattr(
        web,
        'send_forward_telegram_with_config',
        lambda cfg, *_a, **_kw: captured_tg.append(dict(cfg)) or True,
    )
    r_tg_ok = env.post('/api/settings/test-forward-channel', json={
        'channel': 'telegram',
        'config': {'telegram': {
            'bot_token': '', 'chat_id': '123456', 'proxy_url': 'http://proxy.saved.test:8080',
        }},
    })
    assert r_tg_ok.status_code == 200 and r_tg_ok.get_json()['success'] is True
    assert captured_tg[-1]['bot_token'] == '999999:SAVED_TG_TOKEN_456'

    # 2b. Telegram 负向防泄漏：修改 proxy_url 时不得把已存令牌发送到新代理
    env.post('/api/settings/test-forward-channel', json={
        'channel': 'telegram',
        'config': {'telegram': {
            'bot_token': '', 'chat_id': '123456', 'proxy_url': 'http://evil-proxy.test:8080',
        }},
    })
    assert captured_tg[-1]['bot_token'] == ''

    # 3a. 企业微信留空 webhook_url -> 回退已存 Webhook 地址
    captured_wecom = []
    monkeypatch.setattr(
        web,
        'send_forward_wecom_with_config',
        lambda cfg, *_a, **_kw: captured_wecom.append(dict(cfg)) or True,
    )
    r_wc_ok = env.post('/api/settings/test-forward-channel', json={
        'channel': 'wecom',
        'config': {'wecom': {'webhook_url': ''}},
    })
    assert r_wc_ok.status_code == 200 and r_wc_ok.get_json()['success'] is True
    assert captured_wecom[-1]['webhook_url'] == saved_wecom_url

    # 3b. 企业微信留空回退后若发生异常，响应中仍严格脱敏已存密钥与 URL
    monkeypatch.setattr(
        web,
        'send_forward_wecom_with_config',
        Mock(side_effect=RuntimeError(f'upstream error {saved_wecom_url}')),
    )
    r_wc_err = env.post('/api/settings/test-forward-channel', json={
        'channel': 'wecom',
        'config': {'wecom': {'webhook_url': ''}},
    })
    assert r_wc_err.status_code == 200 and r_wc_err.get_json()['success'] is False
    assert 'SAVED_WECOM_KEY_777' not in r_wc_err.get_json()['error']
    assert 'qyapi.weixin.qq.com' not in r_wc_err.get_json()['error']


def test_webdav_ssrf_and_rate_limit_protection(env):
    r_ssrf = env.post('/api/settings/test-webdav-backup', json={
        'config': {'url': 'http://127.0.0.1:8080/dav'},
    })
    assert r_ssrf.get_json()['success'] is False
    assert '内网' in r_ssrf.get_json()['error']

    # Verify rate-limiting applies on repeated wrong login_password in upload-webdav-backup
    with web.login_attempts_lock:
        web.login_attempts.clear()
    statuses = []
    for _ in range(web.MAX_LOGIN_ATTEMPTS + 1):
        resp = env.post('/api/settings/upload-webdav-backup', json={'login_password': 'definitely-wrong-password'})
        statuses.append(resp.status_code)
    assert 429 in statuses
    with web.login_attempts_lock:
        web.login_attempts.clear()


def test_forwarding_replay_delivers_to_newly_added_channel_and_history_validation(env, monkeypatch):
    ch1 = env.post('/api/notification-channels', json={
        'name': 'Feishu1', 'type': 'feishu',
        'config': {'webhook_url': 'https://open.feishu.cn/open-apis/bot/v2/hook/ch1'},
    }).get_json()['channel']['id']
    ch2 = env.post('/api/notification-channels', json={
        'name': 'Feishu2', 'type': 'feishu',
        'config': {'webhook_url': 'https://open.feishu.cn/open-apis/bot/v2/hook/ch2'},
    }).get_json()['channel']['id']

    with web.app.app_context():
        db = web.get_db()
        acc_id = db.execute(
            "INSERT INTO accounts (email, account_type, group_id, forward_enabled) VALUES ('replay@example.com', 'imap', ?, 1)",
            (env.g_a,),
        ).lastrowid
        db.commit()
        acc = dict(db.execute('SELECT * FROM accounts WHERE id=?', (acc_id,)).fetchone())

    env.put('/api/forwarding/policies', json={
        'scope_type': 'account', 'scope_id': acc_id, 'mode': 'custom', 'channel_ids': [ch1],
    })
    sent_hooks = []
    items = [{'id': 'msg-replay-1', 'date': '2090-01-01T00:00:00Z', 'folder': 'inbox'}]
    monkeypatch.setattr(web, 'fetch_forward_candidates', lambda *a, **kw: {'success': True, 'emails': items})
    monkeypatch.setattr(web, 'fetch_forward_detail', lambda _a, mid, _f, *a, **kw: {'id': mid, 'subject': 'Sub', 'body': 'Body'})
    monkeypatch.setattr(web, 'send_forward_feishu', lambda text, config=None: sent_hooks.append(config['webhook_url']) or True)

    with web.app.app_context():
        web.process_forwarding_account(acc, web.build_forwarding_job_config())
        assert len(sent_hooks) == 1 and sent_hooks[0].endswith('/ch1')

    # Add ch2 and reset cursor to trigger replay
    env.put('/api/forwarding/policies', json={
        'scope_type': 'account', 'scope_id': acc_id, 'mode': 'custom', 'channel_ids': [ch1, ch2],
    })
    with web.app.app_context():
        assert web.set_account_forward_cursor(acc_id, None)
        acc = dict(web.get_db().execute('SELECT * FROM accounts WHERE id=?', (acc_id,)).fetchone())
        web.process_forwarding_account(acc, web.build_forwarding_job_config())

    # ch1 must NOT be re-sent; ch2 MUST receive the replayed message!
    assert len(sent_hooks) == 2
    assert sent_hooks[0].endswith('/ch1')
    assert sent_hooks[1].endswith('/ch2')

    # History API rejects non-int source_id/group_id/channel_id with 400 and loads attempt_history cleanly
    assert env.get('/api/forwarding/history?source_id=abc').status_code == 400
    assert env.get('/api/forwarding/history?channel_id=xyz').status_code == 400
    r_hist = env.get(f'/api/forwarding/history?source_id={acc_id}')
    assert r_hist.status_code == 200
    hist_items = r_hist.get_json()['history']
    assert len(hist_items) == 2
    assert all(len(h['attempt_history']) == 1 for h in hist_items)

    # resolve_policy does not hang on cyclic group parent_id
    with web.app.app_context():
        db = web.get_db()
        db.execute('UPDATE groups SET parent_id=? WHERE id=?', (env.g_b, env.g_a))
        db.execute('UPDATE groups SET parent_id=? WHERE id=?', (env.g_a, env.g_b))
        db.commit()
        resolved = forwarding_store.resolve_policy(db, account_id=acc_id)
        assert resolved['source_id'] == acc_id


def test_external_get_emails_v2_updates_count_after_filtering(env, monkeypatch):
    with web.app.app_context():
        web.set_setting('external_api_key', 'ext-count-key')
        web.add_account('count@example.com', '', '', '', group_id=env.g_a, account_type='imap', provider='custom', imap_host='imap.example.com', imap_password='pw')
    monkeypatch.setattr(web, 'fetch_account_emails', lambda *a, **kw: {
        'success': True,
        'emails': [
            {'id': '1', 'subject': 'Keep this', 'from': 'a@b.test', 'body_preview': 'hello'},
            {'id': '2', 'subject': 'Drop this', 'from': 'a@b.test', 'body_preview': 'world'},
        ],
        'count': 2,
    })
    res = env.get('/api/external/emails?email=count@example.com&subject_contains=Keep', headers={'X-API-Key': 'ext-count-key'})
    assert res.status_code == 200
    payload = res.get_json()
    assert len(payload['emails']) == 1
    assert payload['count'] == 1
