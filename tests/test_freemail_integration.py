import importlib
import json
import os
import pathlib
import subprocess
import tempfile

import pytest

os.environ.setdefault('SECRET_KEY', 'test-freemail-secret')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='fm-int-'), 'app.db'))
web = importlib.import_module('web_outlook_app')

from outlook_web.freemail_client import FreemailClient

ROOT = pathlib.Path(__file__).resolve().parents[1]
CLIENT_ID = '3f2504e0-4f89-11d3-9a0c-0305e82c3301'


class FakeFreemailClient:
    def __init__(self, base_url, admin_token, *, timeout=20):
        self.base_url = base_url
        self.admin_token = admin_token
        self.timeout = timeout

    def get_session(self):
        return {'authenticated': True, 'role': 'admin', 'username': '__root__', 'strictAdmin': True}

    def get_domains(self):
        return list(FakeFreemailClient.state['domains'])

    def get_quota(self):
        return {'limit': -1, 'used': len(FakeFreemailClient.state['remote_mailboxes']), 'remaining': -1}

    def list_mailboxes(self, *, page=1, size=200, domain='', q=''):
        items = list(FakeFreemailClient.state['remote_mailboxes'])
        if domain:
            items = [m for m in items if m['address'].endswith('@' + domain)]
        if q:
            items = [m for m in items if q.lower() in m['address'].lower()]
        start = (page - 1) * size
        return {'list': items[start:start + size], 'total': len(items)}

    def generate_random_mailbox(self, *, domain_index=0, length=0):
        FakeFreemailClient.state['seq'] += 1
        dom = FakeFreemailClient.state['domains'][domain_index]
        addr = f"rnd{FakeFreemailClient.state['seq']}@{dom}"
        FakeFreemailClient.state['remote_mailboxes'].append({'id': 100 + FakeFreemailClient.state['seq'], 'address': addr})
        return {'email': addr, 'expires': 9999999999}

    def create_custom_mailbox(self, local, *, domain_index=0):
        dom = FakeFreemailClient.state['domains'][domain_index]
        addr = f'{local}@{dom}'
        FakeFreemailClient.state['remote_mailboxes'].append({'id': 500, 'address': addr})
        return {'email': addr, 'expires': 9999999999}

    def generate_batch_all_domains(self, count_per_domain=3):
        created = []
        for dom in FakeFreemailClient.state['domains']:
            for _ in range(count_per_domain):
                FakeFreemailClient.state['seq'] += 1
                addr = f"bat{FakeFreemailClient.state['seq']}@{dom}"
                created.append({'email': addr, 'domain': dom})
                FakeFreemailClient.state['remote_mailboxes'].append({'id': 200 + FakeFreemailClient.state['seq'], 'address': addr})
        return {'success': True, 'domains': list(FakeFreemailClient.state['domains']), 'created': created, 'total': len(created)}

    def batch_delete_mailboxes(self, addresses):
        FakeFreemailClient.state['deleted_remote'].extend(addresses)
        FakeFreemailClient.state['remote_mailboxes'] = [
            m for m in FakeFreemailClient.state['remote_mailboxes'] if m['address'] not in addresses
        ]
        return {'success': True, 'success_count': len(addresses), 'fail_count': 0, 'results': []}

    def list_emails(self, mailbox, *, limit=50):
        FakeFreemailClient.state['last_mailbox'] = mailbox
        return [{
            'id': '901',
            'sender': 'noreply@service.test',
            'to_addrs': mailbox,
            'subject': 'Your verification code',
            'received_at': '2026-12-22T05:00:00Z',
            'is_read': 0,
            'preview': 'Your code is 654321',
            'verification_code': '654321',
        }]

    def get_email_detail(self, message_id):
        owner = FakeFreemailClient.state.get('detail_owner_override') or FakeFreemailClient.state.get('last_mailbox') or 'alice@iseeu.asia'
        return {
            'id': str(message_id),
            'sender': 'noreply@service.test',
            'to_addrs': owner,
            'subject': 'Your verification code',
            'content': 'Your code is 654321',
            'html_content': '<p>Your code is <b>654321</b></p>',
            'verification_code': '654321',
            'received_at': '2026-12-22T05:00:00Z',
        }

    def download_raw_email(self, message_id):
        return f'From: noreply@service.test\r\nSubject: Raw {message_id}\r\n\r\nCode 654321'

    def delete_email(self, message_id):
        FakeFreemailClient.state['deleted_emails'].append(str(message_id))
        return {'success': True}

    def list_mail_domains(self):
        return {
            'rootZone': FakeFreemailClient.state['root_zone'],
            'items': list(FakeFreemailClient.state['mail_domains']),
        }

    def add_manual_mail_domain(self, domain):
        if domain not in FakeFreemailClient.state['domains']:
            FakeFreemailClient.state['domains'].append(domain)
        FakeFreemailClient.state['mail_domains'].append({'domain': domain, 'source': 'manual', 'status': 'active', 'dns_active': True})
        return {'created': True, 'domain': domain}

    def rotate_random_domain(self):
        new_dom = 'rot99.959298.xyz'
        if new_dom not in FakeFreemailClient.state['domains']:
            FakeFreemailClient.state['domains'].append(new_dom)
        FakeFreemailClient.state['mail_domains'].append({'domain': new_dom, 'source': 'auto', 'status': 'active', 'dns_active': True})
        return {'domain': new_dom}

    def rotate_custom_domain(self, label):
        new_dom = f'{label}.959298.xyz'
        if new_dom not in FakeFreemailClient.state['domains']:
            FakeFreemailClient.state['domains'].append(new_dom)
        return {'domain': new_dom}

    def restore_mail_domain_dns(self, domain, duration_minutes=30):
        FakeFreemailClient.state['dns_actions'].append(('restore', domain, duration_minutes))
        return {'domain': domain, 'restored': True, 'durationMinutes': duration_minutes}

    def remove_mail_domain_dns(self, domain):
        FakeFreemailClient.state['dns_actions'].append(('remove', domain))
        return {'domain': domain, 'removed': True}

    def send_email(self, *, from_addr, to, subject, text='', html='', from_name=''):
        rec = {
            'id': 77,
            'from_addr': from_addr,
            'recipients': to if isinstance(to, str) else ', '.join(to),
            'subject': subject,
            'text_content': text,
            'html_content': html,
            'provider': 'resend',
            'status': 'delivered',
            'created_at': '2026-12-22 13:15:00',
        }
        FakeFreemailClient.state['sent'].append(rec)
        return {'success': True, 'id': 're_77', 'provider': 'resend'}

    def list_sent_emails(self, from_addr, *, limit=20):
        return [s for s in FakeFreemailClient.state['sent'] if s['from_addr'] == from_addr][:limit]

    def get_sent_email_detail(self, sent_id):
        for s in FakeFreemailClient.state['sent']:
            if str(s['id']) == str(sent_id):
                return s
        return {}

    def delete_sent_email(self, sent_id):
        FakeFreemailClient.state['sent'] = [s for s in FakeFreemailClient.state['sent'] if str(s['id']) != str(sent_id)]
        return {'success': True}


@pytest.fixture
def fm_env(tmp_path, monkeypatch):
    FakeFreemailClient.state = {
        'seq': 0,
        'root_zone': '959298.xyz',
        'domains': ['959298.xyz', 'iseeu.asia', 'unlockaiuse.com', 's1.959298.xyz'],
        'remote_mailboxes': [
            {'id': 1, 'address': 'alice@iseeu.asia'},
            {'id': 2, 'address': 'bob@unlockaiuse.com'},
            {'id': 3, 'address': 'sub1@s1.959298.xyz'},
            {'id': 4, 'address': 'existing@outlook.com'},  # Collision with existing Outlook account must be skipped
        ],
        'mail_domains': [
            {'domain': 's1.959298.xyz', 'source': 'auto', 'status': 'active', 'dns_active': True},
            {'domain': 'old1.959298.xyz', 'source': 'auto', 'status': 'retired', 'dns_active': False},
        ],
        'deleted_remote': [],
        'deleted_emails': [],
        'dns_actions': [],
        'sent': [],
    }
    database = str(tmp_path / 'fm.db')
    monkeypatch.setattr(web, 'DATABASE', database)
    monkeypatch.setattr(web.icloud_manager, 'database', database)
    monkeypatch.setattr(web, 'icloud_wake', lambda _: None)
    monkeypatch.setattr(web.icloud_manager, 'schedule', lambda _: False)
    monkeypatch.setattr(web, 'FreemailClient', FakeFreemailClient)
    # 避免本机代理 Fake-IP DNS (如 198.18.x.x) 干扰测试域名解析，仍保留 IP/localhost SSRF 校验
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
        g_fm = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('域名邮箱', 'Freemail', '#0d9488', 1, 1)"
        ).lastrowid
        g_other = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('其他分组', '', '#2563eb', 1, 1)"
        ).lastrowid
        db.commit()
        assert web.add_account('existing@outlook.com', 'pw', CLIENT_ID, 'rt', group_id=g_other)

    client = web.app.test_client()
    with client.session_transaction() as sess:
        sess['logged_in'] = True
    client.g_fm = g_fm
    client.g_other = g_other
    return client


def test_freemail_instance_crud_sync_generate_mail_domains_and_send(fm_env):
    # SSRF and validation checks
    assert fm_env.post('/api/freemail/instances', json={'name': 'bad', 'base_url': 'http://127.0.0.1:8787', 'admin_token': 'tok'}).status_code == 400
    assert fm_env.post('/api/freemail/instances', json={'name': '', 'base_url': 'https://freemail.959298.xyz', 'admin_token': 'tok'}).status_code == 400

    # Create instance
    r_create = fm_env.post('/api/freemail/instances', json={
        'name': '主力 Freemail',
        'base_url': 'https://freemail.959298.xyz/',
        'admin_token': 'super-secret-jwt-token',
        'group_id': fm_env.g_fm,
        'enabled': True,
        'catch_all_enabled': True,
    })
    assert r_create.status_code == 200
    assert 'no-store' in r_create.headers.get('Cache-Control', '')
    inst = r_create.get_json()['instance']
    inst_id = inst['id']
    assert inst['base_url'] == 'https://freemail.959298.xyz'
    assert inst['token_configured'] is True
    assert 'admin_token' not in inst

    # Token is encrypted in SQLite
    with web.app.app_context():
        raw_enc = web.get_db().execute('SELECT admin_token_enc FROM freemail_instances WHERE id = ?', (inst_id,)).fetchone()[0]
        assert raw_enc.startswith('enc:')
        assert 'super-secret-jwt-token' not in raw_enc

    # Test connection populates domains, root_zone, and remote count
    r_test = fm_env.post(f'/api/freemail/instances/{inst_id}/test')
    assert r_test.status_code == 200
    t_body = r_test.get_json()
    assert t_body['success'] is True
    assert len(t_body['domains']) == 4
    assert t_body['root_zone'] == '959298.xyz'
    assert t_body['domain_admin_supported'] is True

    # Sync remote mailboxes into local bound group (existing@outlook.com collision must be skipped safely)
    r_sync = fm_env.post(f'/api/freemail/instances/{inst_id}/sync', json={'max_pages': 5})
    assert r_sync.status_code == 200
    s_body = r_sync.get_json()
    assert s_body['added'] == 3
    assert s_body['skipped'] == 1
    assert s_body['instance']['local_mailbox_count'] == 3

    with web.app.app_context():
        # Existing outlook account remains untouched in g_other
        outlook_acc = web.get_account_by_email('existing@outlook.com')
        assert outlook_acc['account_type'] == 'outlook'
        assert outlook_acc['group_id'] == fm_env.g_other
        # Freemail accounts are real rows in g_fm
        alice = web.get_account_by_email('alice@iseeu.asia')
        assert alice['account_type'] == 'freemail'
        assert alice['group_id'] == fm_env.g_fm

    # Single custom create & batch generate (single + all)
    r_one = fm_env.post(f'/api/freemail/instances/{inst_id}/mailboxes/create', json={
        'domain': 'iseeu.asia', 'local': 'custom1', 'remark': '自定义',
    })
    assert r_one.status_code == 200
    assert r_one.get_json()['email'] == 'custom1@iseeu.asia'

    r_batch = fm_env.post(f'/api/freemail/instances/{inst_id}/mailboxes/generate-batch', json={
        'mode': 'all', 'count_per_domain': 1,
    })
    assert r_batch.status_code == 200
    assert r_batch.get_json()['total'] == 4

    # Unified Web mail endpoints work for BOTH synced AND unsynced Catch-All addresses
    r_mail = fm_env.get('/api/emails/alice@iseeu.asia?folder=all')
    assert r_mail.status_code == 200
    m_body = r_mail.get_json()
    assert m_body['success'] is True
    assert m_body['emails'][0]['verification_code'] == '654321'

    r_catchall = fm_env.get('/api/emails/never_synced_999@s1.959298.xyz?folder=inbox')
    assert r_catchall.status_code == 200
    assert r_catchall.get_json()['emails'][0]['to'] == 'never_synced_999@s1.959298.xyz'

    r_detail = fm_env.get('/api/email/never_synced_999@s1.959298.xyz/901')
    assert r_detail.status_code == 200
    assert '654321' in r_detail.get_json()['email']['body']

    # Cross-mailbox detail / raw / delete must be rejected when to_addrs does not match
    FakeFreemailClient.state['detail_owner_override'] = 'alice@iseeu.asia'
    r_cross = fm_env.get('/api/email/never_synced_999@s1.959298.xyz/901')
    assert r_cross.get_json()['success'] is False
    FakeFreemailClient.state.pop('detail_owner_override', None)
    FakeFreemailClient.state['last_mailbox'] = 'alice@iseeu.asia'

    r_raw = fm_env.get('/api/email/alice@iseeu.asia/901/raw')
    assert r_raw.status_code == 200
    assert 'Code 654321' in r_raw.get_json()['raw']

    r_del_mail = fm_env.post('/api/emails/delete', json={'email': 'alice@iseeu.asia', 'ids': ['901']})
    assert r_del_mail.status_code == 200
    assert r_del_mail.get_json()['success'] is True
    assert FakeFreemailClient.state['deleted_emails'] == ['901']

    # Domain rotation & DNS admin endpoints
    r_md = fm_env.get(f'/api/freemail/instances/{inst_id}/mail-domains')
    assert r_md.status_code == 200
    assert len(r_md.get_json()['items']) == 2

    assert fm_env.post(f'/api/freemail/instances/{inst_id}/mail-domains/rotate-random', json={}).status_code == 200
    assert fm_env.post(f'/api/freemail/instances/{inst_id}/mail-domains/rotate-custom', json={'label': 'vip'}).status_code == 200
    assert fm_env.post(f'/api/freemail/instances/{inst_id}/mail-domains/manual', json={'domain': 'extra.959298.xyz'}).status_code == 200
    assert fm_env.post(f'/api/freemail/instances/{inst_id}/mail-domains/restore-dns', json={'domain': 'old1.959298.xyz', 'duration_minutes': 45}).status_code == 200
    assert fm_env.post(f'/api/freemail/instances/{inst_id}/mail-domains/remove-dns', json={'domain': 'old1.959298.xyz'}).status_code == 200
    assert ('restore', 'old1.959298.xyz', 45) in FakeFreemailClient.state['dns_actions']
    assert ('remove', 'old1.959298.xyz') in FakeFreemailClient.state['dns_actions']

    # Send email & sent history CRUD
    r_send = fm_env.post('/api/freemail/send', json={
        'from': 'alice@iseeu.asia',
        'to': ['target@example.com'],
        'subject': 'Hello Freemail',
        'text': 'Body text',
    })
    assert r_send.status_code == 200
    assert r_send.get_json()['provider'] == 'resend'

    r_sent = fm_env.get('/api/freemail/sent?from=alice@iseeu.asia')
    assert r_sent.status_code == 200
    assert len(r_sent.get_json()['sent']) == 1

    r_sent_det = fm_env.get('/api/freemail/sent/77?from=alice@iseeu.asia')
    assert r_sent_det.status_code == 200
    assert r_sent_det.get_json()['email']['subject'] == 'Hello Freemail'

    assert fm_env.delete('/api/freemail/sent/77?from=alice@iseeu.asia').status_code == 200
    assert fm_env.get('/api/freemail/sent?from=alice@iseeu.asia').get_json()['sent'] == []

    # Guard checks: Freemail accounts are excluded from Outlook refresh / reauth / auto-auth, and editable without IMAP password
    with web.app.app_context():
        alice_id = web.get_account_by_email('alice@iseeu.asia')['id']
    assert fm_env.post(f'/api/accounts/{alice_id}/refresh').get_json()['success'] is False
    assert fm_env.post(f'/api/accounts/{alice_id}/reauthorize', json={'redirected_url': 'https://x'}).status_code == 400
    assert fm_env.post(f'/api/accounts/{alice_id}/outlook-auto-auth').status_code == 400
    r_edit = fm_env.put(f'/api/accounts/{alice_id}', json={
        'email': 'alice@iseeu.asia', 'group_id': fm_env.g_fm, 'remark': '已编辑备注', 'status': 'active',
    })
    assert r_edit.status_code == 200
    assert r_edit.get_json()['success'] is True

    # Settings includes freemail_known_domains for Multi-API-Key suffix chips
    st = fm_env.get('/api/settings').get_json()['settings']
    assert 'iseeu.asia' in st['freemail_known_domains']
    assert '*.959298.xyz' in st['freemail_known_domains']

    # Delete mailbox (remote + local)
    r_mb_del = fm_env.post(f'/api/freemail/instances/{inst_id}/mailboxes/delete', json={
        'addresses': ['bob@unlockaiuse.com'], 'delete_remote': True,
    })
    assert r_mb_del.status_code == 200
    assert r_mb_del.get_json()['local_removed'] == 1
    assert r_mb_del.get_json()['remote_deleted'] == 1


def test_freemail_multi_apikey_scope_external_generate_and_projects(fm_env):
    r_inst = fm_env.post('/api/freemail/instances', json={
        'name': 'Freemail',
        'base_url': 'https://freemail.959298.xyz',
        'admin_token': 'tok-123456',
        'group_id': fm_env.g_fm,
    })
    inst_id = r_inst.get_json()['instance']['id']
    assert fm_env.post(f'/api/freemail/instances/{inst_id}/sync', json={}).status_code == 200

    # Create ReadOnly key for iseeu.asia + *.959298.xyz ONLY in g_fm
    ro_key = fm_env.post('/api/external-api-keys', json={
        'name': 'Freemail只读Key',
        'permission': 'readonly',
        'restrict_groups': True,
        'allowed_group_ids': [fm_env.g_fm],
        'allowed_suffixes': 'iseeu.asia, *.959298.xyz',
    }).get_json()['key']['api_key']

    # Create ReadWrite key for same scope
    rw_key = fm_env.post('/api/external-api-keys', json={
        'name': 'Freemail读写Key',
        'permission': 'readwrite',
        'restrict_groups': True,
        'allowed_group_ids': [fm_env.g_fm],
        'allowed_suffixes': 'iseeu.asia, *.959298.xyz',
    }).get_json()['key']['api_key']

    # GET /api/external/accounts filters strictly by group + suffix (excludes bob@unlockaiuse.com and existing@outlook.com)
    r_acc = fm_env.get('/api/external/accounts', headers={'X-API-Key': ro_key})
    assert r_acc.status_code == 200
    assert {a['email'] for a in r_acc.get_json()['accounts']} == {'alice@iseeu.asia', 'sub1@s1.959298.xyz'}

    # Catch-All external email pull respects suffix whitelist
    assert fm_env.get('/api/external/emails?email=fresh@iseeu.asia', headers={'X-API-Key': ro_key}).status_code == 200
    assert fm_env.get('/api/external/emails?email=fresh@s1.959298.xyz', headers={'X-API-Key': ro_key}).status_code == 200
    assert fm_env.get('/api/external/emails?email=fresh@unlockaiuse.com', headers={'X-API-Key': ro_key}).status_code == 403

    # External dynamic generate enforces permission + suffix
    assert fm_env.post('/api/external/freemail/generate', headers={'X-API-Key': ro_key}, json={'domain': 'iseeu.asia'}).status_code == 403
    assert fm_env.post('/api/external/freemail/generate', headers={'X-API-Key': rw_key}, json={'domain': 'unlockaiuse.com'}).status_code == 403
    r_gen = fm_env.post('/api/external/freemail/generate', headers={'X-API-Key': rw_key}, json={'domain': 'iseeu.asia', 'count': 2})
    assert r_gen.status_code == 200
    assert r_gen.get_json()['total'] == 2

    # External project start + concurrent claim works seamlessly on Freemail mailboxes
    r_proj = fm_env.post('/api/external/projects/start', headers={'X-API-Key': rw_key}, json={'project_key': 'fm-reg'})
    assert r_proj.status_code == 200
    claimed = []
    for idx in range(6):
        rc = fm_env.post('/api/external/projects/fm-reg/claim-random', headers={'X-API-Key': rw_key}, json={
            'caller_id': f'w-{idx}', 'task_id': f't-{idx}',
        }).get_json()
        if not rc['success']:
            break
        claimed.append(rc['data']['email'])
    assert len(claimed) == 4  # alice, sub1, + 2 generated @iseeu.asia (bob@unlockaiuse.com excluded!)
    assert all(e.endswith('@iseeu.asia') or e.endswith('.959298.xyz') for e in claimed)


def test_frontend_freemail_js_and_compose_integration():
    script = r'''
const fs = require('fs'), vm = require('vm');
const elements = new Map();
function makeEl(id) {
    return {
        id, value: '', checked: false, hidden: false, innerHTML: '', textContent: '', dataset: {},
        style: {}, firstChild: { nodeType: 3, textContent: '' },
        classList: { toggle() {}, add() {}, remove() {} },
        querySelectorAll: () => [],
    };
}
function getEl(id) {
    if (!elements.has(id)) elements.set(id, makeEl(id));
    return elements.get(id);
}
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, RegExp, Uint8Array, Object, Promise,
    document: {
        getElementById: getEl,
        querySelectorAll: () => [],
        querySelector: () => null,
        addEventListener: () => {},
    },
    window: {},
    escapeHtml: v => String(v ?? '').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;'),
    isTempEmailGroup: false,
    currentAccount: 'alice@iseeu.asia',
    currentAccountSummary: { id: 42, email: 'alice@iseeu.asia', account_type: 'freemail', provider: 'freemail', status: 'active' },
    elements, getEl,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/17-freemail.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/05-emails.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/07-settings.js', 'utf8'), ctx);
const out = vm.runInContext(`(() => {
    freemailUI.groups = [{ id: 19, name: '域名邮箱', level: 1 }];
    freemailUI.instances = [{
        id: 1, name: '主力 Freemail', base_url: 'https://freemail.959298.xyz',
        group_id: 19, group_name: '域名邮箱', enabled: true, catch_all_enabled: true,
        token_configured: true, domains: ['959298.xyz', 'iseeu.asia', 'unlockaiuse.com'],
        domain_count: 3, root_zone: '959298.xyz', local_mailbox_count: 10, remote_total_mailboxes: 25,
    }];
    freemailUI.knownDomains = ['959298.xyz', 'iseeu.asia', '*.959298.xyz'];
    freemailUI.selectedId = 1;
    renderFreemailModal();
    const candidate = getGraphSendMailCandidate();
    const presets = getExternalApiSuffixPresetsList();
    return {
        statsHasDomains: getEl('fmInstanceStats').innerHTML.includes('3'),
        chipsHasIseeu: getEl('fmDomainChips').innerHTML.includes('iseeu.asia'),
        isBoundGroup: isFreemailBoundGroup({ id: 19, name: '任意名' }),
        composeChannel: candidate ? candidate.channel : null,
        presetsHaveFreemail: presets.includes('iseeu.asia') && presets.includes('*.959298.xyz'),
    };
})()`, ctx);
console.log(JSON.stringify(out));
'''
    proc = subprocess.run(['node', '-e', script], cwd=ROOT, capture_output=True, text=True)
    assert proc.returncode == 0, proc.stderr
    res = json.loads(proc.stdout)
    assert res == {
        'statsHasDomains': True,
        'chipsHasIseeu': True,
        'isBoundGroup': True,
        'composeChannel': 'freemail',
        'presetsHaveFreemail': True,
    }
