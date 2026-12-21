import importlib
import json
import os
import pathlib
import subprocess
import tempfile
from unittest.mock import Mock

import pytest

os.environ.setdefault('SECRET_KEY', 'test-secret-key')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='ext-scope-'), 'app.db'))
web = importlib.import_module('web_outlook_app')

from outlook_web.icloud_protocol import DirectorySnapshot, HiddenAddress

ROOT = pathlib.Path(__file__).resolve().parents[1]
API_KEY = 'ext-scope-test-key'
CLIENT_ID = '3f2504e0-4f89-11d3-9a0c-0305e82c3301'


@pytest.fixture
def env_client(tmp_path, monkeypatch):
    database = str(tmp_path / 'app.db')
    monkeypatch.setattr(web, 'DATABASE', database)
    monkeypatch.setattr(web.icloud_manager, 'database', database)
    monkeypatch.setattr(web, 'icloud_wake', lambda _: None)
    monkeypatch.setattr(web.icloud_manager, 'schedule', lambda _: False)
    monkeypatch.setitem(web.app.config, 'TESTING', True)
    monkeypatch.setitem(web.app.config, 'WTF_CSRF_ENABLED', False)

    with web.app.app_context():
        web.init_db()
        web.set_setting('external_api_key', API_KEY)
        web.set_setting('external_api_key_permission', 'readwrite')
        web.set_setting('external_api_restrict_groups', 'false')
        web.set_setting('external_api_allowed_group_ids', '[]')
        web.set_setting('external_api_allowed_suffixes', '')

        db = web.get_db()
        g_reg = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('注册机专用', '', '#2563eb', 1, 2)"
        ).lastrowid
        g_priv = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('私人重要号', '', '#dc2626', 1, 2)"
        ).lastrowid
        g_icloud = db.execute(
            "INSERT INTO groups(name, description, color, parent_id, level) VALUES('icloud', '', '#6366f1', 1, 2)"
        ).lastrowid
        db.commit()

        assert web.add_account('bot1@outlook.com', 'p', CLIENT_ID, 'rt', group_id=g_reg)
        assert web.add_account('bot2@outlook.uk', 'p', CLIENT_ID, 'rt', group_id=g_reg)
        assert web.add_account('bot3@hotmail.com', 'p', CLIENT_ID, 'rt', group_id=g_reg)
        assert web.add_account('bot4@gmail.com', '', '', '', group_id=g_reg, account_type='imap', provider='gmail', imap_password='ap')
        assert web.add_account('bot5@evil-outlook.com', '', '', '', group_id=g_reg, account_type='imap', provider='custom', imap_host='imap.example.com', imap_password='ap')
        assert web.add_account('private@outlook.com', 'p', CLIENT_ID, 'rt', group_id=g_priv)
        assert web.add_account('receiver@icloud.com', '', '', '', group_id=g_icloud, account_type='imap', provider='icloud', imap_password='ap')

        ic_box = web.get_account_by_email('receiver@icloud.com')
        store = web.icloud_store()
        ic_main = store.save_account({'apple_id': 'apple@example.com', 'region': 'global', 'mailbox_account_id': ic_box['id']})
        store.sync(ic_main['id'], DirectorySnapshot('web', (
            HiddenAddress('h1', 'hidden1@icloud.com', 'receiver@icloud.com', True, '注册1', ''),
            HiddenAddress('h2', 'hidden2@icloud.com', 'receiver@icloud.com', True, '注册2', ''),
        ), True))

    client = web.app.test_client()
    with client.session_transaction() as sess:
        sess['logged_in'] = True
    client.g_reg = g_reg
    client.g_priv = g_priv
    client.g_icloud = g_icloud
    client.ext_headers = {'X-API-Key': API_KEY}
    return client


def test_settings_api_validates_and_persists_external_scope(env_client):
    res0 = env_client.get('/api/settings').get_json()['settings']
    assert res0['external_api_restrict_groups'] == 'false'
    assert res0['external_api_allowed_group_ids'] == []
    assert res0['external_api_allowed_suffixes'] == ''

    bad_suffix = env_client.put('/api/settings', json={'external_api_allowed_suffixes': 'not_a_domain'})
    assert bad_suffix.status_code == 400

    bad_gid = env_client.put('/api/settings', json={'external_api_allowed_group_ids': ['abc']})
    assert bad_gid.status_code == 400

    ok = env_client.put('/api/settings', json={
        'external_api_restrict_groups': True,
        'external_api_allowed_group_ids': [env_client.g_reg, env_client.g_icloud],
        'external_api_allowed_suffixes': '@outlook.com/hotmail.com, icloud.com\noutlook.uk',
    })
    assert ok.status_code == 200
    assert ok.get_json()['success'] is True

    after = env_client.get('/api/settings').get_json()['settings']
    assert after['external_api_restrict_groups'] == 'true'
    assert after['external_api_allowed_group_ids'] == [env_client.g_reg, env_client.g_icloud]
    assert after['external_api_allowed_suffix_list'] == ['outlook.com', 'hotmail.com', 'icloud.com', 'outlook.uk']


def test_external_accounts_emails_and_writes_enforce_group_and_suffix_policy(env_client, monkeypatch):
    fetch_mock = Mock(return_value={'success': True, 'emails': [], 'method': 'Graph API', 'has_more': False})
    monkeypatch.setattr(web, 'fetch_account_emails', fetch_mock)

    # Restrict to g_reg + g_icloud, and suffixes outlook.uk + icloud.com
    resp_save = env_client.put('/api/settings', json={
        'external_api_restrict_groups': True,
        'external_api_allowed_group_ids': [env_client.g_reg, env_client.g_icloud],
        'external_api_allowed_suffixes': 'outlook.uk/icloud.com',
    })
    assert resp_save.status_code == 200

    # 1. GET /api/external/accounts returns matching group + suffix, INCLUDING active usable iCloud privacy sub-mailboxes by default
    r_list = env_client.get('/api/external/accounts', headers=env_client.ext_headers)
    assert r_list.status_code == 200
    emails = {item['email'] for item in r_list.get_json()['accounts']}
    assert emails == {'bot2@outlook.uk', 'receiver@icloud.com', 'hidden1@icloud.com', 'hidden2@icloud.com'}
    assert 'bot5@evil-outlook.com' not in emails
    assert 'private@outlook.com' not in emails

    # Opt-out via include_icloud_managed=false excludes managed sub-mailboxes
    r_without_ic = env_client.get('/api/external/accounts?include_icloud_managed=false', headers=env_client.ext_headers)
    assert r_without_ic.status_code == 200
    emails_no_ic = {item['email'] for item in r_without_ic.get_json()['accounts']}
    assert emails_no_ic == {'bot2@outlook.uk', 'receiver@icloud.com'}

    # GET /api/groups reports icloud_managed_count accurately
    groups_payload = env_client.get('/api/groups').get_json()['groups']
    icloud_group_row = next(g for g in groups_payload if g['id'] == env_client.g_icloud)
    reg_group_row = next(g for g in groups_payload if g['id'] == env_client.g_reg)
    assert icloud_group_row['account_count'] == 1
    assert icloud_group_row['icloud_managed_count'] == 2
    assert reg_group_row['icloud_managed_count'] == 0

    # Explicit unauthorized group_id returns 403
    r_bad_grp = env_client.get(f'/api/external/accounts?group_id={env_client.g_priv}', headers=env_client.ext_headers)
    assert r_bad_grp.status_code == 403
    assert r_bad_grp.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'

    # 2. GET /api/external/emails enforces both group & suffix before fetching
    assert env_client.get('/api/external/emails?email=bot2@outlook.uk', headers=env_client.ext_headers).status_code == 200
    assert env_client.get('/api/external/emails?email=hidden1@icloud.com', headers=env_client.ext_headers).status_code == 200
    assert fetch_mock.call_count == 2

    for denied_email in ('private@outlook.com', 'bot1@outlook.com', 'bot4@gmail.com', 'bot5@evil-outlook.com'):
        r_deny = env_client.get(f'/api/external/emails?email={denied_email}', headers=env_client.ext_headers)
        assert r_deny.status_code == 403, denied_email
        assert r_deny.get_json()['code'] == 'EXTERNAL_API_SCOPE_DENIED'
    assert fetch_mock.call_count == 2  # Never reached IMAP/Graph for denied targets

    # 3. Write APIs cannot import into forbidden group, delete forbidden mailbox, or move forbidden mailbox into allowed group
    r_imp_bad_grp = env_client.post('/api/external/accounts', headers=env_client.ext_headers, json={
        'group_id': env_client.g_priv,
        'accounts': [f'new1@outlook.uk----pw----{CLIENT_ID}----rt'],
    })
    assert r_imp_bad_grp.status_code == 403

    r_imp_bad_sfx = env_client.post('/api/external/accounts', headers=env_client.ext_headers, json={
        'group_id': env_client.g_reg,
        'accounts': [f'new2@gmail.com----pw----{CLIENT_ID}----rt'],
    })
    assert r_imp_bad_sfx.status_code == 403

    r_del_priv = env_client.delete('/api/external/accounts/email/private@outlook.com', headers=env_client.ext_headers)
    assert r_del_priv.status_code == 403
    with web.app.app_context():
        assert web.get_account_by_email('private@outlook.com') is not None
        priv_id = web.get_account_by_email('private@outlook.com')['id']

    r_move_esc = env_client.post('/api/external/accounts/batch-update-group', headers=env_client.ext_headers, json={
        'account_ids': [priv_id],
        'group_id': env_client.g_reg,
    })
    assert r_move_esc.status_code == 403

    # Upload endpoint respects suffix whitelist
    r_upload_bad = env_client.post('/api/external/outlook/upload', headers=env_client.ext_headers, json={
        'email': 'nope@gmail.com', 'password': 'pw',
    })
    assert r_upload_bad.status_code == 403


def test_external_projects_respect_group_and_suffix_policy(env_client):
    # Pre-create project containing ALL groups via internal API before restricting external API
    with web.app.app_context():
        web.start_project('reg-bot-pool')

    # Now restrict external API to g_reg ONLY + suffixes outlook.uk & hotmail.com
    env_client.put('/api/settings', json={
        'external_api_restrict_groups': True,
        'external_api_allowed_group_ids': [env_client.g_reg],
        'external_api_allowed_suffixes': 'outlook.uk, hotmail.com',
    })

    # External start with forbidden group_ids -> 403
    r_start_bad = env_client.post('/api/external/projects/start', headers=env_client.ext_headers, json={
        'project_key': 'bad-proj', 'group_ids': [env_client.g_priv],
    })
    assert r_start_bad.status_code == 403

    # External start without group_ids -> auto-narrows to allowed_group_ids only
    r_start_auto = env_client.post('/api/external/projects/start', headers=env_client.ext_headers, json={
        'project_key': 'auto-narrow-proj',
    })
    assert r_start_auto.status_code == 200
    assert r_start_auto.get_json()['data']['group_ids'] == [env_client.g_reg]

    # External list of preexisting all-groups project filters to allowed group + allowed suffixes only
    r_pool = env_client.get('/api/external/projects/reg-bot-pool/accounts', headers=env_client.ext_headers)
    assert r_pool.status_code == 200
    visible = {item['email'] for item in r_pool.get_json()['data']['accounts']}
    assert visible == {'bot2@outlook.uk', 'bot3@hotmail.com'}

    # Claiming repeatedly via external API ONLY claims outlook.uk & hotmail.com from g_reg, never private@ or outlook.com or gmail.com
    claimed = []
    for idx in range(5):
        r_claim = env_client.post('/api/external/projects/reg-bot-pool/claim-random', headers=env_client.ext_headers, json={
            'caller_id': 'worker', 'task_id': f't-{idx}',
        })
        assert r_claim.status_code == 200
        body = r_claim.get_json()
        if not body['success']:
            break
        claimed.append(body['data']['email'])
    assert set(claimed) == {'bot2@outlook.uk', 'bot3@hotmail.com'}

    # Restrict groups enabled with EMPTY allowed list denies everything cleanly
    env_client.put('/api/settings', json={
        'external_api_restrict_groups': True,
        'external_api_allowed_group_ids': [],
    })
    assert env_client.get('/api/external/accounts', headers=env_client.ext_headers).get_json()['total'] == 0
    assert env_client.post('/api/external/projects/start', headers=env_client.ext_headers, json={'project_key': 'none'}).status_code == 403


def test_multi_external_api_keys_crud_isolation_and_icloud_project_pool(env_client, monkeypatch):
    fetch_mock = Mock(return_value={'success': True, 'emails': [], 'method': 'IMAP', 'has_more': False})
    monkeypatch.setattr(web, 'fetch_account_emails', fetch_mock)

    # Initial list empty with no-store header
    r_init = env_client.get('/api/external-api-keys')
    assert r_init.status_code == 200
    assert 'no-store' in r_init.headers.get('Cache-Control', '')
    assert r_init.get_json()['keys'] == []

    # Validation checks
    assert env_client.post('/api/external-api-keys', json={'name': ''}).status_code == 400
    assert env_client.post('/api/external-api-keys', json={'name': '短Key', 'api_key': '1234'}).status_code == 400
    assert env_client.post('/api/external-api-keys', json={'name': '重复主Key', 'api_key': API_KEY}).status_code == 400
    assert env_client.post('/api/external-api-keys', json={'name': '非法权限', 'permission': 'admin'}).status_code == 400
    assert env_client.post('/api/external-api-keys', json={'name': '非法后缀', 'allowed_suffixes': 'bad_domain'}).status_code == 400

    # Create Key A: readonly, auto-generated key, g_reg only, hotmail.com only
    r_a = env_client.post('/api/external-api-keys', json={
        'name': '注册机A-Hotmail只读',
        'permission': 'readonly',
        'enabled': True,
        'restrict_groups': True,
        'allowed_group_ids': [env_client.g_reg],
        'allowed_suffixes': 'hotmail.com',
    })
    assert r_a.status_code == 200
    key_a = r_a.get_json()['key']
    assert len(key_a['api_key']) == 32
    assert key_a['permission'] == 'readonly'
    assert key_a['allowed_group_ids'] == [env_client.g_reg]
    assert key_a['allowed_suffix_list'] == ['hotmail.com']

    # Create Key B: readwrite, custom key, g_icloud only, icloud.com only
    custom_b = 'icloud-key-custom-00001111'
    r_b = env_client.post('/api/external-api-keys', json={
        'name': 'iCloud隐私专用Key',
        'api_key': custom_b,
        'permission': 'readwrite',
        'enabled': True,
        'restrict_groups': True,
        'allowed_group_ids': [env_client.g_icloud],
        'allowed_suffixes': '@icloud.com',
    })
    assert r_b.status_code == 200
    key_b = r_b.get_json()['key']
    assert key_b['api_key'] == custom_b

    # Duplicate key rejected both in multi-key create and legacy /api/settings
    assert env_client.post('/api/external-api-keys', json={'name': '重复', 'api_key': custom_b}).status_code == 400
    assert env_client.put('/api/settings', json={'external_api_key': custom_b}).status_code == 400

    headers_a = {'X-API-Key': key_a['api_key']}
    headers_b = {'X-API-Key': custom_b}

    # Key A only sees bot3@hotmail.com; forbidden from g_icloud and write endpoints
    r_a_acc = env_client.get('/api/external/accounts', headers=headers_a)
    assert r_a_acc.status_code == 200
    assert {item['email'] for item in r_a_acc.get_json()['accounts']} == {'bot3@hotmail.com'}
    assert env_client.get(f'/api/external/accounts?group_id={env_client.g_icloud}', headers=headers_a).status_code == 403
    assert env_client.get('/api/external/emails?email=hidden1@icloud.com', headers=headers_a).status_code == 403
    assert env_client.post('/api/external/projects/start', headers=headers_a, json={'project_key': 'deny-ro'}).status_code == 403

    # Key B sees receiver + ALL active usable iCloud privacy sub-mailboxes (3 total)
    r_b_acc = env_client.get(f'/api/external/accounts?group_id={env_client.g_icloud}', headers=headers_b)
    assert r_b_acc.status_code == 200
    assert r_b_acc.get_json()['total'] == 3
    assert {item['email'] for item in r_b_acc.get_json()['accounts']} == {
        'receiver@icloud.com', 'hidden1@icloud.com', 'hidden2@icloud.com',
    }
    assert env_client.get('/api/external/emails?email=hidden1@icloud.com', headers=headers_b).status_code == 200
    assert env_client.get('/api/external/emails?email=bot3@hotmail.com', headers=headers_b).status_code == 403

    # Key B starts a project WITHOUT use_alias_email=True -> automatically includes all iCloud privacy sub-mailboxes & supports concurrent claims
    r_start_ic = env_client.post('/api/external/projects/start', headers=headers_b, json={
        'project_key': 'icloud-auto-pool',
    })
    assert r_start_ic.status_code == 200
    assert r_start_ic.get_json()['data']['group_ids'] == [env_client.g_icloud]
    assert r_start_ic.get_json()['data']['total_count'] == 3

    r_ic_pool = env_client.get('/api/external/projects/icloud-auto-pool/accounts', headers=headers_b)
    assert r_ic_pool.status_code == 200
    assert {item['email'] for item in r_ic_pool.get_json()['data']['accounts']} == {
        'receiver@icloud.com', 'hidden1@icloud.com', 'hidden2@icloud.com',
    }

    # Concurrent claim of multiple iCloud addresses in the same group (without releasing first!)
    claimed_ic = []
    for idx in range(3):
        r_c = env_client.post('/api/external/projects/icloud-auto-pool/claim-random', headers=headers_b, json={
            'caller_id': f'ic-worker-{idx}', 'task_id': f'ic-task-{idx}',
        })
        assert r_c.status_code == 200
        body = r_c.get_json()
        assert body['success'] is True, body
        claimed_ic.append(body['data']['email'])
    assert set(claimed_ic) == {'receiver@icloud.com', 'hidden1@icloud.com', 'hidden2@icloud.com'}

    # last_used_at recorded for both keys
    keys_after = {item['id']: item for item in env_client.get('/api/external-api-keys').get_json()['keys']}
    assert keys_after[key_a['id']]['last_used_at'] != ''
    assert keys_after[key_b['id']]['last_used_at'] != ''

    # Disable Key A -> 401
    r_dis = env_client.put(f"/api/external-api-keys/{key_a['id']}", json={'enabled': False})
    assert r_dis.status_code == 200
    assert r_dis.get_json()['key']['enabled'] is False
    r_a_disabled = env_client.get('/api/external/accounts', headers=headers_a)
    assert r_a_disabled.status_code == 401

    # Re-enable Key A & expand suffix to outlook.com + hotmail.com
    r_upd = env_client.put(f"/api/external-api-keys/{key_a['id']}", json={
        'enabled': True,
        'allowed_suffixes': 'outlook.com, hotmail.com',
    })
    assert r_upd.status_code == 200
    r_a_acc2 = env_client.get('/api/external/accounts', headers=headers_a)
    assert {item['email'] for item in r_a_acc2.get_json()['accounts']} == {'bot1@outlook.com', 'bot3@hotmail.com'}

    # Delete Key A -> 401; legacy key still works with its own policy
    r_del = env_client.delete(f"/api/external-api-keys/{key_a['id']}")
    assert r_del.status_code == 200
    assert env_client.get('/api/external/accounts', headers=headers_a).status_code == 401
    assert env_client.get('/api/external/accounts', headers=env_client.ext_headers).status_code == 200


def test_frontend_settings_js_external_scope_helpers():
    script = r'''
const fs = require('fs'), vm = require('vm');
const elements = new Map();
function makeEl(id) {
    return {
        id, value: '', checked: false, hidden: false, innerHTML: '', textContent: '', dataset: {},
        classList: { toggle() {}, add() {}, remove() {} },
        querySelectorAll: () => [],
    };
}
function getEl(id) {
    if (!elements.has(id)) elements.set(id, makeEl(id));
    return elements.get(id);
}
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, RegExp, Uint8Array,
    document: {
        getElementById: getEl,
        querySelectorAll: () => [],
        querySelector: () => null,
    },
    escapeHtml: v => String(v ?? '').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;'),
    groups: [
        { id: 1, name: '默认分组', is_system: 0, level: 1, account_count: 2, icloud_managed_count: 0 },
        { id: 2, name: '临时邮箱', is_system: 1, level: 1, account_count: 5, icloud_managed_count: 0 },
        { id: 5, name: '二手号', is_system: 0, level: 1, account_count: 100, icloud_managed_count: 0 },
        { id: 18, name: 'icloud', is_system: 0, level: 2, parent_id: 1, account_count: 1, icloud_managed_count: 83 },
    ],
    elements, getEl,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/07-settings.js', 'utf8'), ctx);
const res = vm.runInContext(`(() => {
    const parsed = parseExternalApiSuffixInput('@outlook.com/hotmail.com, icloud.com\\noutlook.uk outlook.com');
    getEl('settingsExternalApiAllowedSuffixes').value = 'outlook.com';
    toggleExternalApiSuffixPreset('outlook.uk');
    const afterAdd = getEl('settingsExternalApiAllowedSuffixes').value;
    toggleExternalApiSuffixPreset('outlook.com');
    const afterRemove = getEl('settingsExternalApiAllowedSuffixes').value;
    renderExternalApiGroupScopeList([18]);
    const listHtml = getEl('settingsExternalApiGroupList').innerHTML;
    externalApiKeysList = [{
        id: 7, name: 'iCloud专用', api_key: 'abcdef1234567890abcdef1234567890',
        permission: 'readwrite', enabled: true, restrict_groups: true,
        allowed_group_ids: [18], allowed_suffixes: 'icloud.com', allowed_suffix_list: ['icloud.com'],
        last_used_at: '2026-12-21 19:30:00',
    }];
    renderExternalApiKeysList();
    const cardsMasked = getEl('externalApiKeyList').innerHTML;
    toggleRevealExternalApiKey(7);
    const cardsRevealed = getEl('externalApiKeyList').innerHTML;
    openExternalApiKeyEditor(7);
    const editorVisible = !getEl('externalApiKeyEditorCard').hidden;
    const editorGroupHtml = getEl('extKeyGroupList').innerHTML;
    return {
        parsed, afterAdd, afterRemove,
        hasDefault: listHtml.includes('默认分组'),
        hasTemp: listHtml.includes('临时邮箱'),
        hasIcloudChecked: listHtml.includes('value="18" checked'),
        hasIcloudTotalCount: listHtml.includes('ID:18 · 84（含 83 隐私）'),
        hasSecondHandCount: listHtml.includes('ID:5 · 100'),
        cardsMaskedHasMask: cardsMasked.includes('abcdef••••••7890') && cardsMasked.includes('icloud(84)'),
        cardsRevealedHasPlain: cardsRevealed.includes('abcdef1234567890abcdef1234567890'),
        editorVisible,
        editorHasIcloudTotal: editorGroupHtml.includes('ID:18 · 84（含 83 隐私）'),
    };
})()`, ctx);
console.log(JSON.stringify(res));
'''
    proc = subprocess.run(['node', '-e', script], cwd=ROOT, capture_output=True, text=True)
    assert proc.returncode == 0, proc.stderr
    out = json.loads(proc.stdout)
    assert out['parsed'] == ['outlook.com', 'hotmail.com', 'icloud.com', 'outlook.uk']
    assert out['afterAdd'] == 'outlook.com, outlook.uk'
    assert out['afterRemove'] == 'outlook.uk'
    assert out['hasDefault'] is True
    assert out['hasTemp'] is False
    assert out['hasIcloudChecked'] is True
    assert out['hasIcloudTotalCount'] is True
    assert out['hasSecondHandCount'] is True
    assert out['cardsMaskedHasMask'] is True
    assert out['cardsRevealedHasPlain'] is True
    assert out['editorVisible'] is True
    assert out['editorHasIcloudTotal'] is True
