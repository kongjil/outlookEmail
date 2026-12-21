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

    # 1. GET /api/external/accounts returns only matching group + suffix
    r_list = env_client.get('/api/external/accounts', headers=env_client.ext_headers)
    assert r_list.status_code == 200
    emails = {item['email'] for item in r_list.get_json()['accounts']}
    assert emails == {'bot2@outlook.uk', 'receiver@icloud.com'}
    assert 'bot5@evil-outlook.com' not in emails
    assert 'private@outlook.com' not in emails

    # Include usable iCloud hidden sub-mailboxes when requested
    r_with_ic = env_client.get('/api/external/accounts?include_icloud_managed=true', headers=env_client.ext_headers)
    assert r_with_ic.status_code == 200
    emails_ic = {item['email'] for item in r_with_ic.get_json()['accounts']}
    assert 'hidden1@icloud.com' in emails_ic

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
        { id: 1, name: '默认分组', is_system: 0, level: 1, account_count: 2 },
        { id: 2, name: '临时邮箱', is_system: 1, level: 1, account_count: 5 },
        { id: 18, name: 'icloud', is_system: 0, level: 2, parent_id: 1, account_count: 1 },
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
    return { parsed, afterAdd, afterRemove, hasDefault: listHtml.includes('默认分组'), hasTemp: listHtml.includes('临时邮箱'), hasIcloudChecked: listHtml.includes('value="18" checked') };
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
