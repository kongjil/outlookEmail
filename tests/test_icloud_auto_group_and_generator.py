import importlib
import json
import os
import pathlib
import subprocess
import tempfile
import threading
import time
from unittest.mock import Mock

import pytest

os.environ.setdefault('SECRET_KEY', 'test-secret-key')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='icloud-auto-'), 'app.db'))
web = importlib.import_module('web_outlook_app')

from outlook_web.icloud_protocol import AppleProtocolError, DirectorySnapshot, HiddenAddress
from outlook_web.icloud_store import ICloudStore

ROOT = pathlib.Path(__file__).resolve().parents[1]


class _FakeListOnlyImap:
    def __init__(self, selectable=None, list_entries=None):
        self.selectable = set(selectable or [])
        self.list_entries = list_entries or []
        self.select_calls = []
        self.list_calls = 0

    def list(self):
        self.list_calls += 1
        return 'OK', self.list_entries

    def select(self, name, readonly=True):
        self.select_calls.append((name, readonly))
        if name in self.selectable or name.strip('"') in self.selectable:
            return 'OK', [b'1']
        return 'NO', [b'[NONEXISTENT] Mailbox does not exist']


def test_resolve_imap_folder_non_inbox_checks_list_first_to_avoid_blind_selects():
    mail = _FakeListOnlyImap(
        selectable={'INBOX'},
        list_entries=[b'(\\HasNoChildren) "/" "INBOX"'],
    )
    selected, diagnostics = web.resolve_imap_folder(mail, 'icloud', 'junkemail', readonly=True)
    assert selected is None
    assert mail.list_calls == 1
    assert mail.select_calls == []
    assert diagnostics.get('available_folders') == ['INBOX']


def test_resolve_imap_folder_empty_list_still_falls_back_to_candidates():
    mail = _FakeListOnlyImap(selectable={'Junk'}, list_entries=[])
    selected, _ = web.resolve_imap_folder(mail, 'icloud', 'junkemail', readonly=True)
    assert selected == 'Junk'
    assert mail.list_calls == 1
    assert len(mail.select_calls) >= 1


def test_imap_recipient_search_falls_back_when_apple_rejects_delivered_to_search(monkeypatch):
    raw_a = (
        b'Subject: For Alpha\r\n'
        b'From: sender@example.com\r\n'
        b'To: alpha@icloud.com\r\n'
        b'Date: Sun, 20 Dec 2026 10:00:00 +0000\r\n\r\n'
    )
    raw_b = (
        b'Subject: For Receiver\r\n'
        b'From: sender@example.com\r\n'
        b'To: receiver@icloud.com\r\n'
        b'Date: Sun, 20 Dec 2026 11:00:00 +0000\r\n\r\n'
    )

    class _AppleSearchFallbackMail:
        def __init__(self):
            self.logged_out = False

        def login(self, *_a, **_k):
            return 'OK', [b'ok']

        def xatom(self, *_a, **_k):
            return 'OK', [b'ID completed']

        def select(self, name, readonly=True):
            return 'OK', [b'2']

        def uid(self, command, *args):
            if command == 'SEARCH':
                criteria = ' '.join(str(x) for x in args if x)
                if 'Delivered-To' in criteria or 'X-Original-To' in criteria:
                    return 'NO', [b'[UNAVAILABLE] Unexpected exception']
                return 'OK', [b'1 2']
            if command == 'FETCH':
                return 'OK', [
                    (b'1 (UID 1 FLAGS () INTERNALDATE "20-Dec-2026 10:00:00 +0000" BODY[HEADER] {120}', raw_a),
                    b')',
                    (b'2 (UID 2 FLAGS () INTERNALDATE "20-Dec-2026 11:00:00 +0000" BODY[HEADER] {120}', raw_b),
                    b')',
                ]
            return 'OK', [b'']

        def logout(self):
            self.logged_out = True
            return 'BYE', [b'bye']

    mail = _AppleSearchFallbackMail()
    monkeypatch.setattr(web, 'create_imap_connection', lambda *a, **k: mail)
    res = web.get_emails_imap_generic(
        email_addr='receiver@icloud.com',
        imap_password='app-password',
        imap_host='imap.mail.me.com',
        folder='inbox',
        provider='icloud',
        recipient_address='alpha@icloud.com',
    )
    assert res['success'] is True
    assert len(res['emails']) == 2
    assert any('alpha@icloud.com' in str(item.get('to', '')).lower() for item in res['emails'])
    assert mail.logged_out is True


@pytest.fixture
def icloud_client(tmp_path, monkeypatch):
    database = str(tmp_path / 'app.db')
    monkeypatch.setattr(web, 'DATABASE', database)
    monkeypatch.setattr(web.icloud_manager, 'database', database)
    monkeypatch.setattr(web.icloud_manager, 'stopped', threading.Event())
    monkeypatch.setattr(web, 'icloud_wake', lambda _: None)
    monkeypatch.setattr(web.icloud_manager, 'schedule', lambda _: False)
    network = Mock(side_effect=AssertionError('offline test must not connect to IMAP'))
    monkeypatch.setattr(web, 'create_imap_connection', network)
    monkeypatch.setattr(web, 'fetch_imap_account_detail_response', lambda *args, **kwargs: {'success': False, 'error': 'no detail'})
    monkeypatch.setitem(web.app.config, 'TESTING', True)
    monkeypatch.setitem(web.app.config, 'WTF_CSRF_ENABLED', False)
    with web.app.app_context():
        web.init_db()
        web.set_setting('external_api_key', 'icloud-auto-key')
        db = web.get_db()
        cur = db.execute("INSERT INTO groups(name, description, color, parent_id, level) VALUES('icloud', '', '#6366f1', 1, 2)")
        group_id = cur.lastrowid
        db.commit()
        assert web.add_account(
            'receiver@icloud.com', '', '', '',
            group_id=group_id, account_type='imap', provider='icloud', imap_password='app-password',
        )
        mailbox = web.get_account_by_email('receiver@icloud.com')
        store = web.icloud_store()
        account = store.save_account({'apple_id': 'apple@example.com', 'region': 'global', 'mailbox_account_id': mailbox['id']})
        web_sess = store.session(account['id'], 'web')
        store.save_session(
            account['id'], 'web', account['config_version'], web_sess['revision'],
            {'state': 'connected', 'dsid': '123', 'premium_url': 'https://p1-maildomainws.icloud.com:443'},
            state='connected', mode='renew', next_attempt=time.time() + 600,
        )
        store.sync(account['id'], DirectorySnapshot('web', (
            HiddenAddress('r1', 'alpha@icloud.com', 'receiver@icloud.com', True, '标签A', '备注A'),
            HiddenAddress('r2', 'beta@icloud.com', 'receiver@icloud.com', False, '停用项', ''),
        ), True))
    client = web.app.test_client()
    with client.session_transaction() as sess:
        sess['logged_in'] = True
    client.main_id = account['id']
    client.mailbox_id = mailbox['id']
    client.icloud_group_id = group_id
    yield client
    web.icloud_manager.stop_auto_create_batch(account['id'])
    assert not network.called


def test_icloud_isolated_all_tolerates_missing_junk_folder_but_rejects_other_errors(icloud_client, monkeypatch):
    def fetch_missing_junk(account, folder, skip, top, *args):
        if folder == 'inbox':
            return {
                'success': True,
                'method': 'IMAP',
                'request_method': 'imap',
                'emails': [
                    {'id': '1', 'to': 'alpha@icloud.com', 'folder': 'inbox', 'date': '2026-12-20T10:00:00Z'},
                    {'id': '2', 'to': 'other@icloud.com', 'folder': 'inbox', 'date': '2026-12-20T11:00:00Z'},
                ],
                'has_more': False,
            }
        return {
            'success': False,
            'error_code': 'IMAP_FOLDER_NOT_FOUND',
            'error': {'code': 'IMAP_FOLDER_NOT_FOUND', 'message': 'IMAP 文件夹不存在'},
        }

    monkeypatch.setattr(web, 'fetch_account_folder_emails', fetch_missing_junk)
    resp = icloud_client.get('/api/emails/alpha@icloud.com?folder=all')
    assert resp.status_code == 200
    payload = resp.get_json()
    assert payload['success'] is True
    assert [m['id'] for m in payload['emails']] == ['1']

    def fetch_network_error(account, folder, skip, top, *args):
        if folder == 'inbox':
            return {'success': True, 'emails': [{'id': '1', 'to': 'alpha@icloud.com', 'folder': 'inbox'}], 'has_more': False}
        return {'success': False, 'error_code': 'IMAP_TIMEOUT', 'error': 'timeout'}

    monkeypatch.setattr(web, 'fetch_account_folder_emails', fetch_network_error)
    resp_err = icloud_client.get('/api/emails/alpha@icloud.com?folder=all')
    payload_err = resp_err.get_json()
    assert payload_err['success'] is False
    assert payload_err.get('scan_incomplete') is True


def test_managed_mailboxes_api_auth_group_filter_and_active_only(icloud_client):
    resp = icloud_client.get('/api/icloud/managed-mailboxes')
    assert resp.status_code == 200
    assert resp.headers['Cache-Control'] == 'no-store'
    data = resp.get_json()
    assert data['success'] is True
    assert data['count'] == 1
    item = data['mailboxes'][0]
    assert item['address'] == 'alpha@icloud.com'
    assert item['label'] == '标签A'
    assert item['note'] == '备注A'
    assert item['mailbox_group_id'] == icloud_client.icloud_group_id
    assert item['mailbox_group_name'] == 'icloud'
    assert item['usable'] is True

    by_group = icloud_client.get(f'/api/icloud/managed-mailboxes?group_id={icloud_client.icloud_group_id}').get_json()
    assert by_group['count'] == 1
    other_group = icloud_client.get('/api/icloud/managed-mailboxes?group_id=1').get_json()
    assert other_group['count'] == 0
    assert icloud_client.get('/api/icloud/managed-mailboxes?group_id=bad').status_code == 400

    with icloud_client.session_transaction() as sess:
        sess.clear()
    unauth = icloud_client.get('/api/icloud/managed-mailboxes', headers={'X-API-Key': 'icloud-auto-key'})
    assert unauth.status_code == 401


def test_auto_create_template_and_config_validation(icloud_client):
    rendered = ICloudStore.render_auto_create_text('隐私-{date}-{seq}-{rand}', 7, now_ts=1797787200)
    assert rendered.startswith('隐私-20261221-7-')
    assert len(rendered) == len('隐私-20261221-7-') + 4

    bad_resp = icloud_client.put(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={'batch_size': 99})
    assert bad_resp.status_code == 400
    bad_tpl = icloud_client.put(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={'label_template': '   '})
    assert bad_tpl.status_code == 400

    ok_resp = icloud_client.put(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={
        'enabled': True,
        'batch_size': 3,
        'alias_interval_seconds': 4,
        'interval_minutes': 60,
        'max_active_aliases': 10,
        'label_template': '批量-{seq}',
        'note_template': '备注-{seq}',
        'next_seq': 5,
    })
    assert ok_resp.status_code == 200
    cfg = ok_resp.get_json()['auto_create']
    assert cfg['enabled'] == 1
    assert cfg['batch_size'] == 3
    assert cfg['label_template'] == '批量-{seq}'
    assert cfg['next_seq'] == 5
    assert cfg['next_run_at'] is not None


def test_auto_create_batch_execution_limit_and_rate_limit_backoff(icloud_client, monkeypatch):
    created_labels = []
    aliases_state = [HiddenAddress('r1', 'alpha@icloud.com', 'receiver@icloud.com', True, '标签A', '备注A')]
    counter = {'n': 0}

    class FakeAutoClient:
        fail_on = None

        def __init__(self, apple_id, region, channel, snapshot=None, proxy='', cancelled=lambda: False):
            self.cancelled = cancelled
            self.state = 'connected'
            self.expires_at = None

        def check(self):
            if self.cancelled():
                raise AppleProtocolError('cancelled')

        def snapshot(self):
            return {'state': self.state}

        def close(self):
            pass

        def generate(self):
            counter['n'] += 1
            return f'gen{counter["n"]}@icloud.com'

        def mutate(self, action, payload):
            if FakeAutoClient.fail_on and counter['n'] >= FakeAutoClient.fail_on[0]:
                raise FakeAutoClient.fail_on[1]
            created_labels.append((payload.get('label'), payload.get('note')))
            aliases_state.append(HiddenAddress(
                f'rid-{counter["n"]}', payload['hme'], 'receiver@icloud.com', True,
                payload.get('label', ''), payload.get('note', ''),
            ))
            return {'hme': {'hme': payload['hme'], 'anonymousId': f'rid-{counter["n"]}'}}

        def directory(self):
            return DirectorySnapshot('web', tuple(aliases_state), True)

    monkeypatch.setattr(web.icloud_manager, 'client_factory', FakeAutoClient)
    monkeypatch.setattr(web.icloud_manager.random, 'uniform', lambda a, b: 0.0)

    # 1. Run batch of 2 with max_active_aliases=3 (already has 1 -> hits exact limit after 2 created)
    resp = icloud_client.post(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={
        'action': 'run_now',
        'batch_size': 2,
        'alias_interval_seconds': 2,
        'max_active_aliases': 3,
        'label_template': '批次-{seq}',
        'note_template': '自动-{seq}',
    })
    assert resp.status_code == 202

    # Wait up to 8s for background thread to complete
    deadline = time.time() + 8
    while time.time() < deadline:
        if not web.icloud_manager.is_auto_create_running(icloud_client.main_id):
            break
        time.sleep(0.1)

    assert not web.icloud_manager.is_auto_create_running(icloud_client.main_id)
    assert created_labels == [('批次-1', '自动-1'), ('批次-2', '自动-2')]

    # Newly created addresses immediately appear in managed-mailboxes for the icloud group
    mm = icloud_client.get(f'/api/icloud/managed-mailboxes?group_id={icloud_client.icloud_group_id}').get_json()
    assert mm['count'] == 3
    assert {item['address'] for item in mm['mailboxes']} == {'alpha@icloud.com', 'gen1@icloud.com', 'gen2@icloud.com'}

    st = icloud_client.get(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create').get_json()['auto_create']
    assert st['last_status'] == 'limit_reached'
    assert st['last_batch_created'] == 2
    assert st['next_seq'] == 3
    assert st['enabled'] == 0

    # 2. Test rate-limit backoff keeps schedule enabled and pushes next_run_at forward
    icloud_client.put(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={
        'enabled': True,
        'batch_size': 3,
        'alias_interval_seconds': 2,
        'interval_minutes': 15,
        'max_active_aliases': 50,
        'label_template': '限流-{seq}',
    })
    FakeAutoClient.fail_on = (3, AppleProtocolError('rate_limited', 'directory', 429, 3600))
    resp2 = icloud_client.post(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={'action': 'run_now'})
    assert resp2.status_code == 202
    deadline = time.time() + 5
    while time.time() < deadline and web.icloud_manager.is_auto_create_running(icloud_client.main_id):
        time.sleep(0.05)
    st2 = icloud_client.get(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create').get_json()['auto_create']
    assert st2['last_status'] == 'rate_limited'
    assert st2['last_error'] == 'rate_limited'
    assert st2['enabled'] == 1
    assert st2['next_run_at'] >= time.time() + 3500

    # 3. Fatal session_expired error automatically pauses schedule
    FakeAutoClient.fail_on = (4, AppleProtocolError('session_expired', 'directory', 401))
    resp3 = icloud_client.post(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create', json={'action': 'run_now'})
    assert resp3.status_code == 202
    deadline = time.time() + 5
    while time.time() < deadline and web.icloud_manager.is_auto_create_running(icloud_client.main_id):
        time.sleep(0.05)
    st3 = icloud_client.get(f'/api/icloud/accounts/{icloud_client.main_id}/auto-create').get_json()['auto_create']
    assert st3['last_status'] == 'paused'
    assert st3['enabled'] == 0
    assert '会话已失效' in st3['disabled_reason']


def test_frontend_icloud_auto_create_and_group_helpers():
    script = r'''
const fs = require('fs'), vm = require('vm');
const elements = new Map(), buttons = [{disabled:false}], requests = [], toasts = [], selected = [];
function element(id) {
    if (!elements.has(id)) elements.set(id, {
        value:'', checked:false, hidden:false, dataset:{}, innerHTML:'', textContent:'',
        classList:{contains:()=>true, add(){}, remove(){}, toggle(){}},
        querySelectorAll:()=>buttons, addEventListener(){}
    });
    return elements.get(id);
}
const ctx = {
    console, Date, Set, Map, Array, Number, String, Boolean, JSON, Math, Promise,
    document: {getElementById:element, querySelectorAll:()=>[], addEventListener(){}},
    escapeHtml: v => String(v ?? '').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;'),
    escapeJs: v => String(v ?? '').replaceAll("'", "\\'"),
    showModal(){}, hideModal(){}, showConfirmModal: async ()=>true,
    showToast: (msg, type) => toasts.push({msg, type}),
    selectAccount: (email, id) => selected.push({email, id}),
    fetch: async (url, options = {}) => {
        requests.push({url, method: options.method || 'GET', body: options.body ? JSON.parse(options.body) : null});
        if (url.endsWith('/auto-create') && options.method === 'PUT') {
            return {ok:true, json:async()=>({success:true, account:{id:2, apple_id:'a@b.com', region:'global', enabled:1, sessions:[], aliases:[], auto_create:{enabled:1, batch_size:4, label_template:'测试-{seq}', next_seq:1}}})};
        }
        if (url.endsWith('/auto-create') && options.method === 'POST') {
            return {ok:true, json:async()=>({success:true, message:'已启动本批自动生成任务', account:{id:2, apple_id:'a@b.com', region:'global', enabled:1, sessions:[], aliases:[], auto_create:{running:true, current_index:1, current_total:4, current_created:0}}})};
        }
        return {ok:true, json:async()=>({success:true, accounts:[{id:2, apple_id:'a@b.com', region:'global', enabled:1, sessions:[], aliases:[], auto_create:{enabled:1, batch_size:4, label_template:'测试-{seq}', next_seq:1}}], mailboxes:[]})};
    },
    elements, requests, toasts, selected, element,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/14-icloud.js', 'utf8'), ctx);
(async () => {
    const out = await vm.runInContext(`(async () => {
        icloudUI.accounts = [{id:2, apple_id:'a@b.com', region:'global', enabled:1, sessions:[], aliases:[], auto_create:{enabled:0, batch_size:5, alias_interval_seconds:5, interval_minutes:65, max_active_aliases:100, label_template:'隐私-{seq}', next_seq:1}}];
        editICloudAccount(2);
        element('icAutoEnabled').checked = true;
        element('icAutoBatchSize').value = '4';
        element('icAutoLabelTemplate').value = '测试-{seq}';
        await icAction('save-auto-create');
        await icAction('run-auto-create');
        await icAction('stop-auto-create');
        return {
            endpoints: requests.map(r => [r.method, r.url]),
            saveBody: requests[0].body,
            runAction: requests[2].body.action,
            stopAction: requests[4].body.action,
            statusHtml: element('icAutoCreateStatus').innerHTML,
        };
    })()`, ctx);
    console.log(JSON.stringify(out));
})().catch(e => { console.error(e); process.exitCode = 1; });
'''
    proc = subprocess.run(['node', '-e', script], cwd=ROOT, capture_output=True, text=True)
    assert proc.returncode == 0, proc.stderr
    out = json.loads(proc.stdout)
    assert out['endpoints'][0] == ['PUT', '/api/icloud/accounts/2/auto-create']
    assert out['saveBody']['batch_size'] == 4
    assert out['saveBody']['label_template'] == '测试-{seq}'
    assert out['runAction'] == 'run_now'
    assert out['stopAction'] == 'stop'
    assert '定时计划已启用' in out['statusHtml'] or '运行中' in out['statusHtml']


def test_frontend_groups_js_renders_icloud_managed_mailboxes_and_routes_clicks():
    script = r'''
const fs = require('fs'), vm = require('vm');
const elements = new Map(), toasts = [], selected = [];
function element(id) {
    if (!elements.has(id)) elements.set(id, {
        value:'', checked:false, hidden:false, dataset:{}, innerHTML:'', textContent:'', style:{},
        classList:{contains:()=>false, add(){}, remove(){}, toggle(){}},
        querySelectorAll:()=>[], querySelector:()=>null, addEventListener(){},
        scrollHeight: 100, scrollTop: 0, clientHeight: 100,
    });
    return elements.get(id);
}
const ctx = {
    console, Date, Set, Map, Array, Number, String, Boolean, JSON, Math, Promise, URLSearchParams,
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    document: { getElementById: element, querySelector: () => ({ style: {} }), querySelectorAll: () => [], addEventListener() {} },
    window: { addEventListener() {} },
    safeStorageGet: () => null, safeStorageSet() {}, safeStorageRemove() {},
    sanitizeCssColor: (c, fb) => c || fb,
    escapeHtml: v => String(v ?? '').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;'),
    escapeJs: v => String(v ?? '').replaceAll("'", "\\'"),
    normalizeGroupName: v => String(v || ''),
    formatGroupIdBadgeText: () => '',
    renderEmptyStateMarkup: () => '',
    updateBatchActionBar() {},
    hasActiveTagFilters: () => false,
    normalizeTagFilterSelectionValue: v => Number(v) || null,
    selectedTagFilters: new Set(),
    excludedTagFilters: new Set(),
    groups: [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 0, descendant_account_count: 1 },
        { id: 18, name: 'icloud', parent_id: 1, level: 2, account_count: 1, descendant_account_count: 1 },
    ],
    icloudManagedMailboxes: [
        { id: 2, address: 'knitted@icloud.com', label: '标签1', note: '测试', forward_to: 'kongjir@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
        { id: 3, address: 'unbound@icloud.com', label: '未绑', note: '', forward_to: '', mailbox_group_id: null, mailbox_group_name: '', usable: false, conflict: '收信未绑定或账号已停用' },
    ],
    accountsCache: {},
    currentAccount: null,
    currentAccountListSource: [],
    currentGroupId: 18,
    isTempEmailGroup: false,
    accountSelectionMode: false,
    accountListPageSize: 200,
    ACCOUNT_LIST_DEFAULT_PAGE_SIZE: 200,
    ACCOUNT_LIST_MAX_PAGE_SIZE: 10000,
    accountPaginationState: { mode:'', key:'', total:0, loaded:0, hasMore:false, loading:false },
    showToast: (msg, type) => toasts.push({ msg, type }),
    selectAccount: (email, id) => selected.push({ email, id }),
    shouldShowAccountCreatedAt: () => false,
    shouldShowAccountSortOrder: () => false,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/02-groups.js', 'utf8'), ctx);
const tree = ctx.buildGroupTree(ctx.groups);
const rootCount = ctx.getICloudManagedCountForGroupNode(tree[0]);
const icloudItems = ctx.getICloudManagedMailboxesForGroup(18);
const merged = ctx.mergeICloudManagedAccounts(
    [{ id: 204, email: 'kongjir@icloud.com', provider: 'icloud', account_type: 'imap', status: 'active' }],
    icloudItems
);
ctx.currentAccountListSource = merged;
ctx.renderAccountList(merged);
const html = element('accountList').innerHTML;
ctx.handleAccountItemClick({ target: {} }, 'knitted@icloud.com', false, 0);
ctx.handleAccountItemClick({ target: {} }, 'unbound@icloud.com', false, 0);
console.log(JSON.stringify({
    rootCount,
    icloudItemCount: icloudItems.length,
    hasManagedClass: html.includes('icloud-managed-item'),
    hasPrivacyPill: html.includes('iCloud 隐私'),
    hasOpenICloudAction: html.includes('data-account-action="openICloud"'),
    checkboxCount: (html.match(/account-select-checkbox/g) || []).length,
    selected,
    toasts,
}));
'''
    proc = subprocess.run(['node', '-e', script], cwd=ROOT, capture_output=True, text=True)
    assert proc.returncode == 0, proc.stderr
    out = json.loads(proc.stdout)
    assert out['rootCount'] == 2
    assert out['icloudItemCount'] == 2
    assert out['hasManagedClass'] is True
    assert out['hasPrivacyPill'] is True
    assert out['hasOpenICloudAction'] is True
    assert out['checkboxCount'] == 1  # Only the primary mailbox gets a bulk checkbox
    assert out['selected'] == [{'email': 'knitted@icloud.com', 'id': 0}]
    assert len(out['toasts']) == 1 and out['toasts'][0]['type'] == 'warning'

