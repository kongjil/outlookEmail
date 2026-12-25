import importlib
import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path

os.environ.setdefault('SECRET_KEY', 'test-startup-perf-secret')
os.environ.setdefault('DATABASE_PATH', os.path.join(tempfile.mkdtemp(prefix='startup-perf-'), 'app.db'))
web_outlook_app = importlib.import_module('web_outlook_app')

ROOT_DIR = Path(__file__).resolve().parents[1]


def _run_node(script: str):
    proc = subprocess.run(
        ['node', '-e', script],
        cwd=ROOT_DIR,
        capture_output=True,
        text=True,
    )
    if proc.returncode != 0:
        raise AssertionError(f'Node execution failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}')
    return json.loads(proc.stdout)


class VersionedStaticCachingTests(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()

    def test_versioned_static_js_returns_immutable_cache_headers_for_get_head_and_304(self):
        get_resp = self.client.get('/static/js/index/01-core.js?v=abc123')
        self.assertEqual(get_resp.status_code, 200)
        self.assertEqual(get_resp.headers.get('Cache-Control'), 'public, max-age=31536000, immutable')
        self.assertNotIn('Expires', get_resp.headers)

        head_resp = self.client.head('/static/js/index/01-core.js?v=abc123')
        self.assertEqual(head_resp.status_code, 200)
        self.assertEqual(head_resp.headers.get('Cache-Control'), 'public, max-age=31536000, immutable')

        etag = get_resp.headers.get('ETag')
        if etag:
            not_modified_resp = self.client.get(
                '/static/js/index/01-core.js?v=abc123',
                headers={'If-None-Match': etag},
            )
            self.assertEqual(not_modified_resp.status_code, 304)
            self.assertEqual(
                not_modified_resp.headers.get('Cache-Control'),
                'public, max-age=31536000, immutable',
            )

        dompurify_resp = self.client.get('/static/vendor/dompurify/purify.min.js?v=hash1')
        self.assertEqual(dompurify_resp.status_code, 200)
        self.assertEqual(dompurify_resp.headers.get('Cache-Control'), 'public, max-age=31536000, immutable')

    def test_unversioned_or_blank_version_static_js_does_not_set_immutable(self):
        unversioned_get = self.client.get('/static/js/index/01-core.js')
        self.assertEqual(unversioned_get.status_code, 200)
        self.assertNotIn('immutable', unversioned_get.headers.get('Cache-Control', ''))

        unversioned_head = self.client.head('/static/js/index/01-core.js')
        self.assertEqual(unversioned_head.status_code, 200)
        self.assertNotIn('immutable', unversioned_head.headers.get('Cache-Control', ''))

        empty_v = self.client.get('/static/js/index/01-core.js?v=')
        self.assertEqual(empty_v.status_code, 200)
        self.assertNotIn('immutable', empty_v.headers.get('Cache-Control', ''))

        blank_v = self.client.get('/static/js/index/01-core.js?v=%20%20')
        self.assertEqual(blank_v.status_code, 200)
        self.assertNotIn('immutable', blank_v.headers.get('Cache-Control', ''))

    def test_missing_versioned_static_file_returns_404_without_immutable(self):
        missing_get = self.client.get('/static/js/does-not-exist.js?v=abc123')
        self.assertEqual(missing_get.status_code, 404)
        self.assertNotIn('immutable', missing_get.headers.get('Cache-Control', ''))

        missing_head = self.client.head('/static/js/does-not-exist.js?v=abc123')
        self.assertEqual(missing_head.status_code, 404)
        self.assertNotIn('immutable', missing_head.headers.get('Cache-Control', ''))

    def test_bundled_index_css_keeps_immutable_cache_control(self):
        versioned_css = self.client.get('/assets/index.css?v=abc123')
        self.assertEqual(versioned_css.status_code, 200)
        self.assertEqual(versioned_css.headers.get('Cache-Control'), 'public, max-age=31536000, immutable')

        unversioned_css = self.client.get('/assets/index.css')
        self.assertEqual(unversioned_css.status_code, 200)
        self.assertNotIn('immutable', unversioned_css.headers.get('Cache-Control', ''))


class FrontendGroupStartupPerformanceTests(unittest.TestCase):
    _HARNESS_PREAMBLE = r"""
const fs = require('fs');
const vm = require('vm');

function createDeferred() {
    let resolve, reject;
    const promise = new Promise((res, rej) => {
        resolve = res;
        reject = rej;
    });
    return { promise, resolve, reject };
}

function flushMicrotasks() {
    return new Promise(resolve => setTimeout(resolve, 0));
}

function buildHarness({ loadFreemailScript = false, initialGroupId = null, fetchImpl }) {
    const elements = new Map();
    const selectors = new Map();
    const storage = new Map();
    const toasts = [];

    function makeClassList(initial = []) {
        const set = new Set(initial);
        return {
            add(...cls) { cls.forEach(c => set.add(c)); },
            remove(...cls) { cls.forEach(c => set.delete(c)); },
            toggle(c, force) {
                if (force === undefined) {
                    if (set.has(c)) { set.delete(c); return false; }
                    set.add(c); return true;
                }
                if (force) set.add(c); else set.delete(c);
                return !!force;
            },
            contains(c) { return set.has(c); },
        };
    }

    function makeEl(id) {
        if (!elements.has(id)) {
            elements.set(id, {
                id,
                value: id === 'accountSearchScopeSelect' ? 'group' : '',
                placeholder: '',
                checked: false,
                hidden: false,
                disabled: false,
                dataset: {},
                innerHTML: '',
                textContent: '',
                style: {},
                options: [{ value: '200' }],
                scrollHeight: 200,
                scrollTop: 0,
                clientHeight: 200,
                classList: makeClassList(),
                querySelectorAll: () => [],
                querySelector: () => null,
                setAttribute() {},
                removeAttribute() {},
                addEventListener() {},
            });
        }
        return elements.get(id);
    }

    function getSelectorEl(selector) {
        if (!selectors.has(selector)) {
            selectors.set(selector, {
                selector,
                innerHTML: '',
                textContent: '',
                style: {},
                classList: makeClassList(),
                querySelectorAll: () => [],
                querySelector: () => null,
            });
        }
        return selectors.get(selector);
    }

    const ctx = {
        console, Date, Set, Map, Array, Number, String, Boolean, JSON, Math, Promise, URLSearchParams, Object, RegExp,
        setTimeout, clearTimeout,
        localStorage: {
            getItem: (k) => (storage.has(k) ? storage.get(k) : null),
            setItem: (k, v) => { storage.set(k, String(v)); },
            removeItem: (k) => { storage.delete(k); },
        },
        document: {
            getElementById: makeEl,
            querySelector: (sel) => {
                if (sel === '.account-panel-header-actions' || sel === '.sort-control' || sel === '.search-container') {
                    return getSelectorEl(sel);
                }
                return null;
            },
            querySelectorAll: () => [],
            addEventListener() {},
        },
        window: { addEventListener() {}, setTimeout, clearTimeout },
        safeStorageGet: (k, fb = null) => (storage.has(k) ? storage.get(k) : fb),
        safeStorageSet: (k, v) => { storage.set(k, String(v)); return true; },
        safeStorageRemove: (k) => { storage.delete(k); return true; },
        sanitizeCssColor: (c, fb) => c || fb,
        escapeHtml: v => String(v ?? '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;'),
        escapeJs: v => String(v ?? '').replaceAll("'", "\\'"),
        normalizeGroupName: v => String(v || ''),
        formatGroupIdBadgeText: () => '',
        renderEmptyStateMarkup: (_icon, text) => `<div class="empty">${text}</div>`,
        updateBatchActionBar() {},
        updateCurrentGroupHeader() {},
        updateMobileContext() {},
        updateTagFilter() {},
        updateTagFilterSummary() {},
        syncAccountTagFilterOptions() {},
        syncAccountMoreActiveDot() {},
        isMobileLayout: () => false,
        openMobilePanel() {},
        hasActiveTagFilters: () => false,
        matchesSelectedTagFilters: () => true,
        normalizeTagFilterSelectionValue: v => Number(v) || null,
        selectedTagFilters: new Set(),
        excludedTagFilters: new Set(),
        groups: [],
        icloudManagedMailboxes: [],
        accountsCache: {},
        currentAccount: null,
        currentAccountSummary: null,
        currentAccountListSource: [],
        currentGroupId: initialGroupId,
        tempEmailGroupId: null,
        isTempEmailGroup: false,
        editingGroupId: null,
        selectedColor: '#1a1a1a',
        accountSelectionMode: false,
        accountListPageSize: 200,
        accountListRequestSeq: 0,
        ACCOUNT_LIST_DEFAULT_PAGE_SIZE: 200,
        ACCOUNT_LIST_MAX_PAGE_SIZE: 10000,
        accountPaginationState: { mode: '', key: '', total: 0, loaded: 0, hasMore: false, loading: false },
        showToast: (msg, type) => toasts.push({ msg, type }),
        handleApiError: (d, m) => toasts.push({ msg: d?.error || m, type: 'error' }),
        shouldShowAccountCreatedAt: () => false,
        shouldShowAccountSortOrder: () => false,
        formatAbsoluteDateTime: v => String(v || ''),
        loadTempEmails: async () => {},
        fetch: fetchImpl,
    };

    vm.createContext(ctx);
    if (loadFreemailScript) {
        vm.runInContext(fs.readFileSync('static/js/index/17-freemail.js', 'utf8'), ctx);
    }
    vm.runInContext(fs.readFileSync('static/js/index/02-groups.js', 'utf8'), ctx);
    return { ctx, makeEl, getSelectorEl, storage, toasts };
}
"""

    def test_load_groups_unblocks_first_paint_and_deduplicates_background_icloud_fetch(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const icloudDeferred = createDeferred();
    const freemailDeferred = createDeferred();
    const fetchLog = [];

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 2, descendant_account_count: 2, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 5, color: '#6366f1' },
    ];

    const { ctx, makeEl } = buildHarness({
        initialGroupId: 1,
        fetchImpl: async (url) => {
            fetchLog.push(url);
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return icloudDeferred.promise;
            }
            if (url.startsWith('/api/accounts?')) {
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 2,
                        has_more: false,
                        accounts: [
                            { id: 10, email: 'u1@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
                            { id: 11, email: 'u2@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    let freemailCalls = 0;
    ctx.loadFreemailInstancesQuietly = async () => {
        freemailCalls += 1;
        await freemailDeferred.promise;
    };

    const selectCalls = [];
    const origSelectGroup = ctx.selectGroup;
    ctx.selectGroup = function wrappedSelectGroup(gid) {
        selectCalls.push(gid);
        return origSelectGroup(gid);
    };

    // loadGroups() MUST resolve while /api/icloud/managed-mailboxes and freemail are still pending
    await ctx.loadGroups();
    await flushMicrotasks();

    const groupListBefore = makeEl('groupList').innerHTML;
    const accountListBefore = makeEl('accountList').innerHTML;
    const selectCallsBefore = [...selectCalls];

    // Calling loadGroups() again while background fetches are still in-flight must deduplicate them
    await ctx.loadGroups();
    await flushMicrotasks();

    const icloudFetchCountWhileInFlight = fetchLog.filter(u => u === '/api/icloud/managed-mailboxes').length;
    const freemailCallsWhileInFlight = freemailCalls;

    icloudDeferred.resolve({ ok: true, json: async () => ({ success: true, mailboxes: [] }) });
    freemailDeferred.resolve();
    await flushMicrotasks();

    console.log(JSON.stringify({
        hasDefaultGroupBefore: groupListBefore.includes('默认分组'),
        hasICloudGroupBefore: groupListBefore.includes('icloud'),
        showsICloudFallbackCountBefore: groupListBefore.includes('<span class="group-count">6</span>'),
        selectCallsBefore,
        accountRenderedBeforeICloud: accountListBefore.includes('u1@outlook.com'),
        icloudFetchCountWhileInFlight,
        freemailCallsWhileInFlight,
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertTrue(res['hasDefaultGroupBefore'])
        self.assertTrue(res['hasICloudGroupBefore'])
        self.assertTrue(res['showsICloudFallbackCountBefore'])
        self.assertEqual(res['selectCallsBefore'], [1])
        self.assertTrue(res['accountRenderedBeforeICloud'])
        self.assertEqual(res['icloudFetchCountWhileInFlight'], 1)
        self.assertEqual(res['freemailCallsWhileInFlight'], 1)

    def test_background_icloud_completion_does_not_disturb_non_icloud_group(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const icloudDeferred = createDeferred();
    const accountRequests = [];

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 2, color: '#6366f1' },
    ];

    const { ctx, makeEl } = buildHarness({
        initialGroupId: 1,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return icloudDeferred.promise;
            }
            if (url.startsWith('/api/accounts?')) {
                accountRequests.push(url);
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 101, email: 'alice@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    await ctx.loadGroups();
    await flushMicrotasks();

    // Simulate user interacting with non-iCloud group
    ctx.currentAccount = 'alice@outlook.com';
    makeEl('accountList').scrollTop = 140;

    let extraSelectGroupCalls = 0;
    let extraRenderAccountListCalls = 0;
    let extraRenderGroupListCalls = 0;
    let extraPanelActionCalls = 0;
    const origSelect = ctx.selectGroup;
    const origRenderAcc = ctx.renderAccountList;
    const origRenderGrp = ctx.renderGroupList;
    const origPanelActions = ctx.updateAccountPanelActions;
    ctx.selectGroup = (...a) => { extraSelectGroupCalls += 1; return origSelect(...a); };
    ctx.renderAccountList = (...a) => { extraRenderAccountListCalls += 1; return origRenderAcc(...a); };
    ctx.renderGroupList = (...a) => { extraRenderGroupListCalls += 1; return origRenderGrp(...a); };
    ctx.updateAccountPanelActions = (...a) => { extraPanelActionCalls += 1; return origPanelActions(...a); };

    const accountRequestsBefore = accountRequests.length;

    // Resolve delayed iCloud managed mailboxes (for group 18, matching icloud_managed_count=2)
    icloudDeferred.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 2, address: 'hide1@icloud.com', label: 'A', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                { id: 3, address: 'hide2@icloud.com', label: 'B', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();

    console.log(JSON.stringify({
        extraSelectGroupCalls,
        extraRenderAccountListCalls,
        extraRenderGroupListCalls,
        extraPanelActionCalls,
        extraAccountRequests: accountRequests.length - accountRequestsBefore,
        currentAccountPreserved: ctx.currentAccount === 'alice@outlook.com',
        scrollTopPreserved: makeEl('accountList').scrollTop === 140,
        group1CachePreserved: Array.isArray(ctx.accountsCache[1]) && ctx.accountsCache[1].length === 1,
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertEqual(res['extraSelectGroupCalls'], 0)
        self.assertEqual(res['extraRenderAccountListCalls'], 0)
        self.assertEqual(res['extraRenderGroupListCalls'], 0)
        self.assertEqual(res['extraPanelActionCalls'], 0)
        self.assertEqual(res['extraAccountRequests'], 0)
        self.assertTrue(res['currentAccountPreserved'])
        self.assertTrue(res['scrollTopPreserved'])
        self.assertTrue(res['group1CachePreserved'])

    def test_background_icloud_completion_smoothly_refreshes_current_icloud_group_and_guards_stale_races(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const icloudStartupDeferred = createDeferred();
    let icloudFetchSeq = 0;
    const accountRequests = [];
    const htmlTransitions = [];

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 2, color: '#6366f1' },
    ];

    const { ctx, makeEl, getSelectorEl } = buildHarness({
        initialGroupId: 18,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                icloudFetchSeq += 1;
                if (icloudFetchSeq === 1) {
                    return icloudStartupDeferred.promise;
                }
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        mailboxes: [
                            { id: 9, address: 'fresh-alias@icloud.com', label: '最新', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                        ],
                    }),
                };
            }
            if (url.startsWith('/api/accounts?')) {
                accountRequests.push(url);
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 204, email: 'main@icloud.com', provider: 'icloud', account_type: 'imap', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    const accountListEl = makeEl('accountList');
    let rawHtml = '';
    Object.defineProperty(accountListEl, 'innerHTML', {
        get() { return rawHtml; },
        set(val) { rawHtml = val; htmlTransitions.push(val); },
    });

    await ctx.loadGroups();
    await flushMicrotasks();

    const beforeHasPrimary = rawHtml.includes('main@icloud.com');
    const beforeHasManaged = rawHtml.includes('hidden1@icloud.com');
    const beforeHasCloudShortcut = getSelectorEl('.account-panel-header-actions').innerHTML.includes('☁️');

    // Simulate user selecting primary mailbox and scrolling
    ctx.currentAccount = 'main@icloud.com';
    accountListEl.scrollTop = 95;
    const transitionsBeforeResolve = htmlTransitions.length;
    const accountReqCountBeforeResolve = accountRequests.length;

    // Resolve delayed iCloud managed mailboxes
    icloudStartupDeferred.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 2, address: 'hidden1@icloud.com', label: '隐私1', note: '说明1', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                { id: 3, address: 'hidden2@icloud.com', label: '隐私2', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();

    const newTransitions = htmlTransitions.slice(transitionsBeforeResolve);
    const showedLoadingSpinnerDuringReconcile = newTransitions.some(html => html.includes('loading-spinner'));
    const afterHasPrimary = rawHtml.includes('main@icloud.com');
    const afterHasHidden1 = rawHtml.includes('hidden1@icloud.com');
    const afterHasHidden2 = rawHtml.includes('hidden2@icloud.com');
    const afterHasPrivacyPill = rawHtml.includes('iCloud 隐私');
    const primaryStillActive = rawHtml.includes('account-item  active') || /main@icloud\.com/.test(rawHtml) && /class="account-item [^"]*active[^"]*"[\s\S]*?data-account-email="main@icloud\.com"/.test(rawHtml);
    const scrollPreserved = accountListEl.scrollTop === 95;
    const accountReqCountAfterResolve = accountRequests.length;
    const paginationTotalAfterResolve = ctx.accountPaginationState.total;

    // Stale-response race check: start a slow request, supersede it with forced refresh, then resolve slow request
    const staleDeferred = createDeferred();
    const origFetch = ctx.fetch;
    ctx.fetch = async (url) => {
        if (url === '/api/icloud/managed-mailboxes') {
            return staleDeferred.promise;
        }
        return origFetch(url);
    };
    const stalePromise = ctx.loadICloudManagedMailboxes({ force: true });
    ctx.fetch = origFetch;
    await ctx.loadICloudManagedMailboxes({ force: true });
    staleDeferred.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 99, address: 'stale-old@icloud.com', label: '旧数据', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, usable: true, conflict: '' },
            ],
        }),
    });
    await stalePromise;
    await flushMicrotasks();

    console.log(JSON.stringify({
        beforeHasPrimary,
        beforeHasManaged,
        beforeHasCloudShortcut,
        showedLoadingSpinnerDuringReconcile,
        afterHasPrimary,
        afterHasHidden1,
        afterHasHidden2,
        afterHasPrivacyPill,
        primaryStillActive,
        scrollPreserved,
        extraAccountRequestsDuringReconcile: accountReqCountAfterResolve - accountReqCountBeforeResolve,
        paginationTotalAfterResolve,
        latestMailboxAddresses: ctx.icloudManagedMailboxes.map(m => m.address),
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertTrue(res['beforeHasPrimary'])
        self.assertFalse(res['beforeHasManaged'])
        self.assertTrue(res['beforeHasCloudShortcut'])
        self.assertFalse(res['showedLoadingSpinnerDuringReconcile'])
        self.assertTrue(res['afterHasPrimary'])
        self.assertTrue(res['afterHasHidden1'])
        self.assertTrue(res['afterHasHidden2'])
        self.assertTrue(res['afterHasPrivacyPill'])
        self.assertTrue(res['primaryStillActive'])
        self.assertTrue(res['scrollPreserved'])
        self.assertEqual(res['extraAccountRequestsDuringReconcile'], 0)
        self.assertEqual(res['paginationTotalAfterResolve'], 3)
        self.assertEqual(res['latestMailboxAddresses'], ['fresh-alias@icloud.com'])

    def test_background_freemail_discovery_updates_group_tree_without_reselecting_group(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const freemailDeferred = createDeferred();
    const accountRequests = [];

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 9, name: '客户业务组', parent_id: null, level: 1, account_count: 2, descendant_account_count: 2, icloud_managed_count: 0, color: '#0d9488' },
    ];

    const { ctx, makeEl, getSelectorEl } = buildHarness({
        loadFreemailScript: true,
        initialGroupId: 9,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return { ok: true, json: async () => ({ success: true, mailboxes: [] }) };
            }
            if (url === '/api/freemail/instances') {
                return freemailDeferred.promise;
            }
            if (url.startsWith('/api/accounts?')) {
                accountRequests.push(url);
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 50, email: 'bot@custom.tld', provider: 'freemail', account_type: 'freemail', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    const selectCalls = [];
    const origSelectGroup = ctx.selectGroup;
    ctx.selectGroup = function wrappedSelectGroup(gid) {
        selectCalls.push(gid);
        return origSelectGroup(gid);
    };

    let renderGroupListCalls = 0;
    const origRenderGroupList = ctx.renderGroupList;
    ctx.renderGroupList = function wrappedRenderGroupList(...args) {
        renderGroupListCalls += 1;
        return origRenderGroupList(...args);
    };

    await ctx.loadGroups();
    await flushMicrotasks();

    makeEl('groupList').scrollTop = 64;
    const beforeGroupListHasBoundAttr = makeEl('groupList').innerHTML.includes('data-freemail-bound="true"');
    const beforeActionsHasGlobe = getSelectorEl('.account-panel-header-actions').innerHTML.includes('🌐');
    const selectCallsBefore = selectCalls.length;
    const renderCallsBefore = renderGroupListCalls;
    const accountRequestsBefore = accountRequests.length;

    // Resolve Freemail instances binding non-default-named group id=9
    freemailDeferred.resolve({
        ok: true,
        json: async () => ({
            success: true,
            instances: [
                { id: 1, name: '主力', base_url: 'https://fm.example.com', group_id: 9, enabled: true },
            ],
            groups: groupsPayload,
            known_domains: ['custom.tld'],
        }),
    });
    await flushMicrotasks();

    const afterGroupListHasBoundAttr = makeEl('groupList').innerHTML.includes('data-freemail-bound="true"');
    const afterActionsHasGlobe = getSelectorEl('.account-panel-header-actions').innerHTML.includes('🌐');
    const groupScrollPreserved = makeEl('groupList').scrollTop === 64;
    const selectCallsAfter = selectCalls.length;
    const renderCallsAfter = renderGroupListCalls;
    const accountRequestsAfter = accountRequests.length;

    // Second scenario: group already named '域名邮箱' should NOT trigger redundant tree re-render
    const freemailDeferred2 = createDeferred();
    const groupsNamedFreemail = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 12, name: '域名邮箱', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#0d9488' },
    ];
    const h2 = buildHarness({
        loadFreemailScript: true,
        initialGroupId: 12,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsNamedFreemail }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return { ok: true, json: async () => ({ success: true, mailboxes: [] }) };
            }
            if (url === '/api/freemail/instances') {
                return freemailDeferred2.promise;
            }
            if (url.startsWith('/api/accounts?')) {
                return { ok: true, json: async () => ({ success: true, total: 0, has_more: false, accounts: [] }) };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });
    await h2.ctx.loadGroups();
    await flushMicrotasks();
    let namedGroupExtraRenders = 0;
    const origRender2 = h2.ctx.renderGroupList;
    h2.ctx.renderGroupList = (...args) => { namedGroupExtraRenders += 1; return origRender2(...args); };
    freemailDeferred2.resolve({
        ok: true,
        json: async () => ({
            success: true,
            instances: [{ id: 2, name: '默认名实例', base_url: 'https://fm2.example.com', group_id: 12, enabled: true }],
            groups: groupsNamedFreemail,
            known_domains: [],
        }),
    });
    await flushMicrotasks();

    console.log(JSON.stringify({
        beforeGroupListHasBoundAttr,
        beforeActionsHasGlobe,
        afterGroupListHasBoundAttr,
        afterActionsHasGlobe,
        groupScrollPreserved,
        selectCallsBefore,
        selectCallsAfter,
        renderCallsDelta: renderCallsAfter - renderCallsBefore,
        accountRequestsDelta: accountRequestsAfter - accountRequestsBefore,
        namedGroupExtraRenders,
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertFalse(res['beforeGroupListHasBoundAttr'])
        self.assertFalse(res['beforeActionsHasGlobe'])
        self.assertTrue(res['afterGroupListHasBoundAttr'])
        self.assertTrue(res['afterActionsHasGlobe'])
        self.assertTrue(res['groupScrollPreserved'])
        self.assertEqual(res['selectCallsBefore'], 1)
        self.assertEqual(res['selectCallsAfter'], 1)
        self.assertEqual(res['renderCallsDelta'], 1)
        self.assertEqual(res['accountRequestsDelta'], 0)
        self.assertEqual(res['namedGroupExtraRenders'], 0)

    def test_global_all_scope_search_on_non_icloud_group_reconciles_and_checks_search_key_and_inflight(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const icloudDeferred1 = createDeferred();
    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 2, color: '#6366f1' },
    ];

    // Scenario A: on non-iCloud group with global all-scope search, delayed iCloud list reconciles search results
    const h1 = buildHarness({
        initialGroupId: 1,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return icloudDeferred1.promise;
            }
            if (url.startsWith('/api/accounts/search?')) {
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 101, email: 'hidden1-real@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
                        ],
                    }),
                };
            }
            if (url.startsWith('/api/accounts?')) {
                return { ok: true, json: async () => ({ success: true, total: 0, has_more: false, accounts: [] }) };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });
    h1.makeEl('accountSearchScopeSelect').value = 'all';
    h1.makeEl('globalSearch').value = 'hidden1';

    await h1.ctx.loadGroups();
    await flushMicrotasks();

    const beforeSearchHasManaged = h1.makeEl('accountList').innerHTML.includes('hidden1@icloud.com');
    const beforeSearchTotal = h1.ctx.accountPaginationState.total;

    icloudDeferred1.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 2, address: 'hidden1@icloud.com', label: 'A', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                { id: 3, address: 'other@icloud.com', label: 'B', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();

    const afterSearchHasManaged = h1.makeEl('accountList').innerHTML.includes('hidden1@icloud.com');
    const afterSearchExcludesOther = !h1.makeEl('accountList').innerHTML.includes('other@icloud.com');
    const afterSearchTotal = h1.ctx.accountPaginationState.total;

    // Scenario B: user edits search input before debounce fires -> pagination key mismatch must prevent mixing
    const icloudDeferred2 = createDeferred();
    const h2 = buildHarness({
        initialGroupId: 1,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return icloudDeferred2.promise;
            }
            if (url.startsWith('/api/accounts/search?')) {
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 101, email: 'oldquery@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });
    h2.makeEl('accountSearchScopeSelect').value = 'all';
    h2.makeEl('globalSearch').value = 'oldquery';
    await h2.ctx.loadGroups();
    await flushMicrotasks();

    // User changes input to 'hidden2' before new debounced search runs
    h2.makeEl('globalSearch').value = 'hidden2';
    icloudDeferred2.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 4, address: 'hidden2@icloud.com', label: 'C', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();
    const mismatchMixedHidden2 = h2.makeEl('accountList').innerHTML.includes('hidden2@icloud.com');
    const mismatchTotal = h2.ctx.accountPaginationState.total;

    // Scenario C: search request still in-flight when iCloud finishes -> defers cleanly and search response merges
    const icloudDeferred3 = createDeferred();
    const searchDeferred3 = createDeferred();
    const h3 = buildHarness({
        initialGroupId: 1,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                return icloudDeferred3.promise;
            }
            if (url.startsWith('/api/accounts/search?')) {
                return searchDeferred3.promise;
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });
    h3.makeEl('accountSearchScopeSelect').value = 'all';
    h3.makeEl('globalSearch').value = 'hidden3';
    await h3.ctx.loadGroups();
    await flushMicrotasks();

    let renderCallsWhileInFlight = 0;
    const origRender3 = h3.ctx.renderAccountList;
    h3.ctx.renderAccountList = (...args) => { renderCallsWhileInFlight += 1; return origRender3(...args); };

    icloudDeferred3.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 5, address: 'hidden3@icloud.com', label: 'D', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();
    const rendersBeforeSearchDone = renderCallsWhileInFlight;

    searchDeferred3.resolve({
        ok: true,
        json: async () => ({
            success: true,
            total: 1,
            has_more: false,
            accounts: [
                { id: 103, email: 'hidden3-real@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' },
            ],
        }),
    });
    await flushMicrotasks();

    console.log(JSON.stringify({
        beforeSearchHasManaged,
        beforeSearchTotal,
        afterSearchHasManaged,
        afterSearchExcludesOther,
        afterSearchTotal,
        mismatchMixedHidden2,
        mismatchTotal,
        rendersBeforeSearchDone,
        inFlightFinalHasManaged: h3.makeEl('accountList').innerHTML.includes('hidden3@icloud.com'),
        inFlightFinalTotal: h3.ctx.accountPaginationState.total,
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertFalse(res['beforeSearchHasManaged'])
        self.assertEqual(res['beforeSearchTotal'], 1)
        self.assertTrue(res['afterSearchHasManaged'])
        self.assertTrue(res['afterSearchExcludesOther'])
        self.assertEqual(res['afterSearchTotal'], 2)
        self.assertFalse(res['mismatchMixedHidden2'])
        self.assertEqual(res['mismatchTotal'], 1)
        self.assertEqual(res['rendersBeforeSearchDone'], 0)
        self.assertTrue(res['inFlightFinalHasManaged'])
        self.assertEqual(res['inFlightFinalTotal'], 2)

    def test_icloud_resolving_before_groups_and_cross_group_refresh_invalidate_stale_caches(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const groupsDeferred = createDeferred();
    let icloudCall = 0;

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 2, color: '#6366f1' },
    ];

    const { ctx, makeEl } = buildHarness({
        initialGroupId: 18,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return groupsDeferred.promise;
            }
            if (url === '/api/icloud/managed-mailboxes') {
                icloudCall += 1;
                const mailboxes = icloudCall === 1
                    ? [
                        { id: 2, address: 'old1@icloud.com', label: '旧', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                        { id: 3, address: 'new2@icloud.com', label: '新', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                    ]
                    : [
                        { id: 2, address: 'old1@icloud.com', label: '旧', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                        { id: 3, address: 'new2@icloud.com', label: '新', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                        { id: 4, address: 'new3@icloud.com', label: '跨组新', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                    ];
                return { ok: true, json: async () => ({ success: true, mailboxes }) };
            }
            if (url.startsWith('/api/accounts?')) {
                const isGroup1 = url.includes('group_id=1&') || url.endsWith('group_id=1');
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: isGroup1
                            ? [{ id: 101, email: 'alice@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' }]
                            : [{ id: 204, email: 'main@icloud.com', provider: 'icloud', account_type: 'imap', status: 'active' }],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    // Seed pre-existing groups & caches (group 18 stale with only old1, group 1 non-iCloud)
    ctx.groups = groupsPayload;
    ctx.accountsCache[1] = [{ id: 101, email: 'alice@outlook.com', provider: 'outlook', account_type: 'outlook', status: 'active' }];
    ctx.accountsCache[18] = [
        { id: 204, email: 'main@icloud.com', provider: 'icloud', account_type: 'imap', status: 'active' },
        ctx.buildICloudManagedAccountItem({ id: 2, address: 'old1@icloud.com', label: '旧', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' }),
    ];

    // Start loadGroups(): /api/icloud/managed-mailboxes resolves IMMEDIATELY while /api/groups is still pending
    const loadPromise = ctx.loadGroups();
    await flushMicrotasks();

    const group18CacheClearedBeforeGroups = !Object.prototype.hasOwnProperty.call(ctx.accountsCache, 18);
    const group1CacheIntactBeforeGroups = Array.isArray(ctx.accountsCache[1]) && ctx.accountsCache[1].length === 1;

    groupsDeferred.resolve({ ok: true, json: async () => ({ success: true, groups: groupsPayload }) });
    await loadPromise;
    await flushMicrotasks();

    const afterLoadHasNew2 = makeEl('accountList').innerHTML.includes('new2@icloud.com');
    const afterLoadCachedLen = (ctx.accountsCache[18] || []).length;

    // Cross-group refresh: switch to group 1, trigger refreshICloudManagedMailboxes(), then switch back to group 18
    await ctx.selectGroup(1);
    await flushMicrotasks();
    await ctx.refreshICloudManagedMailboxes({ reloadList: false });
    await flushMicrotasks();

    const group18InvalidatedCrossGroup = !Object.prototype.hasOwnProperty.call(ctx.accountsCache, 18);
    const group1KeptCrossGroup = Array.isArray(ctx.accountsCache[1]) && ctx.accountsCache[1].length === 1;

    await ctx.selectGroup(18);
    await flushMicrotasks();
    const afterSwitchBackHasNew3 = makeEl('accountList').innerHTML.includes('new3@icloud.com');

    console.log(JSON.stringify({
        group18CacheClearedBeforeGroups,
        group1CacheIntactBeforeGroups,
        afterLoadHasNew2,
        afterLoadCachedLen,
        group18InvalidatedCrossGroup,
        group1KeptCrossGroup,
        afterSwitchBackHasNew3,
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertTrue(res['group18CacheClearedBeforeGroups'])
        self.assertTrue(res['group1CacheIntactBeforeGroups'])
        self.assertTrue(res['afterLoadHasNew2'])
        self.assertEqual(res['afterLoadCachedLen'], 3)
        self.assertTrue(res['group18InvalidatedCrossGroup'])
        self.assertTrue(res['group1KeptCrossGroup'])
        self.assertTrue(res['afterSwitchBackHasNew3'])

    def test_force_refresh_group_accounts_bypasses_stale_inflight_icloud_fetch(self):
        script = self._HARNESS_PREAMBLE + r"""
(async () => {
    const slowStartupICloud = createDeferred();
    let icloudFetchCount = 0;

    const groupsPayload = [
        { id: 1, name: '默认分组', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 0, color: '#2563eb' },
        { id: 18, name: 'icloud', parent_id: null, level: 1, account_count: 1, descendant_account_count: 1, icloud_managed_count: 1, color: '#6366f1' },
    ];

    const { ctx, makeEl } = buildHarness({
        initialGroupId: 18,
        fetchImpl: async (url) => {
            if (url === '/api/groups') {
                return { ok: true, json: async () => ({ success: true, groups: groupsPayload }) };
            }
            if (url === '/api/icloud/managed-mailboxes') {
                icloudFetchCount += 1;
                if (icloudFetchCount === 1) {
                    return slowStartupICloud.promise;
                }
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        mailboxes: [
                            { id: 10, address: 'forced-fresh@icloud.com', label: '强制刷新', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
                        ],
                    }),
                };
            }
            if (url.startsWith('/api/accounts?')) {
                return {
                    ok: true,
                    json: async () => ({
                        success: true,
                        total: 1,
                        has_more: false,
                        accounts: [
                            { id: 204, email: 'main@icloud.com', provider: 'icloud', account_type: 'imap', status: 'active' },
                        ],
                    }),
                };
            }
            throw new Error('Unexpected URL: ' + url);
        },
    });

    await ctx.loadGroups();
    await flushMicrotasks();

    makeEl('groupList').scrollTop = 72;

    // While startup /api/icloud/managed-mailboxes (#1) is STILL pending, click force refresh
    await ctx.loadAccountsByGroup(18, true);
    await flushMicrotasks();

    const icloudFetchCountAfterForce = icloudFetchCount;
    const hasForcedFresh = makeEl('accountList').innerHTML.includes('forced-fresh@icloud.com');
    const groupScrollPreserved = makeEl('groupList').scrollTop === 72;

    // Now resolve the older slow startup request (#1) — must NOT overwrite newer data
    slowStartupICloud.resolve({
        ok: true,
        json: async () => ({
            success: true,
            mailboxes: [
                { id: 1, address: 'stale-startup@icloud.com', label: '旧启动', note: '', forward_to: 'main@icloud.com', mailbox_group_id: 18, mailbox_group_name: 'icloud', usable: true, conflict: '' },
            ],
        }),
    });
    await flushMicrotasks();

    console.log(JSON.stringify({
        icloudFetchCountAfterForce,
        hasForcedFresh,
        groupScrollPreserved,
        finalAddresses: ctx.icloudManagedMailboxes.map(m => m.address),
        listStillHasForcedFresh: makeEl('accountList').innerHTML.includes('forced-fresh@icloud.com'),
        listExcludesStale: !makeEl('accountList').innerHTML.includes('stale-startup@icloud.com'),
    }));
})().catch(err => { console.error(err); process.exitCode = 1; });
"""
        res = _run_node(script)
        self.assertEqual(res['icloudFetchCountAfterForce'], 2)
        self.assertTrue(res['hasForcedFresh'])
        self.assertTrue(res['groupScrollPreserved'])
        self.assertEqual(res['finalAddresses'], ['forced-fresh@icloud.com'])
        self.assertTrue(res['listStillHasForcedFresh'])
        self.assertTrue(res['listExcludesStale'])


if __name__ == '__main__':
    unittest.main()
