import json
import re
import subprocess
from pathlib import Path
import unittest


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


class AuditPass4FrontendAndExtensionTests(unittest.TestCase):
    def test_xss_sinks_removed_and_delegated_with_malicious_payloads(self):
        script = r"""
const fs = require('fs');
const vm = require('vm');
const docListeners = {};
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        const listeners = {};
        elements.set(id, {
            id,
            value: '',
            innerHTML: '',
            textContent: '',
            hidden: false,
            checked: false,
            disabled: false,
            dataset: {},
            style: {},
            classList: { toggle() {}, add() {}, remove() {} },
            querySelectorAll: () => [],
            addEventListener(type, fn) { (listeners[type] ||= []).push(fn); },
            _listeners: listeners,
        });
    }
    return elements.get(id);
}
const copied = [];
const activated = [];
const dnsCalls = [];
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, RegExp, Object, Promise, URLSearchParams,
    document: {
        getElementById: makeEl,
        querySelector: () => null,
        querySelectorAll: () => [],
        addEventListener(type, fn) { (docListeners[type] ||= []).push(fn); },
    },
    window: {},
    escapeHtml: v => String(v ?? '')
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;'),
    formatAbsoluteDateTime: v => String(v || ''),
    copyTextToClipboard: (text) => copied.push(text),
    showToast() {},
    showConfirmModal: async () => true,
    fetch: async (url, opts) => {
        dnsCalls.push({ url, opts });
        return { ok: true, json: async () => ({ success: true, items: [], instances: [], groups: [], known_domains: [] }) };
    },
    groups: [],
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/17-freemail.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/07-settings.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/11-email-shares.js', 'utf8'), ctx);

(async () => {
    const evilDomain = "evil.com'+alert(1)+'";
    const evilSkin = "bad'+alert(2)+'";
    const evilUrl = "https://share.test/s/1'+alert(3)+'";

    // 1. Freemail DNS table delegation
    vm.runInContext(`
        freemailUI.selectedId = 9;
        freemailUI.mailDomains = [{ domain: ${JSON.stringify(evilDomain)}, status: 'retired', dns_active: false }];
        renderFreemailMailDomainsTable();
    `, ctx);
    const fmHtml = makeEl('fmMailDomainsBody').innerHTML;

    // Trigger delegated document click for DNS restore
    const fakeDnsBtn = { dataset: { fmDnsAction: 'restore-dns', domain: evilDomain } };
    for (const fn of (docListeners.click || [])) {
        fn({ target: { closest: (sel) => (sel === '[data-fm-dns-action]' ? fakeDnsBtn : null) } });
    }
    await new Promise(r => setTimeout(r, 10));

    // 2. External API suffix preset chips delegation
    vm.runInContext(`
        freemailSettingsKnownDomains = [${JSON.stringify(evilDomain)}];
        renderExternalApiSuffixPresets();
        renderExternalApiKeyEditorSuffixPresets();
    `, ctx);
    const mainChipsHtml = makeEl('settingsExternalApiSuffixPresets').innerHTML;
    const editorChipsHtml = makeEl('extKeySuffixPresets').innerHTML;
    for (const fn of (makeEl('settingsExternalApiSuffixPresets')._listeners.click || [])) {
        fn({ target: { closest: () => ({ dataset: { suffix: evilDomain } }) } });
    }
    const suffixValueAfterClick = makeEl('settingsExternalApiAllowedSuffixes').value;

    // 3. Skin card delegation
    vm.runInContext(`
        activateSkin = (id) => { _activated.push(id); };
    `, Object.assign(ctx, { _activated: activated }));
    vm.runInContext(`
        renderSkinList({
            active_skin: { id: 'classic', name: 'Classic' },
            skins: [{ id: ${JSON.stringify(evilSkin)}, name: 'Evil', source_type: 'git', active: false, builtin: false, status: 'ok' }],
        });
    `, ctx);
    const skinHtml = makeEl('settingsSkinList').innerHTML;
    for (const fn of (makeEl('settingsSkinList')._listeners.click || [])) {
        fn({ target: { closest: () => ({ dataset: { skinAction: 'activate', skinId: evilSkin } }) } });
    }

    // 4. Email share copy button delegation
    vm.runInContext(`
        renderEmailShareCreateResult({ share_url: ${JSON.stringify(evilUrl)}, never_expires: true }, "CODE1234");
        renderEmailShareTable([{ id: 1, email: 'a@b.com', status: 'active', never_expires: true, created_at: '2026-01-01', share_url: ${JSON.stringify(evilUrl)} }]);
    `, ctx);
    const shareCreateHtml = makeEl('emailShareCreateResult').innerHTML;
    const shareTableHtml = makeEl('emailShareTableBody').innerHTML;
    for (const fn of (docListeners.click || [])) {
        fn({ target: { closest: (sel) => (sel === '[data-copy-share-url]' ? { dataset: { copyShareUrl: evilUrl, copyShareCode: 'CODE1234' } } : null) } });
    }

    console.log(JSON.stringify({
        fmHasOnclick: fmHtml.includes('onclick='),
        fmHasDataAttr: fmHtml.includes('data-fm-dns-action="restore-dns"'),
        dnsCalledDomain: dnsCalls[0] ? JSON.parse(dnsCalls[0].opts.body).domain : null,
        mainChipsHasOnclick: mainChipsHtml.includes('onclick='),
        editorChipsHasOnclick: editorChipsHtml.includes('onclick='),
        suffixValueAfterClick,
        skinHasOnclick: skinHtml.includes('onclick='),
        skinHasDataAttr: skinHtml.includes('data-skin-action="activate"'),
        activated,
        shareCreateHasOnclick: shareCreateHtml.includes('onclick='),
        shareTableHasCopyOnclick: shareTableHtml.includes('copyEmailShareUrl('),
        shareTableHasDataAttr: shareTableHtml.includes('data-copy-share-url='),
        copied,
    }));
})();
"""
        res = _run_node(script)
        self.assertFalse(res['fmHasOnclick'])
        self.assertTrue(res['fmHasDataAttr'])
        self.assertEqual(res['dnsCalledDomain'], "evil.com'+alert(1)+'")
        self.assertFalse(res['mainChipsHasOnclick'])
        self.assertFalse(res['editorChipsHasOnclick'])
        self.assertEqual(res['suffixValueAfterClick'], "evil.com'+alert(1)+'")
        self.assertFalse(res['skinHasOnclick'])
        self.assertTrue(res['skinHasDataAttr'])
        self.assertEqual(res['activated'], ["bad'+alert(2)+'"])
        self.assertFalse(res['shareCreateHasOnclick'])
        self.assertFalse(res['shareTableHasCopyOnclick'])
        self.assertTrue(res['shareTableHasDataAttr'])
        self.assertTrue(any("https://share.test/s/1'+alert(3)+'" in item for item in res['copied']))

    def test_web_freemail_edit_modal_supports_freemail_and_hides_imap_and_oauth(self):
        dialogs = (ROOT_DIR / 'templates' / 'partials' / 'index' / 'dialogs-primary.html').read_text(encoding='utf-8')
        edit_section = dialogs.split('id="editProviderSelect"', 1)[1].split('</select>', 1)[0]
        import_section = dialogs.split('id="importProviderSelect"', 1)[1].split('</select>', 1)[0]
        self.assertIn('<option value="freemail">', edit_section)
        self.assertNotIn('<option value="freemail">', import_section)

        script = r"""
const fs = require('fs');
const vm = require('vm');
const groupsMap = new Map();
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        const group = { style: {} };
        groupsMap.set(id, group);
        elements.set(id, {
            id, value: '', textContent: '', innerHTML: '', checked: false, disabled: false,
            dataset: {}, style: {}, options: [],
            classList: { toggle() {}, add() {}, remove() {} },
            closest: () => group,
            setAttribute() {},
        });
    }
    return elements.get(id);
}
const requests = [];
const toasts = [];
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, Object, Promise,
    document: {
        getElementById: makeEl,
        querySelector: () => null,
        querySelectorAll: () => [],
        addEventListener() {},
    },
    window: {},
    accountsCache: {},
    currentGroupId: 19,
    allTags: [],
    closeAllModals() {},
    setModalVisible() {},
    hideEditAccountModal() {},
    loadGroups() {},
    loadAccountsByGroup() {},
    buildTagFilterOptionsHtml: () => '',
    getTagFilterSelectedIds: () => [],
    updateTagFilterSummaryText() {},
    showToast: (msg, type) => toasts.push([msg, type]),
    handleApiError: (d, m) => toasts.push([m, 'error']),
    fetch: async (url, opts) => {
        if (!opts) {
            return {
                json: async () => ({
                    success: true,
                    account: {
                        id: 55, email: 'bot@mydomain.tld', account_type: 'freemail', provider: 'freemail',
                        group_id: 19, status: 'active', remark: 'old', aliases: [], managed_aliases: [], tags: [],
                    },
                }),
            };
        }
        requests.push({ url, method: opts.method, body: JSON.parse(opts.body) });
        return { json: async () => ({ success: true, message: 'updated' }) };
    },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/02-groups.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/07-settings.js', 'utf8'), ctx);
ctx.loadGroups = () => {};
ctx.loadAccountsByGroup = () => {};

(async () => {
    await vm.runInContext('showEditAccountModal(55)', ctx);
    const providerVal = makeEl('editProviderSelect').value;
    const providerDisabled = makeEl('editProviderSelect').disabled;
    const imapDisplay = makeEl('editImapFields').style.display;
    const passwordDisplay = groupsMap.get('editPassword').style.display;

    makeEl('editRemark').value = 'new-remark';
    await vm.runInContext('updateAccount()', ctx);
    console.log(JSON.stringify({ providerVal, providerDisabled, imapDisplay, passwordDisplay, requests, toasts }));
})();
"""
        res = _run_node(script)
        self.assertEqual(res['providerVal'], 'freemail')
        self.assertTrue(res['providerDisabled'])
        self.assertEqual(res['imapDisplay'], 'none')
        self.assertEqual(res['passwordDisplay'], 'none')
        self.assertEqual(len(res['requests']), 1)
        self.assertEqual(res['requests'][0]['body']['account_type'], 'freemail')
        self.assertEqual(res['requests'][0]['body']['provider'], 'freemail')
        self.assertEqual(res['requests'][0]['body']['remark'], 'new-remark')

    def test_select_account_exact_match_export_cleanup_and_confirm_cancel_text(self):
        dialogs_mgmt = (ROOT_DIR / 'templates' / 'partials' / 'index' / 'dialogs-management.html').read_text(encoding='utf-8')
        self.assertIn('id="genericConfirmCancelBtn"', dialogs_mgmt)

        script = r"""
const fs = require('fs');
const vm = require('vm');
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        elements.set(id, {
            id, value: '', textContent: '', innerHTML: '', className: '',
            style: {}, dataset: {}, checked: false,
            classList: {
                _set: new Set(),
                add(c) { this._set.add(c); },
                remove(c) { this._set.delete(c); },
                toggle(c, v) { if (v) this._set.add(c); else this._set.delete(c); },
                contains(c) { return this._set.has(c); },
            },
            setAttribute() {},
            focus() {},
        });
    }
    return elements.get(id);
}
function makeAccountItem(email) {
    const classes = new Set();
    return {
        dataset: { accountEmail: email },
        querySelector: () => ({ textContent: email }),
        classList: {
            add(c) { classes.add(c); },
            remove(c) { classes.delete(c); },
            contains(c) { return classes.has(c); },
        },
    };
}
const itemShort = makeAccountItem('a@example.com');
const itemLong = makeAccountItem('aa@example.com');
const exportChecks = [{ value: '2' }];

const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Promise,
    document: {
        body: { style: {}, classList: { toggle() {}, add() {}, remove() {} } },
        getElementById: makeEl,
        querySelector: () => null,
        querySelectorAll: (sel) => {
            if (sel === '.account-item') return [itemShort, itemLong];
            if (sel === '.export-group-checkbox:checked') return exportChecks;
            return [];
        },
        addEventListener() {},
    },
    window: {
        fetch: async () => ({ ok: true, json: async () => ({}) }),
        matchMedia: () => ({ matches: false }),
        addEventListener() {},
        URL: { createObjectURL: () => '', revokeObjectURL() {} },
    },
    groups: [{ id: 2, name: 'G2', parent_id: null }],
    currentAccount: '',
    currentAccountSummary: null,
    currentAccountListSource: [{ id: 1, email: 'a@example.com' }, { id: 2, email: 'aa@example.com' }],
    currentFolder: 'all',
    currentEmailId: null,
    currentEmailDetail: null,
    currentEmails: [],
    isTempEmailGroup: false,
    showEmailList() {},
    closeMobilePanels() {},
    closeNavbarActionsMenu() {},
    closeAllModals() {},
    updateMobileContext() {},
    getEmailListCacheEntry: () => null,
    loadEmails() {},
    showToast() {},
    hideExportModal() {},
    showExportVerifyModal() {},
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/01-core.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync('static/js/index/04-accounts.js', 'utf8'), ctx);
ctx.closeAllModals = () => {};
ctx.updateMobileContext = () => {};
ctx.hideExportModal = () => {};
ctx.showExportVerifyModal = () => {};

(async () => {
    vm.runInContext("selectAccount('a@example.com', 1)", ctx);
    const shortActive = itemShort.classList.contains('active');
    const longActive = itemLong.classList.contains('active');

    // Confirm modal cancelText
    const confirmPromise = vm.runInContext("showConfirmModal('msg', { cancelText: '放弃删除', confirmText: '确认删除' })", ctx);
    const cancelBtnText = makeEl('genericConfirmCancelBtn').textContent;
    vm.runInContext('hideGenericConfirmModal()', ctx);
    const confirmResolved = await confirmPromise;

    // showRefreshError hides reauthorize for freemail
    vm.runInContext("showRefreshError(11, 'err', 'fm@dom.tld', 'freemail')", ctx);
    const freemailReauthDisplay = makeEl('reauthorizeAccountFromErrorBtn').style.display;
    vm.runInContext("showRefreshError(12, 'err', 'ol@outlook.com', 'outlook')", ctx);
    const outlookReauthDisplay = makeEl('reauthorizeAccountFromErrorBtn').style.display;

    // Export pending array cleanup
    vm.runInContext('startUploadAccountExport([99])', ctx);
    await vm.runInContext('exportSelectedGroups()', ctx);
    const uploadAfterGroupExport = vm.runInContext('pendingExportUploadAccountIds', ctx);
    vm.runInContext('hideExportVerifyModal()', ctx);
    const groupAfterHide = vm.runInContext('pendingExportGroupIds', ctx);

    console.log(JSON.stringify({
        shortActive, longActive, cancelBtnText, confirmResolved,
        freemailReauthDisplay, outlookReauthDisplay,
        uploadAfterGroupExport, groupAfterHide,
    }));
})();
"""
        res = _run_node(script)
        self.assertTrue(res['shortActive'])
        self.assertFalse(res['longActive'])
        self.assertEqual(res['cancelBtnText'], '放弃删除')
        self.assertFalse(res['confirmResolved'])
        self.assertEqual(res['freemailReauthDisplay'], 'none')
        self.assertEqual(res['outlookReauthDisplay'], '')
        self.assertEqual(res['uploadAfterGroupExport'], [])
        self.assertEqual(res['groupAfterHide'], [])

    def test_freemail_delete_cancel_aborts_and_no_dead_branch_or_wrong_class(self):
        freemail_js = (ROOT_DIR / 'static' / 'js' / 'index' / '17-freemail.js').read_text(encoding='utf-8')
        self.assertNotIn('icloud-account-item', freemail_js)
        self.assertIn('class="icloud-account"', freemail_js)
        self.assertIn('aria-current=', freemail_js)
        self.assertNotIn('else if (typeof refreshVisibleAccountList', freemail_js)

        script = r"""
const fs = require('fs');
const vm = require('vm');
const docListeners = {};
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        elements.set(id, { id, value: '', checked: false, innerHTML: '', textContent: '', hidden: false, dataset: {}, querySelectorAll: () => [] });
    }
    return elements.get(id);
}
let confirmReturn = false;
const fetchCalls = [];
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Promise, URLSearchParams,
    document: {
        getElementById: makeEl,
        querySelectorAll: () => [],
        addEventListener(type, fn) { (docListeners[type] ||= []).push(fn); },
    },
    escapeHtml: v => String(v ?? ''),
    showConfirmModal: async () => confirmReturn,
    showToast() {},
    loadGroups: async () => {},
    fetch: async (url, opts) => {
        fetchCalls.push({ url, method: opts?.method || 'GET', body: opts?.body ? JSON.parse(opts.body) : null });
        return { ok: true, json: async () => ({ success: true, instances: [], groups: [], known_domains: [] }) };
    },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/17-freemail.js', 'utf8'), ctx);
(async () => {
    vm.runInContext('freemailUI.selectedId = 7;', ctx);
    confirmReturn = false;
    for (const fn of (docListeners.click || [])) {
        fn({ target: { closest: (sel) => (sel === '[data-fm-action]' ? { dataset: { fmAction: 'delete-instance' } } : null) } });
    }
    await new Promise(r => setTimeout(r, 20));
    const afterCancelCount = fetchCalls.length;

    makeEl('fmDeleteRemoveLocal').checked = true;
    confirmReturn = true;
    for (const fn of (docListeners.click || [])) {
        fn({ target: { closest: (sel) => (sel === '[data-fm-action]' ? { dataset: { fmAction: 'delete-instance' } } : null) } });
    }
    await new Promise(r => setTimeout(r, 20));
    console.log(JSON.stringify({ afterCancelCount, deleteCall: fetchCalls[0] || null }));
})();
"""
        res = _run_node(script)
        self.assertEqual(res['afterCancelCount'], 0)
        self.assertEqual(res['deleteCall']['url'], '/api/freemail/instances/7')
        self.assertEqual(res['deleteCall']['method'], 'DELETE')
        self.assertEqual(res['deleteCall']['body'], {'remove_local_accounts': True})

    def test_web_refresh_sse_uses_post_ticket_and_polling_and_batch_fixes(self):
        refresh_js = (ROOT_DIR / 'static' / 'js' / 'index' / '08-refresh.js').read_text(encoding='utf-8')
        settings_js = (ROOT_DIR / 'static' / 'js' / 'index' / '07-settings.js').read_text(encoding='utf-8')
        batch_js = (ROOT_DIR / 'static' / 'js' / 'index' / '10-batch-actions.js').read_text(encoding='utf-8')

        self.assertNotIn('stopNormalMailRetentionStatusPolling', refresh_js)
        self.assertIn('stopNormalMailRetentionStatusPoll();', refresh_js)
        self.assertIn('stopNormalMailRetentionStatusPoll();', settings_js.split('function hideSettingsModal()', 1)[1].split('function setSkinSettingsStatus', 1)[0])
        self.assertNotIn('refreshEnableForwardingBtn', refresh_js)
        self.assertNotIn('refreshDisableForwardingBtn', refresh_js)
        self.assertNotIn('batchEnableForwardingBtn', batch_js)
        self.assertNotIn('batchDisableForwardingBtn', batch_js)
        self.assertIn('/api/accounts/trigger-scheduled-refresh-task', refresh_js)
        self.assertIn('/api/accounts/refresh-failed-task', refresh_js)
        self.assertNotIn("!== 'imap'", batch_js)

        script = r"""
const fs = require('fs');
const vm = require('vm');
const calls = [];
const openedStreams = [];
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        elements.set(id, { id, value: '3', disabled: false, textContent: '', innerHTML: '', dataset: {}, style: {}, options: [], classList: { toggle() {}, add() {}, remove() {} } });
    }
    return elements.get(id);
}
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Promise, URLSearchParams, encodeURIComponent,
    document: { getElementById: makeEl, querySelector: () => null, querySelectorAll: () => [], addEventListener() {} },
    showConfirmModal: async () => true,
    showToast() {},
    escapeHtml: v => String(v ?? ''),
    syncAccountStatusBatchControls() {},
    EventSource: function FakeEventSource(url) {
        openedStreams.push(url);
        this.close = () => {};
    },
    fetch: async (url, opts) => {
        calls.push({ url, method: opts.method, body: JSON.parse(opts.body) });
        return { ok: true, status: 200, json: async () => ({ success: true, task_id: 'tk-123' }) };
    },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/08-refresh.js', 'utf8'), ctx);
(async () => {
    await vm.runInContext('refreshAllAccounts()', ctx);
    vm.runInContext('finishRefreshTaskRuntime();', ctx);
    await vm.runInContext('retryFailedAccounts()', ctx);
    console.log(JSON.stringify({ calls, openedStreams }));
})();
"""
        res = _run_node(script)
        self.assertEqual(res['calls'][0]['url'], '/api/accounts/trigger-scheduled-refresh-task')
        self.assertEqual(res['calls'][0]['method'], 'POST')
        self.assertIn('task_id=tk-123', res['openedStreams'][0])
        self.assertEqual(res['calls'][1]['url'], '/api/accounts/refresh-failed-task')
        self.assertEqual(res['calls'][1]['method'], 'POST')
        self.assertIn('/api/accounts/refresh-failed-stream', res['openedStreams'][1])
        self.assertIn('task_id=tk-123', res['openedStreams'][1])

    def test_web_settings_masked_secrets_never_wipe_when_untouched(self):
        script = r"""
const fs = require('fs');
const vm = require('vm');
const elements = new Map();
function makeEl(id) {
    if (!elements.has(id)) {
        elements.set(id, {
            id, value: '', placeholder: '', checked: false, disabled: false, hidden: false,
            dataset: {}, style: {}, innerHTML: '', textContent: '', options: [],
            classList: { toggle() {}, add() {}, remove() {} },
            appendChild() {},
            addEventListener() {},
        });
    }
    return elements.get(id);
}
const savedPayloads = [];
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, Date, Intl, URL, URLSearchParams,
    setTimeout, clearTimeout,
    document: {
        getElementById: makeEl,
        querySelector: () => ({ value: 'days' }),
        querySelectorAll: () => [],
        createElement: () => ({}),
        addEventListener() {},
    },
    window: { setTimeout, clearTimeout },
    groups: [],
    ensureForwardingSettingsUI() {},
    setAppTimeZone() {},
    getAppTimeZone: () => 'Asia/Shanghai',
    isValidAppTimeZone: () => true,
    getAvailableAppTimeZones: () => ['Asia/Shanghai'],
    setMailFetchTimeoutSeconds() {},
    setShowAccountCreatedAt() {},
    setShowAccountSortOrder() {},
    setShowGroupId() {},
    setShowProjectManagement() {},
    setNormalMailLocalRetentionEnabled() {},
    isNormalMailLocalRetentionEnabled: () => false,
    setSelectedForwardChannels() {},
    getSelectedForwardChannels: () => ['telegram', 'wecom'],
    normalizeSmtpForwardProvider: v => v || 'custom',
    syncSmtpProviderUI() {},
    showToast() {},
    handleApiError() {},
    escapeHtml: v => String(v ?? ''),
    formatAbsoluteDateTime: v => String(v ?? ''),
    fetch: async (url, opts) => {
        if (url === '/api/settings' && (!opts || opts.method === 'GET')) {
            return {
                ok: true,
                json: async () => ({
                    success: true,
                    settings: {
                        app_timezone: 'Asia/Shanghai',
                        gptmail_api_key: '', gptmail_api_key_configured: true,
                        external_api_key: '', external_api_key_configured: true,
                        duckmail_api_key: '', duckmail_api_key_configured: true,
                        smtp_password: '', smtp_password_configured: true,
                        telegram_bot_token: '', telegram_bot_token_configured: true,
                        telegram_chat_id: '12345',
                        wecom_webhook_url: '', wecom_webhook_url_configured: true,
                        feishu_webhook_url_configured: true,
                        feishu_sign_secret_configured: true,
                        webdav_backup_cron: '0 3 * * *',
                        forward_channels: ['telegram', 'wecom'],
                    },
                }),
            };
        }
        if (url === '/api/settings' && opts && opts.method === 'PUT') {
            savedPayloads.push(JSON.parse(opts.body));
            return { ok: true, json: async () => ({ success: false, error: 'inspect' }) };
        }
        return { ok: true, json: async () => ({ success: true, keys: [], channels: [], status: {} }) };
    },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('static/js/index/07-settings.js', 'utf8'), ctx);
(async () => {
    await vm.runInContext('loadSettings()', ctx);
    await vm.runInContext('saveSettings()', ctx);
    const firstPayload = savedPayloads[0];

    makeEl('settingsClearExternalApiKey').checked = true;
    await vm.runInContext('saveSettings()', ctx);
    const secondPayload = savedPayloads[1];

    console.log(JSON.stringify({
        extPlaceholder: makeEl('settingsExternalApiKey').placeholder,
        firstPayload,
        secondPayload,
    }));
})();
"""
        res = _run_node(script)
        self.assertIn('留空保持不变', res['extPlaceholder'])
        first = res['firstPayload']
        for secret_key in (
            'gptmail_api_key', 'external_api_key', 'duckmail_api_key',
            'smtp_password', 'telegram_bot_token', 'wecom_webhook_url',
        ):
            self.assertNotIn(secret_key, first)
        self.assertTrue(res['secondPayload'].get('clear_external_api_key'))

    def test_dark_mode_css_variables_and_email_share_timeout(self):
        css_dir = ROOT_DIR / 'static' / 'css' / 'index'
        for css_file in sorted(css_dir.glob('*.css')):
            text = css_file.read_text(encoding='utf-8')
            self.assertIsNone(
                re.search(r'var\(--(?:bg-primary|bg-secondary|border-color)\b', text),
                f'Undefined CSS token found in {css_file.name}',
            )

        groups_js = (ROOT_DIR / 'static' / 'js' / 'index' / '02-groups.js').read_text(encoding='utf-8')
        sort_block = groups_js.split('function syncAccountSortButtons()', 1)[1].split('const savedAccountSort', 1)[0]
        self.assertNotIn('style.backgroundColor', sort_block)
        self.assertNotIn('#ffffff', sort_block)

        share_js = (ROOT_DIR / 'static' / 'js' / 'email-share.js').read_text(encoding='utf-8')
        self.assertIn('new AbortController()', share_js)
        self.assertIn('AbortError', share_js)

    def test_browser_extension_api_client_security_and_graceful_permissions(self):
        script = r"""
const fs = require('fs');
const vm = require('vm');
const calls = [];
const ctx = {
    console, Map, Set, URL, Promise, setTimeout, clearTimeout, AbortController,
    window: {},
    fetch: async (url, opts) => {
        calls.push({ url, method: opts.method, body: opts.body || null });
        if (url.endsWith('/api/csrf-token')) {
            return { ok: calls.length > 1, status: calls.length > 1 ? 200 : 401, json: async () => ({ csrf_token: 'csrf-1' }) };
        }
        if (url.endsWith('/api/extension/login')) {
            return { ok: true, status: 200, json: async () => ({ success: true, launch_url: '/extension-login/tok-abc' }) };
        }
        if (url.endsWith('/extension-login')) {
            return { ok: true, status: 200, json: async () => ({ success: true }) };
        }
        return { ok: true, status: 200, json: async () => ({ success: true }) };
    },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('browser-extension/api-client.js', 'utf8'), ctx);
(async () => {
    const Api = ctx.window.OutlookExtensionApi;
    const permNoChrome = await Api.ensureHostPermission('https://mail.example.com');
    await Api.ensureSession({ serverUrl: 'https://mail.example.com', password: 'secret' });
    console.log(JSON.stringify({
        permNoChrome,
        httpRemote: Api.isInsecureRemoteHttpUrl('http://10.0.0.5:5000'),
        httpLocal: Api.isInsecureRemoteHttpUrl('http://127.0.0.1:5000'),
        httpLocalhost: Api.isInsecureRemoteHttpUrl('http://localhost:5000'),
        httpsRemote: Api.isInsecureRemoteHttpUrl('https://mail.example.com'),
        calls,
    }));
})();
"""
        res = _run_node(script)
        self.assertTrue(res['permNoChrome'])
        self.assertTrue(res['httpRemote'])
        self.assertFalse(res['httpLocal'])
        self.assertFalse(res['httpLocalhost'])
        self.assertFalse(res['httpsRemote'])
        post_login = [c for c in res['calls'] if c['url'].endswith('/extension-login')]
        self.assertEqual(len(post_login), 1)
        self.assertEqual(post_login[0]['method'], 'POST')
        self.assertEqual(json.loads(post_login[0]['body']), {'token': 'tok-abc'})

    def test_browser_extension_sidepanel_contracts_settings_editor_refresh_export_cloudflare(self):
        sidepanel_js = (ROOT_DIR / 'browser-extension' / 'sidepanel.js').read_text(encoding='utf-8')
        # 1. Legacy single-channel Cloudflare settings removed from sidepanel settings
        self.assertNotIn('settingCloudflareWorkerDomain', sidepanel_js)
        self.assertNotIn('settingCloudflareEmailDomains', sidepanel_js)
        self.assertNotIn('settingCloudflareAdminPassword', sidepanel_js)
        self.assertNotIn('cloudflare_worker_domain:', sidepanel_js)
        # 2. Export all uses POST, not GET query verify_token
        self.assertNotIn('/api/accounts/export?verify_token=', sidepanel_js)
        self.assertIn("Api.apiTextRequest(config, '/api/accounts/export'", sidepanel_js)
        self.assertIn("'X-Export-Verify-Token': token", sidepanel_js)
        # 3. Refresh streams use POST ticket endpoints
        self.assertIn("'/api/accounts/refresh-all': '/api/accounts/refresh-all-task'", sidepanel_js)
        self.assertIn("'/api/accounts/refresh-failed-stream': '/api/accounts/refresh-failed-task'", sidepanel_js)
        # 4. SMTP provider list decoupled from normalProviders
        self.assertIn('const smtpForwardProviders =', sidepanel_js)
        self.assertIn('renderOptions(smtpForwardProviders,', sidepanel_js)
        # 5. Normal providers include icloud, 2925, freemail
        self.assertIn("['icloud', 'iCloud']", sidepanel_js)
        self.assertIn("['2925', '2925邮箱']", sidepanel_js)
        self.assertIn("['freemail', '域名邮箱（Freemail）']", sidepanel_js)
        # 6. Cloudflare multi-channel support wired in temp/global/import/domains/generate
        self.assertIn('/api/cloudflare/channels', sidepanel_js)
        self.assertIn('channel_id: mailState.selectedCloudflareChannelId', sidepanel_js)
        self.assertIn("pathWithQuery('/api/cloudflare/domains', { channel_id: channelId })", sidepanel_js)
        self.assertIn('body.channel_id = channelId;', sidepanel_js)
        # 7. Managed aliases stripped & Freemail editor handled
        self.assertIn('account.managed_aliases', sidepanel_js)
        self.assertIn('editManagedAliases', sidepanel_js)
        self.assertIn('editOutlookFields', sidepanel_js)

        # Behavioral Node VM verification of masked settings roundtrip
        script = r"""
const fs = require('fs');
const vm = require('vm');
const source = fs.readFileSync('browser-extension/sidepanel.js', 'utf8');
const exposed = source.replace(
    /\}\)\(\);\s*$/,
    '\nwindow.__testSidepanel = { mailState, collectSettingsPayload, getSecretFieldDisplay, applyMaskedSecretField, smtpForwardProviders, normalProviders };\n})();'
);
const elements = new Map();
function makeEl(id, init = {}) {
    if (!elements.has(id)) {
        elements.set(id, { id, value: '', checked: false, textContent: '', innerHTML: '', classList: { toggle() {}, add() {}, remove() {} }, addEventListener() {}, ...init });
    }
    return elements.get(id);
}
const ctx = {
    console, Set, Map, Array, Number, String, Boolean, JSON, Math, Object, Promise, URLSearchParams,
    document: {
        getElementById: makeEl,
        querySelector: () => null,
        querySelectorAll: () => [],
        addEventListener() {},
    },
    window: {
        ExtensionStorage: {
            getConfig: async () => ({}),
            getBlockRemoteImages: async () => false,
            onBlockRemoteImagesChanged() {},
            getSidePanelPath: async () => '/',
        },
        OutlookExtensionApi: { trimUrl: v => String(v || '').trim() },
    },
    chrome: {},
};
vm.createContext(ctx);
vm.runInContext(exposed, ctx);
const t = ctx.window.__testSidepanel;
t.mailState.lastLoadedSettings = {
    gptmail_api_key_configured: true,
    duckmail_api_key_configured: true,
    external_api_key_configured: true,
    smtp_password_configured: true,
    telegram_bot_token_configured: true,
    wecom_webhook_url_configured: true,
    feishu_webhook_url_configured: true,
    feishu_sign_secret_configured: true,
    webdav_backup_password_configured: true,
};
const untouchedPayload = t.collectSettingsPayload();
makeEl('settingFeishuClearWebhook').checked = true;
makeEl('settingFeishuClearSignSecret').checked = true;
makeEl('settingClearExternalKey').checked = true;
const clearedPayload = t.collectSettingsPayload();
console.log(JSON.stringify({
    untouchedPayload,
    clearedPayload,
    smtpKeys: t.smtpForwardProviders.map(([k]) => k),
    normalKeys: t.normalProviders.map(([k]) => k),
}));
"""
        res = _run_node(script)
        for secret in (
            'gptmail_api_key', 'duckmail_api_key', 'external_api_key',
            'smtp_password', 'telegram_bot_token', 'wecom_webhook_url',
            'feishu_webhook_url', 'feishu_sign_secret', 'webdav_backup_password',
            'cloudflare_worker_domain', 'cloudflare_email_domains', 'cloudflare_admin_password',
        ):
            self.assertNotIn(secret, res['untouchedPayload'])
        self.assertTrue(res['clearedPayload'].get('feishu_clear_webhook'))
        self.assertTrue(res['clearedPayload'].get('feishu_clear_sign_secret'))
        self.assertTrue(res['clearedPayload'].get('clear_external_api_key'))
        self.assertEqual(res['smtpKeys'], ['outlook', 'qq', '163', '126', 'yahoo', 'aliyun', 'custom'])
        self.assertIn('icloud', res['normalKeys'])
        self.assertIn('2925', res['normalKeys'])
        self.assertIn('freemail', res['normalKeys'])


if __name__ == '__main__':
    unittest.main()
