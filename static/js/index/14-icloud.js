/* global escapeHtml, showModal, hideModal, showConfirmModal, showToast, refreshICloudManagedMailboxes */

const icloudUI = {accounts: [], mailboxes: [], selected: null, busy: false, pollTimer: null, lastAliasCount: null};
const icElement = id => document.getElementById(id);
const icTime = value => value ? new Date(value * 1000).toLocaleString() : '—';
const icStateLabel = state => ({connected: '管理连接可用', verification_required: '等待验证码',
    signed_out: '未登录', expired: '会话失效', retry: '等待重试', manual_required: '需要人工处理',
    service_pending: '正在建立管理连接', active: '有效', inactive: '已停用', removed: '远端移除', pending: '待核对'}[state] || state);
const icAutoStatusLabel = state => ({
    idle: '空闲',
    completed: '上次批次已完成',
    limit_reached: '已触达有效地址总量上限',
    rate_limited: '触发 Apple 限流，已自动退避',
    service_error: 'Apple 服务暂限，已自动退避',
    paused: '遇到异常，已自动暂停',
    stopped: '已手动停止',
    error: '执行异常',
}[state] || state || '空闲');
const icErrorLabel = code => ({
    account_action_required: 'Apple 要求人工处理（account_action_required）：请先登录 icloud.com 同意最新条款，并确认 iOS 已开启「在网页上访问 iCloud 数据」',
    invalid_code: '验证码无效或已过期（invalid_code），请核对 6 位验证码后重试',
    authentication_failed: 'Apple ID 认证失败（authentication_failed），请检查密码与区域设置',
    session_expired: 'Apple 管理会话已失效（session_expired），请重新点击「人工登录 / 接管」',
    invalid_session: '当前会话不在等待验证码状态（invalid_session），请先点击「人工登录 / 接管」再提交新验证码',
    hme_unavailable: '隐藏邮件地址服务不可用（hme_unavailable），请确认已开通 iCloud+ 且 Web 通道已连接',
    rate_limited: '触发 Apple 频率限制（rate_limited），请稍后重试',
    service_error: 'Apple 隐藏地址服务拒绝或暂限（service_error），可能已触达单小时创建配额，请稍后再试',
    temporary_failure: '连接 Apple 服务暂时失败（temporary_failure），请稍后重试',
    session_identity_mismatch: 'Apple 账号或区域与主号不一致（session_identity_mismatch），请检查国际区/中国大陆设置',
    configuration_required: '本地加密凭据无法读取（configuration_required），请重新输入密码并登录',
}[code] || '');

function icMessage(message, error = false, {toast = false} = {}) {
    const el = icElement('icloudMessage');
    if (el) {
        el.textContent = message;
        el.dataset.error = String(error);
        if (error && typeof el.scrollIntoView === 'function') {
            el.scrollIntoView({block: 'nearest', behavior: 'smooth'});
        }
    }
    if ((error || toast) && typeof showToast === 'function' && message) {
        showToast(message, error ? 'error' : 'info');
    }
}

async function icRequest(path, method = 'GET', body) {
    const response = await fetch('/api/icloud/accounts' + path, {
        method, headers: {'Content-Type': 'application/json'},
        ...(body === undefined ? {} : {body: JSON.stringify(body)}),
    });
    const data = await response.json();
    if (!response.ok || !data.success) {
        const friendly = icErrorLabel(data.code);
        const err = new Error(friendly || data.error || 'iCloud 操作失败');
        err.code = data.code || '';
        throw err;
    }
    return data;
}

async function icRun(work) {
    if (icloudUI.busy) return;
    icloudUI.busy = true;
    const buttons = [...icElement('icloudManagementModal').querySelectorAll('button:not(.modal-close)')];
    buttons.forEach(button => {button.disabled = true;});
    icMessage('处理中…');
    try {
        await work();
    } catch (error) {
        icMessage(error.message || '请求失败，请稍后重试', true);
    } finally {
        icloudUI.busy = false;
        icElement('icloudManagementModal').querySelectorAll('button').forEach(button => {button.disabled = false;});
    }
}

function icStopAutoCreatePoll() {
    if (icloudUI.pollTimer && typeof clearTimeout === 'function') {
        clearTimeout(icloudUI.pollTimer);
    }
    icloudUI.pollTimer = null;
}

function icScheduleAutoCreatePoll(selected) {
    icStopAutoCreatePoll();
    if (typeof setTimeout !== 'function') return;
    const modal = icElement('icloudManagementModal');
    const isModalOpen = !modal?.classList || modal.classList.contains('show');
    if (!isModalOpen || !selected?.auto_create?.running) return;
    icloudUI.pollTimer = setTimeout(async () => {
        icloudUI.pollTimer = null;
        const currentModal = icElement('icloudManagementModal');
        if (currentModal?.classList && !currentModal.classList.contains('show')) {
            return;
        }
        if (icloudUI.busy) {
            icScheduleAutoCreatePoll(selected);
            return;
        }
        try {
            const prevCount = icloudUI.lastAliasCount;
            await loadICloudState();
            const current = icloudUI.accounts.find(a => a.id === icloudUI.selected);
            const nextCount = current?.active_alias_count ?? (current?.aliases || []).filter(x => x.state === 'active').length;
            if (prevCount !== null && nextCount !== prevCount && typeof refreshICloudManagedMailboxes === 'function') {
                await refreshICloudManagedMailboxes({reloadList: true});
            }
            if (current && !current.auto_create?.running && typeof refreshICloudManagedMailboxes === 'function') {
                await refreshICloudManagedMailboxes({reloadList: true});
            }
        } catch (_err) {
            // 静默等待下次人工刷新
        }
    }, 3000);
}

function icFillAutoCreateForm(account) {
    const cfg = account?.auto_create || {};
    const setVal = (id, val) => { const el = icElement(id); if (el) el.value = val; };
    const setChk = (id, val) => { const el = icElement(id); if (el) el.checked = !!val; };
    setChk('icAutoEnabled', !!cfg.enabled);
    setVal('icAutoLabelTemplate', cfg.label_template || '隐私-{seq}');
    setVal('icAutoNoteTemplate', cfg.note_template || '');
    setVal('icAutoBatchSize', String(cfg.batch_size ?? 5));
    setVal('icAutoAliasInterval', String(cfg.alias_interval_seconds ?? 5));
    setVal('icAutoIntervalMinutes', String(cfg.interval_minutes ?? 65));
    setVal('icAutoMaxActive', String(cfg.max_active_aliases ?? 100));
    setVal('icAutoNextSeq', String(cfg.next_seq ?? 1));
}

function icReadAutoCreatePayload() {
    return {
        enabled: !!icElement('icAutoEnabled')?.checked,
        label_template: String(icElement('icAutoLabelTemplate')?.value || '').trim(),
        note_template: String(icElement('icAutoNoteTemplate')?.value || '').trim(),
        batch_size: Number(icElement('icAutoBatchSize')?.value || 5),
        alias_interval_seconds: Number(icElement('icAutoAliasInterval')?.value || 5),
        interval_minutes: Number(icElement('icAutoIntervalMinutes')?.value || 65),
        max_active_aliases: Number(icElement('icAutoMaxActive')?.value ?? 100),
        next_seq: Number(icElement('icAutoNextSeq')?.value || 1),
    };
}

function renderICloudState() {
    const e = escapeHtml;
    icElement('icloudAccountList').innerHTML = icloudUI.accounts.length ? icloudUI.accounts.map(account => `
        <button type="button" class="icloud-account" data-ic-action="select" data-id="${account.id}"
            aria-current="${account.id === icloudUI.selected}">${e(account.apple_id)}<br>
            <small>${account.region === 'cn' ? '中国大陆' : '国际区'} · ${account.enabled ? '启用' : '停用'}</small></button>`).join('')
        : '<p class="form-hint">先新增 Apple 主号，再人工登录并同步隐藏地址。收信账号可稍后绑定。</p>';
    const selected = icloudUI.accounts.find(account => account.id === icloudUI.selected);
    icElement('icloudConnectedPanel').hidden = !selected;
    if (!selected) {
        icStopAutoCreatePoll();
        return;
    }
    const activeCount = selected.active_alias_count ?? (selected.aliases || []).filter(item => item.state === 'active').length;
    icloudUI.lastAliasCount = activeCount;
    const mailbox = icloudUI.mailboxes.find(item => item.id === selected.mailbox_account_id);
    icElement('icMailboxState').textContent = selected.binding_lost ? '原收信账号已删除，请重新绑定或显式解除绑定。'
        : mailbox ? `收信绑定：${mailbox.email}（${mailbox.status === 'active' ? '账号启用' : '账号停用'}）。IMAP 是否可收信需在邮箱列表单独验证。`
        : '收信未绑定：可管理 Apple 地址，暂不可在本项目取信。';
    icElement('icloudSessions').innerHTML = selected.sessions.map(row => `<div class="icloud-session">
        <strong>${row.channel === 'web' ? 'iCloud Web' : 'Apple Account'} · ${e(icStateLabel(row.state))}</strong>
        <small>最近成功 ${e(icTime(row.last_success))} · 下次尝试 ${e(icTime(row.next_attempt))}</small>
        <small>最近尝试 ${e(icTime(row.last_attempt))} · 失败次数 ${row.failures} · ${e(icErrorLabel(row.last_error) || row.last_error || '无错误')}</small>
        </div>`).join('');
    const autoEl = icElement('icAutoCreateStatus');
    if (autoEl) {
        const cfg = selected.auto_create || {};
        const statusHeadline = cfg.running
            ? `运行中：正在处理第 ${cfg.current_index || 1} / ${cfg.current_total || cfg.batch_size || 5} 条（本批已成功 ${cfg.current_created || 0} 条）`
            : `${cfg.enabled ? '定时计划已启用' : '定时计划未启用'} · ${icAutoStatusLabel(cfg.last_status)}`;
        const limitText = Number(cfg.max_active_aliases) > 0 ? `${activeCount} / ${cfg.max_active_aliases}` : `${activeCount} / 不限`;
        const errText = cfg.disabled_reason || icErrorLabel(cfg.last_error) || cfg.last_error || '无异常';
        autoEl.innerHTML = `<strong>${e(statusHeadline)}</strong>
            <small>当前有效地址 ${e(limitText)} · 下次序号 ${e(String(cfg.next_seq ?? 1))} · 下次定时 ${e(icTime(cfg.next_run_at))}</small>
            <small>上次执行 ${e(icTime(cfg.last_run_at))}（成功 ${cfg.last_batch_created || 0} / ${cfg.last_batch_requested || 0}） · ${e(errText)}</small>`;
    }
    icElement('icloudAliases').innerHTML = selected.aliases.map(alias => `<tr>
        <td>${e(alias.address)}<br>${e(alias.label)}<br>${e(alias.note)}</td><td>${e(alias.forward_to || '—')}</td>
        <td>${e(icStateLabel(alias.state))}<br>${e(alias.conflict)}</td><td>
        ${alias.state === 'active' ? `<button class="btn btn-secondary" type="button" data-ic-action="deactivate" data-id="${alias.id}">停用</button>` : ''}
        ${alias.state === 'inactive' ? `<button class="btn btn-secondary" type="button" data-ic-action="delete" data-id="${alias.id}">永久删除</button>` : ''}
        </td></tr>`).join('') || '<tr><td colspan="4">尚无目录。Web 管理连接可用后，点击“同步”。</td></tr>';
    icScheduleAutoCreatePoll(selected);
}

function editICloudAccount(id) {
    icloudUI.selected = id || null;
    const account = icloudUI.accounts.find(item => item.id === id);
    icElement('icAppleId').value = account?.apple_id || '';
    icElement('icRegion').value = account?.region || 'global';
    icElement('icMailbox').value = account?.mailbox_account_id || '';
    icElement('icRemark').value = account?.remark || '';
    icElement('icEnabled').checked = account ? !!account.enabled : true;
    icElement('icAutoLogin').checked = !!account?.auto_login;
    ['icPassword', 'icCodeUrl', 'icLoginPassword', 'icCode'].forEach(field => {icElement(field).value = '';});
    ['icClearPassword', 'icClearCodeUrl'].forEach(field => {icElement(field).checked = false;});
    icElement('icCredentialFlags').textContent = `密码${account?.password_configured ? '已配置' : '未配置'} · 接码 URL ${account?.code_url_configured ? '已配置' : '未配置'}`;
    icFillAutoCreateForm(account);
    renderICloudState();
}

async function loadICloudState() {
    const data = await icRequest('');
    icloudUI.accounts = data.accounts;
    icloudUI.mailboxes = data.mailboxes;
    const binding = icElement('icMailbox').value;
    icElement('icMailbox').innerHTML = '<option value="">不绑定，独立管理</option>' + data.mailboxes.map(item =>
        `<option value="${item.id}">${escapeHtml(item.email)}${item.status === 'active' ? '' : '（停用）'}</option>`).join('');
    icElement('icMailbox').value = binding;
    renderICloudState();
}

async function showICloudManagement() {
    showModal('icloudManagementModal');
    await icRun(async () => {
        await loadICloudState();
        editICloudAccount(icloudUI.selected || icloudUI.accounts[0]?.id);
        icMessage('当前展示本地保存状态。');
    });
}

async function icSyncSidebarManagedMailboxes() {
    if (typeof refreshICloudManagedMailboxes === 'function') {
        try {
            await refreshICloudManagedMailboxes({reloadList: true});
        } catch (_err) {
            // 不阻塞主操作反馈
        }
    }
}

async function saveICloudAccount(event) {
    event.preventDefault();
    await icRun(async () => {
        const id = icloudUI.selected;
        const data = await icRequest(id ? `/${id}` : '', id ? 'PUT' : 'POST', {
            apple_id: icElement('icAppleId').value, region: icElement('icRegion').value,
            mailbox_account_id: Number(icElement('icMailbox').value) || null,
            remark: icElement('icRemark').value, enabled: icElement('icEnabled').checked,
            auto_login: icElement('icAutoLogin').checked, password: icElement('icPassword').value,
            code_url: icElement('icCodeUrl').value, clear_password: icElement('icClearPassword').checked,
            clear_code_url: icElement('icClearCodeUrl').checked,
        });
        await loadICloudState();
        editICloudAccount(data.account.id);
        await icSyncSidebarManagedMailboxes();
        icMessage('主号已保存。管理连接与收信状态分别维护。');
    });
}

async function icAction(action, id) {
    if (icloudUI.busy) return;
    if (action === 'select' || action === 'new') {editICloudAccount(action === 'new' ? null : id); return;}
    await icRun(async () => {
        if (action === 'refresh') {await loadICloudState(); await icSyncSidebarManagedMailboxes(); icMessage('本地状态已刷新。'); return;}
        const accountId = icloudUI.selected;
        const account = icloudUI.accounts.find(item => item.id === accountId);
        if (!account) throw new Error('请先保存或选择主号');
        if (action === 'delete-main') {
            if (!await showConfirmModal('确认删除本地主号？仅清理本地凭据和托管映射，Apple 地址与收信账号保留。', {title: '删除本地主号'})) return;
            await icRequest(`/${accountId}`, 'DELETE', {confirm: true});
            await loadICloudState(); editICloudAccount(null); await icSyncSidebarManagedMailboxes(); icMessage('本地主号已删除。'); return;
        }
        if (action === 'save-auto-create') {
            const payload = icReadAutoCreatePayload();
            const result = await icRequest(`/${accountId}/auto-create`, 'PUT', payload);
            await loadICloudState();
            icFillAutoCreateForm(result.account);
            icMessage('自动生成配置已保存。', false, {toast: true});
            return;
        }
        if (action === 'run-auto-create') {
            const payload = icReadAutoCreatePayload();
            const result = await icRequest(`/${accountId}/auto-create`, 'POST', {action: 'run_now', ...payload});
            await loadICloudState();
            icMessage(result.message || '已启动本批自动生成任务。', false, {toast: true});
            return;
        }
        if (action === 'stop-auto-create') {
            const result = await icRequest(`/${accountId}/auto-create`, 'POST', {action: 'stop'});
            await loadICloudState();
            icMessage(result.message || '已请求停止当前生成任务。', false, {toast: true});
            return;
        }
        if (['login', 'verify', 'logout'].includes(action)) {
            if (action === 'logout' && !await showConfirmModal(account.auto_login
                ? '自动重登仍开启，退出后将重新登录。确认退出当前会话？' : '确认退出 Apple 会话？', {title: '退出 Apple 会话'})) return;
            try {
                const result = await icRequest(`/${accountId}/${action}`, 'POST', {
                    channel: icElement('icChannel').value, password: icElement('icLoginPassword').value, code: icElement('icCode').value,
                });
                icElement('icLoginPassword').value = ''; icElement('icCode').value = '';
                await loadICloudState();
                icMessage(result.message || (result.state === 'verification_required' ? 'Apple 要求双重验证，请输入本次验证码。' : '管理连接状态已更新。'), false, {toast: true});
            } catch (error) {
                await loadICloudState().catch(() => {});
                throw error;
            }
            return;
        }
        if (action === 'delete' && !await showConfirmModal('永久删除后无法恢复。确认从 Apple 永久删除该已停用地址？', {title: '永久删除隐藏地址'})) return;
        try {
            let label = String(icElement('icAliasLabel').value || '').trim();
            if (action === 'create' && !label) {
                const now = new Date();
                label = `隐私-${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}-${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
            }
            await icRequest(`/${accountId}/aliases`, 'POST', {action, alias_id: id,
                label, note: icElement('icAliasNote').value, confirm: action === 'delete'});
            await loadICloudState();
            await icSyncSidebarManagedMailboxes();
            icMessage('隐藏地址状态已更新。', false, {toast: true});
        } catch (error) {
            await loadICloudState().catch(() => {});
            throw error;
        }
    });
}

document.addEventListener('DOMContentLoaded', () => {
    icElement('icloudManagementModal').addEventListener('click', event => {
        const button = event.target.closest('[data-ic-action]');
        if (button) icAction(button.dataset.icAction, Number(button.dataset.id) || null);
    });
});
