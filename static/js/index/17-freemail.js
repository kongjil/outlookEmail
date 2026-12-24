/* global escapeHtml, showModal, hideModal, showConfirmModal, showToast, loadGroups, currentAccount, currentGroupId, accountsCache, refreshVisibleAccountList */

const freemailUI = {
    instances: [],
    groups: [],
    selectedId: null,
    activeTab: 'mailboxes',
    mailDomains: [],
    sentItems: [],
    busy: false,
    knownDomains: [],
};

const fmEl = id => document.getElementById(id);

function fmMessage(message, error = false, { toast = false } = {}) {
    const el = fmEl('freemailMessage');
    if (el) {
        el.textContent = message;
        el.dataset.error = String(error);
    }
    if ((error || toast) && typeof showToast === 'function' && message) {
        showToast(message, error ? 'error' : 'success');
    }
}

async function fmRequest(path, method = 'GET', body) {
    const response = await fetch('/api/freemail' + path, {
        method,
        headers: { 'Content-Type': 'application/json' },
        ...(body === undefined ? {} : { body: JSON.stringify(body) }),
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok || !data.success) {
        throw new Error(data.error || `请求失败（HTTP ${response.status}）`);
    }
    return data;
}

async function fmRun(work) {
    if (freemailUI.busy) return;
    freemailUI.busy = true;
    const modal = fmEl('freemailManagementModal');
    const buttons = modal ? [...modal.querySelectorAll('button:not(.modal-close)')] : [];
    buttons.forEach(btn => { btn.disabled = true; });
    fmMessage('处理中…');
    try {
        await work();
    } catch (error) {
        fmMessage(error.message || '操作失败，请稍后重试', true, { toast: true });
    } finally {
        freemailUI.busy = false;
        buttons.forEach(btn => { btn.disabled = false; });
    }
}

function isFreemailBoundGroup(group) {
    if (!group) return false;
    const gid = Number(group.id);
    if (freemailUI.instances.some(inst => Number(inst.group_id) === gid)) {
        return true;
    }
    const name = String(group.name || '').trim().toLowerCase();
    return name.includes('freemail') || name.includes('域名邮箱');
}

function getFreemailKnownDomains() {
    return Array.isArray(freemailUI.knownDomains) ? freemailUI.knownDomains : [];
}

function switchFreemailTab(tabName) {
    const allowed = ['mailboxes', 'domains', 'send'];
    const target = allowed.includes(tabName) ? tabName : 'mailboxes';
    freemailUI.activeTab = target;
    document.querySelectorAll('#freemailManagementModal .freemail-tab-btn').forEach(btn => {
        btn.classList.toggle('is-active', btn.dataset.fmTab === target);
    });
    const paneMap = {
        mailboxes: 'fmTabMailboxes',
        domains: 'fmTabDomains',
        send: 'fmTabSend',
    };
    Object.entries(paneMap).forEach(([key, elId]) => {
        const pane = fmEl(elId);
        if (pane) pane.hidden = key !== target;
    });
    if (target === 'domains' && freemailUI.selectedId && !freemailUI.mailDomains.length) {
        fmRun(() => loadFreemailMailDomains());
    }
    if (target === 'send') {
        const fromInput = fmEl('fmSendFrom');
        if (fromInput && !fromInput.value && typeof currentAccount === 'string' && currentAccount.includes('@')) {
            const inst = freemailUI.instances.find(i => i.id === freemailUI.selectedId);
            const domain = currentAccount.split('@')[1].toLowerCase();
            if (inst && ((inst.domains || []).includes(domain) || (inst.root_zone && domain.endsWith('.' + inst.root_zone)))) {
                fromInput.value = currentAccount;
            }
        }
    }
}

function syncFreemailBatchModeUI() {
    const mode = fmEl('fmBatchMode')?.value || 'single';
    const domainLabel = fmEl('fmBatchDomainLabel');
    const countLabel = fmEl('fmBatchCountLabel');
    const countInput = fmEl('fmBatchCount');
    if (domainLabel) domainLabel.style.display = mode === 'all' ? 'none' : '';
    if (countLabel && countInput) {
        const textNode = countLabel.firstChild;
        if (textNode && textNode.nodeType === 3) {
            textNode.textContent = mode === 'all' ? '每个域名生成数量（1–20）' : '生成数量（1–50）';
        }
        countInput.max = mode === 'all' ? '20' : '50';
        if (mode === 'all' && Number(countInput.value) > 20) countInput.value = '3';
    }
}

function populateFreemailDomainSelects(domains = []) {
    const list = Array.isArray(domains) ? domains : [];
    const options = list.length
        ? list.map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('')
        : '<option value="">请先点击「刷新域名列表」</option>';
    ['fmCreateDomain', 'fmBatchDomain'].forEach(id => {
        const sel = fmEl(id);
        if (!sel) return;
        const prev = sel.value;
        sel.innerHTML = options;
        if (prev && list.includes(prev)) sel.value = prev;
    });
    const syncSel = fmEl('fmSyncDomain');
    if (syncSel) {
        const prev = syncSel.value;
        syncSel.innerHTML = '<option value="">全部域名</option>' + list.map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('');
        if (prev && list.includes(prev)) syncSel.value = prev;
    }
    const chips = fmEl('fmDomainChips');
    if (chips) {
        chips.innerHTML = list.length
            ? list.map(d => `<span class="freemail-domain-chip">${escapeHtml(d)}</span>`).join('')
            : '<span class="form-hint">尚未同步域名列表，请点击「测试连接」或「刷新域名列表」</span>';
    }
}

function renderFreemailMailDomainsTable() {
    const tbody = fmEl('fmMailDomainsBody');
    if (!tbody) return;
    if (!freemailUI.mailDomains.length) {
        tbody.innerHTML = '<tr><td colspan="4">暂无域名轮换记录</td></tr>';
        return;
    }
    tbody.innerHTML = freemailUI.mailDomains.map(item => {
        const domain = String(item.domain || '');
        const status = String(item.status || 'unknown');
        const source = String(item.source || 'auto');
        const dnsActive = item.dns_active !== undefined ? !!item.dns_active : (status === 'active');
        const dnsText = dnsActive ? '已生效' : '已移除';
        const isRetired = status === 'retired';
        return `
            <tr>
                <td><code>${escapeHtml(domain)}</code></td>
                <td>${escapeHtml(source)} / <strong>${escapeHtml(status)}</strong></td>
                <td>${escapeHtml(dnsText)}${item.dns_restore_until ? `<br><small>至 ${escapeHtml(String(item.dns_restore_until))}</small>` : ''}</td>
                <td>
                    ${isRetired && !dnsActive ? `<button type="button" class="btn btn-secondary btn-sm" data-fm-dns-action="restore-dns" data-domain="${escapeHtml(domain)}">恢复 DNS</button>` : ''}
                    ${isRetired && dnsActive ? `<button type="button" class="btn btn-secondary btn-sm" data-fm-dns-action="remove-dns" data-domain="${escapeHtml(domain)}">移除 DNS</button>` : ''}
                </td>
            </tr>
        `;
    }).join('');
}

function renderFreemailSentTable() {
    const tbody = fmEl('fmSentHistoryBody');
    if (!tbody) return;
    if (!freemailUI.sentItems.length) {
        tbody.innerHTML = '<tr><td colspan="5">暂无发件记录</td></tr>';
        return;
    }
    tbody.innerHTML = freemailUI.sentItems.map(item => `
        <tr>
            <td>${escapeHtml(String(item.recipients || item.to_addrs || ''))}</td>
            <td>${escapeHtml(String(item.subject || '无主题'))}</td>
            <td>${escapeHtml(String(item.provider || 'auto'))} / ${escapeHtml(String(item.status || ''))}</td>
            <td>${escapeHtml(String(item.created_at || ''))}</td>
            <td>
                <button type="button" class="btn btn-secondary btn-sm" onclick="deleteFreemailSentItem(${Number(item.id)})">删除</button>
            </td>
        </tr>
    `).join('');
}

function renderFreemailModal() {
    const groupSelect = fmEl('fmGroupId');
    if (groupSelect) {
        groupSelect.innerHTML = (freemailUI.groups || []).map(g => {
            const prefix = Number(g.level || 1) > 1 ? '└ '.repeat(Number(g.level) - 1) : '';
            return `<option value="${Number(g.id)}">${escapeHtml(prefix + g.name)} (ID:${Number(g.id)})</option>`;
        }).join('') || '<option value="1">默认分组 (ID:1)</option>';
    }

    const listEl = fmEl('freemailInstanceList');
    if (listEl) {
        listEl.innerHTML = freemailUI.instances.length
            ? freemailUI.instances.map(inst => `
                <button type="button" class="icloud-account" aria-current="${inst.id === freemailUI.selectedId ? 'true' : 'false'}" data-fm-select="${inst.id}">
                    <strong>${escapeHtml(inst.name || inst.base_url)}</strong>
                    <span>${escapeHtml(inst.base_url)}</span>
                    <span>分组：${escapeHtml(inst.group_name || `ID:${inst.group_id || 1}`)} · 本地 ${inst.local_mailbox_count || 0} / 远端 ${inst.remote_total_mailboxes || 0}</span>
                    <span>${inst.enabled ? '已启用' : '已停用'} · ${inst.domain_count || 0} 域名</span>
                </button>
            `).join('')
            : '<p class="form-hint">还没有 Freemail 实例，请在右侧填写地址与管理员 Token 保存。</p>';
    }

    const selected = freemailUI.instances.find(i => i.id === freemailUI.selectedId) || null;
    if (fmEl('fmName')) fmEl('fmName').value = selected?.name || '';
    if (fmEl('fmBaseUrl')) fmEl('fmBaseUrl').value = selected?.base_url || '';
    if (fmEl('fmGroupId') && selected?.group_id) fmEl('fmGroupId').value = String(selected.group_id);
    if (fmEl('fmAdminToken')) fmEl('fmAdminToken').value = '';
    if (fmEl('fmRemark')) fmEl('fmRemark').value = selected?.remark || '';
    if (fmEl('fmEnabled')) fmEl('fmEnabled').checked = selected ? !!selected.enabled : true;
    if (fmEl('fmCatchAll')) fmEl('fmCatchAll').checked = selected ? !!selected.catch_all_enabled : true;
    if (fmEl('fmMoveExisting')) fmEl('fmMoveExisting').checked = false;
    if (fmEl('fmDeleteRemoveLocal')) fmEl('fmDeleteRemoveLocal').checked = false;
    if (fmEl('fmCredentialHint')) {
        fmEl('fmCredentialHint').textContent = selected
            ? `管理员 Token：${selected.token_configured ? '已加密保存（留空保持不变）' : '未配置'}`
            : '新增实例时请填入 Freemail Worker 的 JWT_TOKEN。';
    }

    const connected = fmEl('freemailConnectedPanel');
    if (connected) connected.hidden = !selected;
    if (selected) {
        const statsEl = fmEl('fmInstanceStats');
        if (statsEl) {
            statsEl.innerHTML = `
                <div class="freemail-stat-card"><span>绑定分组</span><strong>${escapeHtml(selected.group_name || `ID:${selected.group_id || 1}`)}</strong></div>
                <div class="freemail-stat-card"><span>可用域名</span><strong>${selected.domain_count || 0}</strong></div>
                <div class="freemail-stat-card"><span>本地镜像邮箱</span><strong>${selected.local_mailbox_count || 0}</strong></div>
                <div class="freemail-stat-card"><span>远端总邮箱</span><strong>${selected.remote_total_mailboxes || 0}</strong></div>
            `;
        }
        populateFreemailDomainSelects(selected.domains || []);
        if (fmEl('fmRootZoneLabel')) fmEl('fmRootZoneLabel').textContent = selected.root_zone || '—';
        if (fmEl('fmLastSyncSummary')) {
            fmEl('fmLastSyncSummary').textContent = selected.last_sync_message
                ? `最近同步（${selected.last_synced_at || '—'}）：${selected.last_sync_message}`
                : '尚未执行全量同步；点击上方按钮即可把远端邮箱导入本地分组。';
        }
        syncFreemailBatchModeUI();
        renderFreemailMailDomainsTable();
        renderFreemailSentTable();
    }
}

async function loadFreemailInstances(selectId = freemailUI.selectedId) {
    const data = await fmRequest('/instances');
    freemailUI.instances = Array.isArray(data.instances) ? data.instances : [];
    freemailUI.groups = Array.isArray(data.groups) ? data.groups : [];
    freemailUI.knownDomains = Array.isArray(data.known_domains) ? data.known_domains : [];
    freemailUI.selectedId = freemailUI.instances.some(i => i.id === selectId)
        ? selectId
        : (freemailUI.instances[0]?.id ?? null);
    renderFreemailModal();
}

async function loadFreemailInstancesQuietly() {
    try {
        const data = await fmRequest('/instances');
        freemailUI.instances = Array.isArray(data.instances) ? data.instances : [];
        freemailUI.groups = Array.isArray(data.groups) ? data.groups : [];
        freemailUI.knownDomains = Array.isArray(data.known_domains) ? data.known_domains : [];
    } catch (_) {
        // Ignore silent prefetch errors
    }
}

async function refreshMainGroupUI() {
    if (typeof accountsCache === 'object' && accountsCache !== null) {
        Object.keys(accountsCache).forEach(k => delete accountsCache[k]);
    }
    if (typeof loadGroups === 'function') {
        await loadGroups();
    }
}

async function showFreemailManagement() {
    showModal('freemailManagementModal');
    await fmRun(async () => {
        await loadFreemailInstances();
        switchFreemailTab(freemailUI.activeTab || 'mailboxes');
        fmMessage('已加载 Freemail 域名邮箱状态');
    });
}

async function saveFreemailInstance(event) {
    event.preventDefault();
    await fmRun(async () => {
        const payload = {
            name: fmEl('fmName')?.value.trim() || '',
            base_url: fmEl('fmBaseUrl')?.value.trim() || '',
            group_id: Number(fmEl('fmGroupId')?.value || 1),
            enabled: !!fmEl('fmEnabled')?.checked,
            catch_all_enabled: !!fmEl('fmCatchAll')?.checked,
            move_existing: !!fmEl('fmMoveExisting')?.checked,
            remark: fmEl('fmRemark')?.value.trim() || '',
        };
        const token = fmEl('fmAdminToken')?.value.trim() || '';
        if (token) payload.admin_token = token;
        const isEdit = !!freemailUI.selectedId;
        const res = await fmRequest(isEdit ? `/instances/${freemailUI.selectedId}` : '/instances', isEdit ? 'PUT' : 'POST', payload);
        freemailUI.mailDomains = [];
        await loadFreemailInstances(res.instance.id);
        await refreshMainGroupUI(res.instance.group_id);
        fmMessage(res.message || 'Freemail 实例已保存', false, { toast: true });
    });
}

async function loadFreemailMailDomains() {
    if (!freemailUI.selectedId) return;
    const res = await fmRequest(`/instances/${freemailUI.selectedId}/mail-domains`);
    freemailUI.mailDomains = Array.isArray(res.items) ? res.items : [];
    if (fmEl('fmRootZoneLabel')) fmEl('fmRootZoneLabel').textContent = res.root_zone || '—';
    renderFreemailMailDomainsTable();
    fmMessage(`已加载 ${freemailUI.mailDomains.length} 条子域名记录`);
}

async function freemailDomainDnsAction(action, domain) {
    if (!freemailUI.selectedId || !domain) return;
    await fmRun(async () => {
        const body = { domain };
        if (action === 'restore-dns') {
            body.duration_minutes = Math.max(1, parseInt(fmEl('fmRestoreDnsMinutes')?.value || '30', 10) || 30);
        }
        await fmRequest(`/instances/${freemailUI.selectedId}/mail-domains/${action}`, 'POST', body);
        await loadFreemailInstances(freemailUI.selectedId);
        await loadFreemailMailDomains();
        fmMessage(action === 'restore-dns' ? `已临时恢复 ${domain} 的 DNS 解析` : `已移除 ${domain} 的 DNS 解析`, false, { toast: true });
    });
}

async function deleteFreemailSentItem(sentId) {
    if (!sentId) return;
    const fromAddr = fmEl('fmSendFrom')?.value.trim() || '';
    await fmRun(async () => {
        const params = new URLSearchParams();
        if (fromAddr) params.set('from', fromAddr);
        if (freemailUI.selectedId) params.set('instance_id', String(freemailUI.selectedId));
        await fmRequest(`/sent/${sentId}?${params.toString()}`, 'DELETE');
        freemailUI.sentItems = freemailUI.sentItems.filter(item => Number(item.id) !== Number(sentId));
        renderFreemailSentTable();
        fmMessage('已删除发件记录', false, { toast: true });
    });
}

document.addEventListener('click', event => {
    const dnsBtn = event.target?.closest?.('[data-fm-dns-action]');
    if (dnsBtn) {
        freemailDomainDnsAction(dnsBtn.dataset.fmDnsAction, dnsBtn.dataset.domain || '');
        return;
    }

    const selectBtn = event.target?.closest?.('[data-fm-select]');
    if (selectBtn) {
        freemailUI.selectedId = Number(selectBtn.dataset.fmSelect);
        freemailUI.mailDomains = [];
        freemailUI.sentItems = [];
        renderFreemailModal();
        if (freemailUI.activeTab === 'domains') {
            fmRun(() => loadFreemailMailDomains());
        }
        return;
    }

    const actionBtn = event.target.closest('[data-fm-action]');
    if (!actionBtn) return;
    const action = actionBtn.dataset.fmAction;

    if (action === 'new') {
        freemailUI.selectedId = null;
        freemailUI.mailDomains = [];
        freemailUI.sentItems = [];
        renderFreemailModal();
        fmMessage('请填写新 Freemail 实例信息并保存');
        return;
    }
    if (action === 'refresh') {
        fmRun(async () => {
            await loadFreemailInstances();
            fmMessage('已刷新本地实例状态');
        });
        return;
    }
    if (!freemailUI.selectedId) {
        fmMessage('请先选择或保存一个 Freemail 实例', true);
        return;
    }

    if (action === 'test') {
        fmRun(async () => {
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/test`, 'POST');
            await loadFreemailInstances(freemailUI.selectedId);
            fmMessage(res.message || '连接测试通过', false, { toast: true });
        });
    } else if (action === 'delete-instance') {
        fmRun(async () => {
            const removeLocal = !!fmEl('fmDeleteRemoveLocal')?.checked;
            const confirmMsg = removeLocal
                ? '确定删除该本地 Freemail 实例配置并同时清理已同步到本地分组的镜像邮箱行吗？（不会删除远端 Cloudflare 数据）'
                : '确定删除该本地 Freemail 实例配置吗？（仅删除本地配置，保留已同步的本地镜像邮箱，不会删除远端 Cloudflare 数据）';
            if (!(await showConfirmModal(confirmMsg, { title: '删除 Freemail 实例', confirmText: '确认删除', cancelText: '放弃删除' }))) {
                return;
            }
            const res = await fmRequest(`/instances/${freemailUI.selectedId}`, 'DELETE', { remove_local_accounts: removeLocal });
            freemailUI.selectedId = null;
            freemailUI.mailDomains = [];
            await loadFreemailInstances();
            await refreshMainGroupUI();
            fmMessage(res.message || '已删除实例', false, { toast: true });
        });
    } else if (action === 'refresh-domains') {
        fmRun(async () => {
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/domains`);
            await loadFreemailInstances(freemailUI.selectedId);
            fmMessage(`已刷新 ${(res.domains || []).length} 个运行时可用域名`, false, { toast: true });
        });
    } else if (action === 'create-one') {
        fmRun(async () => {
            const payload = {
                domain: fmEl('fmCreateDomain')?.value || '',
                local: fmEl('fmCreateLocal')?.value.trim() || '',
                remark: fmEl('fmCreateRemark')?.value.trim() || '',
            };
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/mailboxes/create`, 'POST', payload);
            if (fmEl('fmCreateLocal')) fmEl('fmCreateLocal').value = '';
            await loadFreemailInstances(freemailUI.selectedId);
            await refreshMainGroupUI(res.group_id);
            fmMessage(res.message || `已创建 ${res.email}`, false, { toast: true });
        });
    } else if (action === 'generate-batch') {
        fmRun(async () => {
            const mode = fmEl('fmBatchMode')?.value || 'single';
            const count = parseInt(fmEl('fmBatchCount')?.value || '5', 10) || 5;
            const payload = {
                mode,
                domain: fmEl('fmBatchDomain')?.value || '',
                count,
                count_per_domain: count,
                remark: fmEl('fmBatchRemark')?.value.trim() || '',
            };
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/mailboxes/generate-batch`, 'POST', payload);
            await loadFreemailInstances(freemailUI.selectedId);
            await refreshMainGroupUI(res.group_id);
            fmMessage(res.message || `已批量生成 ${res.total} 个邮箱`, false, { toast: true });
        });
    } else if (action === 'sync') {
        fmRun(async () => {
            const payload = {
                domain: fmEl('fmSyncDomain')?.value || '',
                max_pages: parseInt(fmEl('fmSyncMaxPages')?.value || '25', 10) || 25,
                page_size: 200,
            };
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/sync`, 'POST', payload);
            await loadFreemailInstances(freemailUI.selectedId);
            await refreshMainGroupUI(res.instance?.group_id);
            fmMessage(res.message || '远端邮箱同步完成', false, { toast: true });
        });
    } else if (action === 'load-mail-domains') {
        fmRun(() => loadFreemailMailDomains());
    } else if (action === 'rotate-random') {
        fmRun(async () => {
            if (!(await showConfirmModal('确定触发 Freemail 随机轮换生成新子域名吗？', { title: '随机轮换子域名', confirmText: '立即轮换' }))) {
                return;
            }
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/mail-domains/rotate-random`, 'POST', {});
            await loadFreemailInstances(freemailUI.selectedId);
            await loadFreemailMailDomains();
            fmMessage(`子域名随机轮换完成：${res.result?.domain || res.result?.created?.domain || '已更新'}`, false, { toast: true });
        });
    } else if (action === 'rotate-custom') {
        fmRun(async () => {
            const label = fmEl('fmRotateCustomLabel')?.value.trim() || '';
            if (!label) throw new Error('请输入自定义子域前缀');
            const res = await fmRequest(`/instances/${freemailUI.selectedId}/mail-domains/rotate-custom`, 'POST', { label });
            if (fmEl('fmRotateCustomLabel')) fmEl('fmRotateCustomLabel').value = '';
            await loadFreemailInstances(freemailUI.selectedId);
            await loadFreemailMailDomains();
            fmMessage(`指定子域轮换完成：${res.result?.domain || label}`, false, { toast: true });
        });
    } else if (action === 'add-manual-domain') {
        fmRun(async () => {
            const domain = fmEl('fmManualDomainInput')?.value.trim() || '';
            if (!domain) throw new Error('请输入要手动添加的域名');
            await fmRequest(`/instances/${freemailUI.selectedId}/mail-domains/manual`, 'POST', { domain });
            if (fmEl('fmManualDomainInput')) fmEl('fmManualDomainInput').value = '';
            await loadFreemailInstances(freemailUI.selectedId);
            await loadFreemailMailDomains();
            fmMessage(`已添加域名：${domain}`, false, { toast: true });
        });
    } else if (action === 'send-mail') {
        fmRun(async () => {
            const fromAddr = fmEl('fmSendFrom')?.value.trim() || '';
            const toAddr = fmEl('fmSendTo')?.value.trim() || '';
            const subject = fmEl('fmSendSubject')?.value.trim() || '';
            const text = fmEl('fmSendBody')?.value || '';
            const fromName = fmEl('fmSendFromName')?.value.trim() || '';
            const res = await fmRequest('/send', 'POST', {
                instance_id: freemailUI.selectedId,
                from: fromAddr,
                from_name: fromName,
                to: toAddr,
                subject,
                text,
            });
            if (fmEl('fmSendSubject')) fmEl('fmSendSubject').value = '';
            if (fmEl('fmSendBody')) fmEl('fmSendBody').value = '';
            fmMessage(res.message || '邮件已发送', false, { toast: true });
        });
    } else if (action === 'load-sent') {
        fmRun(async () => {
            const fromAddr = fmEl('fmSendFrom')?.value.trim() || '';
            if (!fromAddr) throw new Error('请先在上方填写要查询发件记录的发件域名邮箱');
            const params = new URLSearchParams({ from: fromAddr, instance_id: String(freemailUI.selectedId) });
            const res = await fmRequest(`/sent?${params.toString()}`);
            freemailUI.sentItems = Array.isArray(res.sent) ? res.sent : [];
            renderFreemailSentTable();
            fmMessage(`已加载 ${freemailUI.sentItems.length} 条发件记录`);
        });
    }
});
