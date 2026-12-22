"""Native Freemail (Cloudflare domain email) management, mail adapter, domain rotation, and send routes."""

from outlook_web.freemail_client import FreemailApiError, FreemailClient
from outlook_web.freemail_store import FreemailStore, normalize_domain_list


def freemail_store() -> FreemailStore:
    return FreemailStore(get_db(), get_cipher())


def freemail_client_for_instance(instance: Dict[str, Any]) -> FreemailClient:
    timeout = min(60, max(15, int(get_mail_fetch_timeout_seconds() or 20)))
    return FreemailClient(
        instance.get('base_url', ''),
        instance.get('admin_token', ''),
        timeout=timeout,
    )


def _freemail_payload() -> Dict[str, Any]:
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        raise ValueError('请求体必须为 JSON 对象')
    return data


def _freemail_resolve_instance_for_address(email_addr: str, instance_id: Any = None) -> Dict[str, Any]:
    store = freemail_store()
    if instance_id not in (None, ''):
        try:
            iid = int(instance_id)
        except (TypeError, ValueError):
            raise ValueError('instance_id 无效') from None
        inst = store.require_instance(iid, include_secret=True)
        if not inst.get('enabled'):
            raise ValueError('该 Freemail 实例已停用')
        return inst

    normalized = normalize_email_address(email_addr)
    if normalized:
        row = get_db().execute(
            "SELECT freemail_instance_id FROM accounts WHERE LOWER(email) = ? AND account_type = 'freemail' LIMIT 1",
            (normalized,),
        ).fetchone()
        if row and row['freemail_instance_id']:
            inst = store.get_instance(int(row['freemail_instance_id']), include_secret=True)
            if inst and inst.get('enabled'):
                return inst
        inst = store.find_instance_for_email(normalized, include_catchall=False)
        if inst:
            return inst

    instances = store.list_instances(include_disabled=False, include_secret=True)
    if len(instances) == 1:
        return instances[0]
    raise ValueError('未找到匹配的已启用 Freemail 实例，请先在「域名邮箱」中配置实例')


def _format_freemail_list_item(item: Dict[str, Any], mailbox_addr: str) -> Dict[str, Any]:
    msg_id = str(item.get('id') or '').strip()
    sender = str(item.get('sender') or '未知').strip()
    to_addrs = str(item.get('to_addrs') or mailbox_addr).strip()
    subject = str(item.get('subject') or '无主题')
    preview = str(item.get('preview') or '').strip()
    code = str(item.get('verification_code') or '').strip()
    received_at = str(item.get('received_at') or '').strip()
    is_read = bool(item.get('is_read'))
    return {
        'id': msg_id,
        'subject': subject,
        'from': sender,
        'to': to_addrs,
        'date': received_at,
        'body_preview': preview[:300],
        'is_read': is_read,
        'has_attachments': False,
        'folder': 'inbox',
        'method': 'freemail',
        'verification_code': code,
    }


def fetch_freemail_account_emails(account: Dict[str, Any], folder: str, skip: int, top: int) -> Dict[str, Any]:
    """Unified mail list fetcher for Freemail accounts (Web UI, External API, Shares)."""
    folder_name = normalize_folder_name(folder)
    if folder_name not in VALID_MAIL_FOLDERS:
        return {
            'success': False,
            'error': f'folder 参数无效，支持: {", ".join(sorted(VALID_MAIL_FOLDERS))}',
        }
    if folder_name == 'junkemail':
        return {
            'success': True,
            'emails': [],
            'count': 0,
            'has_more': False,
            'method': 'Freemail API',
            'folder': 'junkemail',
        }

    store = freemail_store()
    instance = store.resolve_instance_for_account(account)
    if not instance:
        return {'success': False, 'error': '未找到可用的 Freemail 实例或实例已停用'}

    mailbox_addr = str(account.get('email') or '').strip().lower()
    safe_skip = max(0, int(skip or 0))
    safe_top = max(1, min(50, int(top or 20)))
    remote_limit = min(50, safe_skip + safe_top + 1)

    try:
        client = freemail_client_for_instance(instance)
        raw_items = client.list_emails(mailbox_addr, limit=remote_limit)
    except FreemailApiError as exc:
        return {'success': False, 'error': str(exc), 'method': 'Freemail API'}

    formatted_all = [_format_freemail_list_item(item, mailbox_addr) for item in raw_items if isinstance(item, dict)]
    sliced = formatted_all[safe_skip:safe_skip + safe_top]
    return {
        'success': True,
        'emails': sliced,
        'count': len(sliced),
        'has_more': len(formatted_all) > safe_skip + safe_top,
        'method': 'Freemail API',
        'folder': folder_name,
    }


def fetch_freemail_account_email_detail(account: Dict[str, Any], message_id: Any) -> Dict[str, Any]:
    """Unified mail detail fetcher for Freemail accounts."""
    store = freemail_store()
    instance = store.resolve_instance_for_account(account)
    if not instance:
        return {'success': False, 'error': '未找到可用的 Freemail 实例或实例已停用'}

    mailbox_addr = str(account.get('email') or '').strip().lower()
    try:
        client = freemail_client_for_instance(instance)
        detail = client.get_email_detail(message_id)
    except FreemailApiError as exc:
        return {'success': False, 'error': str(exc), 'method': 'Freemail API'}

    html_body = str(detail.get('html_content') or '')
    text_body = str(detail.get('content') or '')
    has_html = bool(html_body.strip())
    return {
        'success': True,
        'method': 'Freemail API',
        'email': {
            'id': str(detail.get('id') or message_id),
            'subject': str(detail.get('subject') or '无主题'),
            'from': str(detail.get('sender') or '未知'),
            'to': str(detail.get('to_addrs') or mailbox_addr),
            'date': str(detail.get('received_at') or ''),
            'body': html_body if has_html else text_body,
            'body_type': 'html' if has_html else 'text',
            'text_body': text_body,
            'verification_code': str(detail.get('verification_code') or ''),
            'attachments': [],
            'has_attachments': False,
            'folder': 'inbox',
        },
    }


def delete_freemail_account_emails(account: Dict[str, Any], items: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Delete one or more Freemail messages via remote API."""
    store = freemail_store()
    instance = store.resolve_instance_for_account(account)
    if not instance:
        return {'success': False, 'error': '未找到可用的 Freemail 实例或实例已停用', 'success_count': 0, 'failed_count': len(items)}

    client = freemail_client_for_instance(instance)
    success_count = 0
    failed_ids: List[str] = []
    errors: List[str] = []
    for item in items:
        msg_id = str(item.get('id') or '').strip()
        if not msg_id:
            continue
        try:
            client.delete_email(msg_id)
            success_count += 1
        except FreemailApiError as exc:
            failed_ids.append(msg_id)
            errors.append(str(exc))

    return {
        'success': success_count > 0 and not failed_ids,
        'success_count': success_count,
        'failed_count': len(failed_ids),
        'failed_ids': failed_ids,
        'error': errors[0] if errors else '',
    }


def fetch_freemail_raw_email(account: Dict[str, Any], message_id: Any) -> Optional[str]:
    store = freemail_store()
    instance = store.resolve_instance_for_account(account)
    if not instance:
        return None
    try:
        return freemail_client_for_instance(instance).download_raw_email(message_id)
    except FreemailApiError:
        return None


def _refresh_instance_domains_quietly(store: FreemailStore, instance_id: int, client: FreemailClient) -> Dict[str, Any]:
    """Refresh cached runtime domains and root_zone after domain admin mutations."""
    domains = client.get_domains()
    root_zone = None
    try:
        md = client.list_mail_domains()
        root_zone = str(md.get('rootZone') or '').strip().lower()
    except FreemailApiError:
        pass
    return store.update_instance_metadata(instance_id, domains=domains, root_zone=root_zone)


# ==================== Web 管理端点（@login_required） ====================

@app.route('/api/freemail/instances', methods=['GET', 'POST'])
@login_required
def api_freemail_instances():
    store = freemail_store()
    if request.method == 'GET':
        instances = store.list_instances(include_disabled=True)
        group_rows = [
            dict(row)
            for row in get_db().execute(
                "SELECT id, name, color, parent_id, level FROM groups WHERE COALESCE(is_system, 0) = 0 AND name != '临时邮箱' ORDER BY sort_order, id"
            ).fetchall()
        ]
        return jsonify({
            'success': True,
            'instances': instances,
            'groups': group_rows,
            'known_domains': store.list_all_known_domains(),
        })

    try:
        data = _freemail_payload()
        inst = store.save_instance(data, ssrf_checker=is_disallowed_ssrf_host)
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    log_audit('create', 'freemail_instance', str(inst['id']), f"创建 Freemail 实例 '{inst['name']}'（{inst['base_url']}）")
    return jsonify({'success': True, 'message': 'Freemail 实例已创建', 'instance': inst})


@app.route('/api/freemail/instances/<int:instance_id>', methods=['GET', 'PUT', 'DELETE'])
@login_required
def api_freemail_instance_detail(instance_id):
    store = freemail_store()
    if request.method == 'GET':
        inst = store.get_instance(instance_id)
        if not inst:
            return jsonify({'success': False, 'error': 'Freemail 实例不存在'}), 404
        return jsonify({'success': True, 'instance': inst})

    if request.method == 'PUT':
        try:
            data = _freemail_payload()
            inst = store.save_instance(data, instance_id=instance_id, ssrf_checker=is_disallowed_ssrf_host)
        except ValueError as exc:
            status = 404 if '不存在' in str(exc) else 400
            return jsonify({'success': False, 'error': str(exc)}), status
        log_audit('update', 'freemail_instance', str(inst['id']), f"更新 Freemail 实例 '{inst['name']}'")
        return jsonify({'success': True, 'message': 'Freemail 实例已更新', 'instance': inst})

    raw = request.get_json(silent=True) or {}
    remove_local = bool(raw.get('remove_local_accounts', False))
    try:
        outcome = store.delete_instance(instance_id, remove_local_accounts=remove_local)
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404
    log_audit(
        'delete',
        'freemail_instance',
        str(instance_id),
        f"删除 Freemail 实例 '{outcome['deleted']['name']}'（remove_local_accounts={remove_local}，removed={outcome['removed_accounts']}）",
    )
    return jsonify({
        'success': True,
        'message': f"已删除 Freemail 实例（本地清理 {outcome['removed_accounts']} 条镜像记录，未影响远端数据）",
        'removed_accounts': outcome['removed_accounts'],
    })


@app.route('/api/freemail/instances/<int:instance_id>/test', methods=['POST'])
@login_required
def api_freemail_test_instance(instance_id):
    store = freemail_store()
    try:
        inst = store.require_instance(instance_id, include_secret=True)
        client = freemail_client_for_instance(inst)
        session_info = client.get_session()
        domains = client.get_domains()
        quota = client.get_quota()
        mail_domains_info: Dict[str, Any] = {'rootZone': '', 'items': []}
        domain_admin_ok = False
        try:
            mail_domains_info = client.list_mail_domains()
            domain_admin_ok = True
        except FreemailApiError:
            pass

        updated_inst = store.update_instance_metadata(
            instance_id,
            domains=domains,
            root_zone=str(mail_domains_info.get('rootZone') or '').strip().lower(),
            remote_total_mailboxes=int(quota.get('used') or 0),
        )
        return jsonify({
            'success': True,
            'message': f"连接成功：识别到 {len(domains)} 个运行时域名，远端共 {int(quota.get('used') or 0)} 个邮箱",
            'instance': updated_inst,
            'session': session_info,
            'domains': domains,
            'quota': quota,
            'domain_admin_supported': domain_admin_ok,
            'root_zone': mail_domains_info.get('rootZone') or '',
            'mail_domain_records': len(mail_domains_info.get('items') or []),
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/domains', methods=['GET'])
@login_required
def api_freemail_instance_domains(instance_id):
    store = freemail_store()
    try:
        inst = store.require_instance(instance_id, include_secret=True)
        client = freemail_client_for_instance(inst)
        updated_inst = _refresh_instance_domains_quietly(store, instance_id, client)
        return jsonify({
            'success': True,
            'domains': updated_inst['domains'],
            'root_zone': updated_inst['root_zone'],
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/sync', methods=['POST'])
@login_required
def api_freemail_sync_instance(instance_id):
    store = freemail_store()
    data = request.get_json(silent=True) or {}
    domain_filter = str(data.get('domain') or '').strip().lower()
    search_query = str(data.get('q') or '').strip()
    try:
        page_size = max(10, min(500, int(data.get('page_size') or 200)))
        max_pages = max(1, min(100, int(data.get('max_pages') or 25)))
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': '分页参数无效'}), 400

    try:
        inst = store.require_instance(instance_id, include_secret=True)
        if not inst.get('enabled'):
            return jsonify({'success': False, 'error': '该 Freemail 实例已停用'}), 400
        client = freemail_client_for_instance(inst)

        domains = client.get_domains()
        root_zone = inst.get('root_zone', '')
        try:
            md = client.list_mail_domains()
            root_zone = str(md.get('rootZone') or root_zone).strip().lower()
        except FreemailApiError:
            pass

        collected: List[Dict[str, Any]] = []
        remote_total = 0
        pages_fetched = 0
        for page in range(1, max_pages + 1):
            res = client.list_mailboxes(page=page, size=page_size, domain=domain_filter, q=search_query)
            items = res.get('list') or []
            remote_total = max(remote_total, int(res.get('total') or 0))
            pages_fetched = page
            if not items:
                break
            collected.extend(items)
            if len(items) < page_size or (remote_total and len(collected) >= remote_total):
                break

        target_group_id = data.get('group_id') or inst.get('group_id') or 1
        summary = store.upsert_synced_mailboxes(inst, collected, group_id=int(target_group_id))
        msg = (
            f"同步完成（{pages_fetched} 页，拉取 {len(collected)} / 远端 {remote_total}）："
            f"新增 {summary['added']}，更新 {summary['updated']}，跳过 {summary['skipped']}"
        )
        updated_inst = store.update_instance_metadata(
            instance_id,
            domains=domains,
            root_zone=root_zone,
            remote_total_mailboxes=remote_total if not domain_filter and not search_query else None,
            sync_status='ok',
            sync_message=msg,
            mark_synced=True,
        )
        log_audit('sync', 'freemail_instance', str(instance_id), msg)
        return jsonify({
            'success': True,
            'message': msg,
            'pages_fetched': pages_fetched,
            'fetched_count': len(collected),
            'remote_total': remote_total,
            **summary,
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        try:
            store.update_instance_metadata(instance_id, sync_status='error', sync_message=str(exc))
        except Exception:
            pass
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/mailboxes/create', methods=['POST'])
@login_required
def api_freemail_create_mailbox(instance_id):
    store = freemail_store()
    try:
        data = _freemail_payload()
        inst = store.require_instance(instance_id, include_secret=True)
        if not inst.get('enabled'):
            return jsonify({'success': False, 'error': '该 Freemail 实例已停用'}), 400
        client = freemail_client_for_instance(inst)

        domains = client.get_domains()
        if not domains:
            return jsonify({'success': False, 'error': 'Freemail 实例没有可用域名'}), 400
        requested_domain = str(data.get('domain') or '').strip().lower()
        if requested_domain:
            if requested_domain not in domains:
                return jsonify({'success': False, 'error': f'域名 {requested_domain} 不在当前可用域名列表中'}), 400
            domain_index = domains.index(requested_domain)
        else:
            domain_index = 0

        local_part = str(data.get('local') or '').strip().lower()
        if local_part:
            created = client.create_custom_mailbox(local_part, domain_index=domain_index)
        else:
            length = int(data.get('length') or 0)
            created = client.generate_random_mailbox(domain_index=domain_index, length=length)

        email_addr = str(created.get('email') or '').strip().lower()
        if not email_addr or '@' not in email_addr:
            return jsonify({'success': False, 'error': 'Freemail 未返回有效邮箱地址'}), 502

        target_group_id = int(data.get('group_id') or inst.get('group_id') or 1)
        remark = sanitize_input(str(data.get('remark') or '').strip(), max_length=300)
        summary = store.upsert_synced_mailboxes(
            inst,
            [{'address': email_addr, 'remark': remark}],
            group_id=target_group_id,
        )
        updated_inst = store.update_instance_metadata(instance_id, domains=domains)
        log_audit('create', 'freemail_mailbox', email_addr, f"通过 Freemail 实例 #{instance_id} 创建域名邮箱 '{email_addr}'")
        return jsonify({
            'success': True,
            'message': f'已创建并纳入分组：{email_addr}',
            'email': email_addr,
            'group_id': target_group_id,
            **summary,
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/mailboxes/generate-batch', methods=['POST'])
@login_required
def api_freemail_generate_batch(instance_id):
    store = freemail_store()
    try:
        data = _freemail_payload()
        inst = store.require_instance(instance_id, include_secret=True)
        if not inst.get('enabled'):
            return jsonify({'success': False, 'error': '该 Freemail 实例已停用'}), 400
        client = freemail_client_for_instance(inst)

        mode = str(data.get('mode') or 'single').strip().lower()
        target_group_id = int(data.get('group_id') or inst.get('group_id') or 1)
        remark = sanitize_input(str(data.get('remark') or '').strip(), max_length=300)
        domains = client.get_domains()
        if not domains:
            return jsonify({'success': False, 'error': 'Freemail 实例没有可用域名'}), 400

        created_emails: List[str] = []
        if mode == 'all':
            count_per_domain = max(1, min(20, int(data.get('count_per_domain') or data.get('count') or 3)))
            res = client.generate_batch_all_domains(count_per_domain=count_per_domain)
            raw_created = res.get('created') if isinstance(res.get('created'), list) else []
            created_emails = [
                str(item.get('email') or '').strip().lower()
                for item in raw_created
                if isinstance(item, dict) and str(item.get('email') or '').strip()
            ]
        else:
            count = max(1, min(50, int(data.get('count') or 5)))
            length = int(data.get('length') or 0)
            requested_domain = str(data.get('domain') or '').strip().lower()
            if requested_domain:
                if requested_domain not in domains:
                    return jsonify({'success': False, 'error': f'域名 {requested_domain} 不在当前可用域名列表中'}), 400
                domain_index = domains.index(requested_domain)
            else:
                domain_index = 0
            for _ in range(count):
                item = client.generate_random_mailbox(domain_index=domain_index, length=length)
                addr = str(item.get('email') or '').strip().lower()
                if addr and '@' in addr:
                    created_emails.append(addr)

        summary = store.upsert_synced_mailboxes(
            inst,
            [{'address': addr, 'remark': remark} for addr in created_emails],
            group_id=target_group_id,
        )
        updated_inst = store.update_instance_metadata(instance_id, domains=domains)
        log_audit(
            'generate_batch',
            'freemail_instance',
            str(instance_id),
            f"批量生成 Freemail 邮箱 {len(created_emails)} 个（mode={mode}，新增入库 {summary['added']}）",
        )
        return jsonify({
            'success': True,
            'message': f"已批量生成 {len(created_emails)} 个域名邮箱（新增入库 {summary['added']} 个）",
            'emails': created_emails,
            'total': len(created_emails),
            'group_id': target_group_id,
            **summary,
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/mailboxes/delete', methods=['POST'])
@login_required
def api_freemail_delete_mailboxes(instance_id):
    store = freemail_store()
    try:
        data = _freemail_payload()
        inst = store.require_instance(instance_id, include_secret=True)
        raw_addresses = data.get('addresses') or []
        if isinstance(raw_addresses, str):
            raw_addresses = [line.strip() for line in raw_addresses.splitlines() if line.strip()]
        if not isinstance(raw_addresses, list) or not raw_addresses:
            return jsonify({'success': False, 'error': '请提供要删除的邮箱地址列表'}), 400
        addresses = [str(a or '').strip().lower() for a in raw_addresses if str(a or '').strip()]
        delete_remote = bool(data.get('delete_remote', False))

        remote_result = {'success_count': 0, 'fail_count': 0}
        if delete_remote:
            client = freemail_client_for_instance(inst)
            remote_result = client.batch_delete_mailboxes(addresses)

        local_removed = store.remove_local_mailboxes(instance_id, addresses)
        updated_inst = store.require_instance(instance_id)
        log_audit(
            'delete',
            'freemail_mailbox',
            str(instance_id),
            f"删除 Freemail 邮箱：本地移除 {local_removed}，远端删除 {remote_result.get('success_count', 0)}（delete_remote={delete_remote}）",
        )
        return jsonify({
            'success': True,
            'message': f"本地已移除 {local_removed} 个邮箱" + (f"，远端已删除 {remote_result.get('success_count', 0)} 个" if delete_remote else ''),
            'local_removed': local_removed,
            'remote_deleted': int(remote_result.get('success_count') or 0),
            'remote_failed': int(remote_result.get('fail_count') or 0),
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


# ==================== Freemail 子域名轮换与 DNS 管理代理 ====================

@app.route('/api/freemail/instances/<int:instance_id>/mail-domains', methods=['GET'])
@login_required
def api_freemail_list_mail_domains(instance_id):
    store = freemail_store()
    try:
        inst = store.require_instance(instance_id, include_secret=True)
        client = freemail_client_for_instance(inst)
        data = client.list_mail_domains()
        root_zone = str(data.get('rootZone') or '').strip().lower()
        updated_inst = store.update_instance_metadata(instance_id, root_zone=root_zone)
        return jsonify({
            'success': True,
            'root_zone': root_zone,
            'items': data.get('items') or [],
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/instances/<int:instance_id>/mail-domains/<action>', methods=['POST'])
@login_required
def api_freemail_mail_domain_action(instance_id, action):
    allowed_actions = {'manual', 'rotate-random', 'rotate-custom', 'restore-dns', 'remove-dns'}
    if action not in allowed_actions:
        return jsonify({'success': False, 'error': '不支持的域名管理操作'}), 404

    store = freemail_store()
    try:
        data = request.get_json(silent=True) or {}
        if not isinstance(data, dict):
            raise ValueError('请求体必须为 JSON 对象')
        inst = store.require_instance(instance_id, include_secret=True)
        client = freemail_client_for_instance(inst)

        if action == 'manual':
            domain_input = str(data.get('domain') or data.get('label') or '').strip()
            if not domain_input:
                raise ValueError('请输入要添加的域名或子域前缀')
            result = client.add_manual_mail_domain(domain_input)
        elif action == 'rotate-random':
            result = client.rotate_random_domain()
        elif action == 'rotate-custom':
            label_input = str(data.get('label') or data.get('domain') or '').strip()
            if not label_input:
                raise ValueError('请输入自定义子域前缀')
            result = client.rotate_custom_domain(label_input)
        elif action == 'restore-dns':
            target_domain = str(data.get('domain') or '').strip()
            if not target_domain:
                raise ValueError('请指定要恢复 DNS 的域名')
            mins = int(data.get('duration_minutes') or data.get('durationMinutes') or 30)
            result = client.restore_mail_domain_dns(target_domain, duration_minutes=mins)
        else:
            target_domain = str(data.get('domain') or '').strip()
            if not target_domain:
                raise ValueError('请指定要移除 DNS 的域名')
            result = client.remove_mail_domain_dns(target_domain)

        updated_inst = _refresh_instance_domains_quietly(store, instance_id, client)
        log_audit('domain_admin', 'freemail_instance', str(instance_id), f"Freemail 域名操作 {action}：{json.dumps(result, ensure_ascii=False)[:240]}")
        return jsonify({
            'success': True,
            'action': action,
            'result': result,
            'instance': updated_inst,
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 404 if '不存在' in str(exc) else 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


# ==================== Freemail 发件与发件记录 ====================

@app.route('/api/freemail/send', methods=['POST'])
@login_required
def api_freemail_send_email():
    try:
        data = _freemail_payload()
        from_addr = normalize_email_address(data.get('from') or '')
        if not from_addr or '@' not in from_addr:
            raise ValueError('请填写有效的发件人域名邮箱地址')

        raw_to = data.get('to')
        if isinstance(raw_to, str):
            to_list = [part.strip() for part in re.split(r'[,;\n，；]+', raw_to) if part.strip()]
        elif isinstance(raw_to, list):
            to_list = [str(part or '').strip() for part in raw_to if str(part or '').strip()]
        else:
            to_list = []
        if not to_list:
            raise ValueError('请至少填写一个收件人邮箱地址')

        subject = str(data.get('subject') or '').strip()
        text_body = str(data.get('text') or data.get('body') or '')
        html_body = str(data.get('html') or '')
        from_name = sanitize_input(str(data.get('from_name') or data.get('fromName') or '').strip(), max_length=100)
        if not subject and not text_body.strip() and not html_body.strip():
            raise ValueError('邮件主题和正文不能同时为空')

        inst = _freemail_resolve_instance_for_address(from_addr, data.get('instance_id'))
        client = freemail_client_for_instance(inst)
        to_payload: Any = to_list[0] if len(to_list) == 1 else to_list
        res = client.send_email(
            from_addr=from_addr,
            to=to_payload,
            subject=subject,
            text=text_body,
            html=html_body,
            from_name=from_name,
        )
        provider_used = str(res.get('provider') or 'auto')
        log_audit('send', 'freemail_mail', from_addr, f"通过 Freemail（{provider_used}）发信至 {','.join(to_list)[:120]}")
        return jsonify({
            'success': True,
            'message': f"邮件已提交发送（渠道：{provider_used}）",
            'id': res.get('id'),
            'provider': provider_used,
            'instance_id': inst['id'],
        })
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/sent', methods=['GET'])
@login_required
def api_freemail_list_sent():
    from_addr = normalize_email_address(request.args.get('from') or request.args.get('mailbox') or '')
    if not from_addr:
        return jsonify({'success': False, 'error': '缺少 from 发件人邮箱参数'}), 400
    limit = max(1, min(50, parse_non_negative_int(request.args.get('limit', 20), 20) or 20))
    try:
        inst = _freemail_resolve_instance_for_address(from_addr, request.args.get('instance_id'))
        items = freemail_client_for_instance(inst).list_sent_emails(from_addr, limit=limit)
        return jsonify({'success': True, 'sent': items, 'count': len(items), 'instance_id': inst['id']})
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.route('/api/freemail/sent/<int:sent_id>', methods=['GET', 'DELETE'])
@login_required
def api_freemail_sent_detail(sent_id):
    from_addr = normalize_email_address(request.args.get('from') or '')
    instance_id = request.args.get('instance_id')
    try:
        inst = _freemail_resolve_instance_for_address(from_addr, instance_id)
        client = freemail_client_for_instance(inst)
        if request.method == 'DELETE':
            client.delete_sent_email(sent_id)
            return jsonify({'success': True, 'message': '已删除发件记录'})
        detail = client.get_sent_email_detail(sent_id)
        return jsonify({'success': True, 'email': detail, 'instance_id': inst['id']})
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


# ==================== 对外 API：按 Key 范围动态生成域名邮箱 ====================

@app.route('/api/external/freemail/generate', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_freemail_generate():
    """对外 API（需读写权限）：在授权分组与允许后缀白名单内，生成新的 Freemail 域名邮箱并自动入库。"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400

    policy = get_external_api_scope_policy()
    store = freemail_store()
    raw_instance_id = data.get('instance_id')
    if raw_instance_id not in (None, ''):
        try:
            inst = store.get_instance(int(raw_instance_id), include_secret=True)
        except (TypeError, ValueError):
            return jsonify({'success': False, 'error': 'instance_id 无效'}), 400
        if not inst or not inst.get('enabled'):
            return jsonify({'success': False, 'error': 'Freemail 实例不存在或已停用'}), 404
    else:
        enabled_instances = store.list_instances(include_disabled=False, include_secret=True)
        allowed_instances = [
            item for item in enabled_instances
            if is_group_allowed_for_external_api(item.get('group_id') or 1, policy)
        ]
        if not allowed_instances:
            return jsonify({
                'success': False,
                'error': '没有对该 API Key 授权的可用 Freemail 实例',
                'code': 'EXTERNAL_API_SCOPE_DENIED',
            }), 403
        inst = allowed_instances[0]

    target_group_id = int(data.get('group_id') or inst.get('group_id') or 1)
    if not is_group_allowed_for_external_api(target_group_id, policy):
        return jsonify({
            'success': False,
            'error': f'分组 {target_group_id} 未授权给对外 API 调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403

    try:
        count = max(1, min(20, int(data.get('count') or 1)))
        length = int(data.get('length') or 0)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'count 或 length 参数无效'}), 400

    requested_domain = str(data.get('domain') or '').strip().lower()
    local_part = str(data.get('local') or '').strip().lower()
    if local_part and count > 1:
        return jsonify({'success': False, 'error': '指定自定义前缀 local 时 count 必须为 1'}), 400

    try:
        client = freemail_client_for_instance(inst)
        domains = client.get_domains()
        if not domains:
            return jsonify({'success': False, 'error': 'Freemail 实例没有可用域名'}), 502

        if requested_domain:
            if requested_domain not in domains:
                return jsonify({'success': False, 'error': f'域名 {requested_domain} 不在可用域名列表中'}), 400
            if not is_email_suffix_allowed_for_external_api(f'check@{requested_domain}', policy):
                return jsonify({
                    'success': False,
                    'error': f'邮箱后缀 @{requested_domain} 未在该 API Key 允许调用的后缀白名单中',
                    'code': 'EXTERNAL_API_SCOPE_DENIED',
                }), 403
            chosen_domain = requested_domain
        else:
            allowed_domains = [
                d for d in domains
                if is_email_suffix_allowed_for_external_api(f'check@{d}', policy)
            ]
            if not allowed_domains:
                return jsonify({
                    'success': False,
                    'error': 'Freemail 实例没有任何域名匹配当前 API Key 的后缀白名单',
                    'code': 'EXTERNAL_API_SCOPE_DENIED',
                }), 403
            chosen_domain = allowed_domains[0]

        domain_index = domains.index(chosen_domain)
        created_emails: List[str] = []
        if local_part:
            res = client.create_custom_mailbox(local_part, domain_index=domain_index)
            addr = str(res.get('email') or '').strip().lower()
            if addr:
                created_emails.append(addr)
        else:
            for _ in range(count):
                res = client.generate_random_mailbox(domain_index=domain_index, length=length)
                addr = str(res.get('email') or '').strip().lower()
                if addr:
                    created_emails.append(addr)

        remark = sanitize_input(str(data.get('remark') or '').strip(), max_length=300)
        store.upsert_synced_mailboxes(inst, [{'address': a, 'remark': remark} for a in created_emails], group_id=target_group_id)
        store.update_instance_metadata(inst['id'], domains=domains)
        return jsonify({
            'success': True,
            'emails': created_emails,
            'total': len(created_emails),
            'domain': chosen_domain,
            'group_id': target_group_id,
        })
    except FreemailApiError as exc:
        return jsonify({'success': False, 'error': str(exc)}), exc.status_code if 400 <= exc.status_code < 600 else 502


@app.after_request
def freemail_response_policy(response):
    if request.path.startswith('/api/freemail/'):
        response.headers['Cache-Control'] = 'no-store'
    return response
