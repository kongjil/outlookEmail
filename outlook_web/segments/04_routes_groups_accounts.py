from __future__ import annotations

from typing import TYPE_CHECKING, Any, Dict, List, Optional

if TYPE_CHECKING:
    # These segmented files are executed into the shared `web_outlook_app`
    # globals at runtime. Importing from the assembled module keeps IDE
    # inspections from flagging the shared names as unresolved.
    from web_outlook_app import *  # noqa: F403


@app.route('/login', methods=['GET', 'POST'])
@csrf_exempt  # 登录接口排除CSRF保护（用户未登录时无法获取token）
def login():
    """登录页面"""
    if request.method == 'POST':
        try:
            # 使用经 ProxyFix 处理后的 remote_addr，避免客户端伪造 X-Forwarded-For 绕过限流
            client_ip = (request.remote_addr or '').strip() or 'unknown'

            # 检查速率限制
            allowed, remaining_time = check_rate_limit(client_ip)
            if not allowed:
                return jsonify({
                    'success': False,
                    'error': f'登录失败次数过多，请在 {remaining_time} 秒后重试'
                }), 429

            data = request.get_json(silent=True) if request.is_json else request.form
            data = data if isinstance(data, dict) or hasattr(data, 'get') else {}
            password = data.get('password', '')
            duration_provided = 'session_duration_days' in data
            duration_days = normalize_login_session_duration(
                data.get('session_duration_days'),
                allow_default=not duration_provided,
            )

            # 验证密码（兼容 bcrypt 哈希与未迁移明文配置）
            if verify_login_password(password):
                if duration_days is None:
                    return jsonify({'success': False, 'error': '登录有效期无效'}), 400
                # 登录成功，重置失败记录
                reset_login_attempts(client_ip)
                establish_web_login_session(duration_days)
                return jsonify({'success': True, 'message': '登录成功'})
            else:
                # 登录失败，记录失败次数
                record_login_failure(client_ip)
                return jsonify({'success': False, 'error': '密码错误'})
        except Exception:
            app.logger.exception('Login error')
            return jsonify({'success': False, 'error': '登录处理失败，请稍后重试'}), 500

    # GET 请求返回登录页面
    return render_template('login.html')


@app.route('/logout', methods=['POST'])
def logout():
    """退出登录（仅允许受 CSRF 保护的 POST 请求，防止邮件图片触发强制登出）"""
    clear_web_login_session()
    if request.is_json or (
        request.accept_mimetypes.accept_json
        and not request.accept_mimetypes.accept_html
    ):
        return jsonify({'success': True, 'redirect': url_for('login')})
    return redirect(url_for('login'))


extension_login_tokens = {}
extension_login_tokens_lock = threading.Lock()
export_verify_tokens_lock = threading.Lock()
EXTENSION_LOGIN_TOKEN_TTL_SECONDS = 60


def prune_extension_login_tokens():
    now = time.time()
    with extension_login_tokens_lock:
        expired_tokens = [
            token for token, payload in extension_login_tokens.items()
            if float(payload.get('expires_at', 0)) <= now
        ]
        for token in expired_tokens:
            extension_login_tokens.pop(token, None)


def normalize_extension_next_path(next_path: str) -> str:
    value = str(next_path or '').strip()
    if not value or not value.startswith('/') or value.startswith('//'):
        return '/'
    if any(ch in value for ch in ('\\', '\r', '\n', '\x00')):
        return '/'
    parsed = urlparse(value)
    if parsed.scheme or parsed.netloc:
        return '/'
    return value


def _is_same_client_ip(expected_ip: Any, actual_ip: Any) -> bool:
    exp = str(expected_ip or '').strip()
    act = str(actual_ip or '').strip()
    if not exp or exp == 'unknown' or not act or act == 'unknown':
        return True
    loopbacks = {'127.0.0.1', '::1', '::ffff:127.0.0.1'}
    if exp in loopbacks and act in loopbacks:
        return True
    return exp == act


def _consume_extension_login_token(token: str) -> tuple[Optional[Dict[str, Any]], int]:
    """校验并原子消费一次性扩展登录票据（含客户端 IP 与会话版本绑定）。"""
    prune_extension_login_tokens()
    clean_token = str(token or '').strip()
    if not clean_token:
        return None, 401
    client_ip = (request.remote_addr or '').strip() or 'unknown'
    with extension_login_tokens_lock:
        payload = extension_login_tokens.get(clean_token)
        if not payload:
            return None, 401
        if float(payload.get('expires_at', 0)) <= time.time():
            extension_login_tokens.pop(clean_token, None)
            return None, 401
        if not _is_same_client_ip(payload.get('ip'), client_ip):
            return None, 403
        payload = extension_login_tokens.pop(clean_token, None)

    token_version = str(payload.get('login_session_version') or DEFAULT_LOGIN_SESSION_VERSION)
    if token_version != get_login_session_version():
        return None, 401
    return payload, 200


@app.route('/api/extension/login', methods=['POST'])
@csrf_exempt
def api_extension_login():
    """浏览器扩展密码登录：返回一次性 Web 会话跳转地址。"""
    client_ip = (request.remote_addr or '').strip() or 'unknown'

    allowed, remaining_time = check_rate_limit(client_ip)
    if not allowed:
        return jsonify({
            'success': False,
            'error': f'登录失败次数过多，请在 {remaining_time} 秒后重试'
        }), 429

    raw_data = request.get_json(silent=True)
    data = raw_data if isinstance(raw_data, dict) else {}
    password = str(data.get('password') or '')
    if not verify_login_password(password):
        record_login_failure(client_ip)
        return jsonify({'success': False, 'error': '密码错误'}), 401

    reset_login_attempts(client_ip)
    prune_extension_login_tokens()

    token = secrets.token_urlsafe(32)
    next_path = normalize_extension_next_path(data.get('next') or '/')
    with extension_login_tokens_lock:
        extension_login_tokens[token] = {
            'expires_at': time.time() + EXTENSION_LOGIN_TOKEN_TTL_SECONDS,
            'next': next_path,
            'login_session_version': get_login_session_version(),
            'ip': client_ip,
        }

    return jsonify({
        'success': True,
        'token': token,
        'launch_url': url_for('extension_login', token=token, next=next_path),
        'post_url': url_for('extension_login_post'),
        'expires_in': EXTENSION_LOGIN_TOKEN_TTL_SECONDS,
    })


@app.route('/extension-login', methods=['POST'])
@csrf_exempt
def extension_login_post():
    """以 POST 请求体消费扩展一次性登录票据，避免票据落入 URL 访问日志。"""
    raw_data = request.get_json(silent=True)
    if isinstance(raw_data, dict):
        token = str(raw_data.get('token') or '').strip()
        next_override = str(raw_data.get('next') or '').strip()
        wants_json = True
    else:
        token = str(request.form.get('token') or '').strip()
        next_override = str(request.form.get('next') or '').strip()
        wants_json = 'application/json' in str(request.headers.get('Accept') or '').lower()

    payload, status_code = _consume_extension_login_token(token)
    if not payload:
        if wants_json:
            resp = jsonify({'success': False, 'error': '扩展登录票据无效、已过期或客户端不匹配'})
            resp.status_code = status_code
        else:
            resp = redirect(url_for('login'))
        resp.headers['Referrer-Policy'] = 'no-referrer'
        resp.headers['Cache-Control'] = 'no-store'
        return resp

    establish_web_login_session()
    target_path = normalize_extension_next_path(next_override or payload.get('next') or '/')
    if wants_json:
        resp = jsonify({'success': True, 'redirect': target_path})
    else:
        resp = redirect(target_path)
    resp.headers['Referrer-Policy'] = 'no-referrer'
    resp.headers['Cache-Control'] = 'no-store'
    return resp


@app.route('/extension-login/<token>', methods=['GET'])
@csrf_exempt
def extension_login(token):
    """消费扩展一次性登录票据，在服务端域名下建立 Web Session。"""
    payload, _status_code = _consume_extension_login_token(token)
    if not payload:
        resp = redirect(url_for('login'))
        resp.headers['Referrer-Policy'] = 'no-referrer'
        resp.headers['Cache-Control'] = 'no-store'
        return resp

    establish_web_login_session()
    resp = redirect(normalize_extension_next_path(payload.get('next') or '/'))
    resp.headers['Referrer-Policy'] = 'no-referrer'
    resp.headers['Cache-Control'] = 'no-store'
    return resp


@app.route('/favicon.ico')
def favicon():
    """返回内联 SVG favicon，避免 500 错误"""
    svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">
        <rect width="100" height="100" rx="20" fill="#1a1a1a"/>
        <text x="50" y="55" font-size="60" text-anchor="middle" dominant-baseline="middle">📧</text>
    </svg>'''
    response = make_response(svg)
    response.headers['Content-Type'] = 'image/svg+xml'
    response.headers['Cache-Control'] = 'public, max-age=31536000'
    return response


_INDEX_CSS_CACHE_LOCK = threading.Lock()
_INDEX_CSS_CACHE: Dict[str, Any] = {
    'signature': None,
    'css': '',
    'etag': '',
}


@app.route('/assets/index.css')
def bundled_index_css():
    """返回合并后的首页样式，避免代理层拦截 CSS @import 子请求。"""
    static_root = Path(app.static_folder)
    signature_parts = []
    for filename in INDEX_CSS_FILES:
        stat_result = (static_root / filename).stat()
        signature_parts.append((filename, stat_result.st_mtime_ns, stat_result.st_size))
    signature = (str(static_root), tuple(signature_parts))

    with _INDEX_CSS_CACHE_LOCK:
        if _INDEX_CSS_CACHE['signature'] == signature:
            combined_css = _INDEX_CSS_CACHE['css']
            etag_value = _INDEX_CSS_CACHE['etag']
        else:
            combined_css = '\n\n'.join(
                (static_root / filename).read_text(encoding='utf-8')
                for filename in INDEX_CSS_FILES
            )
            etag_value = f'"index-{compute_static_assets_hash(INDEX_CSS_FILES)}"'
            _INDEX_CSS_CACHE['signature'] = signature
            _INDEX_CSS_CACHE['css'] = combined_css
            _INDEX_CSS_CACHE['etag'] = etag_value

    cache_control = (
        'public, max-age=31536000, immutable'
        if request.args.get('v')
        else 'no-cache, max-age=0'
    )
    etag_token = etag_value.strip('"')
    if request.if_none_match.contains(etag_token):
        response = Response('', status=304)
        response.headers['ETag'] = etag_value
        response.headers['Cache-Control'] = cache_control
        return response

    response = Response(combined_css, mimetype='text/css')
    response.headers['ETag'] = etag_value
    response.headers['Cache-Control'] = cache_control
    return response


@app.route('/assets/active-skin.css')
def active_skin_css():
    """返回当前启用皮肤的 CSS；失败时回退为空 classic 覆盖。"""
    css_text, asset_hash = get_active_skin_css()
    response = Response(css_text, mimetype='text/css')
    response.headers['Cache-Control'] = 'public, max-age=300'
    response.headers['ETag'] = f'"skin-{asset_hash}"'
    return response


@app.after_request
def apply_versioned_static_cache_headers(response):
    """为带非空版本哈希参数（v）的 /static/ 资源设置长期不可变缓存，消除刷新时的 304 往返。"""
    if (
        request.method in ('GET', 'HEAD')
        and request.path.startswith('/static/')
        and response.status_code in (200, 304)
        and (request.args.get('v') or '').strip()
    ):
        response.headers['Cache-Control'] = 'public, max-age=31536000, immutable'
        response.headers.pop('Expires', None)
    return response


@app.route('/')
@login_required
def index():
    """主页"""
    response = make_response(render_template(
        'index.html',
        app_version=APP_VERSION,
        changelog_url=CHANGELOG_URL,
        frontend_asset_hash=get_frontend_asset_hash(),
        dompurify_asset_hash=get_dompurify_asset_hash(),
        skin_asset_hash=get_active_skin_asset_hash(),
        mail_fetch_timeout_seconds=get_mail_fetch_timeout_seconds(),
    ))
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    response.vary.add('Cookie')
    return response


@app.route('/api/version-status', methods=['GET'])
@login_required
def api_get_version_status():
    """获取当前版本与仓库版本状态"""
    refresh = str(request.args.get('refresh', '')).strip().lower() in {'1', 'true', 'yes'}
    return jsonify({
        'success': True,
        'version_status': get_version_status_payload(force_refresh=refresh),
    })


@app.route('/api/csrf-token', methods=['GET'])
@login_required
@csrf_exempt  # CSRF token获取接口排除CSRF保护
def get_csrf_token():
    """获取CSRF Token"""
    response = None
    if CSRF_AVAILABLE:
        token = generate_csrf()
        response = jsonify({'csrf_token': token, 'csrf_disabled': False})
    else:
        response = jsonify({'csrf_token': None, 'csrf_disabled': True})

    # CSRF token 必须与当前登录 session 一致，禁止浏览器或代理缓存。
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    response.vary.add('Cookie')
    return response


# ==================== 分组 API ====================

def _get_group_icloud_managed_counts() -> Dict[int, int]:
    """统计每个分组下当前可用的 iCloud 隐私子邮箱数量。"""
    db = get_db()
    rows = db.execute(
        '''
        SELECT m.group_id, COUNT(DISTINCT LOWER(h.address)) AS cnt
        FROM icloud_hme_aliases h
        JOIN icloud_accounts a ON a.id = h.account_id
        JOIN accounts m ON m.id = a.mailbox_account_id
        WHERE h.state = 'active'
          AND h.conflict = ''
          AND a.enabled = 1
          AND a.binding_lost = 0
          AND m.status = 'active'
          AND m.group_id IS NOT NULL
        GROUP BY m.group_id
        '''
    ).fetchall()
    return {int(row['group_id']): int(row['cnt'] or 0) for row in rows if row['group_id'] is not None}


def _get_group_icloud_managed_count_recursive(
    group_id: int,
    icloud_counts: Dict[int, int],
    db=None,
) -> int:
    descendant_ids = get_descendant_group_ids(int(group_id), db)
    return sum(int(icloud_counts.get(int(gid), 0) or 0) for gid in descendant_ids)


@app.route('/api/groups', methods=['GET'])
@login_required
def api_get_groups():
    """获取所有分组"""
    groups = load_groups()
    icloud_counts = _get_group_icloud_managed_counts()
    # 添加每个分组的邮箱数量
    for group in groups:
        if group['name'] == '临时邮箱':
            # 临时邮箱分组从 temp_emails 表获取数量
            group['account_count'] = get_temp_email_count()
            group['descendant_account_count'] = group['account_count']
            group['icloud_managed_count'] = 0
            group['sort_position'] = None
        else:
            group['account_count'] = get_group_account_count(group['id'])
            group['descendant_account_count'] = get_group_account_count(group['id'], recursive=True)
            group['icloud_managed_count'] = _get_group_icloud_managed_count_recursive(group['id'], icloud_counts)
            group['sort_position'] = get_group_sort_position(group['id'])
    return jsonify({'success': True, 'groups': groups})


@app.route('/api/groups/<int:group_id>', methods=['GET'])
@login_required
def api_get_group(group_id):
    """获取单个分组"""
    group = get_group_by_id(group_id)
    if not group:
        return jsonify({'success': False, 'error': '分组不存在'})
    if is_temp_group_row(group):
        group['account_count'] = get_temp_email_count()
        group['descendant_account_count'] = group['account_count']
        group['icloud_managed_count'] = 0
        group['sort_position'] = None
    else:
        icloud_counts = _get_group_icloud_managed_counts()
        group['account_count'] = get_group_account_count(group_id)
        group['descendant_account_count'] = get_group_account_count(group_id, recursive=True)
        group['icloud_managed_count'] = _get_group_icloud_managed_count_recursive(group_id, icloud_counts)
        group['sort_position'] = get_group_sort_position(group_id)
    return jsonify({'success': True, 'group': group})


@app.route('/api/groups', methods=['POST'])
@login_required
def api_add_group():
    """添加分组"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    name = sanitize_input(str(data.get('name') or '').strip(), max_length=100)
    description = sanitize_input(str(data.get('description') or ''), max_length=500)
    color = normalize_hex_color(data.get('color'), '#1a1a1a')
    if color is None:
        return jsonify({'success': False, 'error': '分组颜色格式无效'}), 400
    proxy_url = str(data.get('proxy_url') or '').strip()
    fallback_proxy_url_1 = str(data.get('fallback_proxy_url_1') or '').strip()
    fallback_proxy_url_2 = str(data.get('fallback_proxy_url_2') or '').strip()
    sort_position_raw = data.get('sort_position')
    parent_id_raw = data.get('parent_id')

    if not name:
        return jsonify({'success': False, 'error': '分组名称不能为空'})

    try:
        sort_position = int(sort_position_raw) if sort_position_raw not in (None, '') else None
        parent_id = normalize_group_parent_id(parent_id_raw)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': '分组参数无效'})

    valid_parent, parent_error, _ = validate_group_parent_for_create(parent_id)
    if not valid_parent:
        return jsonify({'success': False, 'error': parent_error})

    group_id = add_group(name, description, color, proxy_url, fallback_proxy_url_1, fallback_proxy_url_2, sort_position, parent_id)
    if group_id:
        return jsonify({'success': True, 'message': '分组创建成功', 'group_id': group_id})
    else:
        return jsonify({'success': False, 'error': '分组名称已存在'})


@app.route('/api/groups/<int:group_id>', methods=['PUT'])
@login_required
def api_update_group(group_id):
    """更新分组"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    name = sanitize_input(str(data.get('name') or '').strip(), max_length=100)
    description = sanitize_input(str(data.get('description') or ''), max_length=500)
    color = normalize_hex_color(data.get('color'), '#1a1a1a')
    if color is None:
        return jsonify({'success': False, 'error': '分组颜色格式无效'}), 400
    proxy_url = str(data.get('proxy_url') or '').strip()
    fallback_proxy_url_1 = str(data.get('fallback_proxy_url_1') or '').strip()
    fallback_proxy_url_2 = str(data.get('fallback_proxy_url_2') or '').strip()
    sort_position_raw = data.get('sort_position')
    parent_id_provided = 'parent_id' in data
    parent_id_raw = data.get('parent_id') if parent_id_provided else None

    if not name:
        return jsonify({'success': False, 'error': '分组名称不能为空'})

    existing_group = get_group_by_id(group_id)
    if not existing_group:
        return jsonify({'success': False, 'error': '分组不存在'}), 404
    if is_temp_group_row(existing_group) and name != existing_group.get('name'):
        return jsonify({'success': False, 'error': '系统分组不能重命名'})
    if is_default_group_row(existing_group) and name != existing_group.get('name'):
        return jsonify({'success': False, 'error': '默认分组不能重命名'})

    try:
        sort_position = int(sort_position_raw) if sort_position_raw not in (None, '') else None
        parent_id = normalize_group_parent_id(parent_id_raw) if parent_id_provided else None
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': '分组参数无效'})

    if parent_id_provided:
        valid_move, move_error = validate_group_move(group_id, parent_id)
        if not valid_move:
            return jsonify({'success': False, 'error': move_error})
        update_success = update_group(
            group_id, name, description, color, proxy_url,
            fallback_proxy_url_1, fallback_proxy_url_2, sort_position,
            parent_id=parent_id
        )
    else:
        update_success = update_group(group_id, name, description, color, proxy_url, fallback_proxy_url_1, fallback_proxy_url_2, sort_position)

    if update_success:
        return jsonify({'success': True, 'message': '分组更新成功'})
    else:
        return jsonify({'success': False, 'error': '更新失败'})


@app.route('/api/groups/<int:group_id>', methods=['DELETE'])
@login_required
def api_delete_group(group_id):
    """删除分组"""
    if group_id == 1:
        return jsonify({'success': False, 'error': '默认分组不能删除'})

    result = delete_group_tree(group_id)
    if result.get('success'):
        child_count = int(result.get('deleted_child_count') or 0)
        return jsonify({
            'success': True,
            'message': '分组已删除，邮箱已移至默认分组',
            'deleted_child_count': child_count,
        })
    else:
        return jsonify({'success': False, 'error': result.get('error') or '删除失败'})


@app.route('/api/groups/reorder', methods=['PUT'])
@login_required
def api_reorder_groups():
    """重新排序分组"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    group_ids = data.get('group_ids', [])
    parent_id_raw = data.get('parent_id')

    if not isinstance(group_ids, list) or not all(isinstance(group_id, int) for group_id in group_ids):
        return jsonify({'success': False, 'error': '分组排序参数无效'})

    try:
        parent_id = normalize_group_parent_id(parent_id_raw)
    except ValueError:
        return jsonify({'success': False, 'error': '父分组无效'})

    if reorder_groups(group_ids, parent_id):
        return jsonify({'success': True, 'message': '分组排序已更新'})
    else:
        return jsonify({'success': False, 'error': '分组排序失败'})


def append_temp_email_export_sections(lines: List[str], temp_emails: List[Dict[str, Any]]) -> int:
    exported_count = 0
    gptmail_list = [te for te in temp_emails if te.get('provider', 'gptmail') == 'gptmail']
    duckmail_list = [te for te in temp_emails if te.get('provider') == 'duckmail']
    cloudflare_list = [te for te in temp_emails if te.get('provider') == 'cloudflare']

    if gptmail_list:
        lines.append('[gptmail]')
        for te in gptmail_list:
            lines.append(te['email'])
            exported_count += 1

    if duckmail_list:
        lines.append('[duckmail]')
        for te in duckmail_list:
            raw_duck_pw = te.get('duckmail_password', '')
            if raw_duck_pw:
                try:
                    duckmail_password = decrypt_data(raw_duck_pw)
                except RuntimeError:
                    duckmail_password = ''
            else:
                duckmail_password = ''
            lines.append(f"{te['email']}----{duckmail_password}")
            exported_count += 1

    if cloudflare_list:
        grouped: Dict[str, List[Dict[str, Any]]] = {}
        for te in cloudflare_list:
            channel_name = str(te.get('cloudflare_channel_name') or 'default').strip() or 'default'
            grouped.setdefault(channel_name, []).append(te)
        for channel_name in sorted(grouped.keys(), key=str.lower):
            lines.append(f'[cloudflare:{channel_name}]')
            for te in grouped[channel_name]:
                lines.append(te['email'])
                exported_count += 1

    return exported_count


def _extract_export_verify_token_no_query() -> tuple[str, Optional[Any]]:
    """从 POST 请求体或 X-Export-Verify-Token 请求头提取导出验证令牌，显式拒绝 URL 查询串传参。"""
    if request.method == 'GET' and 'verify_token' in request.args:
        return '', (jsonify({
            'success': False,
            'error': '禁止通过 URL 查询参数传递验证令牌，请使用 POST 请求体或 X-Export-Verify-Token 请求头',
            'need_verify': True,
        }), 400)
    header_token = str(request.headers.get('X-Export-Verify-Token') or '').strip()
    if header_token:
        return header_token, None
    if request.method == 'POST':
        raw_data = request.get_json(silent=True)
        if isinstance(raw_data, dict):
            body_token = str(raw_data.get('verify_token') or '').strip()
            if body_token:
                return body_token, None
        form_token = str(request.form.get('verify_token') or '').strip()
        if form_token:
            return form_token, None
    return '', None


def _consume_export_verify_token(verify_token: Any) -> tuple[Optional[Dict[str, Any]], Optional[Any]]:
    """原子校验并消费导出二次验证令牌（校验有效期、客户端 IP 与会话绑定）。"""
    token_str = str(verify_token or '').strip()
    now = time.time()
    client_ip = (request.remote_addr or '').strip() or 'unknown'
    current_sid = str(session.get('_export_verify_session_id') or '').strip()

    with export_verify_tokens_lock:
        expired_keys = [k for k, v in export_verify_tokens.items() if v.get('expires', 0) < now]
        for expired_key in expired_keys:
            export_verify_tokens.pop(expired_key, None)
        token_data = export_verify_tokens.get(token_str) if token_str else None
        if not token_data:
            return None, (jsonify({'success': False, 'error': '需要二次验证', 'need_verify': True}), 401)
        if token_data['expires'] < now:
            export_verify_tokens.pop(token_str, None)
            return None, (jsonify({'success': False, 'error': '验证已过期，请重新验证', 'need_verify': True}), 401)
        expected_ip = token_data.get('ip')
        expected_sid = str(token_data.get('session_id') or '').strip()
        if not _is_same_client_ip(expected_ip, client_ip) or (expected_sid and current_sid != expected_sid):
            return None, (jsonify({
                'success': False,
                'error': '二次验证令牌与当前会话或客户端不匹配，请重新验证',
                'need_verify': True,
            }), 403)
        token_data = export_verify_tokens.pop(token_str, None)

    return token_data, None


@app.route('/api/groups/<int:group_id>/export', methods=['GET', 'POST'])
@login_required
def api_export_group(group_id):
    """导出分组下的所有邮箱账号为 TXT 文件（需要二次验证）"""
    verify_token, extract_error = _extract_export_verify_token_no_query()
    if extract_error:
        return extract_error
    _token_data, verify_error = _consume_export_verify_token(verify_token)
    if verify_error:
        return verify_error

    group = get_group_by_id(group_id)
    if not group:
        return jsonify({'success': False, 'error': '分组不存在'})

    lines = []
    is_temp_group = group['name'] == '临时邮箱'

    if is_temp_group:
        # 临时邮箱分组从 temp_emails 表获取数据
        temp_emails = load_temp_emails(include_secret=True)
        if not temp_emails:
            return jsonify({'success': False, 'error': '该分组下没有临时邮箱'})

        lines.append(group['name'])
        append_temp_email_export_sections(lines, temp_emails)

        log_audit('export', 'group', str(group_id), f"导出临时邮箱分组的 {len(temp_emails)} 个临时邮箱")
    else:
        # 普通分组从 accounts 表获取数据
        accounts = load_accounts(group_id)
        if not accounts:
            return jsonify({'success': False, 'error': '该分组下没有邮箱账号'})

        lines.append(group['name'])
        log_audit('export', 'group', str(group_id), f"导出分组 '{group['name']}' 的 {len(accounts)} 个账号")

        for acc in accounts:
            line = format_account_export_line(acc)
            lines.append(line)

    content = '\n'.join(lines)

    # 生成文件名（使用 URL 编码处理中文）
    filename = f"{group['name']}_accounts_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    encoded_filename = quote(filename)

    # 返回文件下载响应
    return Response(
        content,
        mimetype='text/plain; charset=utf-8',
        headers={
            'Content-Disposition': f"attachment; filename*=UTF-8''{encoded_filename}"
        }
    )

def format_account_export_line(account: Dict[str, Any]) -> str:
    if account.get('account_type') == 'freemail':
        return str(account.get('email') or '').strip()
    if account.get('account_type') == 'imap':
        provider = account.get('provider', 'custom')
        imap_password = account.get('imap_password', '')
        if provider == 'custom':
            return f"{account['email']}----{imap_password}----{account.get('imap_host', '')}----{account.get('imap_port', 993)}"
        return f"{account['email']}----{imap_password}"
    return f"{account['email']}----{account.get('password', '')}----{account.get('client_id', '')}----{account.get('refresh_token', '')}"


def build_group_export_content(group_ids: List[int], *, include_descendants: bool = True) -> Dict[str, Any]:
    """生成与“导出选中分组”一致的导出内容。"""
    all_lines = []
    exported_group_ids = []
    exported_account_ids = set()
    total_count = 0

    for group_id in group_ids:
        group = get_group_by_id(group_id)
        if not group:
            continue

        if group['name'] == '临时邮箱':
            temp_emails = load_temp_emails(include_secret=True)
            if not temp_emails:
                continue

            exported_group_ids.append(group_id)
            all_lines.append(group['name'])
            total_count += append_temp_email_export_sections(all_lines, temp_emails)
            continue

        accounts = [
            account for account in load_accounts(group_id, include_descendants=include_descendants)
            if int(account.get('id') or 0) not in exported_account_ids
        ]
        if not accounts:
            continue

        exported_group_ids.append(group_id)
        all_lines.append(group['name'])
        for acc in accounts:
            exported_account_ids.add(int(acc.get('id') or 0))
            all_lines.append(format_account_export_line(acc))
            total_count += 1

    return {
        'content': '\n'.join(all_lines),
        'lines': all_lines,
        'total_count': total_count,
        'group_ids': exported_group_ids,
    }


def load_accounts_by_ids_for_export(account_ids: List[int]) -> List[Dict[str, Any]]:
    normalized_ids = normalize_account_ids(account_ids)
    if not normalized_ids:
        return []

    db = get_db()
    accounts_by_id = {}
    for chunk_ids in chunk_account_ids(normalized_ids):
        placeholders = ','.join('?' * len(chunk_ids))
        rows = db.execute(f'''
            SELECT a.*, g.name as group_name, g.color as group_color
            FROM accounts a
            LEFT JOIN groups g ON a.group_id = g.id
            WHERE a.id IN ({placeholders})
        ''', chunk_ids).fetchall()
        for account in serialize_account_rows(rows, db):
            accounts_by_id[int(account['id'])] = account

    return [
        accounts_by_id[account_id]
        for account_id in normalized_ids
        if account_id in accounts_by_id
    ]


def build_selected_account_export_content(account_ids: List[int]) -> Dict[str, Any]:
    accounts = load_accounts_by_ids_for_export(account_ids)
    lines = [format_account_export_line(account) for account in accounts]
    return {
        'content': '\n'.join(lines),
        'total_count': len(accounts),
        'account_ids': [int(account['id']) for account in accounts],
    }


def build_all_groups_export_content() -> Dict[str, Any]:
    groups = load_groups()
    return build_group_export_content([group['id'] for group in groups], include_descendants=False)


@app.route('/api/accounts/export', methods=['GET', 'POST'])
@login_required
def api_export_all_accounts():
    """导出所有邮箱账号为 TXT 文件（需要二次验证）"""
    verify_token, extract_error = _extract_export_verify_token_no_query()
    if extract_error:
        return extract_error
    _token_data, verify_error = _consume_export_verify_token(verify_token)
    if verify_error:
        return verify_error


    # 使用 load_accounts 获取所有账号（自动解密）
    accounts = load_accounts()

    if not accounts:
        return jsonify({'success': False, 'error': '没有邮箱账号'})

    # 记录审计日志
    log_audit('export', 'all_accounts', None, f"导出所有账号，共 {len(accounts)} 个")

    # 生成导出内容（格式：email----password----client_id----refresh_token）
    lines = []
    for acc in accounts:
        line = format_account_export_line(acc)
        lines.append(line)

    content = '\n'.join(lines)

    # 生成文件名（使用 URL 编码处理中文）
    filename = f"all_accounts_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    encoded_filename = quote(filename)

    # 返回文件下载响应
    return Response(
        content,
        mimetype='text/plain; charset=utf-8',
        headers={
            'Content-Disposition': f"attachment; filename*=UTF-8''{encoded_filename}"
        }
    )


@app.route('/api/accounts/export-selected', methods=['POST'])
@login_required
def api_export_selected_accounts():
    """导出选中分组或选中账号为 TXT 文件（需要二次验证）"""
    raw_data = request.get_json(silent=True)
    data = raw_data if isinstance(raw_data, dict) else {}
    group_ids = data.get('group_ids', [])
    account_ids = data.get('account_ids', [])
    verify_token = data.get('verify_token') or request.headers.get('X-Export-Verify-Token')

    # 检查二次验证token（加锁原子消费并校验 IP 与会话绑定）
    _token_data, verify_error = _consume_export_verify_token(verify_token)
    if verify_error:
        return verify_error

    if account_ids:
        export_payload = build_selected_account_export_content(account_ids)
        total_count = export_payload['total_count']

        if total_count == 0:
            return jsonify({'success': False, 'error': '选中的账号不存在或没有可导出的邮箱账号'})

        log_audit(
            'export',
            'selected_accounts',
            ','.join(map(str, export_payload['account_ids'])),
            f"导出选中的 {total_count} 个账号"
        )

        filename = f"selected_accounts_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        encoded_filename = quote(filename)

        return Response(
            export_payload['content'],
            mimetype='text/plain; charset=utf-8',
            headers={
                'Content-Disposition': f"attachment; filename*=UTF-8''{encoded_filename}"
            }
        )

    if not group_ids:
        return jsonify({'success': False, 'error': '请选择要导出的分组'})

    export_payload = build_group_export_content(group_ids)
    total_count = export_payload['total_count']

    if total_count == 0:
        return jsonify({'success': False, 'error': '选中的分组下没有邮箱账号'})

    # 记录审计日志
    log_audit('export', 'selected_groups', ','.join(map(str, export_payload['group_ids'])), f"导出选中分组的 {total_count} 个账号")

    content = export_payload['content']

    # 生成文件名
    filename = f"selected_accounts_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    encoded_filename = quote(filename)

    # 返回文件下载响应
    return Response(
        content,
        mimetype='text/plain; charset=utf-8',
        headers={
            'Content-Disposition': f"attachment; filename*=UTF-8''{encoded_filename}"
        }
    )


@app.route('/api/export/verify', methods=['POST'])
@login_required
def api_generate_export_verify_token():
    """生成导出验证token（二次验证）"""
    client_ip = (request.remote_addr or '').strip() or 'unknown'
    allowed, remaining_time = check_rate_limit(client_ip)
    if not allowed:
        return jsonify({
            'success': False,
            'error': f'验证失败次数过多，请在 {remaining_time} 秒后重试',
        }), 429

    raw_data = request.get_json(silent=True)
    if raw_data is not None and not isinstance(raw_data, dict):
        return jsonify({'success': False, 'error': '请求体必须是 JSON 对象'}), 400
    data = raw_data or {}
    password = data.get('password', '')

    # 验证密码
    db = get_db()
    cursor = db.execute("SELECT value FROM settings WHERE key = 'login_password'")
    result = cursor.fetchone()

    if not result:
        return jsonify({'success': False, 'error': '系统配置错误'})

    if not verify_login_password(password):
        record_login_failure(client_ip)
        return jsonify({'success': False, 'error': '密码错误'})

    reset_login_attempts(client_ip)

    # 生成一次性验证token（绑定客户端 IP 与当前会话标识）
    verify_token = secrets.token_urlsafe(32)
    session_bind_id = str(session.get('_export_verify_session_id') or '').strip()
    if not session_bind_id:
        session_bind_id = secrets.token_hex(16)
        session['_export_verify_session_id'] = session_bind_id
        session.modified = True

    # 存储到内存字典（设置5分钟过期）
    current_time = time.time()
    with export_verify_tokens_lock:
        export_verify_tokens[verify_token] = {
            'ip': client_ip,
            'session_id': session_bind_id,
            'expires': current_time + 300  # 5分钟有效期
        }
        expired_tokens = [k for k, v in export_verify_tokens.items() if v['expires'] < current_time]
        for token in expired_tokens:
            export_verify_tokens.pop(token, None)

    return jsonify({'success': True, 'verify_token': verify_token})


# ==================== 邮箱账号 API ====================

def get_account_list_request_args() -> Dict[str, Any]:
    limit_arg = request.args.get('limit')
    limit, offset = normalize_account_pagination(limit_arg, request.args.get('offset', 0))
    sort_by, sort_order = normalize_account_sort(
        request.args.get('sort_by', 'created_at'),
        request.args.get('sort_order', 'desc')
    )
    include_untagged = str(request.args.get('include_untagged', '')).strip().lower() in {'1', 'true', 'yes'}
    return {
        'limit': limit,
        'offset': offset,
        'sort_by': sort_by,
        'sort_order': sort_order,
        'tag_ids': normalize_tag_filter_values(request.args.get('tag_ids', '')),
        'exclude_tag_ids': normalize_tag_filter_values(
            ','.join(request.args.getlist('exclude_tag_ids'))
        ),
        'include_untagged': include_untagged,
    }


def build_account_list_response(accounts: List[Dict[str, Any]], total: int,
                                limit: Optional[int], offset: int) -> Dict[str, Any]:
    loaded_count = len(accounts)
    effective_limit = limit if limit is not None else loaded_count
    return {
        'success': True,
        'accounts': accounts,
        'total': total,
        'limit': effective_limit,
        'offset': offset,
        'has_more': offset + loaded_count < total,
    }


@app.route('/api/accounts', methods=['GET'])
@login_required
def api_get_accounts():
    """获取所有账号"""
    group_id = request.args.get('group_id', type=int)
    list_args = get_account_list_request_args()
    accounts = load_accounts(
        group_id,
        limit=list_args['limit'],
        offset=list_args['offset'],
        sort_by=list_args['sort_by'],
        sort_order=list_args['sort_order'],
        tag_ids=list_args['tag_ids'],
        include_untagged=list_args['include_untagged'],
        exclude_tag_ids=list_args['exclude_tag_ids'],
    )

    # 返回时隐藏敏感信息
    safe_accounts = []
    for acc in accounts:
        safe_accounts.append(serialize_account_summary(acc, {}))
    total = count_accounts(
        group_id,
        tag_ids=list_args['tag_ids'],
        include_untagged=list_args['include_untagged'],
        exclude_tag_ids=list_args['exclude_tag_ids'],
    )
    return jsonify(build_account_list_response(
        safe_accounts,
        total,
        list_args['limit'],
        list_args['offset'],
    ))


@app.route('/api/accounts/reorder', methods=['POST'])
@login_required
def api_reorder_accounts():
    """Persist a manual move independently of the existing account sort modes."""
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify({'success': False, 'error': '排序参数无效'}), 400
    account_id, target_id = data.get('account_id'), data.get('target_id')
    position = data.get('position')
    if (type(account_id) is not int or type(target_id) is not int
            or not 0 < account_id <= 9223372036854775807
            or not 0 < target_id <= 9223372036854775807
            or account_id == target_id or position not in ('before', 'after')):
        return jsonify({'success': False, 'error': '排序参数无效'}), 400
    try:
        changes = reorder_account(account_id, target_id, position)
        return jsonify({'success': True, 'manual_order': changes})
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except sqlite3.Error:
        app.logger.exception('保存邮箱手动排序失败')
        return jsonify({'success': False, 'error': '保存排序失败，请稍后重试'}), 500


@app.route('/api/external/accounts', methods=['GET'])
@csrf_exempt
@api_key_required
def api_external_get_accounts():
    """对外 API：通过 API Key 获取邮箱账号列表（受对外 API 分组与后缀范围约束）"""
    policy = get_external_api_scope_policy()
    group_id = request.args.get('group_id', type=int)
    raw_include_icloud = request.args.get('include_icloud_managed')
    if raw_include_icloud is None or str(raw_include_icloud).strip() == '':
        # 默认包含已绑定且可用的 iCloud 隐私子邮箱，确保 icloud 分组下全部隐私地址可直接被外部 API 识别
        include_icloud_managed = True
    else:
        include_icloud_managed = str(raw_include_icloud).strip().lower() not in ('0', 'false', 'no', 'off')
    raw_suffix_filter = str(request.args.get('suffix', '') or '').strip()
    try:
        query_suffixes = parse_external_api_allowed_suffixes(raw_suffix_filter, strict=True) if raw_suffix_filter else []
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    query_suffix_policy = {'allowed_suffixes': query_suffixes} if query_suffixes else None

    if group_id is not None and not is_group_allowed_for_external_api(group_id, policy):
        return jsonify({
            'success': False,
            'error': f'分组 {group_id} 未授权给对外 API 调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403

    accounts = load_accounts(group_id, include_descendants=False)

    safe_accounts = []
    seen_emails = set()
    for acc in accounts:
        if not is_group_allowed_for_external_api(acc.get('group_id'), policy):
            continue
        email_val = str(acc.get('email') or '').strip()
        if not is_email_suffix_allowed_for_external_api(email_val, policy):
            continue
        if query_suffix_policy and not is_email_suffix_allowed_for_external_api(email_val, query_suffix_policy):
            continue
        summary = serialize_account_summary(
            acc,
            {},
            include_client_meta=False,
            include_imap_meta=False
        )
        if policy.get('allowed_suffixes') and isinstance(summary.get('aliases'), list):
            filtered_aliases = [
                alias for alias in summary['aliases']
                if is_email_suffix_allowed_for_external_api(str(alias or ''), policy)
            ]
            summary['aliases'] = filtered_aliases
            summary['alias_count'] = len(filtered_aliases)
        seen_emails.add(email_val.lower())
        safe_accounts.append(summary)

    if include_icloud_managed:
        store = icloud_store()
        for item in store.list_managed_mailboxes(group_id=group_id):
            if not item.get('usable'):
                continue
            if not is_group_allowed_for_external_api(item.get('mailbox_group_id'), policy):
                continue
            addr = str(item.get('address') or '').strip()
            if not addr or addr.lower() in seen_emails:
                continue
            if not is_email_suffix_allowed_for_external_api(addr, policy):
                continue
            if query_suffix_policy and not is_email_suffix_allowed_for_external_api(addr, query_suffix_policy):
                continue
            seen_emails.add(addr.lower())
            safe_accounts.append({
                'id': item.get('mailbox_account_id'),
                'icloud_alias_id': item.get('id'),
                'email': addr,
                'group_id': item.get('mailbox_group_id'),
                'group_name': item.get('mailbox_group_name') or '',
                'group_color': item.get('mailbox_group_color') or '#6366f1',
                'remark': item.get('note') or '',
                'label': item.get('label') or '',
                'forward_to': item.get('forward_to') or '',
                'status': 'active',
                'account_type': 'icloud_hme',
                'provider': 'icloud',
                'is_icloud_managed': True,
            })

    return jsonify({
        'success': True,
        'total': len(safe_accounts),
        'accounts': safe_accounts,
    })


@app.route('/api/external/accounts', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_import_accounts():
    """对外 API：批量导入正式邮箱账号（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400

    raw_accounts = data.get('accounts')
    if isinstance(raw_accounts, str):
        lines = raw_accounts.split('\n')
    elif isinstance(raw_accounts, list):
        lines = raw_accounts
    else:
        return jsonify({'success': False, 'error': '请求体需包含 accounts 字段（多行字符串或字符串数组）'}), 400
    lines = [str(line or '').strip('\r\n') for line in lines if str(line or '').strip()]
    if not lines:
        return jsonify({'success': False, 'error': 'accounts 不能为空'}), 400

    account_format = str(data.get('account_format') or 'client_id_refresh_token').strip()
    if account_format not in ('client_id_refresh_token', 'refresh_token_client_id'):
        return jsonify({'success': False, 'error': 'account_format 无效，支持 client_id_refresh_token 或 refresh_token_client_id'}), 400

    raw_group_id = data.get('group_id', 1)
    if isinstance(raw_group_id, bool):
        return jsonify({'success': False, 'error': 'group_id 无效'}), 400
    try:
        group_id = int(raw_group_id or 1)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'group_id 无效'}), 400
    group = get_group_by_id(group_id)
    if not group:
        return jsonify({'success': False, 'error': f'分组 {group_id} 不存在'}), 404
    if is_temp_group_row(group):
        return jsonify({'success': False, 'error': '不能导入正式账号到临时邮箱系统分组'}), 400

    policy = get_external_api_scope_policy()
    if not is_group_allowed_for_external_api(group_id, policy):
        return jsonify({
            'success': False,
            'error': f'分组 {group_id} 未授权给对外 API 调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403

    imap_host = (data.get('imap_host', '') or '').strip()
    if imap_host and is_disallowed_ssrf_host(imap_host):
        return jsonify({'success': False, 'error': 'IMAP 服务器地址不允许为本地或内网地址'}), 400
    try:
        imap_port = int(data.get('imap_port', 993) or 993)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'IMAP 端口无效'}), 400
    if imap_port < 1 or imap_port > 65535:
        return jsonify({'success': False, 'error': 'IMAP 端口无效'}), 400

    provider = str(data.get('provider', 'outlook') or 'outlook').strip()
    remark = sanitize_input(str(data.get('remark', '') or '').strip(), max_length=500)
    tag_ids = normalize_tag_ids_input(data.get('tag_ids', []))

    parsed_accounts = []
    invalid_count = 0
    blocked_count = 0
    for line in lines:
        parsed = parse_account_import(line, account_format, provider, imap_host, imap_port)
        if parsed:
            if not is_email_suffix_allowed_for_external_api(parsed.get('email', ''), policy):
                blocked_count += 1
            else:
                parsed_accounts.append(parsed)
        else:
            invalid_count += 1

    if blocked_count > 0 and not parsed_accounts:
        return jsonify({
            'success': False,
            'error': '待导入邮箱的后缀均未在对外 API 允许调用的后缀白名单中',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
            'added_count': 0,
            'skipped_count': 0,
            'invalid_count': invalid_count,
            'blocked_count': blocked_count,
            'tagged_count': 0,
        }), 403

    result = add_accounts_bulk(
        parsed_accounts,
        group_id,
        remark=remark,
        tag_ids=tag_ids,
    )
    added_count = result.get('added_count', 0)
    skipped_count = result.get('skipped_count', 0)
    tagged_count = result.get('tagged_count', 0)

    log_audit(
        'import',
        'accounts',
        str(group_id),
        f"对外 API 导入账号：新增 {added_count}，跳过重复 {skipped_count}，"
        f"格式无效 {invalid_count}，分组 {group_id}"
    )

    if added_count > 0:
        resp_body = {
            'success': True,
            'message': f'成功导入 {added_count} 个账号',
            'added_count': added_count,
            'skipped_count': skipped_count,
            'invalid_count': invalid_count,
            'tagged_count': tagged_count,
        }
        if blocked_count > 0:
            resp_body['blocked_count'] = blocked_count
        return jsonify(resp_body)
    err_body = {
        'success': False,
        'error': '没有新账号被导入（可能格式错误或已存在）',
        'added_count': added_count,
        'skipped_count': skipped_count,
        'invalid_count': invalid_count,
        'tagged_count': tagged_count,
    }
    if blocked_count > 0:
        err_body['blocked_count'] = blocked_count
    return jsonify(err_body), 400


@app.route('/api/external/accounts/email/<email_addr>', methods=['DELETE'])
@csrf_exempt
@api_key_write_required
def api_external_delete_account_by_email(email_addr):
    """对外 API：按主邮箱删除正式账号（需读写权限；传入别名拒绝误删主账号）"""
    email_addr = str(email_addr or '').strip()
    if not email_addr:
        return jsonify({'success': False, 'error': '邮箱地址不能为空'}), 400

    account = get_primary_account_by_email(email_addr)
    if not account:
        if is_alias_or_managed_address(email_addr):
            return jsonify({
                'success': False,
                'error': f'地址 {email_addr} 为别名地址，禁止通过别名删除主邮箱账号',
            }), 409
        return jsonify({'success': False, 'error': f'邮箱账号 {email_addr} 不存在'}), 404

    stored_email = account.get('email', email_addr)
    allowed, deny_reason = check_external_api_account_access(account, email_addr=stored_email)
    if not allowed:
        return jsonify({
            'success': False,
            'error': deny_reason,
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403
    if not delete_account_by_email(stored_email):
        return jsonify({'success': False, 'error': '删除失败'}), 500

    log_audit('delete', 'account', stored_email, f"对外 API 按邮箱删除账号 '{stored_email}'")
    return jsonify({
        'success': True,
        'message': f'已删除账号 {stored_email}',
        'deleted_email': stored_email,
    })


@app.route('/api/external/accounts/batch-update-group', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_batch_update_account_group():
    """对外 API：批量修改账号分组（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400

    account_ids = normalize_account_ids(data.get('account_ids', []))
    if not account_ids:
        return jsonify({'success': False, 'error': '缺少 account_ids 或全部无效'}), 400

    group_id = data.get('group_id')
    try:
        group_id = int(group_id)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'group_id 无效'}), 400

    group = get_group_by_id(group_id)
    if not group:
        return jsonify({'success': False, 'error': f'分组 {group_id} 不存在'}), 404
    if group.get('is_system'):
        return jsonify({'success': False, 'error': '不能移动到系统分组'}), 400

    policy = get_external_api_scope_policy()
    if not is_group_allowed_for_external_api(group_id, policy):
        return jsonify({
            'success': False,
            'error': f'目标分组 {group_id} 未授权给对外 API 调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403

    db = get_db()
    try:
        matched_rows = []
        for chunk_ids in chunk_account_ids(account_ids, 500):
            placeholders = ','.join('?' * len(chunk_ids))
            matched_rows.extend(
                db.execute(
                    f'SELECT id, email, group_id FROM accounts WHERE id IN ({placeholders})',
                    chunk_ids,
                ).fetchall()
            )
        updated_count = len(matched_rows)
        if not updated_count:
            return jsonify({'success': False, 'error': '没有匹配的账号'}), 400
        for row in matched_rows:
            allowed, deny_reason = check_external_api_account_access(dict(row), email_addr=row['email'], policy=policy)
            if not allowed:
                return jsonify({
                    'success': False,
                    'error': deny_reason,
                    'code': 'EXTERNAL_API_SCOPE_DENIED',
                }), 403
        for chunk_ids in chunk_account_ids(account_ids, 500):
            placeholders = ','.join('?' * len(chunk_ids))
            db.execute(
                f'''
                UPDATE accounts SET group_id = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id IN ({placeholders})
                ''',
                [group_id] + chunk_ids,
            )
        db.commit()
    except Exception as e:
        db.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500

    log_audit(
        'update',
        'accounts',
        str(group_id),
        f"对外 API 批量移动 {updated_count} 个账号到分组「{group['name']}」",
    )
    return jsonify({
        'success': True,
        'message': f'已将 {updated_count} 个账号移动到「{group["name"]}」分组',
        'updated_count': updated_count,
    })


# ==================== 对外项目 API ====================


def check_external_api_project_access(
    project: Optional[Dict[str, Any]],
    policy: Optional[Dict[str, Any]] = None,
    *,
    require_full_ownership: bool = True,
    db=None,
) -> tuple[bool, str]:
    """统一校验对外 API 对指定项目的分组访问权限。"""
    effective = policy if policy is not None else get_external_api_scope_policy()
    if not effective.get('restrict_groups'):
        return True, ''
    if not project:
        return False, '项目不存在'

    allowed_set = effective.get('allowed_group_id_set') or set()
    if not allowed_set:
        return False, '对外 API 已开启分组限制，但尚未勾选任何允许调用的分组'

    scope_mode = str(project.get('scope_mode') or 'all').strip().lower()
    proj_gids = [int(g) for g in (project.get('group_ids') or [])]
    database = db or get_db()

    if require_full_ownership:
        if scope_mode != 'groups' or not proj_gids:
            return False, '该项目面向全部分组，未授权给当前受限对外 API 调用'
        if any(gid not in allowed_set for gid in proj_gids):
            return False, '该项目包含未授权给对外 API 调用的分组'
        if project.get('id') is not None:
            pa_group_rows = database.execute(
                '''
                SELECT DISTINCT COALESCE(a.group_id, pa.source_group_id) AS gid
                FROM project_accounts pa
                LEFT JOIN accounts a ON a.id = pa.account_id
                WHERE pa.project_id = ?
                  AND COALESCE(a.group_id, pa.source_group_id) IS NOT NULL
                ''',
                (int(project['id']),),
            ).fetchall()
            for row in pa_group_rows:
                gid = int(row['gid'])
                if gid not in allowed_set:
                    return False, '该项目已纳入未授权分组的邮箱账号，拒绝越权操作'
        return True, ''

    # 只读项目池筛选与领取：允许全部分组共享项目或与允许分组存在交集的项目
    if scope_mode == 'all':
        return True, ''
    if not proj_gids:
        return False, '该项目分组范围未授权给对外 API 调用'
    expanded = set(expand_group_ids_with_descendants(proj_gids, database))
    if not (expanded & allowed_set):
        return False, '该项目所属分组未授权给对外 API 调用'
    return True, ''


def _sanitize_external_project_payload(
    project: Dict[str, Any],
    policy: Optional[Dict[str, Any]] = None,
    *,
    db=None,
) -> Dict[str, Any]:
    """按当前对外 API 分组与后缀策略重算项目统计并脱敏未授权分组 ID。"""
    effective = policy if policy is not None else get_external_api_scope_policy()
    if not effective.get('restrict_groups') and not effective.get('allowed_suffixes'):
        return dict(project)

    sanitized = dict(project)
    allowed_set = effective.get('allowed_group_id_set') or set()
    if effective.get('restrict_groups'):
        if sanitized.get('scope_mode') == 'groups':
            sanitized['group_ids'] = [
                int(gid) for gid in (sanitized.get('group_ids') or []) if int(gid) in allowed_set
            ]
        else:
            sanitized['group_ids'] = list(effective.get('allowed_group_ids') or [])

    if sanitized.get('id') is not None:
        database = db or get_db()
        rows = database.execute(
            '''
            SELECT pa.status, pa.normalized_email, pa.source_group_id, a.email, a.group_id
            FROM project_accounts pa
            LEFT JOIN accounts a ON a.id = pa.account_id
            WHERE pa.project_id = ?
            ''',
            (int(sanitized['id']),),
        ).fetchall()
        counts = {
            'total_count': 0,
            'to_claim_count': 0,
            'claiming_count': 0,
            'done_count': 0,
            'failed_count': 0,
            'removed_count': 0,
            'deleted_count': 0,
        }
        status_field_map = {
            'toClaim': 'to_claim_count',
            'claiming': 'claiming_count',
            'done': 'done_count',
            'failed': 'failed_count',
            'removed': 'removed_count',
            'deleted': 'deleted_count',
        }
        for row in rows:
            eff_gid = row['group_id'] if row['group_id'] is not None else row['source_group_id']
            eff_email = str(row['normalized_email'] or row['email'] or '').strip()
            if not is_group_allowed_for_external_api(eff_gid, effective):
                continue
            if not is_email_suffix_allowed_for_external_api(eff_email, effective):
                continue
            counts['total_count'] += 1
            field_name = status_field_map.get(str(row['status'] or ''))
            if field_name:
                counts[field_name] += 1
        sanitized.update(counts)
    return sanitized


@app.route('/api/external/projects', methods=['GET'])
@csrf_exempt
@api_key_required
def api_external_get_projects():
    """对外 API：获取项目列表（受对外 API 分组与后缀范围约束）"""
    policy = get_external_api_scope_policy()
    projects = load_projects()
    if policy.get('restrict_groups') or policy.get('allowed_suffixes'):
        visible_projects = []
        for proj in projects:
            allowed, _reason = check_external_api_project_access(proj, policy, require_full_ownership=True)
            if allowed:
                visible_projects.append(_sanitize_external_project_payload(proj, policy))
        projects = visible_projects
    return jsonify({
        'success': True,
        'total': len(projects),
        'data': {'projects': projects},
    })


@app.route('/api/external/projects/<project_key>', methods=['GET'])
@csrf_exempt
@api_key_required
def api_external_get_project(project_key):
    """对外 API：获取项目详情（受对外 API 分组与后缀范围约束）"""
    policy = get_external_api_scope_policy()
    project = get_project_by_key(project_key)
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    allowed, deny_reason = check_external_api_project_access(project, policy, require_full_ownership=True)
    if not allowed:
        return jsonify({
            'success': False,
            'error': deny_reason,
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403
    project = _sanitize_external_project_payload(project, policy)
    return jsonify({'success': True, 'data': {'project': project}})


@app.route('/api/external/projects/<project_key>/accounts', methods=['GET'])
@csrf_exempt
@api_key_required
def api_external_get_project_accounts(project_key):
    """对外 API：查询项目邮箱池（支持 status/group_id/provider/keyword 过滤，受对外 API 分组与后缀范围约束）"""
    policy = get_external_api_scope_policy()
    status = request.args.get('status', '').strip()
    group_id = request.args.get('group_id', type=int)
    provider = request.args.get('provider', '').strip()
    keyword = request.args.get('keyword', '').strip()
    if group_id is not None and not is_group_allowed_for_external_api(group_id, policy):
        return jsonify({
            'success': False,
            'error': f'分组 {group_id} 未授权给对外 API 调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403
    result = load_project_accounts(project_key, status=status, group_id=group_id, provider=provider, keyword=keyword)
    if not result:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    allowed, deny_reason = check_external_api_project_access(
        result.get('project'),
        policy,
        require_full_ownership=False,
    )
    if not allowed:
        return jsonify({
            'success': False,
            'error': deny_reason,
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403
    if policy.get('restrict_groups') or policy.get('allowed_suffixes'):
        filtered_accounts = [
            item for item in result.get('accounts', [])
            if is_group_allowed_for_external_api(item.get('group_id'), policy)
            and is_email_suffix_allowed_for_external_api(
                str(item.get('email') or item.get('normalized_email') or ''),
                policy,
            )
        ]
        sanitized_project = _sanitize_external_project_payload(result.get('project') or {}, policy)
        result = dict(result, project=sanitized_project, accounts=filtered_accounts)
    return jsonify({
        'success': True,
        'total': len(result['accounts']),
        'data': result,
    })


def _external_int_account_id(data):
    """校验并转换请求体中的 account_id，返回 (account_id 或 None, 错误响应或 None)"""
    account_id = data.get('account_id')
    if account_id in (None, ''):
        return None, (jsonify({'success': False, 'error': '缺少 account_id'}), 400)
    if isinstance(account_id, bool):
        return None, (jsonify({'success': False, 'error': 'account_id 无效'}), 400)
    try:
        parsed_id = int(account_id)
    except (TypeError, ValueError):
        return None, (jsonify({'success': False, 'error': 'account_id 无效'}), 400)
    if parsed_id <= 0:
        return None, (jsonify({'success': False, 'error': 'account_id 无效'}), 400)
    return parsed_id, None


def _parse_project_account_locator(data):
    """解析项目池操作定位参数：(account_id, project_account_id, email, error_response)"""
    raw_account_id = data.get('account_id')
    raw_pa_id = data.get('project_account_id')
    email = str(data.get('email') or '').strip()

    account_id = None
    if raw_account_id not in (None, ''):
        if isinstance(raw_account_id, bool):
            return None, None, '', (jsonify({'success': False, 'error': 'account_id 无效'}), 400)
        try:
            account_id = int(raw_account_id)
        except (TypeError, ValueError):
            return None, None, '', (jsonify({'success': False, 'error': 'account_id 无效'}), 400)
        if account_id <= 0:
            return None, None, '', (jsonify({'success': False, 'error': 'account_id 无效'}), 400)

    project_account_id = None
    if raw_pa_id not in (None, ''):
        if isinstance(raw_pa_id, bool):
            return None, None, '', (jsonify({'success': False, 'error': 'project_account_id 无效'}), 400)
        try:
            project_account_id = int(raw_pa_id)
        except (TypeError, ValueError):
            return None, None, '', (jsonify({'success': False, 'error': 'project_account_id 无效'}), 400)
        if project_account_id <= 0:
            return None, None, '', (jsonify({'success': False, 'error': 'project_account_id 无效'}), 400)

    if account_id is None and project_account_id is None and not email:
        return None, None, '', (jsonify({'success': False, 'error': '缺少 account_id'}), 400)
    return account_id, project_account_id, email, None


@app.route('/api/external/projects/start', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_start_project():
    """对外 API：启动/同步项目（需读写权限；受对外 API 分组范围约束）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    project_key = data.get('project_key', '')
    name = data['name'] if 'name' in data else None
    description = data['description'] if 'description' in data else None
    group_ids_provided = 'group_ids' in data
    group_ids = data.get('group_ids', []) if group_ids_provided else None
    use_alias_email_provided = 'use_alias_email' in data
    use_alias_email = data.get('use_alias_email') if use_alias_email_provided else None

    policy = get_external_api_scope_policy()
    allowed_scope_group_set = None
    if policy.get('restrict_groups'):
        allowed_gids = policy.get('allowed_group_ids') or []
        allowed_set = policy.get('allowed_group_id_set') or set()
        if not allowed_gids:
            return jsonify({
                'success': False,
                'error': '对外 API 已开启分组限制，但尚未勾选任何允许调用的分组',
                'code': 'EXTERNAL_API_SCOPE_DENIED',
            }), 403
        existing_project = get_project_by_key(project_key)
        if existing_project:
            proj_allowed, proj_deny_reason = check_external_api_project_access(
                existing_project,
                policy,
                require_full_ownership=True,
            )
            if not proj_allowed:
                return jsonify({
                    'success': False,
                    'error': proj_deny_reason,
                    'code': 'EXTERNAL_API_SCOPE_DENIED',
                }), 403
        normalized_req_gids = normalize_project_group_ids(group_ids) if group_ids_provided else []
        if normalized_req_gids:
            disallowed = [gid for gid in normalized_req_gids if gid not in allowed_set]
            if disallowed:
                return jsonify({
                    'success': False,
                    'error': f'请求的分组 {disallowed} 未授权给对外 API 调用',
                    'code': 'EXTERNAL_API_SCOPE_DENIED',
                }), 403
            group_ids = normalized_req_gids
        else:
            group_ids = list(allowed_gids)
            group_ids_provided = True
        allowed_scope_group_set = set(allowed_set)

    try:
        project = start_project(
            project_key,
            name=name,
            description=description,
            group_ids=group_ids,
            group_ids_provided=group_ids_provided,
            use_alias_email=use_alias_email,
            use_alias_email_provided=use_alias_email_provided,
            allowed_group_ids=allowed_scope_group_set,
        )
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except Exception as exc:
        return jsonify({'success': False, 'error': str(exc)}), 500

    if policy.get('restrict_groups') or policy.get('allowed_suffixes'):
        project = _sanitize_external_project_payload(project, policy)

    log_audit(
        'start',
        'project',
        project.get('project_key'),
        f"对外 API 启动/同步项目：created={bool(project.get('created'))}，"
        f"新增 {int(project.get('added_count', 0))}，移除 {int(project.get('deleted_count', 0))}，"
        f"总数 {int(project.get('total_count', 0))}",
    )
    return jsonify({'success': True, 'message': '项目已启动', 'data': project})


@app.route('/api/external/projects/<project_key>/claim-random', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_claim_project_account(project_key):
    """对外 API：随机领取一个项目邮箱（需读写权限；受对外 API 分组与后缀范围约束）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    lease_seconds = data.get('lease_seconds', 600)

    if not get_project_by_key(project_key):
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    policy = get_external_api_scope_policy()
    try:
        account = claim_project_account(
            project_key,
            caller_id,
            task_id,
            lease_seconds,
            allowed_group_ids=policy.get('allowed_group_id_set'),
            allowed_suffixes=policy.get('allowed_suffixes') or None,
        )
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except Exception as exc:
        return jsonify({'success': False, 'error': str(exc)}), 500

    if not account:
        return jsonify({'success': False, 'error': '没有可领取的项目邮箱'}), 200
    log_audit(
        'claim',
        'project',
        project_key,
        f"对外 API 领取项目邮箱 '{account.get('email', '')}'（caller_id={caller_id}，task_id={task_id}）",
    )
    return jsonify({'success': True, 'data': account})


@app.route('/api/external/projects/<project_key>/complete-success', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_complete_project_success(project_key):
    """对外 API：标记项目邮箱注册成功（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if complete_project_account_success(project_key, account_id, claim_token, caller_id, task_id, detail):
        log_audit(
            'complete',
            'project',
            project_key,
            f"对外 API 标记项目账号成功：account_id={account_id}（caller_id={caller_id}）",
        )
        return jsonify({'success': True, 'message': '项目账号已标记成功'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/external/projects/<project_key>/complete-failed', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_complete_project_failed(project_key):
    """对外 API：标记项目邮箱注册失败（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if complete_project_account_failed(project_key, account_id, claim_token, caller_id, task_id, detail):
        log_audit(
            'complete',
            'project',
            project_key,
            f"对外 API 标记项目账号失败：account_id={account_id}（caller_id={caller_id}）",
        )
        return jsonify({'success': True, 'message': '项目账号已标记失败'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/external/projects/<project_key>/release', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_release_project_account(project_key):
    """对外 API：释放项目邮箱回待领取池（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if release_project_account(project_key, account_id, claim_token, caller_id, task_id, detail):
        log_audit(
            'release',
            'project',
            project_key,
            f"对外 API 释放项目账号：account_id={account_id}（caller_id={caller_id}）",
        )
        return jsonify({'success': True, 'message': '项目账号已释放'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


def _check_external_project_locator_scope(project_key, account_id, project_account_id, email):
    """校验对外项目单账号操作是否处于允许调用的分组与后缀范围内。"""
    policy = get_external_api_scope_policy()
    if not policy.get('restrict_groups') and not policy.get('allowed_suffixes'):
        return None
    db = get_db()
    project = get_project_by_key(project_key, db=db)
    if not project:
        return None
    row = None
    if project_account_id is not None:
        row = db.execute(
            '''
            SELECT pa.normalized_email, pa.source_group_id, a.email, a.group_id
            FROM project_accounts pa
            LEFT JOIN accounts a ON a.id = pa.account_id
            WHERE pa.project_id = ? AND pa.id = ?
            LIMIT 1
            ''',
            (project['id'], project_account_id),
        ).fetchone()
    elif email:
        row = db.execute(
            '''
            SELECT pa.normalized_email, pa.source_group_id, a.email, a.group_id
            FROM project_accounts pa
            LEFT JOIN accounts a ON a.id = pa.account_id
            WHERE pa.project_id = ? AND LOWER(pa.normalized_email) = LOWER(?)
            LIMIT 1
            ''',
            (project['id'], email),
        ).fetchone()
    elif account_id is not None:
        row = db.execute(
            '''
            SELECT pa.normalized_email, pa.source_group_id, a.email, a.group_id
            FROM project_accounts pa
            LEFT JOIN accounts a ON a.id = pa.account_id
            WHERE pa.project_id = ? AND pa.account_id = ?
            LIMIT 1
            ''',
            (project['id'], account_id),
        ).fetchone()
    if not row:
        return None
    effective_group_id = row['group_id'] if row['group_id'] is not None else row['source_group_id']
    effective_email = str(row['normalized_email'] or row['email'] or '').strip()
    allowed, deny_reason = check_external_api_account_access(
        {'group_id': effective_group_id, 'email': effective_email},
        email_addr=effective_email,
        policy=policy,
    )
    if not allowed:
        return jsonify({'success': False, 'error': deny_reason, 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403
    return None


@app.route('/api/external/projects/<project_key>/reset-failed', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_reset_project_failed(project_key):
    """对外 API：重置失败邮箱为可领取（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response
    policy = get_external_api_scope_policy()

    try:
        updated = reset_project_account_failed(
            project_key,
            account_id,
            detail,
            project_account_id=project_account_id,
            email=email,
            scope_policy=policy,
        )
    except PermissionError as exc:
        return jsonify({'success': False, 'error': str(exc), 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403

    if updated:
        log_audit(
            'reset',
            'project',
            project_key,
            f"对外 API 重置失败邮箱：account_id={account_id}, project_account_id={project_account_id}",
        )
        return jsonify({'success': True, 'message': '失败邮箱已重置为可领取'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/external/projects/<project_key>/remove-account', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_remove_project_account(project_key):
    """对外 API：从项目移除邮箱（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response
    policy = get_external_api_scope_policy()

    try:
        removed = remove_project_account(
            project_key,
            account_id,
            detail,
            project_account_id=project_account_id,
            email=email,
            scope_policy=policy,
        )
    except PermissionError as exc:
        return jsonify({'success': False, 'error': str(exc), 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403

    if removed:
        log_audit(
            'remove',
            'project',
            project_key,
            f"对外 API 移除项目邮箱：account_id={account_id}, project_account_id={project_account_id}",
        )
        return jsonify({'success': True, 'message': '项目邮箱已移除'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配或正在领取中'}), 400


@app.route('/api/external/projects/<project_key>/restore-account', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_restore_project_account(project_key):
    """对外 API：恢复被移除的项目邮箱（需读写权限）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)

    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response
    policy = get_external_api_scope_policy()

    try:
        restored = restore_project_account(
            project_key,
            account_id,
            detail,
            project_account_id=project_account_id,
            email=email,
            scope_policy=policy,
        )
    except PermissionError as exc:
        return jsonify({'success': False, 'error': str(exc), 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403

    if restored:
        log_audit(
            'restore',
            'project',
            project_key,
            f"对外 API 恢复项目邮箱：account_id={account_id}, project_account_id={project_account_id}",
        )
        return jsonify({'success': True, 'message': '项目邮箱已恢复'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/external/projects/<project_key>/archive', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_archive_project(project_key):
    """对外 API：停用项目（需读写权限；受对外 API 分组范围约束）"""
    policy = get_external_api_scope_policy()
    existing = get_project_by_key(project_key)
    if not existing:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    allowed, deny_reason = check_external_api_project_access(existing, policy, require_full_ownership=True)
    if not allowed:
        return jsonify({'success': False, 'error': deny_reason, 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403
    try:
        project = set_project_status(project_key, 'archived')
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    project = _sanitize_external_project_payload(project, policy)
    log_audit('archive', 'project', project_key, '对外 API 停用项目（archived）')
    return jsonify({'success': True, 'message': '项目已停用', 'data': {'project': project}})


@app.route('/api/external/projects/<project_key>/restore', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_restore_project(project_key):
    """对外 API：恢复停用的项目（需读写权限；受对外 API 分组范围约束）"""
    policy = get_external_api_scope_policy()
    existing = get_project_by_key(project_key)
    if not existing:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    allowed, deny_reason = check_external_api_project_access(existing, policy, require_full_ownership=True)
    if not allowed:
        return jsonify({'success': False, 'error': deny_reason, 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403
    try:
        project = set_project_status(project_key, 'active')
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    project = _sanitize_external_project_payload(project, policy)
    log_audit('restore', 'project', project_key, '对外 API 恢复项目（active）')
    return jsonify({'success': True, 'message': '项目已恢复', 'data': {'project': project}})


@app.route('/api/external/projects/<project_key>', methods=['DELETE'])
@csrf_exempt
@api_key_write_required
def api_external_delete_project(project_key):
    """对外 API：删除项目及其邮箱池关联（需读写权限；受对外 API 分组范围约束）"""
    policy = get_external_api_scope_policy()
    existing = get_project_by_key(project_key)
    if not existing:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    allowed, deny_reason = check_external_api_project_access(existing, policy, require_full_ownership=True)
    if not allowed:
        return jsonify({'success': False, 'error': deny_reason, 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403
    try:
        summary = delete_project(project_key)
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not summary:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    log_audit(
        'delete',
        'project',
        project_key,
        f"对外 API 删除项目：移除 {int(summary.get('total_count', 0))} 个邮箱池关联",
    )
    return jsonify({
        'success': True,
        'message': f"已删除项目 {project_key}",
        'deleted_project': summary,
    })


# ==================== 项目 API ====================

@app.route('/api/projects', methods=['GET'])
@login_required
def api_get_projects():
    return jsonify({'success': True, 'data': {'projects': load_projects()}})


@app.route('/api/projects/<project_key>', methods=['GET'])
@login_required
def api_get_project(project_key):
    project = get_project_by_key(project_key)
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    return jsonify({'success': True, 'data': {'project': project}})


@app.route('/api/projects/start', methods=['POST'])
@login_required
def api_start_project():
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    project_key = data.get('project_key', '')
    name = data['name'] if 'name' in data else None
    description = data['description'] if 'description' in data else None
    group_ids_provided = 'group_ids' in data
    group_ids = data.get('group_ids', []) if group_ids_provided else None
    use_alias_email_provided = 'use_alias_email' in data
    use_alias_email = data.get('use_alias_email') if use_alias_email_provided else None

    try:
        project = start_project(
            project_key,
            name=name,
            description=description,
            group_ids=group_ids,
            group_ids_provided=group_ids_provided,
            use_alias_email=use_alias_email,
            use_alias_email_provided=use_alias_email_provided,
        )
        log_audit(
            'start',
            'project',
            project.get('project_key'),
            json.dumps(
                {
                    'created': bool(project.get('created')),
                    'added_count': int(project.get('added_count', 0)),
                    'deleted_count': int(project.get('deleted_count', 0)),
                    'use_alias_email': bool(project.get('use_alias_email', False)),
                },
                ensure_ascii=False,
            ),
        )
        return jsonify({'success': True, 'message': '项目已启动', 'data': project})
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except Exception as exc:
        return jsonify({'success': False, 'error': str(exc)}), 500


@app.route('/api/projects/<project_key>/accounts', methods=['GET'])
@login_required
def api_get_project_accounts(project_key):
    status = request.args.get('status', '').strip()
    group_id = request.args.get('group_id', type=int)
    provider = request.args.get('provider', '').strip()
    keyword = request.args.get('keyword', '').strip()
    result = load_project_accounts(project_key, status=status, group_id=group_id, provider=provider, keyword=keyword)
    if not result:
        return jsonify({'success': False, 'error': '项目不存在'}), 404
    return jsonify({'success': True, 'data': result})


@app.route('/api/projects/<project_key>/claim-random', methods=['POST'])
@login_required
def api_claim_project_account(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    lease_seconds = data.get('lease_seconds', 600)
    try:
        account = claim_project_account(project_key, caller_id, task_id, lease_seconds)
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    except Exception as exc:
        return jsonify({'success': False, 'error': str(exc)}), 500

    if not account:
        return jsonify({'success': False, 'error': '没有可领取的项目邮箱'}), 200
    return jsonify({'success': True, 'data': account})


@app.route('/api/projects/<project_key>/complete-success', methods=['POST'])
@login_required
def api_complete_project_success(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if complete_project_account_success(project_key, account_id, claim_token, caller_id, task_id, detail):
        return jsonify({'success': True, 'message': '项目账号已标记成功'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/projects/<project_key>/complete-failed', methods=['POST'])
@login_required
def api_complete_project_failed(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if complete_project_account_failed(project_key, account_id, claim_token, caller_id, task_id, detail):
        return jsonify({'success': True, 'message': '项目账号已标记失败'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/projects/<project_key>/release', methods=['POST'])
@login_required
def api_release_project_account(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    claim_token = str(data.get('claim_token') or '').strip()
    caller_id = str(data.get('caller_id') or '').strip()
    task_id = str(data.get('task_id') or '').strip()
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, error_response = _external_int_account_id(data)
    if not claim_token:
        return jsonify({'success': False, 'error': '缺少 account_id 或 claim_token'}), 400
    if error_response:
        return error_response

    if release_project_account(project_key, account_id, claim_token, caller_id, task_id, detail):
        return jsonify({'success': True, 'message': '项目账号已释放'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/projects/<project_key>/reset-failed', methods=['POST'])
@login_required
def api_reset_project_failed(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response

    if reset_project_account_failed(
        project_key,
        account_id,
        detail,
        project_account_id=project_account_id,
        email=email,
    ):
        return jsonify({'success': True, 'message': '失败邮箱已重置为可领取'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/projects/<project_key>/remove-account', methods=['POST'])
@login_required
def api_remove_project_account(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response

    if remove_project_account(
        project_key,
        account_id,
        detail,
        project_account_id=project_account_id,
        email=email,
    ):
        return jsonify({'success': True, 'message': '项目邮箱已移除'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配或正在领取中'}), 400


@app.route('/api/projects/<project_key>/restore-account', methods=['POST'])
@login_required
def api_restore_project_account(project_key):
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    detail = sanitize_input(str(data.get('detail') or ''), max_length=500)
    account_id, project_account_id, email, error_response = _parse_project_account_locator(data)
    if error_response:
        return error_response

    if restore_project_account(
        project_key,
        account_id,
        detail,
        project_account_id=project_account_id,
        email=email,
    ):
        return jsonify({'success': True, 'message': '项目邮箱已恢复'})
    return jsonify({'success': False, 'error': '项目账号状态不匹配'}), 400


@app.route('/api/projects/<project_key>/archive', methods=['POST'])
@login_required
def api_archive_project(project_key):
    """停用项目（archived），停用后无法领取邮箱"""
    try:
        project = set_project_status(project_key, 'archived')
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    log_audit('archive', 'project', project_key, 'Web 端停用项目（archived）')
    return jsonify({'success': True, 'message': '项目已停用', 'data': {'project': project}})


@app.route('/api/projects/<project_key>/restore', methods=['POST'])
@login_required
def api_restore_project(project_key):
    """恢复停用的项目（active）"""
    try:
        project = set_project_status(project_key, 'active')
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not project:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    log_audit('restore', 'project', project_key, 'Web 端恢复项目（active）')
    return jsonify({'success': True, 'message': '项目已恢复', 'data': {'project': project}})


@app.route('/api/projects/<project_key>', methods=['DELETE'])
@login_required
def api_delete_project(project_key):
    """删除项目及其邮箱池关联（不影响账号本身）"""
    try:
        summary = delete_project(project_key)
    except ValueError as exc:
        return jsonify({'success': False, 'error': str(exc)}), 400
    if not summary:
        return jsonify({'success': False, 'error': '项目不存在'}), 404

    log_audit(
        'delete',
        'project',
        project_key,
        f"Web 端删除项目：移除 {int(summary.get('total_count', 0))} 个邮箱池关联",
    )
    return jsonify({
        'success': True,
        'message': f'已删除项目 {project_key}',
        'deleted_project': summary,
    })


# ==================== 标签 API ====================

@app.route('/api/tags', methods=['GET'])
@login_required
def api_get_tags():
    """获取所有标签"""
    return jsonify({'success': True, 'tags': get_tags()})


@app.route('/api/tags', methods=['POST'])
@login_required
def api_add_tag():
    """添加标签"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    name = sanitize_input(str(data.get('name') or '').strip(), max_length=50)
    color = normalize_hex_color(data.get('color'), '#1a1a1a')
    if color is None:
        return jsonify({'success': False, 'error': '标签颜色格式无效'}), 400

    if not name:
        return jsonify({'success': False, 'error': '标签名称不能为空'})

    tag_id = add_tag(name, color)
    if tag_id:
        return jsonify({'success': True, 'tag': {'id': tag_id, 'name': name, 'color': color}})
    else:
        return jsonify({'success': False, 'error': '标签名称已存在'})


@app.route('/api/tags/<int:tag_id>', methods=['DELETE'])
@login_required
def api_delete_tag(tag_id):
    """删除标签"""
    if delete_tag(tag_id):
        return jsonify({'success': True, 'message': '标签已删除'})
    else:
        return jsonify({'success': False, 'error': '删除失败'})


@app.route('/api/accounts/tags', methods=['POST'])
@login_required
def api_batch_manage_tags():
    """批量管理账号标签"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    raw_account_ids = data.get('account_ids')
    raw_tag_id = data.get('tag_id')
    action = str(data.get('action') or '').strip().lower()

    if not isinstance(raw_account_ids, list) or not raw_account_ids:
        return jsonify({'success': False, 'error': 'account_ids 必须为非空数组'}), 400
    if action not in ('add', 'remove'):
        return jsonify({'success': False, 'error': 'action 仅支持 add 或 remove'}), 400
    if isinstance(raw_tag_id, bool):
        return jsonify({'success': False, 'error': 'tag_id 无效'}), 400
    try:
        tag_id = int(raw_tag_id)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'tag_id 无效'}), 400
    if tag_id <= 0:
        return jsonify({'success': False, 'error': 'tag_id 无效'}), 400

    account_ids = []
    for item in raw_account_ids:
        if isinstance(item, bool):
            return jsonify({'success': False, 'error': 'account_ids 包含无效账号 ID'}), 400
        try:
            acc_id = int(item)
        except (TypeError, ValueError):
            return jsonify({'success': False, 'error': 'account_ids 包含无效账号 ID'}), 400
        if acc_id <= 0:
            return jsonify({'success': False, 'error': 'account_ids 包含无效账号 ID'}), 400
        account_ids.append(acc_id)

    count = 0
    for acc_id in account_ids:
        if action == 'add':
            if add_account_tag(acc_id, tag_id):
                count += 1
        elif action == 'remove':
            if remove_account_tag(acc_id, tag_id):
                count += 1

    return jsonify({'success': True, 'message': f'成功处理 {count} 个账号'})


@app.route('/api/accounts/batch-update-group', methods=['POST'])
@login_required
def api_batch_update_account_group():
    """批量更新账号分组"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    account_ids = data.get('account_ids', [])
    group_id = data.get('group_id')

    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要修改的账号'})

    if not group_id:
        return jsonify({'success': False, 'error': '请选择目标分组'})

    # 验证分组存在
    group = get_group_by_id(group_id)
    if not group:
        return jsonify({'success': False, 'error': '目标分组不存在'})

    # 检查是否是临时邮箱分组（系统保留分组）
    if group.get('is_system'):
        return jsonify({'success': False, 'error': '不能移动到系统分组'})

    # 批量更新
    db = get_db()
    try:
        normalized_ids = normalize_account_ids(account_ids)
        if not normalized_ids:
            return jsonify({'success': False, 'error': '请选择要移动的账号'})
        for chunk_ids in chunk_account_ids(normalized_ids, 500):
            placeholders = ','.join('?' * len(chunk_ids))
            db.execute(f'''
                UPDATE accounts SET group_id = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id IN ({placeholders})
            ''', [group_id] + chunk_ids)
        db.commit()
        return jsonify({
            'success': True,
            'message': f'已将 {len(normalized_ids)} 个账号移动到「{group["name"]}」分组'
        })
    except Exception as e:
        db.rollback()
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/accounts/batch-update-status', methods=['POST'])
@login_required
def api_batch_update_account_status():
    """批量启用或停用账号。"""
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    result = update_accounts_status_by_ids(data.get('account_ids'), data.get('status'))
    if not result.get('success'):
        return jsonify(result), 400

    action_label = '启用' if data['status'] == 'active' else '停用'
    message = f"已{action_label} {result['updated_count']} 个账号"
    if result['unchanged_count']:
        message += f"，{result['unchanged_count']} 个账号已处于该状态"
    if result['missing_ids']:
        message += f"，忽略 {len(result['missing_ids'])} 个不存在的账号"
    return jsonify({**result, 'message': message})


@app.route('/api/accounts/batch-update-forwarding', methods=['POST'])
@login_required
def api_batch_update_account_forwarding():
    """批量更新账号转发状态"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    account_ids = data.get('account_ids', [])

    if 'forward_enabled' not in data:
        return jsonify({'success': False, 'error': '缺少转发状态参数'})

    raw_forward_enabled = data.get('forward_enabled')
    if isinstance(raw_forward_enabled, str):
        forward_enabled = raw_forward_enabled.strip().lower() in {'1', 'true', 'yes', 'on'}
    else:
        forward_enabled = bool(raw_forward_enabled)

    result = update_accounts_forwarding_by_ids(account_ids, forward_enabled)
    if not result.get('success'):
        return jsonify(result)

    action_label = '开启' if forward_enabled else '关闭'
    updated_count = result.get('updated_count', 0)
    unchanged_count = result.get('unchanged_count', 0)

    if updated_count and unchanged_count:
        message = f'已为 {updated_count} 个账号{action_label}转发，{unchanged_count} 个账号已处于该状态'
    elif updated_count:
        message = f'已为 {updated_count} 个账号{action_label}转发'
    elif unchanged_count:
        message = f'所选 {unchanged_count} 个账号已处于{action_label}转发状态'
    else:
        message = '没有可更新的账号'

    return jsonify({
        'success': True,
        'message': message,
        'updated_count': updated_count,
        'updated_accounts': result.get('updated_accounts', []),
        'unchanged_count': unchanged_count,
        'missing_ids': result.get('missing_ids', []),
    })


@app.route('/api/accounts/batch-update-proxy', methods=['POST'])
@login_required
def api_batch_update_account_proxy():
    """批量更新账号级代理配置"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    result = update_accounts_proxy_by_ids(
        data.get('account_ids', []),
        str(data.get('proxy_url', '') or '').strip(),
        str(data.get('fallback_proxy_url_1', '') or '').strip(),
        str(data.get('fallback_proxy_url_2', '') or '').strip(),
    )
    if not result.get('success'):
        return jsonify(result)

    updated_count = result.get('updated_count', 0)
    unchanged_count = result.get('unchanged_count', 0)
    is_clearing = not any((
        str(data.get('proxy_url', '') or '').strip(),
        str(data.get('fallback_proxy_url_1', '') or '').strip(),
        str(data.get('fallback_proxy_url_2', '') or '').strip(),
    ))

    if updated_count:
        action_label = '清空账号代理，改为继承分组代理' if is_clearing else '设置账号代理'
        message = f'已为 {updated_count} 个账号{action_label}'
        if unchanged_count:
            message += f'，{unchanged_count} 个账号无需更新'
    elif unchanged_count:
        message = f'所选 {unchanged_count} 个账号代理配置无需更新'
    else:
        message = '没有可更新的账号'

    return jsonify({
        'success': True,
        'message': message,
        'updated_count': updated_count,
        'updated_accounts': result.get('updated_accounts', []),
        'unchanged_count': unchanged_count,
        'missing_ids': result.get('missing_ids', []),
    })



@app.route('/api/accounts/search', methods=['GET'])
@login_required
def api_search_accounts():
    """搜索账号"""
    query = request.args.get('q', '').strip()
    group_id = request.args.get('group_id', type=int)
    list_args = get_account_list_request_args()

    if not query:
        return jsonify(build_account_list_response([], 0, list_args['limit'], list_args['offset']))

    if len(normalize_account_search_terms(query)) > ACCOUNT_SEARCH_MAX_TERMS:
        return jsonify({'success': False, 'error': f'搜索关键词最多支持 {ACCOUNT_SEARCH_MAX_TERMS} 个'}), 400

    accounts = search_account_records(
        query,
        group_id=group_id,
        limit=list_args['limit'],
        offset=list_args['offset'],
        sort_by=list_args['sort_by'],
        sort_order=list_args['sort_order'],
        tag_ids=list_args['tag_ids'],
        include_untagged=list_args['include_untagged'],
        exclude_tag_ids=list_args['exclude_tag_ids'],
    )
    safe_accounts = []
    for acc in accounts:
        safe_accounts.append(serialize_account_summary(acc, {}))

    total = count_accounts(
        group_id,
        query=query,
        tag_ids=list_args['tag_ids'],
        include_untagged=list_args['include_untagged'],
        exclude_tag_ids=list_args['exclude_tag_ids'],
    )
    return jsonify(build_account_list_response(
        safe_accounts,
        total,
        list_args['limit'],
        list_args['offset'],
    ))


@app.route('/api/accounts/<int:account_id>', methods=['GET'])
@login_required
def api_get_account(account_id):
    """获取单个账号详情"""
    account = get_account_by_id(account_id)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    log_audit(
        'view_account_detail',
        'account',
        str(account_id),
        f"查看账号 '{account.get('email', '')}' 详情（含密码字段）"
    )
    return jsonify({
        'success': True,
        'account': {
            'id': account['id'],
            'email': account['email'],
            'has_password': bool(account.get('password')),
            'password': account.get('password', '') or '',
            'client_id': account['client_id'],
            'refresh_token': account['refresh_token'],
            'account_type': account.get('account_type', 'outlook'),
            'provider': account.get('provider', 'outlook'),
            'authorization_type': get_account_authorization_type(account),
            'graph_token_scope': account.get('graph_token_scope', '') or '',
            'imap_host': account.get('imap_host', ''),
            'imap_port': account.get('imap_port', 993),
            'has_imap_password': bool(account.get('imap_password')),
            'imap_password': account.get('imap_password', '') or '',
            'aliases': account.get('aliases', []),
            'managed_aliases': [row[0] for row in get_db().execute(
                'SELECT alias_email FROM account_aliases WHERE account_id=? AND icloud_alias_id IS NOT NULL', (account_id,))],
            'alias_count': account.get('alias_count', 0),
            'matched_alias': account.get('matched_alias', ''),
            'forward_enabled': bool(account.get('forward_enabled')),
            'forward_last_checked_at': account.get('forward_last_checked_at', ''),
            'proxy_url': account.get('proxy_url', '') or '',
            'fallback_proxy_url_1': account.get('fallback_proxy_url_1', '') or '',
            'fallback_proxy_url_2': account.get('fallback_proxy_url_2', '') or '',
            'proxy_override_enabled': account_has_proxy_override(account),
            'group_id': account.get('group_id'),
            'group_name': account.get('group_name', '默认分组'),
            'sort_order': normalize_account_sort_order(account.get('sort_order', 0)),
            'remark': account.get('remark', ''),
            'status': account.get('status', 'active'),
            'created_at': account.get('created_at', ''),
            'updated_at': account.get('updated_at', ''),
            'tags': get_account_tags(account['id'])
        }
    })


def parse_alias_payload(raw_aliases: Any) -> List[str]:
    if isinstance(raw_aliases, str):
        values = raw_aliases.replace(',', '\n').splitlines()
    elif isinstance(raw_aliases, (list, tuple, set)):
        values = list(raw_aliases)
    else:
        values = []
    return [str(value or '').strip() for value in values if str(value or '').strip()]


@app.route('/api/accounts/<int:account_id>/aliases', methods=['GET'])
@login_required
def api_get_account_aliases_endpoint(account_id):
    account = get_account_by_id(account_id)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'}), 404
    return jsonify({
        'success': True,
        'account_id': account_id,
        'email': account.get('email', ''),
        'aliases': account.get('aliases', []),
    })


@app.route('/api/accounts/<int:account_id>/aliases', methods=['PUT'])
@login_required
def api_replace_account_aliases_endpoint(account_id):
    account = get_account_by_id(account_id)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'}), 404

    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    aliases = parse_alias_payload(data.get('aliases', []))
    db = get_db()
    success, cleaned_aliases, errors = replace_account_aliases(account_id, account.get('email', ''), aliases, db)
    if not success:
        db.rollback()
        return jsonify({'success': False, 'error': '；'.join(errors), 'errors': errors}), 400

    db.commit()
    return jsonify({
        'success': True,
        'message': f'已保存 {len(cleaned_aliases)} 个别名',
        'aliases': cleaned_aliases,
    })


@app.route('/api/accounts', methods=['POST'])
@login_required
def api_add_account():
    """添加账号"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    account_str = data.get('account_string', '')
    raw_group_id = data.get('group_id', 1)
    if isinstance(raw_group_id, bool):
        return jsonify({'success': False, 'error': '目标分组无效'}), 400
    try:
        group_id = int(raw_group_id or 1)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': '目标分组无效'}), 400
    target_group = get_group_by_id(group_id)
    if not target_group:
        return jsonify({'success': False, 'error': '目标分组不存在'}), 404
    if is_temp_group_row(target_group):
        return jsonify({'success': False, 'error': '不能添加正式账号到系统临时邮箱分组'}), 400

    account_format = data.get('account_format', 'client_id_refresh_token')
    provider = data.get('provider', 'outlook')
    forward_enabled = bool(data.get('forward_enabled', False))
    sort_order = parse_account_sort_order_input(data.get('sort_order')) if 'sort_order' in data else None
    remark = sanitize_input(str(data.get('remark', '') or '').strip(), max_length=500)
    raw_status = data.get('status', 'active')
    if raw_status not in ('active', 'inactive'):
        return jsonify({'success': False, 'error': '账号状态仅支持 active 或 inactive'}), 400
    status = normalize_account_status(raw_status)
    tag_ids = normalize_tag_ids_input(data.get('tag_ids', []))
    proxy_url = str(data.get('proxy_url', '') or '').strip()
    fallback_proxy_url_1 = str(data.get('fallback_proxy_url_1', '') or '').strip()
    fallback_proxy_url_2 = str(data.get('fallback_proxy_url_2', '') or '').strip()
    imap_host = (data.get('imap_host', '') or '').strip()
    try:
        imap_port = int(data.get('imap_port', 993) or 993)
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'IMAP 端口无效'})
    if imap_port < 1 or imap_port > 65535:
        return jsonify({'success': False, 'error': 'IMAP 端口无效'})

    graph_token_scope = normalize_graph_token_scope(data.get('graph_token_scope', ''))

    if not account_str:
        return jsonify({'success': False, 'error': '请输入账号信息'})
    
    # 支持批量导入（多行）
    lines = str(account_str).splitlines()
    parsed_accounts = []
    invalid_count = 0
    
    for line in lines:
        if not line.strip():
            continue
        
        parsed = parse_account_import(line, account_format, provider, imap_host, imap_port)
        if parsed:
            parsed_accounts.append(parsed)
        else:
            invalid_count += 1

    result = add_accounts_bulk(
        parsed_accounts,
        group_id,
        forward_enabled,
        sort_order,
        remark,
        status,
        tag_ids,
        proxy_url,
        fallback_proxy_url_1,
        fallback_proxy_url_2,
        graph_token_scope,
    )
    added = result.get('added_count', 0)
    skipped_count = result.get('skipped_count', 0)
    tagged_count = result.get('tagged_count', 0)
    
    if added > 0:
        message = f'成功添加 {added} 个账号'
        detail_parts = []
        if skipped_count:
            detail_parts.append(f'跳过重复 {skipped_count} 个')
        if invalid_count:
            detail_parts.append(f'格式无效 {invalid_count} 行')
        if detail_parts:
            message += '，' + '，'.join(detail_parts)
        return jsonify({
            'success': True,
            'message': message,
            'added_count': added,
            'skipped_count': skipped_count,
            'invalid_count': invalid_count,
            'tagged_count': tagged_count,
        })
    else:
        return jsonify({
            'success': False,
            'error': '没有新账号被添加（可能格式错误或已存在）',
            'skipped_count': skipped_count,
            'invalid_count': invalid_count,
        })


@app.route('/api/accounts/<int:account_id>', methods=['PUT'])
@login_required
def api_update_account(account_id):
    """更新账号（由 08 分段中的统一实现 api_update_account_v2 处理）"""
    return api_update_account_v2(account_id)


def api_update_account_status(account_id: int, status: str):
    """只更新账号状态"""
    if status not in ('active', 'inactive'):
        return jsonify({'success': False, 'error': '账号状态仅支持 active 或 inactive'}), 400
    db = get_db()
    try:
        cursor = db.execute('''
            UPDATE accounts
            SET status = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        ''', (status, account_id))
        if int(cursor.rowcount or 0) == 0:
            db.rollback()
            return jsonify({'success': False, 'error': '账号不存在'}), 404
        db.commit()
        return jsonify({'success': True, 'message': '状态更新成功'})
    except Exception:
        db.rollback()
        return jsonify({'success': False, 'error': '更新失败'})


@app.route('/api/accounts/<int:account_id>', methods=['DELETE'])
@login_required
def api_delete_account(account_id):
    """删除账号"""
    if delete_account_by_id(account_id):
        return jsonify({'success': True})
    else:
        return jsonify({'success': False, 'error': '账号不存在或删除失败'}), 404


@app.route('/api/accounts/email/<email_addr>', methods=['DELETE'])
@login_required
def api_delete_account_by_email(email_addr):
    """根据主邮箱地址删除账号（拒绝别名误删主号）"""
    email_addr = str(email_addr or '').strip()
    if not email_addr:
        return jsonify({'success': False, 'error': '邮箱地址不能为空'}), 400
    if not get_primary_account_by_email(email_addr):
        if is_alias_or_managed_address(email_addr):
            return jsonify({'success': False, 'error': '不能通过别名删除主邮箱账号'}), 409
        return jsonify({'success': False, 'error': '邮箱账号不存在'}), 404
    if delete_account_by_email(email_addr):
        return jsonify({'success': True})
    else:
        return jsonify({'success': False, 'error': '删除失败'}), 500


@app.route('/api/accounts/batch-delete', methods=['POST'])
@login_required
def api_batch_delete_accounts():
    """批量删除账号"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    result = delete_accounts_by_ids(data.get('account_ids') or [])
    if not result.get('success'):
        return jsonify({'success': False, 'error': result.get('error', '删除失败')})

    deleted_count = result.get('deleted_count', 0)
    missing_ids = result.get('missing_ids', [])
    message = f'已删除 {deleted_count} 个账号'
    if missing_ids:
        message += f'，忽略 {len(missing_ids)} 个不存在的账号'

    return jsonify({
        'success': True,
        'message': message,
        'deleted_count': deleted_count,
        'deleted_accounts': result.get('deleted_accounts', []),
        'missing_ids': missing_ids,
    })


# ==================== 账号刷新 API ====================
