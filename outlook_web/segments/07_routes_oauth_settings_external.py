from __future__ import annotations

import os
import sqlite3
import threading
import time

from typing import TYPE_CHECKING, Any, Dict, List, Optional

if TYPE_CHECKING:
    # These segmented files are executed into the shared `web_outlook_app`
    # globals at runtime. Importing from the assembled module keeps IDE
    # inspections from flagging the shared names as unresolved.
    from web_outlook_app import *  # noqa: F403


# ==================== OAuth Token API ====================

def extract_oauth_authorization_code(redirected_url: str) -> tuple[bool, str, str]:
    """从 OAuth 回调 URL 提取授权码。"""
    import urllib.parse

    normalized_url = str(redirected_url or '').strip()
    if not normalized_url:
        return False, '', '请提供授权后的完整 URL'

    try:
        parsed_url = urllib.parse.urlparse(normalized_url)
        query_params = urllib.parse.parse_qs(parsed_url.query)
        auth_code = str(query_params['code'][0] or '').strip()
    except (KeyError, IndexError):
        return False, '', '无法从 URL 中提取授权码，请检查 URL 是否正确'

    if not auth_code:
        return False, '', '无法从 URL 中提取授权码，请检查 URL 是否正确'
    return True, auth_code, ''


def exchange_oauth_code_for_tokens(redirected_url: str, *,
                                  proxy_url: Optional[str] = None,
                                  fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """使用授权后的回调 URL 换取 Microsoft OAuth token。"""
    import urllib.parse

    success, auth_code, error_message = extract_oauth_authorization_code(redirected_url)
    if not success:
        return {'success': False, 'error': error_message}

    try:
        parsed_redirect = urllib.parse.urlparse(str(redirected_url or '').strip())
        query_params = urllib.parse.parse_qs(parsed_redirect.query)
        incoming_state = str((query_params.get('state') or [''])[0] or '').strip()
    except Exception:
        incoming_state = ''
    expected_state = str(session.get('oauth_manual_state') or '').strip()
    if expected_state:
        if not incoming_state or not secrets.compare_digest(incoming_state, expected_state):
            return {'success': False, 'error': 'OAuth state 校验失败，请重新生成授权链接后再试'}
    elif incoming_state:
        return {'success': False, 'error': 'OAuth state 已过期或无效，请重新生成授权链接后再试'}

    token_url = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
    token_data = {
        "client_id": OAUTH_CLIENT_ID,
        "code": auth_code,
        "redirect_uri": OAUTH_REDIRECT_URI,
        "grant_type": "authorization_code",
        "scope": " ".join(OAUTH_SCOPES)
    }

    has_proxy = bool(str(proxy_url or '').strip()) or any(str(item or '').strip() for item in (fallback_proxy_urls or []))
    try:
        if has_proxy:
            response = post_with_proxy_fallback(
                token_url,
                data=token_data,
                timeout=30,
                proxy_url=proxy_url,
                fallback_proxy_urls=fallback_proxy_urls,
            )
        else:
            response = requests.post(token_url, data=token_data, timeout=30)
    except Exception as e:
        return {'success': False, 'error': f'请求失败: {sanitize_error_details(str(e))}'}

    if response.status_code != 200:
        try:
            error_data = response.json() if response.headers.get('content-type', '').startswith('application/json') else {}
        except Exception:
            error_data = {}
        error_msg = error_data.get('error_description', response.text)
        return {'success': False, 'error': f'获取令牌失败: {sanitize_error_details(error_msg)}'}

    try:
        tokens = response.json()
    except Exception:
        return {'success': False, 'error': '获取令牌失败: 响应不是有效 JSON'}
    refresh_token = str(tokens.get('refresh_token') or '').strip()
    if not refresh_token:
        return {'success': False, 'error': '未能获取 Refresh Token'}
    session.pop('oauth_manual_state', None)

    return {
        'success': True,
        'refresh_token': refresh_token,
        'client_id': OAUTH_CLIENT_ID,
        'refresh_token_expires_in': tokens.get('refresh_token_expires_in'),
        'token_type': tokens.get('token_type'),
        'expires_in': tokens.get('expires_in'),
        'scope': tokens.get('scope')
    }


def update_account_authorization_for_reauth(account_id: int, client_id: str, refresh_token: str,
                                            db_conn=None, refresh_token_expires_in: Any = None) -> bool:
    """只更新已有 Outlook 账号的授权字段，并清理旧刷新失败状态与旧渠道缓存。"""
    token_value = str(refresh_token or '').strip()
    client_id_value = str(client_id or '').strip()
    if not token_value or not client_id_value:
        return False

    db = db_conn or get_db()
    should_commit = db_conn is None
    try:
        now = datetime.now(OUTLOOK_REFRESH_TIMEZONE)
        expiry = build_refresh_token_expiry(
            refresh_token_expires_in=refresh_token_expires_in,
            default_lifetime_days=get_refresh_token_default_lifetime_days(db),
            now=now,
        )
        register_graph_token_scope_preference(client_id_value, token_value, '')
        db.execute(
            '''
            UPDATE accounts
            SET client_id = ?,
                refresh_token = ?,
                authorization_type = 'graph',
                graph_token_scope = '',
                refresh_token_updated_at = ?,
                refresh_token_expires_at = ?,
                last_refresh_status = 'never',
                last_refresh_error = NULL,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            ''',
            (
                client_id_value,
                encrypt_data(token_value),
                format_refresh_token_datetime(now),
                expiry,
                account_id,
            )
        )
        if should_commit:
            db.commit()
        return True
    except Exception as e:
        if should_commit:
            try:
                db.rollback()
            except Exception:
                pass
        print(f"更新账号重新授权信息失败: {sanitize_error_details(str(e))}")
        return False


@app.route('/api/oauth/auth-url', methods=['GET'])
@login_required
def api_get_oauth_auth_url():
    """生成 OAuth 授权 URL"""
    import urllib.parse

    oauth_state = secrets.token_urlsafe(16)
    session['oauth_manual_state'] = oauth_state
    base_auth_url = "https://login.microsoftonline.com/common/oauth2/v2.0/authorize"
    params = {
        "client_id": OAUTH_CLIENT_ID,
        "response_type": "code",
        "redirect_uri": OAUTH_REDIRECT_URI,
        "response_mode": "query",
        "scope": " ".join(OAUTH_SCOPES),
        "state": oauth_state,
    }
    auth_url = f"{base_auth_url}?{urllib.parse.urlencode(params)}"

    return jsonify({
        'success': True,
        'auth_url': auth_url,
        'client_id': OAUTH_CLIENT_ID,
        'redirect_uri': OAUTH_REDIRECT_URI,
        'state': oauth_state,
    })


@app.route('/api/oauth/exchange-token', methods=['POST'])
@login_required
def api_exchange_oauth_token():
    """使用授权码换取 Refresh Token"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    token_result = exchange_oauth_code_for_tokens(data.get('redirected_url', ''))
    return jsonify(token_result)


@app.route('/api/accounts/<int:account_id>/reauthorize', methods=['POST'])
@login_required
def api_reauthorize_account(account_id):
    """为已有 Outlook 账号重新授权，并立即执行一次刷新验证。"""
    db = get_db()
    account = db.execute(
        '''
        SELECT id, email, client_id, refresh_token, group_id, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE id = ?
        ''',
        (account_id,)
    ).fetchone()

    if not account:
        return jsonify({
            'success': False,
            'error': build_error_payload(
                "ACCOUNT_NOT_FOUND",
                "账号不存在",
                "NotFoundError",
                404,
                f"account_id={account_id}"
            )
        }), 404

    acc_type_norm = (account['account_type'] or 'outlook').strip().lower()
    if acc_type_norm in ('imap', 'freemail'):
        return jsonify({
            'success': False,
            'error': build_error_payload(
                "ACCOUNT_REAUTH_UNSUPPORTED",
                "Freemail 域名邮箱不支持重新授权" if acc_type_norm == 'freemail' else "IMAP 账号不支持重新授权",
                "UnsupportedAccountTypeError",
                400,
                f"account_id={account_id}"
            )
        }), 400

    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    proxy_config = get_account_resolved_proxy_config(dict(account), db=db)
    reauth_proxy = str(proxy_config.get('proxy_url') or '').strip()
    reauth_fallbacks = [
        item for item in (
            str(proxy_config.get('fallback_proxy_url_1') or '').strip(),
            str(proxy_config.get('fallback_proxy_url_2') or '').strip(),
        )
        if item
    ]
    if reauth_proxy or reauth_fallbacks:
        token_result = exchange_oauth_code_for_tokens(
            data.get('redirected_url', ''),
            proxy_url=reauth_proxy,
            fallback_proxy_urls=reauth_fallbacks,
        )
    else:
        token_result = exchange_oauth_code_for_tokens(data.get('redirected_url', ''))
    if not token_result.get('success'):
        return jsonify({
            'success': False,
            'error': build_error_payload(
                "OAUTH_EXCHANGE_FAILED",
                "重新授权失败",
                "OAuthExchangeError",
                400,
                token_result.get('error') or '未知错误'
            )
        }), 400

    if not update_account_authorization_for_reauth(
        account_id,
        token_result.get('client_id', ''),
        token_result.get('refresh_token', ''),
        db,
        refresh_token_expires_in=token_result.get('refresh_token_expires_in'),
    ):
        db.rollback()
        return jsonify({
            'success': False,
            'error': build_error_payload(
                "ACCOUNT_REAUTH_SAVE_FAILED",
                "保存重新授权信息失败",
                "DatabaseError",
                500,
                f"account_id={account_id}"
            )
        }), 500

    db.commit()

    refreshed_account = db.execute(
        '''
        SELECT id, email, client_id, refresh_token, group_id, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE id = ?
        ''',
        (account_id,)
    ).fetchone()
    validation_result = refresh_outlook_account_token(refreshed_account, 'reauthorize', db_conn=db)
    db.commit()

    if validation_result.get('success'):
        return jsonify({
            'success': True,
            'message': '重新授权成功，Token 刷新验证通过',
            'authorization_updated': True,
            'validation': {
                'success': True,
                'status': 'success',
                'message': validation_result.get('message') or 'Token 刷新成功',
                'authorization_type': validation_result.get('authorization_type') or '',
            }
        })

    return jsonify({
        'success': True,
        'message': '重新授权已保存，但自动刷新验证失败',
        'authorization_updated': True,
        'validation': {
            'success': False,
            'status': 'failed',
            'error': validation_result.get('error_payload'),
            'error_message': validation_result.get('error_message') or '未知错误'
        }
    })


# ==================== 设置 API ====================

WEBDAV_BACKUP_SETTING_KEYS = (
    'webdav_backup_enabled',
    'webdav_backup_url',
    'webdav_backup_username',
    'webdav_backup_password',
    'webdav_backup_cron',
)


def normalize_bool_setting_value(value) -> str:
    return 'true' if str(value).strip().lower() in ('1', 'true', 'yes', 'on') else 'false'


def normalize_webdav_backup_setting_value(key: str, value) -> str:
    if key == 'webdav_backup_enabled':
        return normalize_bool_setting_value(value)
    return str(value or '').strip()


def get_current_webdav_backup_setting_value(key: str) -> str:
    if key == 'webdav_backup_password':
        return get_setting_decrypted(key, '')
    if key == 'webdav_backup_enabled':
        return normalize_bool_setting_value(get_setting(key, 'false'))
    if key == 'webdav_backup_cron':
        return get_setting(key, '0 3 * * *')
    return get_setting(key, '')


def has_webdav_backup_setting_changes(data) -> bool:
    if bool(data.get('webdav_backup_clear_password')):
        if get_current_webdav_backup_setting_value('webdav_backup_password'):
            return True
    for key in WEBDAV_BACKUP_SETTING_KEYS:
        if key not in data:
            continue
        incoming_value = normalize_webdav_backup_setting_value(key, data.get(key))
        current_value = normalize_webdav_backup_setting_value(key, get_current_webdav_backup_setting_value(key))
        if key == 'webdav_backup_password' and incoming_value == '' and not bool(data.get('webdav_backup_clear_password')):
            continue
        if incoming_value != current_value:
            return True
    return False


def validate_cron_expression_for_timezone(cron_expr: str, time_zone: str):
    if not cron_expr:
        return 'Cron 表达式不能为空'
    if not is_valid_app_timezone_name(time_zone):
        return 'Invalid time zone'
    try:
        from croniter import croniter
        from datetime import datetime
        croniter(cron_expr, datetime.now(ZoneInfo(time_zone)))
        return None
    except ImportError:
        return 'croniter 库未安装'
    except Exception as exc:
        return f'Cron 表达式无效: {str(exc)}'


def validate_five_field_cron_expression_for_timezone(cron_expr: str, time_zone: str):
    normalized = str(cron_expr or '').strip()
    if not normalized:
        return 'Cron 表达式不能为空'
    if len(normalized.split()) != 5:
        return '仅支持 5 段 Cron'
    return validate_cron_expression_for_timezone(normalized, time_zone)


def build_cron_preview(cron_expr: str, time_zone: str, count: int = 5):
    from croniter import croniter
    from datetime import datetime

    tzinfo = ZoneInfo(time_zone)
    base_time = datetime.now(tzinfo)
    cron = croniter(cron_expr, base_time)
    next_run = cron.get_next(datetime)
    if next_run.tzinfo is None:
        next_run = next_run.replace(tzinfo=tzinfo)

    future_runs = [next_run.isoformat()]
    for _ in range(max(0, count - 1)):
        future_run = cron.get_next(datetime)
        if future_run.tzinfo is None:
            future_run = future_run.replace(tzinfo=tzinfo)
        future_runs.append(future_run.isoformat())

    return {
        'next_run': next_run.isoformat(),
        'future_runs': future_runs,
        'time_zone': time_zone,
    }


NORMAL_MAIL_RETENTION_TEXT_COLUMNS = (
    'folder',
    'provider_message_id',
    'id_mode',
    'subject',
    'sender',
    'recipients',
    'cc',
    'received_at',
    'body_preview',
    'body',
    'body_type',
    'attachments_json',
    'list_cached_at',
    'body_cached_at',
    'last_synced_at',
    'created_at',
    'updated_at',
)


NORMAL_MAIL_RETENTION_CLEAR_STATUS_LOCK = threading.Lock()
NORMAL_MAIL_RETENTION_CLEAR_RETRY_ATTEMPTS = 3
NORMAL_MAIL_RETENTION_CLEAR_RETRY_DELAY_SECONDS = 0.05
NORMAL_MAIL_RETENTION_CLEAR_STATUS = {
    'state': 'idle',
    'message': '普通邮箱本地缓存清理空闲',
}


def set_normal_mail_retention_clear_status(state: str, message: str):
    with NORMAL_MAIL_RETENTION_CLEAR_STATUS_LOCK:
        NORMAL_MAIL_RETENTION_CLEAR_STATUS.update({
            'state': state,
            'message': message,
        })
        return dict(NORMAL_MAIL_RETENTION_CLEAR_STATUS)


def get_normal_mail_retention_clear_status():
    with NORMAL_MAIL_RETENTION_CLEAR_STATUS_LOCK:
        return dict(NORMAL_MAIL_RETENTION_CLEAR_STATUS)


def is_sqlite_database_locked_error(exc: Exception) -> bool:
    return isinstance(exc, sqlite3.OperationalError) and 'database is locked' in str(exc).lower()


def clear_retained_normal_mail_cache_rows() -> int:
    db = get_db()
    last_error = None
    for attempt in range(NORMAL_MAIL_RETENTION_CLEAR_RETRY_ATTEMPTS):
        try:
            cursor = db.execute('DELETE FROM retained_normal_mail_messages')
            db.commit()
            return int(cursor.rowcount if cursor.rowcount is not None else 0)
        except sqlite3.OperationalError as exc:
            db.rollback()
            if not is_sqlite_database_locked_error(exc):
                raise
            last_error = exc
            if attempt + 1 >= NORMAL_MAIL_RETENTION_CLEAR_RETRY_ATTEMPTS:
                break
            time.sleep(NORMAL_MAIL_RETENTION_CLEAR_RETRY_DELAY_SECONDS * (attempt + 1))
    raise last_error or sqlite3.OperationalError('database is locked')


def run_normal_mail_retention_clear_operation():
    with app.app_context():
        try:
            deleted_count = clear_retained_normal_mail_cache_rows()
        except Exception as exc:
            set_normal_mail_retention_clear_status('failed', f'清理失败：{exc}')
            return
        set_normal_mail_retention_clear_status(
            'succeeded',
            f'已清理 {deleted_count} 封普通邮箱本地缓存邮件',
        )


def start_normal_mail_retention_clear_operation():
    worker = threading.Thread(
        target=run_normal_mail_retention_clear_operation,
        name='normal-mail-retention-clear',
        daemon=True,
    )
    with NORMAL_MAIL_RETENTION_CLEAR_STATUS_LOCK:
        if NORMAL_MAIL_RETENTION_CLEAR_STATUS.get('state') == 'running':
            status = dict(NORMAL_MAIL_RETENTION_CLEAR_STATUS)
            status['already_running'] = True
            return status
        NORMAL_MAIL_RETENTION_CLEAR_STATUS.update({
            'state': 'running',
            'message': '正在清理普通邮箱本地缓存…',
        })
        worker.start()
        status = dict(NORMAL_MAIL_RETENTION_CLEAR_STATUS)
        status['already_running'] = False
    return status


def get_normal_mail_retention_db_file_bytes() -> int:
    if postgres_configured():
        return int(get_db().execute('SELECT pg_database_size(current_database())').fetchone()[0])
    if not DATABASE or not os.path.exists(DATABASE):
        return 0
    return max(0, int(os.path.getsize(DATABASE)))


NORMAL_MAIL_RETENTION_SIZE_SQL_TERMS = tuple(
    "length(CAST(coalesce(" + column + ", '') AS BLOB))"
    for column in NORMAL_MAIL_RETENTION_TEXT_COLUMNS
)
NORMAL_MAIL_RETENTION_SIZE_SQL = ' + '.join(NORMAL_MAIL_RETENTION_SIZE_SQL_TERMS)


def get_normal_mail_retention_size_sql() -> str:
    if postgres_configured():
        return ' + '.join("octet_length(coalesce(" + column + ", ''))"
                          for column in NORMAL_MAIL_RETENTION_TEXT_COLUMNS)
    return NORMAL_MAIL_RETENTION_SIZE_SQL


def get_normal_mail_retention_storage_stats():
    db = get_db()
    size_sql = get_normal_mail_retention_size_sql()
    def query_retention_stats():
        return db.execute(
            f'''
            SELECT
                COUNT(*) AS saved_message_count,
                COALESCE(SUM(CASE WHEN body_cached = 1 THEN 1 ELSE 0 END), 0)
                    AS cached_body_count,
                COALESCE(SUM({size_sql}), 0) AS estimated_retained_bytes
            FROM retained_normal_mail_messages
            '''
        ).fetchone()

    row = query_retention_stats()
    clear_status = get_normal_mail_retention_clear_status()
    if clear_status.get('state') == 'succeeded':
        row = query_retention_stats()

    enabled_value = normalize_bool_setting_value(
        get_setting('normal_mail_local_retention_enabled', 'false')
    )
    return {
        'enabled': enabled_value == 'true',
        'saved_message_count': int(row['saved_message_count'] or 0),
        'cached_body_count': int(row['cached_body_count'] or 0),
        'estimated_retained_bytes': int(row['estimated_retained_bytes'] or 0),
        'db_file_bytes': get_normal_mail_retention_db_file_bytes(),
        'clear_status': clear_status,
    }


@app.route('/api/settings/normal-mail-retention/status', methods=['GET'])
@login_required
def api_get_normal_mail_retention_status():
    """返回普通邮箱本地保留统计，供设置页展示。"""
    return jsonify({
        'success': True,
        'status': get_normal_mail_retention_storage_stats(),
    })


@app.route('/api/settings/normal-mail-retention/clear', methods=['POST'])
@login_required
def api_clear_normal_mail_retention_cache():
    """显式启动普通邮箱本地保留缓存清理。"""
    status = start_normal_mail_retention_clear_operation()
    return jsonify({
        'success': True,
        'status': status,
        'already_running': bool(status.get('already_running', False)),
    })


@app.route('/api/settings/validate-cron', methods=['POST'])
@login_required
def api_validate_cron():
    """验证 Cron 表达式"""
    try:
        from croniter import croniter  # noqa: F401
    except ImportError:
        return jsonify({'success': False, 'error': 'croniter 库未安装，请运行: pip install croniter'})

    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    cron_expr = data.get('cron_expression', '').strip()
    requested_timezone = str(data.get('time_zone', '')).strip()
    expected_fields = data.get('expected_fields')

    if not cron_expr:
        return jsonify({'success': False, 'error': 'Cron 表达式不能为空'})

    if expected_fields is not None:
        try:
            expected_field_count = int(expected_fields)
        except (TypeError, ValueError):
            expected_field_count = 0
        if expected_field_count > 0 and len(cron_expr.split()) != expected_field_count:
            return jsonify({
                'success': False,
                'valid': False,
                'error': f'仅支持 {expected_field_count} 段 Cron'
            })

    if requested_timezone and not is_valid_app_timezone_name(requested_timezone):
        return jsonify({'success': False, 'error': 'Invalid time zone'})

    preview_timezone = normalize_app_timezone_name(requested_timezone, get_app_timezone())

    try:
        preview = build_cron_preview(cron_expr, preview_timezone)
        return jsonify({
            'success': True,
            'valid': True,
            'next_run': preview['next_run'],
            'future_runs': preview['future_runs'],
            'time_zone': preview['time_zone']
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'valid': False,
            'error': f'Cron 表达式无效: {str(e)}'
        })


MASKED_SECRET_SETTING_KEYS = (
    'external_api_key',
    'gptmail_api_key',
    'duckmail_api_key',
    'cloudflare_admin_password',
    'smtp_password',
    'telegram_bot_token',
    'wecom_webhook_url',
)


def _is_truthy_clear_flag(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value == 1
    return str(value or '').strip().lower() in ('true', '1', 'yes', 'on')


def _validate_wecom_webhook_url(raw_url: str) -> Optional[str]:
    cleaned = str(raw_url or '').strip()
    if not cleaned:
        return None
    parsed = urlparse(cleaned)
    if (
        parsed.scheme.lower() != 'https'
        or (parsed.hostname or '').lower() != 'qyapi.weixin.qq.com'
        or parsed.path != '/cgi-bin/webhook/send'
        or is_disallowed_ssrf_host(parsed.hostname)
    ):
        return '企业微信 Webhook 地址必须为 https://qyapi.weixin.qq.com/cgi-bin/webhook/send'
    return None


def _validate_http_ssrf_url(raw_url: str, label: str) -> Optional[str]:
    cleaned = str(raw_url or '').strip()
    if not cleaned:
        return None
    parsed = urlparse(cleaned)
    if parsed.scheme.lower() not in ('http', 'https') or not parsed.netloc or not parsed.hostname:
        return f'{label}必须是有效的 http(s) 地址'
    if is_disallowed_ssrf_host(parsed.hostname):
        return f'{label}不允许为本地或内网地址'
    return None


@app.route('/api/settings', methods=['GET'])
@login_required
def api_get_settings():
    """获取所有设置（敏感凭据仅返回已配置状态与掩码，并禁止浏览器与代理缓存）"""
    settings = get_all_settings()
    # 移除敏感凭据与会话版本，不向前端暴露密码哈希或明文密钥
    pwd = settings.pop('login_password', '')
    settings.pop('login_session_version', None)
    if pwd:
        settings['login_password_masked'] = '********'

    secret_resolvers = {
        'external_api_key': get_external_api_key,
        'gptmail_api_key': get_gptmail_api_key,
        'duckmail_api_key': get_duckmail_api_key,
        'cloudflare_admin_password': get_cloudflare_admin_password,
        'smtp_password': lambda: get_setting_decrypted('smtp_password', ''),
        'telegram_bot_token': lambda: get_setting_decrypted('telegram_bot_token', ''),
        'wecom_webhook_url': lambda: get_setting_decrypted('wecom_webhook_url', ''),
    }
    for secret_key, resolver in secret_resolvers.items():
        settings.pop(secret_key, None)
        plain_val = str(resolver() or '').strip()
        settings[secret_key] = ''
        settings[f'{secret_key}_configured'] = bool(plain_val)
        settings[f'{secret_key}_masked'] = '********' if plain_val else ''

    # 返回对外 API Key 权限级别（未配置时默认 readonly）
    settings['external_api_key_permission'] = get_external_api_key_permission()
    # 返回对外 API 分组与邮箱后缀调用范围控制
    settings['external_api_restrict_groups'] = 'true' if get_external_api_restrict_groups() else 'false'
    settings['external_api_allowed_group_ids'] = get_external_api_allowed_group_ids()
    external_allowed_suffixes = get_external_api_allowed_suffixes()
    settings['external_api_allowed_suffixes'] = ', '.join(external_allowed_suffixes)
    settings['external_api_allowed_suffix_list'] = external_allowed_suffixes
    try:
        settings['freemail_known_domains'] = freemail_store().list_all_known_domains()
    except Exception:
        settings['freemail_known_domains'] = []
    # 返回 DuckMail 与 Cloudflare 非密钥设置
    settings['duckmail_base_url'] = get_duckmail_base_url()
    settings['cloudflare_worker_domain'] = get_cloudflare_worker_domain()
    settings['cloudflare_email_domains'] = ', '.join(get_cloudflare_email_domains())
    settings.pop('cloudflare_ai_username_api_key', None)
    cloudflare_ai_api_key = get_setting_decrypted('cloudflare_ai_username_api_key', '')
    settings['cloudflare_ai_username_enabled'] = get_setting('cloudflare_ai_username_enabled', 'false')
    settings['cloudflare_ai_username_api_url'] = get_setting('cloudflare_ai_username_api_url', '')
    settings['cloudflare_ai_username_model'] = get_setting('cloudflare_ai_username_model', '')
    settings['cloudflare_ai_username_prompt'] = get_setting(
        'cloudflare_ai_username_prompt',
        CLOUDFLARE_AI_USERNAME_DEFAULT_PROMPT,
    )
    settings['cloudflare_ai_username_api_key_configured'] = bool(cloudflare_ai_api_key)
    settings['cloudflare_ai_username_api_key_masked'] = '********' if cloudflare_ai_api_key else ''
    settings['app_timezone'] = get_app_timezone()
    settings['email_share_public_base_url'] = get_setting('email_share_public_base_url', '')
    settings['refresh_token_expires_within_days'] = get_setting('refresh_token_expires_within_days', '7')
    settings['refresh_token_default_lifetime_days'] = get_setting('refresh_token_default_lifetime_days', '90')
    settings['refresh_token_include_missing_anchor'] = get_setting(
        'refresh_token_include_missing_anchor', 'true'
    )
    settings['refresh_parallel_workers'] = str(normalize_refresh_parallel_workers())
    settings['show_account_created_at'] = get_setting('show_account_created_at', 'true')
    settings['show_account_sort_order'] = get_setting('show_account_sort_order', 'false')
    settings['show_group_id'] = get_setting('show_group_id', 'true')
    settings['show_project_management'] = get_setting('show_project_management', 'false')
    settings['mail_fetch_timeout_seconds'] = str(get_mail_fetch_timeout_seconds())
    settings['normal_mail_local_retention_enabled'] = get_setting(
        'normal_mail_local_retention_enabled',
        'false',
    )
    skin_settings = get_skin_settings_payload()
    settings['active_skin_id'] = skin_settings['active_skin_id']
    settings['configured_skin_id'] = skin_settings['configured_skin_id']
    settings['active_skin'] = skin_settings['active_skin']
    settings['active_skin_asset_hash'] = skin_settings['asset_hash']
    settings['forward_channels'] = get_forward_channels()
    settings['forward_check_interval_minutes'] = get_setting('forward_check_interval_minutes', '5')
    settings['forward_check_interval_seconds'] = str(normalize_forward_check_interval_seconds())
    forward_execution_mode = normalize_forward_execution_mode()
    settings['forward_execution_mode'] = forward_execution_mode
    settings['forward_parallel_workers'] = str(normalize_forward_parallel_workers())
    settings['forward_account_delay_seconds'] = (
        '0' if forward_execution_mode == 'parallel' else get_setting('forward_account_delay_seconds', '0')
    )
    settings['forward_email_window_minutes'] = get_setting('forward_email_window_minutes', '0')
    settings['forward_include_junkemail'] = get_setting('forward_include_junkemail', 'false')
    settings['forward_keywords'] = get_setting('forward_keywords', '')
    settings['email_forward_recipient'] = get_setting('email_forward_recipient', '')
    settings['smtp_host'] = get_setting('smtp_host', '')
    settings['smtp_port'] = get_setting('smtp_port', '465')
    settings['smtp_username'] = get_setting('smtp_username', '')
    settings['smtp_from_email'] = get_setting('smtp_from_email', '')
    settings['smtp_provider'] = normalize_smtp_forward_provider(get_setting('smtp_provider', 'custom'))
    settings['smtp_use_tls'] = get_setting('smtp_use_tls', 'false')
    settings['smtp_use_ssl'] = get_setting('smtp_use_ssl', 'true')
    settings['telegram_chat_id'] = get_setting('telegram_chat_id', '')
    settings['telegram_topic_id'] = get_setting('telegram_topic_id', '')
    settings['telegram_proxy_url'] = get_setting('telegram_proxy_url', '')
    for key in ('feishu_webhook_url', 'feishu_sign_secret'):
        settings.pop(key, None)
        settings[f'{key}_configured'] = bool(get_setting_decrypted(key, ''))
    settings['webdav_backup_enabled'] = get_setting('webdav_backup_enabled', 'false')
    settings['webdav_backup_url'] = get_setting('webdav_backup_url', '')
    settings['webdav_backup_username'] = get_setting('webdav_backup_username', '')
    settings.pop('webdav_backup_password', None)
    webdav_backup_password_plain = get_setting_decrypted('webdav_backup_password', '')
    settings['webdav_backup_password_configured'] = bool(webdav_backup_password_plain)
    settings['webdav_backup_cron'] = get_setting('webdav_backup_cron', '0 3 * * *')
    settings['webdav_backup_last_run_at'] = get_setting('webdav_backup_last_run_at', '')
    settings['webdav_backup_last_status'] = get_setting('webdav_backup_last_status', '')
    settings['webdav_backup_last_message'] = get_setting('webdav_backup_last_message', '')
    settings['webdav_backup_last_filename'] = get_setting('webdav_backup_last_filename', '')
    settings['webdav_backup_next_run'] = ''
    cron_error = validate_five_field_cron_expression_for_timezone(settings['webdav_backup_cron'], settings['app_timezone'])
    if not cron_error:
        try:
            settings['webdav_backup_next_run'] = build_cron_preview(
                settings['webdav_backup_cron'],
                settings['app_timezone'],
                count=1,
            )['next_run']
        except Exception:
            settings['webdav_backup_next_run'] = ''
    resp = jsonify({'success': True, 'settings': settings})
    resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp


def _setting_text(value: Any, label: str, errors: List[str]) -> Optional[str]:
    if value is None:
        return ''
    if isinstance(value, (dict, list, tuple, set)):
        errors.append(f'{label}必须为文本')
        return None
    return str(value).strip()


def _setting_int(value: Any) -> int:
    if isinstance(value, bool):
        raise ValueError('boolean is not valid int')
    return int(value)


@app.route('/api/settings', methods=['PUT'])
@login_required
def api_update_settings():
    """更新设置（先全量校验，再单事务原子写入并重载调度器）"""
    data = get_request_json_dict()
    if data is None:
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    data = dict(data)
    updated: List[str] = []
    errors: List[str] = []
    staged_settings: List[tuple[str, str]] = []
    pending_retention_cache_value: Optional[str] = None
    pending_skin_id: Optional[str] = None
    pending_new_session_version: Optional[str] = None

    def stage_plain(key: str, value: str) -> None:
        staged_settings.append((key, str(value)))

    def stage_encrypted(key: str, value: str) -> None:
        normalized = value.strip() if isinstance(value, str) else str(value or '')
        staged_settings.append((key, encrypt_data(normalized) if normalized else ''))

    requested_legacy_enabled = str(data.get('enable_scheduled_refresh', '')).strip().lower()
    stored_refresh_mode = str(get_setting('refresh_strategy_mode', '') or '').strip().lower()
    already_retired = (
        get_setting(REFRESH_LEGACY_RETIRED_SETTING, 'false').lower() == 'true'
        or stored_refresh_mode in ('expiry', 'disabled')
        or get_setting('enable_scheduled_refresh', 'true').lower() != 'true'
    )
    retire_legacy_after_save = already_retired
    if requested_legacy_enabled == 'true' and already_retired:
        return jsonify({'success': False, 'error': '旧刷新策略已关闭，不能重新启用'}), 400
    if stored_refresh_mode in ('expiry', 'disabled'):
        data['enable_scheduled_refresh'] = 'false'
        retire_legacy_after_save = True
    elif 'enable_scheduled_refresh' in data:
        if requested_legacy_enabled == 'false':
            retire_legacy_after_save = True

    feishu_fields = {
        'feishu_webhook_url': 'webhook_url',
        'feishu_sign_secret': 'sign_secret',
        'feishu_clear_sign_secret': 'clear_sign_secret',
        'feishu_clear_webhook': 'clear_webhook',
    }
    feishu_draft = {field: data[key] for key, field in feishu_fields.items() if key in data}
    feishu_config: Dict[str, str] = {}
    if feishu_draft or 'forward_channels' in data:
        channels = (
            normalize_forward_channel_settings(data['forward_channels'])
            if 'forward_channels' in data else get_forward_channels()
        )
        try:
            feishu_config = resolve_feishu_forward_config(
                feishu_draft, require_webhook=FORWARD_CHANNEL_FEISHU_SETTING in channels,
            )
        except ValueError as exc:
            return jsonify({'success': False, 'error': str(exc)})

    client_ip = (request.remote_addr or '').strip() or 'unknown'
    webdav_backup_changed = has_webdav_backup_setting_changes(data)
    if webdav_backup_changed:
        allowed, remaining_time = check_rate_limit(client_ip)
        if not allowed:
            return jsonify({
                'success': False,
                'error': f'密码验证失败次数过多，请在 {remaining_time} 秒后重试',
            }), 429
        confirm_password = str(data.get('webdav_backup_verify_password') or '')
        if not confirm_password:
            return jsonify({'success': False, 'error': '修改 WebDAV 备份设置需要验证登录密码'})
        if not verify_login_password(confirm_password):
            record_login_failure(client_ip)
            return jsonify({'success': False, 'error': 'WebDAV 备份设置验证失败：登录密码错误'})
        reset_login_attempts(client_ip)

        proposed_backup = {
            key: normalize_webdav_backup_setting_value(key, get_current_webdav_backup_setting_value(key))
            for key in WEBDAV_BACKUP_SETTING_KEYS
        }
        for key in WEBDAV_BACKUP_SETTING_KEYS:
            if key in data:
                proposed_backup[key] = normalize_webdav_backup_setting_value(key, data.get(key))

        if proposed_backup['webdav_backup_enabled'] == 'true':
            backup_url = proposed_backup['webdav_backup_url']
            if not backup_url:
                return jsonify({'success': False, 'error': '启用 WebDAV 备份时必须填写 WebDAV 目录 URL'})
            backup_url_error = _validate_http_ssrf_url(backup_url, 'WebDAV 目录 URL')
            if backup_url_error:
                return jsonify({'success': False, 'error': backup_url_error})

            backup_timezone = str(data.get('app_timezone') or get_app_timezone()).strip()
            backup_timezone = normalize_app_timezone_name(backup_timezone, get_app_timezone())
            cron_error = validate_five_field_cron_expression_for_timezone(proposed_backup['webdav_backup_cron'], backup_timezone)
            if cron_error:
                return jsonify({'success': False, 'error': cron_error})

    # 更新登录密码：必须验证当前密码；成功后轮换会话版本，使其他已登录会话失效
    if 'login_password' in data:
        new_password = _setting_text(data.get('login_password'), '登录密码', errors)
        if new_password:
            allowed, remaining_time = check_rate_limit(client_ip)
            if not allowed:
                return jsonify({
                    'success': False,
                    'error': f'密码验证失败次数过多，请在 {remaining_time} 秒后重试',
                }), 429
            password_error = validate_login_password_input(new_password)
            if password_error:
                return jsonify({'success': False, 'error': password_error})
            current_password = str(data.get('current_login_password') or '')
            if not current_password:
                return jsonify({'success': False, 'error': '修改登录密码需要验证当前密码'})
            if not verify_login_password(current_password):
                record_login_failure(client_ip)
                return jsonify({'success': False, 'error': '当前登录密码错误'})
            reset_login_attempts(client_ip)
            hashed_password = hash_password(new_password)
            stage_plain('login_password', hashed_password)
            pending_new_session_version = secrets.token_hex(16)
            stage_plain(LOGIN_SESSION_VERSION_SETTING_KEY, pending_new_session_version)
            updated.append('登录密码')

    # 更新 GPTMail API Key（留空保留原值，显式传 clear_gptmail_api_key 清空）
    if _is_truthy_clear_flag(data.get('clear_gptmail_api_key')):
        stage_encrypted('gptmail_api_key', '')
        updated.append('GPTMail API Key（已清空）')
    elif 'gptmail_api_key' in data:
        new_api_key = _setting_text(data['gptmail_api_key'], 'GPTMail API Key', errors)
        if new_api_key:
            stage_encrypted('gptmail_api_key', new_api_key)
            updated.append('GPTMail API Key')

    # 更新刷新周期
    if 'refresh_interval_days' in data:
        try:
            days = _setting_int(data['refresh_interval_days'])
            if days < 1 or days > 90:
                errors.append('刷新周期必须在 1-90 天之间')
            else:
                stage_plain('refresh_interval_days', str(days))
                updated.append('刷新周期')
        except (TypeError, ValueError):
            errors.append('刷新周期必须是数字')

    for setting_key, label, _default_value in (
        ('refresh_token_expires_within_days', 'RT 提前刷新天数', 7),
        ('refresh_token_default_lifetime_days', 'RT 默认寿命', 90),
    ):
        if setting_key not in data:
            continue
        try:
            days = _setting_int(data[setting_key])
        except (TypeError, ValueError):
            errors.append(f'{label}必须是数字')
            continue
        if days < 1 or days > 3650:
            errors.append(f'{label}必须在 1-3650 天之间')
        else:
            stage_plain(setting_key, str(days))
            updated.append(label)

    if 'refresh_token_include_missing_anchor' in data:
        include_missing = str(data['refresh_token_include_missing_anchor']).strip().lower()
        if include_missing in ('true', 'false'):
            stage_plain('refresh_token_include_missing_anchor', include_missing)
            updated.append('未知 RT 到期账号纳入策略')
        else:
            errors.append('未知 RT 到期账号纳入策略必须是 true 或 false')

    # 更新刷新间隔
    if 'refresh_delay_seconds' in data:
        try:
            seconds = _setting_int(data['refresh_delay_seconds'])
            if seconds < 0 or seconds > 60:
                errors.append('刷新间隔必须在 0-60 秒之间')
            else:
                stage_plain('refresh_delay_seconds', str(seconds))
                updated.append('刷新间隔')
        except (TypeError, ValueError):
            errors.append('刷新间隔必须是数字')

    # 更新刷新并发线程数
    if 'refresh_parallel_workers' in data:
        try:
            workers = parse_refresh_parallel_workers_input(data['refresh_parallel_workers'])
        except ValueError as exc:
            errors.append(str(exc))
        else:
            stage_plain('refresh_parallel_workers', str(workers))
            updated.append('刷新并发数')

    # 更新 Cron 表达式
    if 'refresh_cron' in data:
        cron_expr = _setting_text(data['refresh_cron'], 'Cron 表达式', errors)
        if cron_expr:
            try:
                from croniter import croniter
                from datetime import datetime
                croniter(cron_expr, datetime.now(get_app_timezone_info()))
                stage_plain('refresh_cron', cron_expr)
                updated.append('Cron 表达式')
            except ImportError:
                errors.append('croniter 库未安装')
            except Exception as e:
                errors.append(f'Cron 表达式无效: {str(e)}')

    # 更新刷新策略
    if 'use_cron_schedule' in data:
        use_cron = str(data['use_cron_schedule']).strip().lower()
        if use_cron in ('true', 'false'):
            stage_plain('use_cron_schedule', use_cron)
            updated.append('刷新策略')
        else:
            errors.append('刷新策略必须是 true 或 false')

    # 更新定时刷新开关
    if 'enable_scheduled_refresh' in data:
        enable = str(data['enable_scheduled_refresh']).strip().lower()
        if enable in ('true', 'false'):
            stage_plain('enable_scheduled_refresh', enable)
            updated.append('定时刷新开关')
        else:
            errors.append('定时刷新开关必须是 true 或 false')

    if 'app_timezone' in data:
        app_timezone = _setting_text(data['app_timezone'], '时区', errors)
        if app_timezone is not None:
            if not is_valid_app_timezone_name(app_timezone):
                errors.append('Invalid time zone')
            else:
                stage_plain('app_timezone', app_timezone)
                updated.append('Time zone')

    if 'email_share_public_base_url' in data:
        public_base_url, error = normalize_email_share_public_base_url(
            data['email_share_public_base_url']
        )
        if error:
            errors.append(error)
        else:
            stage_plain('email_share_public_base_url', public_base_url)
            updated.append('分享链接公网地址')

    for bool_key, bool_label in (
        ('show_account_created_at', '创建时间展示'),
        ('show_account_sort_order', '排序值展示'),
        ('show_group_id', '组ID展示'),
        ('show_project_management', '项目管理入口展示'),
    ):
        if bool_key in data:
            val = str(data[bool_key]).strip().lower()
            if val in ('true', 'false'):
                stage_plain(bool_key, val)
                updated.append(bool_label)
            else:
                errors.append(f'{bool_label}必须是 true 或 false')

    if 'normal_mail_local_retention_enabled' in data:
        retention_enabled = str(data['normal_mail_local_retention_enabled']).strip().lower()
        if retention_enabled in ('true', 'false'):
            normalized_retention_enabled = normalize_bool_setting_value(retention_enabled)
            stage_plain('normal_mail_local_retention_enabled', normalized_retention_enabled)
            pending_retention_cache_value = normalized_retention_enabled
            updated.append('普通邮箱本地保留开关')
        else:
            errors.append('普通邮箱本地保留开关必须是 true 或 false')

    if 'active_skin_id' in data:
        candidate_skin_id = normalize_skin_id(data.get('active_skin_id'))
        if not candidate_skin_id:
            errors.append('皮肤 ID 无效')
        else:
            skin_record = get_skin_record_by_id(candidate_skin_id)
            if not skin_record:
                errors.append('皮肤不存在')
            elif skin_record.get('status') != 'ok':
                errors.append(skin_record.get('last_error') or '皮肤不可用')
            else:
                stage_plain('active_skin_id', candidate_skin_id)
                pending_skin_id = candidate_skin_id
                updated.append('当前皮肤')

    # 更新对外 API Key（留空保留原值，显式传 clear_external_api_key 清空；落盘加密）
    if _is_truthy_clear_flag(data.get('clear_external_api_key')):
        stage_encrypted('external_api_key', '')
        updated.append('对外 API Key（已清空）')
    elif 'external_api_key' in data:
        new_ext_key = _setting_text(data['external_api_key'], '对外 API Key', errors)
        if new_ext_key:
            if external_api_key_exists_in_multi_table(new_ext_key):
                return jsonify({'success': False, 'error': '默认对外 API Key 不能与多 API Key 列表中的已有 Key 重复'}), 400
            stage_encrypted('external_api_key', new_ext_key)
            updated.append('对外 API Key')

    # 更新对外 API Key 权限
    if 'external_api_key_permission' in data:
        new_permission = str(data.get('external_api_key_permission') or '').strip().lower()
        if new_permission not in EXTERNAL_API_KEY_PERMISSIONS:
            return jsonify({'success': False, 'error': '对外 API Key 权限必须是 readonly 或 readwrite'}), 400
        stage_plain('external_api_key_permission', new_permission)
        updated.append('对外 API Key 权限')

    # 更新对外 API 分组限制开关与允许分组列表
    if 'external_api_restrict_groups' in data:
        raw_restrict = data.get('external_api_restrict_groups')
        if isinstance(raw_restrict, bool):
            restrict_flag = 'true' if raw_restrict else 'false'
        else:
            norm_restrict = str(raw_restrict or '').strip().lower()
            if norm_restrict in ('true', '1', 'yes', 'on'):
                restrict_flag = 'true'
            elif norm_restrict in ('false', '0', 'no', 'off', ''):
                restrict_flag = 'false'
            else:
                return jsonify({'success': False, 'error': '对外 API 分组限制开关必须是 true 或 false'}), 400
        stage_plain('external_api_restrict_groups', restrict_flag)
        updated.append('对外 API 分组限制开关')

    if 'external_api_allowed_group_ids' in data:
        try:
            allowed_group_ids = parse_external_api_allowed_group_ids(
                data.get('external_api_allowed_group_ids'),
                strict=True,
            )
        except ValueError as exc:
            return jsonify({'success': False, 'error': str(exc)}), 400
        stage_plain('external_api_allowed_group_ids', json.dumps(allowed_group_ids, ensure_ascii=False))
        updated.append('对外 API 允许调用分组')

    # 更新对外 API 允许调用邮箱后缀白名单
    if 'external_api_allowed_suffixes' in data:
        try:
            allowed_suffixes = parse_external_api_allowed_suffixes(
                data.get('external_api_allowed_suffixes'),
                strict=True,
            )
        except ValueError as exc:
            return jsonify({'success': False, 'error': str(exc)}), 400
        stage_plain('external_api_allowed_suffixes', ','.join(allowed_suffixes))
        updated.append('对外 API 允许调用邮箱后缀' if allowed_suffixes else '对外 API 允许调用邮箱后缀（不限）')

    # 更新 DuckMail 设置
    if 'duckmail_base_url' in data:
        new_url = _setting_text(data['duckmail_base_url'], 'DuckMail API 地址', errors)
        if new_url is not None:
            if new_url:
                duck_url_err = _validate_http_ssrf_url(new_url, 'DuckMail API 地址')
                if duck_url_err:
                    errors.append(duck_url_err)
                else:
                    stage_plain('duckmail_base_url', new_url)
                    updated.append('DuckMail API 地址')
            else:
                stage_plain('duckmail_base_url', '')
                updated.append('DuckMail API 地址')

    if _is_truthy_clear_flag(data.get('clear_duckmail_api_key')):
        stage_encrypted('duckmail_api_key', '')
        updated.append('DuckMail API Key（已清空）')
    elif 'duckmail_api_key' in data:
        new_dk_key = _setting_text(data['duckmail_api_key'], 'DuckMail API Key', errors)
        if new_dk_key:
            stage_encrypted('duckmail_api_key', new_dk_key)
            updated.append('DuckMail API Key')

    if 'cloudflare_worker_domain' in data:
        new_domain = _setting_text(data['cloudflare_worker_domain'], 'Cloudflare Worker 域名', errors)
        if new_domain is not None:
            if new_domain:
                normalized_cf_domain, cf_domain_error = normalize_cloudflare_worker_domain(new_domain)
                if cf_domain_error:
                    errors.append(cf_domain_error)
                else:
                    stage_plain('cloudflare_worker_domain', normalized_cf_domain)
                    updated.append('Cloudflare Worker 域名')
            else:
                stage_plain('cloudflare_worker_domain', '')
                updated.append('Cloudflare Worker 域名')

    if 'cloudflare_email_domains' in data:
        new_domains = _setting_text(data['cloudflare_email_domains'], 'Cloudflare 邮箱域名', errors)
        if new_domains is not None:
            stage_plain('cloudflare_email_domains', new_domains)
            updated.append('Cloudflare 邮箱域名')

    if _is_truthy_clear_flag(data.get('clear_cloudflare_admin_password')):
        stage_encrypted('cloudflare_admin_password', '')
        updated.append('Cloudflare 管理密码（已清空）')
    elif 'cloudflare_admin_password' in data:
        new_password = _setting_text(data['cloudflare_admin_password'], 'Cloudflare 管理密码', errors)
        if new_password:
            stage_encrypted('cloudflare_admin_password', new_password)
            updated.append('Cloudflare 管理密码')

    if 'cloudflare_ai_username_enabled' in data:
        enabled = normalize_bool_setting_value(data['cloudflare_ai_username_enabled'])
        stage_plain('cloudflare_ai_username_enabled', enabled)
        updated.append('Cloudflare AI 用户名开关')

    if 'cloudflare_ai_username_api_url' in data:
        ai_url_text = _setting_text(data['cloudflare_ai_username_api_url'], 'Cloudflare AI API 地址', errors)
        if ai_url_text is not None:
            if ai_url_text:
                ai_url_err = validate_cloudflare_ai_api_url(ai_url_text)
                if ai_url_err:
                    errors.append(ai_url_err)
                else:
                    stage_plain('cloudflare_ai_username_api_url', ai_url_text)
                    updated.append('Cloudflare AI API 地址')
            else:
                stage_plain('cloudflare_ai_username_api_url', '')
                updated.append('Cloudflare AI API 地址')

    if 'cloudflare_ai_username_model' in data:
        ai_model_text = _setting_text(data['cloudflare_ai_username_model'], 'Cloudflare AI 模型', errors)
        if ai_model_text is not None:
            stage_plain('cloudflare_ai_username_model', ai_model_text)
            updated.append('Cloudflare AI 模型')

    if 'cloudflare_ai_username_prompt' in data:
        prompt_text = _setting_text(data['cloudflare_ai_username_prompt'], 'Cloudflare AI 提示词', errors)
        if prompt_text is not None:
            stage_plain('cloudflare_ai_username_prompt', prompt_text or CLOUDFLARE_AI_USERNAME_DEFAULT_PROMPT)
            updated.append('Cloudflare AI 提示词')

    if data.get('cloudflare_ai_username_clear_api_key'):
        stage_encrypted('cloudflare_ai_username_api_key', '')
        updated.append('Cloudflare AI API Key（已清空）')
    elif 'cloudflare_ai_username_api_key' in data:
        ai_api_key = _setting_text(data['cloudflare_ai_username_api_key'], 'Cloudflare AI API Key', errors)
        if ai_api_key:
            stage_encrypted('cloudflare_ai_username_api_key', ai_api_key)
            updated.append('Cloudflare AI API Key')

    forward_execution_mode_for_delay = normalize_forward_execution_mode()
    forward_account_delay_updated = False

    if 'forward_check_interval_minutes' in data:
        try:
            minutes = _setting_int(data['forward_check_interval_minutes'])
            if minutes < 1 or minutes > 60:
                errors.append('转发检查间隔必须在 1-60 分钟之间')
            else:
                stage_plain('forward_check_interval_minutes', str(minutes))
                updated.append('转发检查间隔')
                if 'forward_check_interval_seconds' not in data:
                    stage_plain('forward_check_interval_seconds', str(minutes * 60))
        except (TypeError, ValueError):
            errors.append('转发检查间隔必须是数字')

    if 'forward_check_interval_seconds' in data:
        try:
            seconds = parse_forward_check_interval_seconds_input(data['forward_check_interval_seconds'])
            stage_plain('forward_check_interval_seconds', str(seconds))
            updated.append('转发秒级轮询间隔')
        except ValueError as exc:
            errors.append(str(exc))

    if 'forward_execution_mode' in data:
        try:
            execution_mode = parse_forward_execution_mode_input(data['forward_execution_mode'])
            stage_plain('forward_execution_mode', execution_mode)
            updated.append('转发执行模式')
            forward_execution_mode_for_delay = execution_mode
        except ValueError as exc:
            errors.append(str(exc))

    if 'forward_parallel_workers' in data:
        try:
            workers = parse_forward_parallel_workers_input(data['forward_parallel_workers'])
            stage_plain('forward_parallel_workers', str(workers))
            updated.append('转发并行 worker 数')
        except ValueError as exc:
            errors.append(str(exc))

    if 'forward_account_delay_seconds' in data:
        try:
            seconds = (
                0 if forward_execution_mode_for_delay == 'parallel'
                else _setting_int(data['forward_account_delay_seconds'])
            )
            if seconds < 0 or seconds > 60:
                errors.append('账号间拉取间隔必须在 0-60 秒之间')
            else:
                stage_plain('forward_account_delay_seconds', str(seconds))
                updated.append('账号间拉取间隔')
                forward_account_delay_updated = True
        except (TypeError, ValueError):
            errors.append('账号间拉取间隔必须是数字')

    if (
        'forward_execution_mode' in data
        and forward_execution_mode_for_delay == 'parallel'
        and not forward_account_delay_updated
    ):
        stage_plain('forward_account_delay_seconds', '0')
        updated.append('账号间拉取间隔')

    if 'forward_email_window_minutes' in data:
        try:
            minutes = _setting_int(data['forward_email_window_minutes'])
            if minutes < 0 or minutes > 10080:
                errors.append('转发邮件时间范围必须在 0-10080 分钟之间')
            else:
                stage_plain('forward_email_window_minutes', str(minutes))
                updated.append('转发邮件时间范围')
        except (TypeError, ValueError):
            errors.append('转发邮件时间范围必须是数字')

    if 'forward_keywords' in data:
        if not isinstance(data['forward_keywords'], str):
            errors.append('转发关键词必须为文本，每行一个关键词')
        else:
            stage_plain('forward_keywords', '\n'.join(normalize_forward_keywords(data['forward_keywords'])))
            updated.append('转发关键词筛选')

    if 'forward_include_junkemail' in data:
        include_junk = str(data['forward_include_junkemail']).strip().lower()
        if include_junk in ('true', 'false'):
            stage_plain('forward_include_junkemail', include_junk)
            updated.append('转发垃圾箱邮件')
        else:
            errors.append('转发垃圾箱邮件必须是 true 或 false')

    if MAIL_FETCH_TIMEOUT_SETTING_KEY in data:
        mail_fetch_timeout_seconds = parse_mail_fetch_timeout_seconds(data[MAIL_FETCH_TIMEOUT_SETTING_KEY])
        if mail_fetch_timeout_seconds is None:
            errors.append(
                f'邮件获取超时必须在 {MAIL_FETCH_TIMEOUT_MIN_SECONDS}-{MAIL_FETCH_TIMEOUT_MAX_SECONDS} 秒之间'
            )
        else:
            stage_plain(MAIL_FETCH_TIMEOUT_SETTING_KEY, str(mail_fetch_timeout_seconds))
            updated.append('邮件获取超时')

    if 'forward_channels' in data:
        forward_channels = normalize_forward_channel_settings(data['forward_channels'])
        stored_value = ','.join(forward_channels) if forward_channels else 'none'
        stage_plain('forward_channels', stored_value)
        updated.append('转发渠道')

    for plain_key, plain_label in (
        ('email_forward_recipient', '邮件转发收件箱'),
        ('smtp_host', 'SMTP 主机'),
        ('smtp_username', 'SMTP 用户名'),
        ('smtp_from_email', 'SMTP 发件人'),
        ('telegram_chat_id', 'Telegram Chat ID'),
        ('telegram_topic_id', 'Telegram Topic ID'),
        ('telegram_proxy_url', 'Telegram 代理'),
    ):
        if plain_key in data:
            val_text = _setting_text(data[plain_key], plain_label, errors)
            if val_text is not None:
                stage_plain(plain_key, val_text)
                updated.append(plain_label)

    if 'smtp_port' in data:
        try:
            smtp_port = _setting_int(data['smtp_port'])
            if smtp_port <= 0 or smtp_port > 65535:
                errors.append('SMTP 端口无效')
            else:
                stage_plain('smtp_port', str(smtp_port))
                updated.append('SMTP 端口')
        except (TypeError, ValueError):
            errors.append('SMTP 端口必须是数字')

    for enc_key, enc_label in (
        ('smtp_password', 'SMTP 密码'),
        ('telegram_bot_token', 'Telegram Bot Token'),
        ('wecom_webhook_url', '企业微信 Webhook'),
    ):
        if _is_truthy_clear_flag(data.get(f'clear_{enc_key}')):
            stage_encrypted(enc_key, '')
            updated.append(f'{enc_label}（已清空）')
        elif enc_key in data:
            val_text = _setting_text(data[enc_key], enc_label, errors)
            if val_text:
                if enc_key == 'wecom_webhook_url':
                    wecom_err = _validate_wecom_webhook_url(val_text)
                    if wecom_err:
                        errors.append(wecom_err)
                        continue
                stage_encrypted(enc_key, val_text)
                updated.append(enc_label)

    if 'smtp_provider' in data:
        raw_smtp_provider = _setting_text(data['smtp_provider'], 'SMTP 邮箱类型', errors)
        if raw_smtp_provider is not None:
            smtp_provider = normalize_smtp_forward_provider(raw_smtp_provider)
            if raw_smtp_provider.lower() not in SMTP_FORWARD_PROVIDERS:
                errors.append('SMTP 邮箱类型无效')
            else:
                stage_plain('smtp_provider', smtp_provider)
                updated.append('SMTP 邮箱类型')

    if 'smtp_use_tls' in data:
        stage_plain('smtp_use_tls', normalize_bool_setting_value(data['smtp_use_tls']))
        updated.append('SMTP TLS')

    if 'smtp_use_ssl' in data:
        stage_plain('smtp_use_ssl', normalize_bool_setting_value(data['smtp_use_ssl']))
        updated.append('SMTP SSL')

    if feishu_draft:
        if 'webhook_url' in feishu_draft or feishu_draft.get('clear_webhook'):
            stage_encrypted('feishu_webhook_url', feishu_config.get('webhook_url', ''))
        if feishu_draft.get('sign_secret') or feishu_draft.get('clear_sign_secret'):
            stage_encrypted('feishu_sign_secret', feishu_config.get('sign_secret', ''))
        updated.append('飞书配置')

    if 'webdav_backup_enabled' in data:
        enabled = normalize_bool_setting_value(data['webdav_backup_enabled'])
        stage_plain('webdav_backup_enabled', enabled)
        updated.append('WebDAV 备份开关')

    if 'webdav_backup_url' in data:
        webdav_url = _setting_text(data['webdav_backup_url'], 'WebDAV 目录 URL', errors)
        if webdav_url is not None:
            if webdav_url:
                webdav_err = _validate_http_ssrf_url(webdav_url, 'WebDAV 目录 URL')
                if webdav_err:
                    errors.append(webdav_err)
                else:
                    stage_plain('webdav_backup_url', webdav_url)
                    updated.append('WebDAV 目录 URL')
            else:
                stage_plain('webdav_backup_url', '')
                updated.append('WebDAV 目录 URL')

    if 'webdav_backup_username' in data:
        webdav_user = _setting_text(data['webdav_backup_username'], 'WebDAV 用户名', errors)
        if webdav_user is not None:
            stage_plain('webdav_backup_username', webdav_user)
            updated.append('WebDAV 用户名')

    if data.get('webdav_backup_clear_password'):
        stage_encrypted('webdav_backup_password', '')
        updated.append('WebDAV 密码')
    elif 'webdav_backup_password' in data:
        incoming_webdav_password = _setting_text(data['webdav_backup_password'], 'WebDAV 密码', errors)
        if incoming_webdav_password:
            stage_encrypted('webdav_backup_password', incoming_webdav_password)
            updated.append('WebDAV 密码')

    if 'webdav_backup_cron' in data:
        cron_expr = _setting_text(data['webdav_backup_cron'], 'WebDAV 备份 Cron', errors)
        if cron_expr is not None:
            backup_timezone = normalize_app_timezone_name(str(data.get('app_timezone') or get_app_timezone()).strip(), get_app_timezone())
            cron_error = validate_five_field_cron_expression_for_timezone(cron_expr, backup_timezone)
            if cron_error:
                errors.append(cron_error)
            else:
                stage_plain('webdav_backup_cron', cron_expr)
                updated.append('WebDAV 备份 Cron')

    if errors:
        return jsonify({'success': False, 'error': '；'.join(errors)})

    if retire_legacy_after_save:
        stage_plain('enable_scheduled_refresh', 'false')
        stage_plain(REFRESH_LEGACY_RETIRED_SETTING, 'true')
        if stored_refresh_mode == 'legacy':
            stage_plain('refresh_strategy_mode', 'disabled')
        if not already_retired:
            updated.append('旧刷新策略已关闭')

    if not staged_settings and not updated:
        return jsonify({'success': False, 'error': '没有需要更新的设置'})

    db = get_db()
    try:
        db.execute('BEGIN IMMEDIATE')
        for key, value in staged_settings:
            db.execute(SETTING_UPSERT_SQL, (key, value))
        db.commit()
    except Exception as exc:
        db.rollback()
        return jsonify({'success': False, 'error': f'保存设置失败：{str(exc)}'}), 500

    if pending_retention_cache_value is not None:
        set_normal_mail_local_retention_enabled_cache(pending_retention_cache_value)
    if pending_skin_id:
        clear_skin_error(pending_skin_id)
    if pending_new_session_version:
        session['logged_in'] = True
        session.permanent = True
        bind_login_session_version(pending_new_session_version)

    forwarding_keys = {
        'forward_channels', 'forward_keywords', 'feishu_clear_sign_secret', 'feishu_clear_webhook',
        'clear_smtp_password', 'clear_telegram_bot_token', 'clear_wecom_webhook_url',
    } | {
        key for mapping in forwarding_store.LEGACY_FIELDS.values() for key in mapping.values()
    }
    if forwarding_keys.intersection(data):
        sync_legacy_forwarding()

    if (forwarding_keys | {
        'forward_check_interval_seconds',
        'forward_check_interval_minutes',
        'app_timezone',
    }).intersection(data):
        reload_forwarding_job()

    if {
        'refresh_interval_days', 'refresh_cron', 'use_cron_schedule',
        'enable_scheduled_refresh', 'app_timezone',
    }.intersection(data):
        reload_token_refresh_job()

    if {
        'webdav_backup_enabled', 'webdav_backup_url', 'webdav_backup_username',
        'webdav_backup_password', 'webdav_backup_clear_password', 'webdav_backup_cron', 'app_timezone',
    }.intersection(data):
        reload_webdav_backup_job()

    if updated:
        return jsonify({'success': True, 'message': f'已更新：{", ".join(updated)}'})
    return jsonify({'success': False, 'error': '没有需要更新的设置'})


# ==================== 皮肤管理 API ====================

@app.route('/api/skins', methods=['GET'])
@login_required
def api_list_skins():
    return jsonify({
        'success': True,
        **get_skin_settings_payload(),
    })


@app.route('/api/skins/<skin_id>/activate', methods=['POST'])
@login_required
def api_activate_skin(skin_id):
    success, error, skin = set_active_skin(skin_id)
    if not success:
        return jsonify({'success': False, 'error': error or '启用皮肤失败'})
    return jsonify({
        'success': True,
        'message': '皮肤已启用',
        'active_skin': skin,
        'asset_hash': get_active_skin_asset_hash(),
    })


@app.route('/api/skins/upload', methods=['POST'])
@login_required
def api_upload_skin():
    uploaded_file = request.files.get('skin') or request.files.get('file')
    try:
        skin = install_uploaded_skin_file(uploaded_file)
    except SkinValidationError as exc:
        return jsonify({'success': False, 'error': str(exc)})
    except Exception as exc:
        return jsonify({'success': False, 'error': f'安装上传皮肤失败: {sanitize_error_details(str(exc))}'})

    return jsonify({
        'success': True,
        'message': '皮肤已安装',
        'skin': skin,
    })


@app.route('/api/skins/git/install', methods=['POST'])
@login_required
def api_install_git_skin():
    data = request.get_json(silent=True) or {}
    try:
        skin = install_git_skin_package(data.get('git_url'), data.get('git_ref', ''))
    except SkinValidationError as exc:
        return jsonify({'success': False, 'error': str(exc)})
    except subprocess.TimeoutExpired:
        return jsonify({'success': False, 'error': '拉取 Git 皮肤超时'})
    except Exception as exc:
        return jsonify({'success': False, 'error': f'安装 Git 皮肤失败: {sanitize_error_details(str(exc))}'})

    return jsonify({
        'success': True,
        'message': 'Git 皮肤已安装',
        'skin': skin,
    })


@app.route('/api/skins/<skin_id>/git/update', methods=['POST'])
@login_required
def api_update_git_skin(skin_id):
    try:
        skin = update_git_skin_package(skin_id)
    except SkinValidationError as exc:
        return jsonify({'success': False, 'error': str(exc)})
    except subprocess.TimeoutExpired:
        return jsonify({'success': False, 'error': '更新 Git 皮肤超时'})
    except Exception as exc:
        return jsonify({'success': False, 'error': f'更新 Git 皮肤失败: {sanitize_error_details(str(exc))}'})

    return jsonify({
        'success': True,
        'message': 'Git 皮肤已更新',
        'skin': skin,
    })


@app.route('/api/skins/<skin_id>', methods=['DELETE'])
@login_required
def api_delete_skin(skin_id):
    success, error = delete_custom_skin(skin_id)
    if not success:
        return jsonify({'success': False, 'error': error or '删除皮肤失败'})
    return jsonify({'success': True, 'message': '皮肤已删除'})


# ==================== 多对外 API Key 管理 API ====================

def _no_store_json(payload: Dict[str, Any], status_code: int = 200):
    response = make_response(jsonify(payload), status_code)
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    return response


@app.route('/api/external-api-keys', methods=['GET'])
@login_required
def api_list_external_api_keys():
    """获取全部独立对外 API Key 列表（需 Web 登录）。"""
    return _no_store_json({'success': True, 'keys': list_external_api_keys()})


@app.route('/api/external-api-keys', methods=['POST'])
@login_required
def api_create_external_api_key():
    """创建新的独立对外 API Key（支持按 Key 独立配置权限、允许分组与允许邮箱后缀）。"""
    data = get_request_json_dict()
    if data is None:
        return _no_store_json({'success': False, 'error': '请求体必须为 JSON 对象'}, 400)
    try:
        item = create_external_api_key(data)
    except ValueError as exc:
        return _no_store_json({'success': False, 'error': str(exc)}, 400)
    except Exception:
        app.logger.exception('创建对外 API Key 失败')
        return _no_store_json({'success': False, 'error': '创建对外 API Key 失败，请稍后重试'}, 500)

    log_audit(
        'create',
        'external_api_key',
        str(item['id']),
        f"创建对外 API Key '{item['name']}'（permission={item['permission']}，"
        f"restrict_groups={item['restrict_groups']}，groups={item['allowed_group_ids']}，"
        f"suffixes={item['allowed_suffixes'] or '不限'}）",
    )
    return _no_store_json({'success': True, 'message': '已创建 API Key', 'key': item})


@app.route('/api/external-api-keys/<int:key_id>', methods=['PUT'])
@login_required
def api_update_external_api_key(key_id):
    """更新指定 ID 的独立对外 API Key。"""
    data = get_request_json_dict()
    if data is None:
        return _no_store_json({'success': False, 'error': '请求体必须为 JSON 对象'}, 400)
    try:
        item = update_external_api_key(key_id, data)
    except ValueError as exc:
        return _no_store_json({'success': False, 'error': str(exc)}, 400)
    except Exception:
        app.logger.exception('更新对外 API Key 失败')
        return _no_store_json({'success': False, 'error': '更新对外 API Key 失败，请稍后重试'}, 500)

    if not item:
        return _no_store_json({'success': False, 'error': 'API Key 不存在'}, 404)

    log_audit(
        'update',
        'external_api_key',
        str(item['id']),
        f"更新对外 API Key '{item['name']}'（enabled={item['enabled']}，permission={item['permission']}，"
        f"restrict_groups={item['restrict_groups']}，groups={item['allowed_group_ids']}，"
        f"suffixes={item['allowed_suffixes'] or '不限'}）",
    )
    return _no_store_json({'success': True, 'message': 'API Key 已更新', 'key': item})


@app.route('/api/external-api-keys/<int:key_id>', methods=['DELETE'])
@login_required
def api_delete_external_api_key(key_id):
    """删除指定 ID 的独立对外 API Key。"""
    try:
        deleted = delete_external_api_key(key_id)
    except Exception:
        app.logger.exception('删除对外 API Key 失败')
        return _no_store_json({'success': False, 'error': '删除对外 API Key 失败，请稍后重试'}, 500)

    if not deleted:
        return _no_store_json({'success': False, 'error': 'API Key 不存在'}, 404)

    log_audit(
        'delete',
        'external_api_key',
        str(key_id),
        f"删除对外 API Key '{deleted['name']}'",
    )
    return _no_store_json({'success': True, 'message': 'API Key 已删除'})


# ==================== 对外 API ====================

@app.route('/api/external/emails', methods=['GET'])
@csrf_exempt
@api_key_required
def api_external_get_emails():
    """对外 API：通过 API Key 获取邮件列表"""
    email_addr = get_query_arg_preserve_plus('email', '').strip()
    folder = request.args.get('folder', 'inbox').strip().lower()
    skip = parse_non_negative_int(request.args.get('skip', 0), 0)
    top = min(parse_non_negative_int(request.args.get('top', 20), 20), 50)

    if not email_addr:
        return jsonify({'success': False, 'error': '缺少 email 参数'}), 400

    # 验证 folder 参数
    valid_folders = ['inbox', 'junkemail']
    if folder not in valid_folders:
        return jsonify({'success': False, 'error': f'folder 参数无效，支持: {", ".join(valid_folders)}'}), 400

    account = resolve_account_for_email_api(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '邮箱账号不存在'}), 404
    allowed, deny_reason = check_external_api_account_access(account, email_addr=email_addr)
    if not allowed:
        return jsonify({'success': False, 'error': deny_reason, 'code': 'EXTERNAL_API_SCOPE_DENIED'}), 403

    # 获取代理设置：账号级配置优先，未配置时继承分组代理
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)

    # 收集所有错误信息
    all_errors = {}

    # 1. 尝试 Graph API
    graph_result = get_emails_graph(
        account['client_id'],
        account['refresh_token'],
        folder,
        skip,
        top,
        proxy_url,
        fallback_proxy_urls,
        account=account,
    )
    if graph_result.get('success'):
        emails = graph_result.get('emails', [])
        formatted = [format_graph_email_item(e, folder) for e in emails]
        return jsonify({
            'success': True,
            'emails': formatted,
            'method': 'Graph API',
            'has_more': bool(top > 0 and len(formatted) >= top)
        })
    else:
        graph_error = graph_result.get('error')
        all_errors['graph'] = graph_error
        if isinstance(graph_error, dict) and graph_error.get('type') in ('ProxyError', 'ConnectionError'):
            return jsonify({'success': False, 'error': '账号代理或分组代理连接失败', 'details': all_errors})

    # 2. 尝试新版 IMAP
    imap_new_result = get_emails_imap_with_server(
        account['email'], account['client_id'], account['refresh_token'],
        folder, skip, top, IMAP_SERVER_NEW, proxy_url, fallback_proxy_urls,
        account_record=account,
    )
    if imap_new_result.get('success'):
        return jsonify({
            'success': True,
            'emails': imap_new_result.get('emails', []),
            'method': 'IMAP (New)',
            'has_more': False
        })
    else:
        all_errors['imap_new'] = imap_new_result.get('error')

    # 3. 尝试旧版 IMAP
    imap_old_result = get_emails_imap_with_server(
        account['email'], account['client_id'], account['refresh_token'],
        folder, skip, top, IMAP_SERVER_OLD, proxy_url, fallback_proxy_urls,
        account_record=account,
    )
    if imap_old_result.get('success'):
        return jsonify({
            'success': True,
            'emails': imap_old_result.get('emails', []),
            'method': 'IMAP (Old)',
            'has_more': False
        })
    else:
        all_errors['imap_old'] = imap_old_result.get('error')

    return jsonify({'success': False, 'error': '无法获取邮件，所有方式均失败', 'details': all_errors})


@app.route('/api/external/outlook/upload', methods=['POST'])
@csrf_exempt
@api_key_write_required
def api_external_upload_outlook():
    """对外 API：上传 Outlook 邮箱账号密码到上传表（默认未授权）。

    支持单条 {email, password, remark?} 或批量 {accounts: [...]}。
    """
    data = request.get_json(silent=True) or {}

    raw_accounts = data.get('accounts')
    if isinstance(raw_accounts, list) and raw_accounts:
        items = [
            {
                'email': item.get('email', ''),
                'password': item.get('password', ''),
                'remark': item.get('remark', ''),
            }
            for item in raw_accounts
            if isinstance(item, dict)
        ]
    elif data.get('email'):
        items = [{
            'email': data.get('email', ''),
            'password': data.get('password', ''),
            'remark': data.get('remark', ''),
        }]
    else:
        return jsonify({'success': False, 'error': '请求体需包含 email/password 或非空 accounts 数组'}), 400

    policy = get_external_api_scope_policy()
    if policy.get('restrict_groups') and not is_group_allowed_for_external_api(DEFAULT_GROUP_ID, policy):
        return jsonify({
            'success': False,
            'error': f'分组 {DEFAULT_GROUP_ID} 未授权给对外 API 上传调用',
            'code': 'EXTERNAL_API_SCOPE_DENIED',
        }), 403
    if policy.get('allowed_suffixes'):
        blocked_emails = [
            str(item.get('email') or '').strip()
            for item in items
            if str(item.get('email') or '').strip()
            and not is_email_suffix_allowed_for_external_api(str(item.get('email') or ''), policy)
        ]
        if blocked_emails:
            return jsonify({
                'success': False,
                'error': '部分或全部上传邮箱的后缀未在对外 API 允许调用的后缀白名单中',
                'code': 'EXTERNAL_API_SCOPE_DENIED',
                'blocked_count': len(blocked_emails),
            }), 403

    summary = add_upload_accounts_bulk(items)
    return jsonify({'success': True, **summary})


@app.route('/api/outlook-upload-accounts', methods=['GET'])
@login_required
def api_list_outlook_upload_accounts():
    """分页查询外部上传的 Outlook 账号，供前端弹框表格展示。"""
    page = parse_positive_int(request.args.get('page', 1), 1)
    page_size = parse_positive_int(
        request.args.get('page_size', UPLOAD_ACCOUNTS_API_DEFAULT_PAGE_SIZE),
        UPLOAD_ACCOUNTS_API_DEFAULT_PAGE_SIZE,
        UPLOAD_ACCOUNTS_MAX_PAGE_SIZE,
    )
    keyword = str(request.args.get('keyword', '') or '').strip()
    auth_status = str(request.args.get('auth_status', 'all') or 'all').strip().lower()
    result = query_upload_accounts_page(
        page=page,
        page_size=page_size,
        keyword=keyword,
        auth_status=auth_status,
    )
    return jsonify({'success': True, **result})


@app.route('/api/outlook-upload-accounts', methods=['POST'])
@login_required
def api_add_outlook_upload_account():
    """添加单个外部上传的 Outlook 账号。"""
    data = request.get_json(silent=True) or {}
    email = str(data.get('email', '') or '').strip()
    password = str(data.get('password', '') or '').strip()
    remark = str(data.get('remark', '') or '').strip()
    group_id = data.get('group_id')
    proxy_url = str(data.get('proxy_url', '') or '').strip()
    tag_ids = data.get('tag_ids')

    if not email:
        return jsonify({'success': False, 'error': '邮箱不能为空'}), 400
    if not password:
        return jsonify({'success': False, 'error': '密码不能为空'}), 400

    result = add_upload_account(
        email,
        password,
        remark,
        group_id=group_id,
        proxy_url=proxy_url,
        tag_ids=tag_ids,
    )
    db = get_db()
    db.commit()

    if result['status'] == 'added':
        return jsonify({'success': True, 'message': '添加成功', 'account': result})
    elif result['status'] == 'duplicate':
        return jsonify({'success': False, 'error': '该邮箱已存在'}), 400
    else:
        return jsonify({'success': False, 'error': '邮箱格式无效'}), 400


@app.route('/api/outlook-upload-accounts/<int:account_id>', methods=['PUT'])
@login_required
def api_update_outlook_upload_account(account_id):
    """更新指定 ID 的外部上传账号（邮箱 / 密码 / 备注）。

    请求体字段都可选；password 留空表示保持原密码；email/remark 不传入则保持原值。
    """
    data = request.get_json(silent=True) or {}
    email = data.get('email')
    password = data.get('password')
    remark = data.get('remark')

    if email is not None:
        email = str(email).strip()
    if password is not None:
        password = str(password)
    if remark is not None:
        remark = str(remark).strip()

    result = update_upload_account(
        account_id,
        email=email,
        password=password,
        remark=remark,
    )
    status = result.get('status')
    if status == 'updated':
        db = get_db()
        db.commit()
        return jsonify({'success': True, 'message': '修改成功', 'account': result})
    if status == 'not_found':
        return jsonify({'success': False, 'error': '账号不存在'}), 404
    if status == 'duplicate':
        return jsonify({'success': False, 'error': '该邮箱已存在'}), 400
    if status == 'invalid':
        return jsonify({'success': False, 'error': '邮箱格式无效'}), 400
    return jsonify({'success': False, 'error': '修改失败'}), 400


@app.route('/api/outlook-upload-accounts/<int:account_id>', methods=['DELETE'])
@login_required
def api_delete_outlook_upload_account(account_id):
    """删除指定 ID 的外部上传账号。"""
    success = delete_upload_account(account_id)
    if success:
        db = get_db()
        db.commit()
        return jsonify({'success': True, 'message': '删除成功'})
    else:
        return jsonify({'success': False, 'error': '账号不存在'}), 404


@app.route('/api/outlook-upload-accounts/batch-delete', methods=['POST'])
@login_required
def api_batch_delete_outlook_upload_accounts():
    """批量删除 Outlook 上传账号。"""
    data = request.get_json(silent=True) or {}
    account_ids = normalize_account_ids(data.get('account_ids') or [])
    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要删除的账号'}), 400

    summary = delete_upload_accounts_bulk(account_ids)
    get_db().commit()
    return jsonify({
        'success': True,
        'message': f"已删除 {summary['deleted']} 个账号",
        **summary,
    })


@app.route('/api/outlook-upload-accounts/export-selected', methods=['POST'])
@login_required
def api_export_selected_upload_accounts():
    """导出选中的 Outlook 上传账号为 TXT 文件（需要二次验证）"""
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify({'success': False, 'error': '请求体必须为 JSON 对象'}), 400
    account_ids = normalize_account_ids(data.get('account_ids') or [])
    verify_token = str(
        data.get('verify_token') or request.headers.get('X-Export-Verify-Token') or ''
    ).strip()

    # 检查二次验证token（加锁原子消费并校验 IP 与会话绑定）
    _token_data, verify_error = _consume_export_verify_token(verify_token)
    if verify_error:
        return verify_error

    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要导出的账号'}), 400

    # 查询上传账号（按 500 分片防止超出 SQLite 变量上限）
    db = get_db()
    rows = []
    for chunk_ids in chunk_account_ids(account_ids, 500):
        placeholders = ','.join('?' * len(chunk_ids))
        rows.extend(
            db.execute(
                f'''SELECT u.id, u.email, u.password,
                           COALESCE(a.client_id, '') AS client_id,
                           COALESCE(a.refresh_token, '') AS refresh_token
                    FROM outlook_upload_accounts u
                    LEFT JOIN accounts a ON LOWER(a.email) = LOWER(u.email) AND a.account_type = 'outlook'
                    WHERE u.id IN ({placeholders})''',
                chunk_ids,
            ).fetchall()
        )

    if not rows:
        return jsonify({'success': False, 'error': '选中的账号不存在或没有可导出的上传账号'})

    # 格式化导出内容
    lines = []
    for row in rows:
        email = str(row['email'] or '')
        password = get_upload_account_plain_password(row, tolerate_decrypt_error=True)
        client_id = str(row['client_id'] or '')
        # refresh_token 在库中以 'enc:' 密文存储；导出必须解密成明文，否则外部
        # 消费方拿到的是无法使用的密文。与 password 一致：解密失败时留空而不是
        # 把密文泄漏到导出文件里。
        try:
            refresh_token = decrypt_data(str(row['refresh_token'] or ''))
        except RuntimeError:
            refresh_token = ''
        lines.append(f"{email}----{password}----{client_id}----{refresh_token}")

    content = '\n'.join(lines)

    log_audit(
        'export',
        'selected_upload_accounts',
        ','.join(map(str, account_ids)),
        f"导出选中的 {len(rows)} 个上传账号"
    )

    from datetime import datetime
    from urllib.parse import quote
    filename = f"upload_accounts_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    encoded_filename = quote(filename)

    return Response(
        content,
        mimetype='text/plain',
        headers={
            'Content-Disposition': f"attachment; filename*=UTF-8''{encoded_filename}",
            'Content-Type': 'text/plain; charset=utf-8'
        }
    )


def _queue_formal_account_for_auto_auth(account_id: int) -> Dict[str, Any]:
    """将单个正式账号加入自动授权队列；返回结果字典（含 success）。"""
    account = get_account_by_id(account_id)
    if not account:
        return {
            'success': False,
            'account_id': account_id,
            'error': '账号不存在',
            'error_code': 'ACCOUNT_NOT_FOUND',
        }

    account_type = str(account.get('account_type') or 'outlook').lower()
    if account_type in ('imap', 'freemail'):
        return {
            'success': False,
            'account_id': account_id,
            'email': str(account.get('email') or ''),
            'error': 'Freemail 域名邮箱不支持加入 Outlook 自动化授权' if account_type == 'freemail' else 'IMAP 账号不支持加入 Outlook 自动化授权',
            'error_code': 'ACCOUNT_AUTO_AUTH_UNSUPPORTED',
        }

    email = str(account.get('email') or '').strip()
    raw_password = account.get('password')
    password = str(raw_password) if raw_password is not None else ''
    if not email or not password or password.startswith('enc:'):
        return {
            'success': False,
            'account_id': account_id,
            'email': email,
            'error': '账号密码为空或无法解密，请先在编辑中设置密码',
            'error_code': 'ACCOUNT_PASSWORD_MISSING',
        }

    remark = str(account.get('remark') or '').strip()
    group_id = account.get('group_id') or DEFAULT_GROUP_ID
    proxy_url = str(account.get('proxy_url') or '').strip()
    tag_ids = [tag.get('id') for tag in get_account_tags(account_id)]
    result = upsert_upload_account_for_auto_auth(
        email,
        password,
        remark,
        group_id=group_id,
        proxy_url=proxy_url,
        tag_ids=tag_ids,
    )
    if result['status'] == 'invalid':
        return {
            'success': False,
            'account_id': account_id,
            'email': email,
            'error': '邮箱或密码无效，无法加入自动授权',
            'error_code': 'ACCOUNT_AUTO_AUTH_INVALID',
        }

    return {
        'success': True,
        'account_id': account_id,
        'upload_account_id': result['id'],
        'email': result['email'],
        'status': result['status'],
    }


@app.route('/api/accounts/<int:account_id>/outlook-auto-auth', methods=['POST'])
@login_required
def api_queue_account_for_outlook_auto_auth(account_id):
    """将已有 Outlook 正式账号加入 Outlook 自动化授权队列。

    从服务端读取正式账号邮箱和密码，调用显式重新入队 helper 写入
    outlook_upload_accounts。不返回密码。
    """
    result = _queue_formal_account_for_auto_auth(account_id)
    if not result.get('success'):
        error_code = result.get('error_code') or 'ACCOUNT_AUTO_AUTH_FAILED'
        status_code = 404 if error_code == 'ACCOUNT_NOT_FOUND' else 400
        return jsonify({
            'success': False,
            'error': build_error_payload(
                error_code,
                result.get('error') or '加入自动授权失败',
                'NotFoundError' if status_code == 404 else 'ValidationError',
                status_code,
                f"account_id={account_id}",
            ),
        }), status_code

    get_db().commit()
    return jsonify({
        'success': True,
        'message': '已加入自动授权' if result['status'] == 'added' else '已重新加入自动授权',
        'upload_account_id': result['upload_account_id'],
        'email': result['email'],
        'status': result['status'],
    })


@app.route('/api/accounts/batch-outlook-auto-auth', methods=['POST'])
@login_required
def api_batch_queue_accounts_for_outlook_auto_auth():
    """批量将正式 Outlook 账号加入自动化授权队列。"""
    data = request.get_json(silent=True) or {}
    account_ids = normalize_account_ids(data.get('account_ids') or [])
    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要加入自动授权的账号'}), 400

    results: List[Dict[str, Any]] = []
    added = updated = failed = 0
    for account_id in account_ids:
        outcome = _queue_formal_account_for_auto_auth(account_id)
        results.append(outcome)
        if not outcome.get('success'):
            failed += 1
            continue
        if outcome.get('status') == 'updated':
            updated += 1
        else:
            added += 1

    get_db().commit()
    return jsonify({
        'success': True,
        'message': f'已处理 {len(account_ids)} 个账号：新增 {added}，重新入队 {updated}，失败 {failed}',
        'total': len(account_ids),
        'added': added,
        'updated': updated,
        'failed': failed,
        'results': results,
    })
