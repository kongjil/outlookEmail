"""Database schema and encrypted state management for native Freemail integration."""

import json
import logging
import re
import sqlite3
from typing import Any, Dict, List, Optional
from urllib.parse import urlparse

from outlook_web.database import insert_id, is_postgres, recoverable_write, table_info

_LOGGER = logging.getLogger(__name__)
_DOMAIN_LABEL_RE = re.compile(r'^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$')


def init_freemail_schema(db) -> None:
    """Initialize Freemail tables and accounts.freemail_instance_id column (SQLite & PostgreSQL)."""
    db.execute(
        '''
        CREATE TABLE IF NOT EXISTS freemail_instances (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL DEFAULT '',
            base_url TEXT UNIQUE NOT NULL,
            admin_token_enc TEXT NOT NULL DEFAULT '',
            group_id INTEGER,
            enabled INTEGER NOT NULL DEFAULT 1,
            catch_all_enabled INTEGER NOT NULL DEFAULT 1,
            domains_json TEXT NOT NULL DEFAULT '[]',
            root_zone TEXT NOT NULL DEFAULT '',
            last_synced_at TIMESTAMP,
            last_sync_status TEXT NOT NULL DEFAULT 'idle',
            last_sync_message TEXT NOT NULL DEFAULT '',
            remote_total_mailboxes INTEGER NOT NULL DEFAULT 0,
            remark TEXT NOT NULL DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(group_id) REFERENCES groups(id) ON DELETE SET NULL
        )
        '''
    )
    account_columns = {row[1] for row in table_info(db, 'accounts')}
    if account_columns and 'freemail_instance_id' not in account_columns:
        db.execute('ALTER TABLE accounts ADD COLUMN freemail_instance_id INTEGER DEFAULT NULL')
    if account_columns:
        db.execute('CREATE INDEX IF NOT EXISTS idx_accounts_freemail_instance ON accounts(freemail_instance_id)')
    if is_postgres(db):
        db.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_freemail_instances_base_url_ci ON freemail_instances(LOWER(base_url))')


def normalize_freemail_base_url(raw_url: Any, *, ssrf_checker=None) -> str:
    """Validate and normalize Freemail base URL (e.g. https://freemail.959298.xyz)."""
    text = str(raw_url or '').strip().rstrip('/')
    if not text:
        raise ValueError('Freemail 服务地址不能为空')
    if not text.lower().startswith(('https://', 'http://')):
        text = 'https://' + text
    parsed = urlparse(text)
    if parsed.scheme not in ('http', 'https') or not parsed.hostname:
        raise ValueError('Freemail 服务地址必须为有效的 http(s) URL')
    if parsed.username is not None or parsed.password is not None:
        raise ValueError('Freemail 服务地址不能包含认证信息')
    if parsed.query or parsed.fragment:
        raise ValueError('Freemail 服务地址不能包含查询参数或片段')
    hostname = parsed.hostname.strip().lower().rstrip('.')
    if '.' not in hostname:
        raise ValueError('Freemail 服务地址域名无效')
    if callable(ssrf_checker) and ssrf_checker(hostname):
        raise ValueError('Freemail 服务地址不允许指向内网或回环地址')
    try:
        port = parsed.port
    except ValueError:
        raise ValueError('Freemail 服务地址端口无效') from None
    netloc = f'{hostname}:{port}' if port else hostname
    path = parsed.path.rstrip('/')
    return f'{parsed.scheme.lower()}://{netloc}{path}'


def normalize_single_domain(raw_value: Any, *, allow_wildcard: bool = False) -> str:
    """Validate and normalize a single DNS domain (optionally with leading `*.`)."""
    token = str(raw_value or '').strip().lower().lstrip('@')
    if not token:
        return ''
    is_wildcard = False
    if token.startswith('*.'):
        if not allow_wildcard:
            return ''
        is_wildcard = True
        token = token[2:]
    token = token.lstrip('.').rstrip('.')
    if not token or len(token) > 253 or '.' not in token:
        return ''
    labels = token.split('.')
    if any(not _DOMAIN_LABEL_RE.fullmatch(label) for label in labels):
        return ''
    return f'*.{token}' if is_wildcard else token


def normalize_root_zone(raw_value: Any, *, strict: bool = False) -> str:
    """Normalize and validate a root zone domain (empty allowed when unset)."""
    raw = str(raw_value or '').strip()
    if not raw:
        return ''
    normalized = normalize_single_domain(raw, allow_wildcard=False)
    if not normalized:
        if strict:
            raise ValueError('根域名格式无效，请填写合法的多段域名（如 example.com）')
        return ''
    return normalized


def normalize_domain_list(raw_domains: Any, *, allow_wildcard: bool = False) -> List[str]:
    """Normalize deduplicated lowercase domain list while preserving order."""
    if raw_domains is None:
        return []
    if isinstance(raw_domains, str):
        text = raw_domains.strip()
        if not text:
            return []
        if text.startswith('['):
            try:
                raw_items = json.loads(text)
            except Exception:
                raw_items = [text]
        else:
            raw_items = [part for part in text.replace('\n', ',').split(',')]
    elif isinstance(raw_domains, (list, tuple, set)):
        raw_items = list(raw_domains)
    else:
        return []

    result: List[str] = []
    seen = set()
    for item in raw_items:
        if isinstance(item, dict):
            item = item.get('domain') or item.get('name') or ''
        token = normalize_single_domain(item, allow_wildcard=allow_wildcard)
        if not token or token in seen:
            continue
        seen.add(token)
        result.append(token)
    return result


class FreemailStore:
    """Data access layer for Freemail instances and synced local accounts."""

    def __init__(self, db, cipher):
        self.db = db
        self.cipher = cipher

    def seal_token(self, token: str) -> str:
        raw = str(token or '').strip()
        if not raw:
            return ''
        if raw.startswith('enc:'):
            return raw
        return 'enc:' + self.cipher.encrypt(raw.encode('utf-8')).decode('utf-8')

    def unseal_token(self, sealed: str) -> str:
        raw = str(sealed or '').strip()
        if not raw:
            return ''
        if not raw.startswith('enc:'):
            return raw
        try:
            return self.cipher.decrypt(raw[4:].encode('utf-8')).decode('utf-8').strip()
        except Exception:
            raise ValueError('Freemail 管理员 Token 无法解密，请重新保存') from None

    def _local_count_map(self) -> Dict[int, int]:
        rows = self.db.execute(
            '''
            SELECT freemail_instance_id, COUNT(*) AS cnt
            FROM accounts
            WHERE account_type = 'freemail' AND freemail_instance_id IS NOT NULL
            GROUP BY freemail_instance_id
            '''
        ).fetchall()
        return {int(row['freemail_instance_id']): int(row['cnt'] or 0) for row in rows}

    def _group_map(self) -> Dict[int, Dict[str, Any]]:
        rows = self.db.execute('SELECT id, name, color, is_system FROM groups').fetchall()
        return {int(row['id']): dict(row) for row in rows}

    def serialize_instance(
        self,
        row: Any,
        *,
        local_counts: Optional[Dict[int, int]] = None,
        group_map: Optional[Dict[int, Dict[str, Any]]] = None,
        include_secret: bool = False,
    ) -> Dict[str, Any]:
        item = dict(row)
        inst_id = int(item['id'])
        domains = normalize_domain_list(item.get('domains_json'))
        gid = item.get('group_id')
        g_info = (group_map or self._group_map()).get(int(gid)) if gid else None
        counts = local_counts if local_counts is not None else self._local_count_map()
        result: Dict[str, Any] = {
            'id': inst_id,
            'name': str(item.get('name') or '').strip(),
            'base_url': str(item.get('base_url') or '').strip(),
            'token_configured': bool(str(item.get('admin_token_enc') or '').strip()),
            'group_id': int(gid) if gid else None,
            'group_name': str(g_info.get('name') or '') if g_info else '',
            'group_color': str(g_info.get('color') or '#0d9488') if g_info else '#0d9488',
            'enabled': bool(int(item.get('enabled') if item.get('enabled') is not None else 1)),
            'catch_all_enabled': bool(int(item.get('catch_all_enabled') if item.get('catch_all_enabled') is not None else 1)),
            'domains': domains,
            'domain_count': len(domains),
            'root_zone': normalize_root_zone(item.get('root_zone'), strict=False),
            'last_synced_at': str(item.get('last_synced_at') or ''),
            'last_sync_status': str(item.get('last_sync_status') or 'idle'),
            'last_sync_message': str(item.get('last_sync_message') or ''),
            'remote_total_mailboxes': int(item.get('remote_total_mailboxes') or 0),
            'local_mailbox_count': counts.get(inst_id, 0),
            'remark': str(item.get('remark') or ''),
            'created_at': str(item.get('created_at') or ''),
            'updated_at': str(item.get('updated_at') or ''),
        }
        if include_secret:
            result['admin_token'] = self.unseal_token(item.get('admin_token_enc') or '')
        return result

    def list_instances(self, *, include_disabled: bool = True, include_secret: bool = False) -> List[Dict[str, Any]]:
        sql = 'SELECT * FROM freemail_instances'
        if not include_disabled:
            sql += ' WHERE enabled = 1'
        sql += ' ORDER BY id ASC'
        rows = self.db.execute(sql).fetchall()
        counts = self._local_count_map()
        gmap = self._group_map()
        return [
            self.serialize_instance(row, local_counts=counts, group_map=gmap, include_secret=include_secret)
            for row in rows
        ]

    def get_instance(self, instance_id: int, *, include_secret: bool = False) -> Optional[Dict[str, Any]]:
        row = self.db.execute('SELECT * FROM freemail_instances WHERE id = ? LIMIT 1', (int(instance_id),)).fetchone()
        if not row:
            return None
        return self.serialize_instance(row, include_secret=include_secret)

    def require_instance(self, instance_id: int, *, include_secret: bool = False) -> Dict[str, Any]:
        inst = self.get_instance(instance_id, include_secret=include_secret)
        if not inst:
            raise ValueError('Freemail 实例不存在')
        return inst

    def _validate_group_id(self, raw_group_id: Any) -> Optional[int]:
        if raw_group_id in (None, ''):
            return None
        if isinstance(raw_group_id, bool):
            raise ValueError('绑定分组无效')
        try:
            gid = int(raw_group_id)
        except (TypeError, ValueError):
            raise ValueError('绑定分组无效') from None
        if gid <= 0:
            raise ValueError('绑定分组无效')
        row = self.db.execute('SELECT id, name, is_system FROM groups WHERE id = ? LIMIT 1', (gid,)).fetchone()
        if not row:
            raise ValueError(f'绑定分组 {gid} 不存在')
        if int(row['is_system'] or 0) == 1 or row['name'] == '临时邮箱':
            raise ValueError('不能将 Freemail 域名邮箱绑定到系统临时邮箱分组，请选择普通分组')
        return gid

    def save_instance(
        self,
        data: Dict[str, Any],
        instance_id: Optional[int] = None,
        *,
        ssrf_checker=None,
    ) -> Dict[str, Any]:
        existing_row = (
            self.db.execute('SELECT * FROM freemail_instances WHERE id = ? LIMIT 1', (int(instance_id),)).fetchone()
            if instance_id is not None
            else None
        )
        if instance_id is not None and not existing_row:
            raise ValueError('Freemail 实例不存在')
        existing = dict(existing_row) if existing_row else {}

        name = str(data.get('name', existing.get('name', '')) or '').strip()[:80]
        if not name:
            raise ValueError('请填写 Freemail 实例名称')

        raw_url = data.get('base_url', existing.get('base_url', ''))
        base_url = normalize_freemail_base_url(raw_url, ssrf_checker=ssrf_checker)

        raw_token = data.get('admin_token')
        if data.get('clear_token') is True:
            admin_token_enc = ''
        elif raw_token is not None and str(raw_token).strip():
            admin_token_enc = self.seal_token(str(raw_token).strip())
        else:
            admin_token_enc = str(existing.get('admin_token_enc') or '')

        if not admin_token_enc:
            raise ValueError('请填写 Freemail 管理员 Token（对应 Worker 的 JWT_TOKEN）')

        if 'group_id' in data:
            group_id = self._validate_group_id(data.get('group_id'))
        else:
            group_id = existing.get('group_id')
        if group_id is None:
            group_id = 1

        enabled_val = data.get('enabled', existing.get('enabled', 1))
        enabled = 1 if bool(enabled_val) and str(enabled_val).strip().lower() not in ('0', 'false', 'no', 'off') else 0

        catch_all_val = data.get('catch_all_enabled', existing.get('catch_all_enabled', 1))
        catch_all_enabled = (
            1 if bool(catch_all_val) and str(catch_all_val).strip().lower() not in ('0', 'false', 'no', 'off') else 0
        )

        remark = str(data.get('remark', existing.get('remark', '')) or '').strip()[:300]
        domains = (
            normalize_domain_list(data.get('domains'))
            if 'domains' in data
            else normalize_domain_list(existing.get('domains_json'))
        )
        root_zone = normalize_root_zone(
            data.get('root_zone', existing.get('root_zone', '')),
            strict='root_zone' in data,
        )

        dup_sql = 'SELECT id FROM freemail_instances WHERE LOWER(base_url) = LOWER(?)'
        dup_params: List[Any] = [base_url]
        if instance_id is not None:
            dup_sql += ' AND id != ?'
            dup_params.append(int(instance_id))
        if self.db.execute(dup_sql + ' LIMIT 1', dup_params).fetchone():
            raise ValueError('相同服务地址的 Freemail 实例已存在')

        try:
            if instance_id is not None:
                old_group_id = existing.get('group_id')
                self.db.execute(
                    '''
                    UPDATE freemail_instances
                    SET name = ?, base_url = ?, admin_token_enc = ?, group_id = ?,
                        enabled = ?, catch_all_enabled = ?, domains_json = ?, root_zone = ?,
                        remark = ?, updated_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                    ''',
                    (
                        name, base_url, admin_token_enc, group_id,
                        enabled, catch_all_enabled, json.dumps(domains, ensure_ascii=False), root_zone,
                        remark, int(instance_id),
                    ),
                )
                if data.get('move_existing') and old_group_id != group_id:
                    self.db.execute(
                        '''
                        UPDATE accounts
                        SET group_id = ?, updated_at = CURRENT_TIMESTAMP
                        WHERE account_type = 'freemail' AND freemail_instance_id = ?
                        ''',
                        (group_id, int(instance_id)),
                    )
                saved_id = int(instance_id)
            else:
                saved_id = int(
                    insert_id(
                        self.db,
                        '''
                        INSERT INTO freemail_instances (
                            name, base_url, admin_token_enc, group_id,
                            enabled, catch_all_enabled, domains_json, root_zone,
                            remark, created_at, updated_at
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
                        ''',
                        (
                            name, base_url, admin_token_enc, group_id,
                            enabled, catch_all_enabled, json.dumps(domains, ensure_ascii=False), root_zone,
                            remark,
                        ),
                    )
                )
            self.db.commit()
        except sqlite3.IntegrityError:
            self.db.rollback()
            raise ValueError('相同服务地址的 Freemail 实例已存在') from None

        return self.require_instance(saved_id)

    def update_instance_metadata(
        self,
        instance_id: int,
        *,
        domains: Optional[List[str]] = None,
        root_zone: Optional[str] = None,
        remote_total_mailboxes: Optional[int] = None,
        sync_status: Optional[str] = None,
        sync_message: Optional[str] = None,
        mark_synced: bool = False,
    ) -> Dict[str, Any]:
        updates: List[str] = ['updated_at = CURRENT_TIMESTAMP']
        params: List[Any] = []
        if domains is not None:
            updates.append('domains_json = ?')
            params.append(json.dumps(normalize_domain_list(domains), ensure_ascii=False))
        if root_zone is not None:
            updates.append('root_zone = ?')
            params.append(normalize_root_zone(root_zone, strict=False))
        if remote_total_mailboxes is not None:
            updates.append('remote_total_mailboxes = ?')
            params.append(max(0, int(remote_total_mailboxes)))
        if sync_status is not None:
            updates.append('last_sync_status = ?')
            params.append(str(sync_status))
        if sync_message is not None:
            updates.append('last_sync_message = ?')
            params.append(str(sync_message)[:400])
        if mark_synced:
            updates.append('last_synced_at = CURRENT_TIMESTAMP')
        params.append(int(instance_id))
        self.db.execute(f"UPDATE freemail_instances SET {', '.join(updates)} WHERE id = ?", params)
        self.db.commit()
        return self.require_instance(instance_id)

    def delete_instance(self, instance_id: int, *, remove_local_accounts: bool = False) -> Dict[str, Any]:
        inst = self.require_instance(instance_id)
        removed_accounts = 0
        if remove_local_accounts:
            cursor = self.db.execute(
                "DELETE FROM accounts WHERE account_type = 'freemail' AND freemail_instance_id = ?",
                (int(instance_id),),
            )
            removed_accounts = int(cursor.rowcount or 0)
        else:
            self.db.execute(
                "UPDATE accounts SET freemail_instance_id = NULL WHERE freemail_instance_id = ?",
                (int(instance_id),),
            )
        self.db.execute('DELETE FROM freemail_instances WHERE id = ?', (int(instance_id),))
        self.db.commit()
        return {'deleted': inst, 'removed_accounts': removed_accounts}

    def upsert_synced_mailboxes(
        self,
        instance: Dict[str, Any],
        addresses: List[Dict[str, Any]],
        *,
        group_id: Optional[int] = None,
        default_remark: str = '',
    ) -> Dict[str, int]:
        """Idempotently insert or update local `accounts` rows for Freemail mailboxes."""
        inst_id = int(instance['id'])
        target_group_id = int(group_id or instance.get('group_id') or 1)
        added = 0
        updated = 0
        skipped = 0
        seen = set()

        for entry in addresses:
            if isinstance(entry, str):
                raw_addr = entry
                remark = default_remark
            elif isinstance(entry, dict):
                raw_addr = entry.get('address') or entry.get('email') or ''
                remark = str(entry.get('remark') or default_remark or '').strip()
            else:
                skipped += 1
                continue

            email_addr = str(raw_addr or '').strip().lower()
            if not email_addr or '@' not in email_addr or email_addr in seen:
                skipped += 1
                continue
            seen.add(email_addr)

            existing = self.db.execute(
                'SELECT id, account_type, freemail_instance_id, group_id, status, remark FROM accounts WHERE LOWER(email) = ? LIMIT 1',
                (email_addr,),
            ).fetchone()
            if existing:
                if str(existing['account_type'] or '').strip().lower() != 'freemail':
                    # Never overwrite an existing Outlook / IMAP / iCloud primary account
                    skipped += 1
                    continue
                new_remark = remark if remark else (existing['remark'] or '')
                if (
                    existing['freemail_instance_id'] != inst_id
                    or new_remark != (existing['remark'] or '')
                ):
                    self.db.execute(
                        '''
                        UPDATE accounts
                        SET freemail_instance_id = ?,
                            provider = 'freemail',
                            authorization_type = 'freemail',
                            remark = ?,
                            updated_at = CURRENT_TIMESTAMP
                        WHERE id = ?
                        ''',
                        (inst_id, new_remark[:500], existing['id']),
                    )
                    updated += 1
                else:
                    skipped += 1
                continue

            # Avoid collision with iCloud managed addresses, manual aliases, and temp emails
            if self.db.execute('SELECT 1 FROM icloud_hme_aliases WHERE LOWER(address) = ? LIMIT 1', (email_addr,)).fetchone():
                skipped += 1
                continue
            if self.db.execute('SELECT 1 FROM account_aliases WHERE LOWER(alias_email) = ? LIMIT 1', (email_addr,)).fetchone():
                skipped += 1
                continue
            if self.db.execute('SELECT 1 FROM temp_emails WHERE LOWER(email) = ? LIMIT 1', (email_addr,)).fetchone():
                skipped += 1
                continue

            try:
                with recoverable_write(self.db):
                    self.db.execute(
                        '''
                        INSERT INTO accounts (
                            email, password, client_id, refresh_token, group_id,
                            remark, status, account_type, provider, authorization_type,
                            freemail_instance_id, created_at, updated_at
                        )
                        VALUES (?, '', '', '', ?, ?, 'active', 'freemail', 'freemail', 'freemail', ?, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
                        ''',
                        (email_addr, target_group_id, remark[:500], inst_id),
                    )
                added += 1
            except sqlite3.IntegrityError:
                skipped += 1

        self.db.commit()
        return {'added': added, 'updated': updated, 'skipped': skipped}

    def remove_local_mailboxes(self, instance_id: int, addresses: List[str]) -> int:
        normalized = sorted({str(a or '').strip().lower() for a in addresses if str(a or '').strip()})
        if not normalized:
            return 0
        removed = 0
        for addr in normalized:
            cursor = self.db.execute(
                '''
                DELETE FROM accounts
                WHERE LOWER(email) = ?
                  AND account_type = 'freemail'
                  AND (freemail_instance_id = ? OR freemail_instance_id IS NULL)
                ''',
                (addr, int(instance_id)),
            )
            removed += int(cursor.rowcount or 0)
        self.db.commit()
        return removed

    def find_instance_for_email(self, email_addr: str, *, include_catchall: bool = True, include_secret: bool = True) -> Optional[Dict[str, Any]]:
        """Find enabled Freemail instance matching an email's domain (exact domain or root_zone subdomain)."""
        normalized = str(email_addr or '').strip().lower()
        if '@' not in normalized:
            return None
        domain = normalized.rsplit('@', 1)[1].strip().rstrip('.')
        if not domain:
            return None

        instances = self.list_instances(include_disabled=False, include_secret=False)
        matched: Optional[Dict[str, Any]] = None
        # First pass: exact domain match
        for inst in instances:
            if include_catchall and not inst.get('catch_all_enabled'):
                continue
            if domain in inst.get('domains', []):
                matched = inst
                break
        # Second pass: subdomain of root_zone (rotated subdomains)
        if matched is None:
            for inst in instances:
                if include_catchall and not inst.get('catch_all_enabled'):
                    continue
                rz = normalize_root_zone(inst.get('root_zone', ''), strict=False)
                if rz and (domain == rz or domain.endswith('.' + rz)):
                    matched = inst
                    break
        if matched is None:
            return None
        if not include_secret:
            return matched
        return self.get_instance(matched['id'], include_secret=True)

    def resolve_instance_for_account(self, account: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        inst_id = account.get('freemail_instance_id')
        if inst_id:
            inst = self.get_instance(int(inst_id), include_secret=False)
            if inst is not None:
                if not inst.get('enabled'):
                    return None
                return self.get_instance(int(inst_id), include_secret=True)
        return self.find_instance_for_email(str(account.get('email') or ''), include_catchall=False)

    def resolve_catchall_account(self, email_addr: str) -> Optional[Dict[str, Any]]:
        """Resolve an unsynced email address matching a Catch-All enabled Freemail instance."""
        normalized = str(email_addr or '').strip().lower()
        if '@' not in normalized:
            return None
        try:
            inst = self.find_instance_for_email(normalized, include_catchall=True, include_secret=False)
        except ValueError as exc:
            _LOGGER.warning('Freemail Catch-All 解析跳过异常实例: %s', exc)
            return None
        if not inst:
            return None
        try:
            self.get_instance(inst['id'], include_secret=True)
        except ValueError as exc:
            _LOGGER.warning('Freemail 实例 #%s Token 解密失败，跳过 Catch-All 解析: %s', inst['id'], exc)
            return None
        return {
            'id': None,
            'email': normalized,
            'password': '',
            'client_id': '',
            'refresh_token': '',
            'group_id': inst.get('group_id') or 1,
            'group_name': inst.get('group_name') or '',
            'remark': f"Freemail Catch-All ({inst.get('name') or inst.get('base_url')})",
            'status': 'active',
            'account_type': 'freemail',
            'provider': 'freemail',
            'authorization_type': 'freemail',
            'freemail_instance_id': inst['id'],
            'is_freemail_catchall': True,
            'aliases': [],
            'alias_count': 0,
        }

    def list_all_known_domains(self) -> List[str]:
        """Collect all domains across enabled Freemail instances (plus wildcard root_zone) for UI presets."""
        domains: List[str] = []
        seen = set()
        for inst in self.list_instances(include_disabled=False, include_secret=False):
            for d in inst.get('domains', []):
                if d not in seen:
                    seen.add(d)
                    domains.append(d)
            rz = inst.get('root_zone', '')
            if rz:
                wc = f'*.{rz}'
                if wc not in seen:
                    seen.add(wc)
                    domains.append(wc)
        return domains
