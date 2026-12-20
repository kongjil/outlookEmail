"""Database ownership and encrypted state for native iCloud management."""

import json
import secrets
import sqlite3
import string
import time
from datetime import datetime, timedelta, timezone

from outlook_web.database import insert_id, is_postgres, table_info

AUTO_CREATE_DEFAULTS = {
    'enabled': 0,
    'batch_size': 5,
    'alias_interval_seconds': 5,
    'interval_minutes': 65,
    'max_active_aliases': 100,
    'label_template': '隐私-{seq}',
    'note_template': '',
    'next_seq': 1,
    'next_run_at': None,
    'last_run_at': None,
    'last_success_at': None,
    'last_batch_requested': 0,
    'last_batch_created': 0,
    'last_status': 'idle',
    'last_error': '',
    'disabled_reason': '',
}
AUTO_CREATE_RUNTIME_FIELDS = {
    'enabled', 'next_seq', 'next_run_at', 'last_run_at', 'last_success_at',
    'last_batch_requested', 'last_batch_created', 'last_status', 'last_error', 'disabled_reason',
}
_AUTO_CREATE_RAND_ALPHABET = string.ascii_lowercase + string.digits
_SHANGHAI_TZ = timezone(timedelta(hours=8))


class ManagedAddressUnavailable(ValueError):
    pass


def init_icloud_schema(db):
    statements = [
        '''CREATE TABLE IF NOT EXISTS icloud_accounts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            apple_id TEXT NOT NULL COLLATE NOCASE, region TEXT NOT NULL CHECK(region IN ('global','cn')),
            enabled INTEGER NOT NULL DEFAULT 1, mailbox_account_id INTEGER,
            binding_lost INTEGER NOT NULL DEFAULT 0, remark TEXT NOT NULL DEFAULT '',
            password_enc TEXT NOT NULL DEFAULT '', code_url_enc TEXT NOT NULL DEFAULT '',
            auto_login INTEGER NOT NULL DEFAULT 0, config_version INTEGER NOT NULL DEFAULT 1,
            UNIQUE(apple_id, region), FOREIGN KEY(mailbox_account_id) REFERENCES accounts(id) ON DELETE SET NULL)''',
        '''CREATE TABLE IF NOT EXISTS icloud_sessions (
            account_id INTEGER NOT NULL, channel TEXT NOT NULL CHECK(channel IN ('web','account')),
            snapshot_enc TEXT NOT NULL DEFAULT '', state TEXT NOT NULL DEFAULT 'signed_out',
            revision INTEGER NOT NULL DEFAULT 0, failures INTEGER NOT NULL DEFAULT 0,
            next_attempt REAL, expires_at REAL, last_success REAL, last_attempt REAL,
            last_error TEXT NOT NULL DEFAULT '', mode TEXT NOT NULL DEFAULT 'login',
            PRIMARY KEY(account_id,channel), FOREIGN KEY(account_id) REFERENCES icloud_accounts(id) ON DELETE CASCADE)''',
        '''CREATE TABLE IF NOT EXISTS icloud_hme_aliases (
            id INTEGER PRIMARY KEY AUTOINCREMENT, account_id INTEGER,
            remote_id TEXT NOT NULL, address TEXT NOT NULL COLLATE NOCASE,
            label TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', forward_to TEXT NOT NULL DEFAULT '',
            state TEXT NOT NULL, conflict TEXT NOT NULL DEFAULT '', channel TEXT NOT NULL DEFAULT 'web',
            pending_action TEXT NOT NULL DEFAULT '',
            UNIQUE(account_id,remote_id), FOREIGN KEY(account_id) REFERENCES icloud_accounts(id) ON DELETE SET NULL)''',
        'CREATE INDEX IF NOT EXISTS idx_icloud_hme_address ON icloud_hme_aliases(address)',
        '''CREATE TABLE IF NOT EXISTS icloud_auto_create_configs (
            account_id INTEGER PRIMARY KEY,
            enabled INTEGER NOT NULL DEFAULT 0,
            batch_size INTEGER NOT NULL DEFAULT 5,
            alias_interval_seconds INTEGER NOT NULL DEFAULT 5,
            interval_minutes INTEGER NOT NULL DEFAULT 65,
            max_active_aliases INTEGER NOT NULL DEFAULT 100,
            label_template TEXT NOT NULL DEFAULT '隐私-{seq}',
            note_template TEXT NOT NULL DEFAULT '',
            next_seq INTEGER NOT NULL DEFAULT 1,
            next_run_at REAL,
            last_run_at REAL,
            last_success_at REAL,
            last_batch_requested INTEGER NOT NULL DEFAULT 0,
            last_batch_created INTEGER NOT NULL DEFAULT 0,
            last_status TEXT NOT NULL DEFAULT 'idle',
            last_error TEXT NOT NULL DEFAULT '',
            disabled_reason TEXT NOT NULL DEFAULT '',
            FOREIGN KEY(account_id) REFERENCES icloud_accounts(id) ON DELETE CASCADE)''',
    ]
    for statement in statements:
        db.execute(statement)
    if is_postgres(db):
        db.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_icloud_apple_id_region ON icloud_accounts(LOWER(apple_id), region)')
        db.execute('CREATE INDEX IF NOT EXISTS idx_icloud_hme_address_ci ON icloud_hme_aliases(LOWER(address))')
    if 'pending_action' not in {row[1] for row in table_info(db, 'icloud_hme_aliases')}:
        db.execute("ALTER TABLE icloud_hme_aliases ADD COLUMN pending_action TEXT NOT NULL DEFAULT ''")
    retained_columns = {row[1] for row in table_info(db, 'retained_normal_mail_messages')}
    if retained_columns and 'recipient_evidence' not in retained_columns:
        db.execute("ALTER TABLE retained_normal_mail_messages ADD COLUMN recipient_evidence TEXT NOT NULL DEFAULT ''")
    if 'icloud_alias_id' not in {row[1] for row in table_info(db, 'account_aliases')}:
        db.execute('ALTER TABLE account_aliases ADD COLUMN icloud_alias_id INTEGER DEFAULT NULL')
    db.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_alias_icloud_source ON account_aliases(icloud_alias_id) WHERE icloud_alias_id IS NOT NULL')
    db.execute('''CREATE TRIGGER IF NOT EXISTS icloud_primary_insert BEFORE INSERT ON accounts
        WHEN EXISTS (SELECT 1 FROM icloud_hme_aliases WHERE LOWER(address)=LOWER(TRIM(NEW.email)))
          AND NOT EXISTS (SELECT 1 FROM accounts WHERE LOWER(email)=LOWER(TRIM(NEW.email)))
        BEGIN SELECT RAISE(ABORT, 'iCloud 托管地址不能作为普通主邮箱导入'); END''')
    db.execute('''CREATE TRIGGER IF NOT EXISTS icloud_primary_update BEFORE UPDATE OF email ON accounts
        WHEN LOWER(NEW.email)!=LOWER(OLD.email)
          AND EXISTS (SELECT 1 FROM icloud_hme_aliases WHERE LOWER(address)=LOWER(TRIM(NEW.email)))
        BEGIN SELECT RAISE(ABORT, 'iCloud 托管地址不能改为普通主邮箱'); END''')
    db.execute('''CREATE TRIGGER IF NOT EXISTS icloud_mailbox_status AFTER UPDATE OF status ON accounts
        WHEN OLD.status != NEW.status BEGIN
        UPDATE icloud_accounts SET config_version=config_version+1 WHERE mailbox_account_id=NEW.id;
        DELETE FROM account_aliases WHERE icloud_alias_id IN
          (SELECT h.id FROM icloud_hme_aliases h JOIN icloud_accounts a ON a.id=h.account_id
           WHERE a.mailbox_account_id=NEW.id) AND NEW.status != 'active'; END''')
    db.execute('''CREATE TRIGGER IF NOT EXISTS icloud_mailbox_delete BEFORE DELETE ON accounts BEGIN
        UPDATE icloud_accounts SET binding_lost=1,config_version=config_version+1 WHERE mailbox_account_id=OLD.id;
        DELETE FROM account_aliases WHERE icloud_alias_id IN
          (SELECT h.id FROM icloud_hme_aliases h JOIN icloud_accounts a ON a.id=h.account_id
           WHERE a.mailbox_account_id=OLD.id); END''')


class ICloudStore:
    def __init__(self, db, cipher):
        self.db, self.cipher = db, cipher

    def seal(self, value):
        return 'enc:' + self.cipher.encrypt(json.dumps(value, ensure_ascii=False).encode()).decode()

    def unseal(self, value):
        try:
            if not isinstance(value, str) or not value.startswith('enc:'):
                raise ValueError
            return json.loads(self.cipher.decrypt(value[4:].encode()).decode())
        except Exception:
            raise ValueError('iCloud 凭据无法解密，请重新配置或登录') from None

    def account(self, account_id):
        row = self.db.execute('SELECT * FROM icloud_accounts WHERE id=?', (account_id,)).fetchone()
        if not row:
            raise ValueError('iCloud 主号不存在')
        return dict(row)

    def allowed(self, account):
        if not account['enabled'] or account['binding_lost']:
            return False
        if account['mailbox_account_id']:
            mailbox = self.db.execute('SELECT status FROM accounts WHERE id=?', (account['mailbox_account_id'],)).fetchone()
            return bool(mailbox and mailbox['status'] == 'active')
        return True

    def public(self, account):
        result = {key: account[key] for key in ('id', 'apple_id', 'region', 'enabled', 'mailbox_account_id', 'remark', 'auto_login', 'config_version', 'binding_lost')}
        result['password_configured'] = bool(account['password_enc'])
        result['code_url_configured'] = bool(account['code_url_enc'])
        result['working_allowed'] = self.allowed(account)
        result['sessions'] = [dict(row) for row in self.db.execute('''SELECT channel,state,revision,failures,
            next_attempt,expires_at,last_success,last_attempt,last_error,mode FROM icloud_sessions WHERE account_id=?''', (account['id'],))]
        result['aliases'] = [dict(row) for row in self.db.execute('SELECT * FROM icloud_hme_aliases WHERE account_id=? ORDER BY id DESC', (account['id'],))]
        result['active_alias_count'] = sum(1 for row in result['aliases'] if row.get('state') == 'active')
        result['auto_create'] = self.auto_create_config(account['id'])
        return result

    @staticmethod
    def render_auto_create_text(template, seq, now_ts=None, *, fallback=''):
        raw = str(template or '').strip()
        if not raw:
            return fallback[:160]
        dt = datetime.fromtimestamp(time.time() if now_ts is None else now_ts, tz=_SHANGHAI_TZ)
        rand_token = ''.join(secrets.choice(_AUTO_CREATE_RAND_ALPHABET) for _ in range(4))
        rendered = (
            raw.replace('{seq}', str(seq))
               .replace('{date}', dt.strftime('%Y%m%d'))
               .replace('{time}', dt.strftime('%H%M%S'))
               .replace('{rand}', rand_token)
               .strip()
        )
        if not rendered:
            rendered = fallback
        return rendered[:160]

    def auto_create_config(self, account_id):
        self.account(account_id)
        row = self.db.execute('SELECT * FROM icloud_auto_create_configs WHERE account_id=?', (account_id,)).fetchone()
        config = dict(AUTO_CREATE_DEFAULTS)
        config['account_id'] = account_id
        if row:
            row_dict = dict(row)
            for key in AUTO_CREATE_DEFAULTS:
                if key in row_dict and row_dict[key] is not None:
                    config[key] = row_dict[key]
                elif key in ('next_run_at', 'last_run_at', 'last_success_at'):
                    config[key] = row_dict.get(key)
        return config

    @staticmethod
    def _parse_int_field(data, key, default, minimum, maximum, label):
        if key not in data or data[key] is None or data[key] == '':
            return default
        value = data[key]
        if isinstance(value, bool):
            raise ValueError(f'{label}格式无效')
        try:
            parsed = int(value)
        except (TypeError, ValueError):
            raise ValueError(f'{label}格式无效') from None
        if parsed < minimum or parsed > maximum:
            raise ValueError(f'{label}必须在 {minimum} 到 {maximum} 之间')
        return parsed

    def save_auto_create_config(self, account_id, data, now_ts=None):
        if not isinstance(data, dict):
            raise ValueError('自动生成配置格式无效')
        old = self.auto_create_config(account_id)
        now = time.time() if now_ts is None else float(now_ts)
        item = dict(old)

        if 'enabled' in data:
            val = data['enabled']
            if type(val) not in (bool, int) or val not in (0, 1):
                raise ValueError('自动生成开关格式无效')
            item['enabled'] = int(val)
        item['batch_size'] = self._parse_int_field(data, 'batch_size', item['batch_size'], 1, 20, '每批生成数量')
        item['alias_interval_seconds'] = self._parse_int_field(
            data, 'alias_interval_seconds', item['alias_interval_seconds'], 2, 300, '同批单条间隔秒数'
        )
        item['interval_minutes'] = self._parse_int_field(
            data, 'interval_minutes', item['interval_minutes'], 5, 10080, '批次周期分钟数'
        )
        item['max_active_aliases'] = self._parse_int_field(
            data, 'max_active_aliases', item['max_active_aliases'], 0, 750, '有效地址总量上限'
        )
        item['next_seq'] = self._parse_int_field(data, 'next_seq', item['next_seq'], 1, 1000000, '下次起始序号')

        if 'label_template' in data:
            if not isinstance(data['label_template'], str):
                raise ValueError('标签模板格式无效')
            item['label_template'] = data['label_template'].strip()
        if not item['label_template']:
            raise ValueError('标签模板不能为空')
        if len(item['label_template']) > 120:
            raise ValueError('标签模板不能超过 120 个字符')

        if 'note_template' in data:
            if not isinstance(data['note_template'], str):
                raise ValueError('备注模板格式无效')
            item['note_template'] = data['note_template'].strip()
        if len(item['note_template']) > 200:
            raise ValueError('备注模板不能超过 200 个字符')

        if item['enabled']:
            if not old['enabled'] or item['interval_minutes'] != old['interval_minutes'] or not item.get('next_run_at'):
                item['next_run_at'] = now + item['interval_minutes'] * 60
            item['disabled_reason'] = ''
            if not old['enabled']:
                item['last_error'] = ''
        else:
            item['next_run_at'] = None
            if old['enabled']:
                item['disabled_reason'] = '手动暂停'

        cols = (
            'account_id', 'enabled', 'batch_size', 'alias_interval_seconds', 'interval_minutes',
            'max_active_aliases', 'label_template', 'note_template', 'next_seq', 'next_run_at',
            'last_run_at', 'last_success_at', 'last_batch_requested', 'last_batch_created',
            'last_status', 'last_error', 'disabled_reason',
        )
        update_cols = [c for c in cols if c != 'account_id']
        sql = (
            'INSERT INTO icloud_auto_create_configs (' + ','.join(cols) + ') '
            'VALUES (' + ','.join('?' for _ in cols) + ') '
            'ON CONFLICT(account_id) DO UPDATE SET ' + ','.join(f'{c}=excluded.{c}' for c in update_cols)
        )
        with self.db:
            self.db.execute(sql, [item[c] for c in cols])
        return self.auto_create_config(account_id)

    def update_auto_create_runtime(self, account_id, **fields):
        invalid = set(fields) - AUTO_CREATE_RUNTIME_FIELDS
        if invalid:
            raise ValueError('自动生成运行状态字段无效')
        current = self.auto_create_config(account_id)
        current.update(fields)
        cols = (
            'account_id', 'enabled', 'batch_size', 'alias_interval_seconds', 'interval_minutes',
            'max_active_aliases', 'label_template', 'note_template', 'next_seq', 'next_run_at',
            'last_run_at', 'last_success_at', 'last_batch_requested', 'last_batch_created',
            'last_status', 'last_error', 'disabled_reason',
        )
        update_cols = [c for c in cols if c != 'account_id']
        sql = (
            'INSERT INTO icloud_auto_create_configs (' + ','.join(cols) + ') '
            'VALUES (' + ','.join('?' for _ in cols) + ') '
            'ON CONFLICT(account_id) DO UPDATE SET ' + ','.join(f'{c}=excluded.{c}' for c in update_cols)
        )
        with self.db:
            self.db.execute(sql, [current[c] for c in cols])
        return self.auto_create_config(account_id)

    def count_active_aliases(self, account_id):
        row = self.db.execute(
            "SELECT COUNT(*) AS cnt FROM icloud_hme_aliases WHERE account_id=? AND state='active'",
            (account_id,),
        ).fetchone()
        return int(row[0] if row else 0)

    def list_managed_mailboxes(self, group_id=None):
        account_cols = {row[1] for row in table_info(self.db, 'accounts')}
        group_cols = {row[1] for row in table_info(self.db, 'groups')}
        has_groups = 'group_id' in account_cols and 'name' in group_cols
        if has_groups:
            sql = '''SELECT h.id, h.account_id AS icloud_account_id, h.address, h.label, h.note,
                h.forward_to, h.state, h.conflict,
                a.apple_id, a.region, a.enabled AS icloud_enabled, a.binding_lost, a.mailbox_account_id,
                m.email AS mailbox_email, m.status AS mailbox_status, m.group_id AS mailbox_group_id,
                g.name AS mailbox_group_name, g.color AS mailbox_group_color
                FROM icloud_hme_aliases h
                JOIN icloud_accounts a ON a.id = h.account_id
                LEFT JOIN accounts m ON m.id = a.mailbox_account_id
                LEFT JOIN groups g ON g.id = m.group_id
                WHERE h.state = 'active' '''
            params = []
            if group_id is not None:
                sql += 'AND m.group_id = ? '
                params.append(int(group_id))
            sql += 'ORDER BY h.id DESC'
            rows = self.db.execute(sql, params).fetchall()
        else:
            sql = '''SELECT h.id, h.account_id AS icloud_account_id, h.address, h.label, h.note,
                h.forward_to, h.state, h.conflict,
                a.apple_id, a.region, a.enabled AS icloud_enabled, a.binding_lost, a.mailbox_account_id,
                m.email AS mailbox_email, m.status AS mailbox_status
                FROM icloud_hme_aliases h
                JOIN icloud_accounts a ON a.id = h.account_id
                LEFT JOIN accounts m ON m.id = a.mailbox_account_id
                WHERE h.state = 'active' ORDER BY h.id DESC'''
            rows = self.db.execute(sql).fetchall()

        items = []
        for row in rows:
            rec = dict(row)
            usable = bool(
                rec.get('icloud_enabled')
                and not rec.get('binding_lost')
                and rec.get('mailbox_account_id')
                and rec.get('mailbox_status') == 'active'
                and not rec.get('conflict')
            )
            items.append({
                'id': rec['id'],
                'icloud_account_id': rec['icloud_account_id'],
                'apple_id': rec.get('apple_id') or '',
                'region': rec.get('region') or 'global',
                'address': rec.get('address') or '',
                'label': rec.get('label') or '',
                'note': rec.get('note') or '',
                'forward_to': rec.get('forward_to') or '',
                'state': rec.get('state') or 'active',
                'conflict': rec.get('conflict') or '',
                'mailbox_account_id': rec.get('mailbox_account_id'),
                'mailbox_email': rec.get('mailbox_email') or '',
                'mailbox_status': rec.get('mailbox_status') or '',
                'mailbox_group_id': rec.get('mailbox_group_id'),
                'mailbox_group_name': rec.get('mailbox_group_name') or '',
                'mailbox_group_color': rec.get('mailbox_group_color') or '#666666',
                'usable': usable,
            })
        return items

    def save_account(self, data, account_id=None):
        old = self.account(account_id) if account_id else {
            'apple_id': '', 'region': 'global', 'enabled': 1, 'mailbox_account_id': None,
            'binding_lost': 0, 'remark': '', 'auto_login': 0, 'password_enc': '', 'code_url_enc': '',
        }
        item = dict(old)
        for key in ('apple_id', 'region', 'remark'):
            if key in data:
                if not isinstance(data[key], str):
                    raise ValueError('主号字段格式无效')
                item[key] = data[key].strip()
        item['apple_id'] = item['apple_id'].lower()
        if not item['apple_id'] or '@' not in item['apple_id'] or item['region'] not in {'global', 'cn'}:
            raise ValueError('请填写有效 Apple ID 和区域')
        for key in ('enabled', 'auto_login'):
            if key in data:
                if type(data[key]) not in (bool, int) or data[key] not in (0, 1):
                    raise ValueError('开关格式无效')
                item[key] = int(data[key])
        if 'mailbox_account_id' in data:
            binding = data['mailbox_account_id']
            if binding is not None and (type(binding) is not int or binding <= 0):
                raise ValueError('收信绑定无效')
            if binding and not self.db.execute('SELECT id FROM accounts WHERE id=?', (binding,)).fetchone():
                raise ValueError('收信账号不存在')
            item['mailbox_account_id'] = binding
            item['binding_lost'] = 0
        for field in ('password', 'code_url'):
            if data.get('clear_' + field) is True:
                item[field + '_enc'] = ''
            elif data.get(field) != '' and field in data:
                if not isinstance(data[field], str):
                    raise ValueError('秘密字段格式无效')
                if field == 'code_url':
                    from outlook_web.icloud_codes import validate_code_url
                    validate_code_url(data[field])
                item[field + '_enc'] = self.seal(data[field])
        if item['auto_login'] and not (item['password_enc'] and item['code_url_enc']):
            raise ValueError('开启自动重登需要保存密码和接码 URL')
        changed = any(item[key] != old[key] for key in (
            'apple_id', 'region', 'enabled', 'auto_login', 'mailbox_account_id', 'binding_lost', 'password_enc', 'code_url_enc'))
        credentials_changed = any(item[key] != old[key] for key in ('apple_id', 'region', 'password_enc', 'code_url_enc'))
        keys = ('apple_id', 'region', 'enabled', 'mailbox_account_id', 'binding_lost', 'remark', 'auto_login', 'password_enc', 'code_url_enc')
        try:
            with self.db:
                if account_id:
                    self.db.execute('UPDATE icloud_accounts SET ' + ','.join(key + '=?' for key in keys) + ',config_version=config_version+? WHERE id=?',
                                    [item[key] for key in keys] + [int(changed), account_id])
                    if (item['region'], item['apple_id']) != (old['region'], old['apple_id']):
                        self.db.execute("UPDATE icloud_sessions SET snapshot_enc='',state='signed_out',revision=revision+1,next_attempt=NULL WHERE account_id=?", (account_id,))
                        self.db.execute("UPDATE icloud_hme_aliases SET state='removed' WHERE account_id=?", (account_id,))
                    elif credentials_changed:
                        self.db.execute("UPDATE icloud_sessions SET failures=0,next_attempt=NULL,last_error='',state=CASE WHEN state='manual_required' THEN 'signed_out' ELSE state END WHERE account_id=?", (account_id,))
                else:
                    account_id = insert_id(
                        self.db,
                        'INSERT INTO icloud_accounts (' + ','.join(keys) + ') VALUES (' + ','.join('?' for _ in keys) + ')',
                        [item[key] for key in keys],
                    )
                    for channel in ('web', 'account'):
                        self.db.execute('INSERT INTO icloud_sessions(account_id,channel) VALUES (?,?)', (account_id, channel))
                self.project(account_id)
        except sqlite3.IntegrityError:
            raise ValueError('相同区域的 Apple ID 已存在') from None
        return self.account(account_id)

    def project(self, account_id):
        """Called in the caller's short transaction; never performs network I/O."""
        account = self.account(account_id)
        self.db.execute('DELETE FROM account_aliases WHERE icloud_alias_id IN (SELECT id FROM icloud_hme_aliases WHERE account_id=?)', (account_id,))
        mailbox = self.db.execute('SELECT * FROM accounts WHERE id=?', (account['mailbox_account_id'],)).fetchone()
        recognized = set()
        if mailbox:
            recognized.add(mailbox['email'].lower())
            recognized.update(row[0].lower() for row in self.db.execute('SELECT alias_email FROM account_aliases WHERE account_id=? AND icloud_alias_id IS NULL', (mailbox['id'],)))
        for row in self.db.execute('SELECT * FROM icloud_hme_aliases WHERE account_id=?', (account_id,)).fetchall():
            conflict = ''
            if row['state'] != 'active':
                continue
            if not mailbox or not self.allowed(account):
                conflict = '收信未绑定或账号已停用'
            elif row['forward_to'].lower() not in recognized:
                conflict = '转发目标与收信账号不一致'
            elif (self.db.execute('SELECT 1 FROM accounts WHERE LOWER(email)=?', (row['address'],)).fetchone()
                  or self.db.execute('SELECT 1 FROM temp_emails WHERE LOWER(email)=?', (row['address'],)).fetchone()
                  or self.db.execute('SELECT 1 FROM account_aliases WHERE LOWER(alias_email)=?', (row['address'],)).fetchone()
                  or self.db.execute("SELECT 1 FROM icloud_hme_aliases WHERE LOWER(address)=LOWER(?) AND account_id IS NOT NULL AND account_id!=? AND state='active'", (row['address'], account_id)).fetchone()):
                conflict = '地址被主邮箱、手工别名或其他主号占用'
            else:
                self.db.execute('INSERT INTO account_aliases(account_id,alias_email,icloud_alias_id) VALUES (?,?,?)', (mailbox['id'], row['address'], row['id']))
            self.db.execute('UPDATE icloud_hme_aliases SET conflict=? WHERE id=?', (conflict, row['id']))

    def sync(self, account_id, directory):
        if directory.channel != 'web' or not directory.authoritative:
            raise ValueError('仅完整 Web HME 目录可作为同步快照')
        with self.db:
            self.account(account_id)
            self.db.execute("UPDATE icloud_hme_aliases SET state='removed' WHERE account_id=? AND NOT (state='pending' AND pending_action='create')", (account_id,))
            for alias in directory.aliases:
                previous = self.db.execute('SELECT address FROM icloud_hme_aliases WHERE account_id=? AND remote_id=?', (account_id, alias.remote_id)).fetchone()
                if previous and previous['address'] != alias.address:
                    raise ValueError('上游地址身份发生变化，目录未覆盖，请人工核对')
                self.db.execute('''INSERT INTO icloud_hme_aliases(account_id,remote_id,address,label,note,forward_to,state)
                    VALUES (?,?,?,?,?,?,?) ON CONFLICT(account_id,remote_id) DO UPDATE SET
                    address=excluded.address,label=excluded.label,note=excluded.note,forward_to=excluded.forward_to,state=excluded.state,pending_action='' ''',
                    (account_id, alias.remote_id, alias.address, alias.label, alias.note, alias.forward_to, 'active' if alias.active else 'inactive'))
                self.db.execute("DELETE FROM icloud_hme_aliases WHERE account_id=? AND LOWER(address)=LOWER(?) AND remote_id LIKE 'pending:%'", (account_id, alias.address))
            self.project(account_id)

    def stage(self, account_id, address, label, note):
        with self.db:
            self.db.execute('''INSERT INTO icloud_hme_aliases(account_id,remote_id,address,label,note,state,pending_action)
                VALUES (?,?,?,?,?,'pending','create') ON CONFLICT(account_id,remote_id) DO UPDATE SET state='pending',pending_action='create' ''',
                (account_id, 'pending:' + address, address, label, note))
            self.project(account_id)

    def reserved_identity(self, account_id, address, result):
        alias = result.get('hme') if isinstance(result, dict) else None
        if not isinstance(alias, dict):
            return  # Keep the candidate pending until a complete directory confirms it.
        if not isinstance(alias.get('hme'), str) or alias['hme'].lower() != address:
            from outlook_web.icloud_protocol import AppleProtocolError
            raise AppleProtocolError('invalid_response', 'directory')
        remote_id = alias.get('anonymousId')
        if isinstance(remote_id, str) and remote_id:
            existing = self.db.execute('SELECT address FROM icloud_hme_aliases WHERE account_id=? AND remote_id=?', (account_id, remote_id)).fetchone()
            if existing:
                if existing['address'] != address:
                    from outlook_web.icloud_protocol import AppleProtocolError
                    raise AppleProtocolError('invalid_response', 'directory')
                self.db.execute('DELETE FROM icloud_hme_aliases WHERE account_id=? AND remote_id=?', (account_id, 'pending:' + address))
                return
            self.db.execute("UPDATE icloud_hme_aliases SET remote_id=? WHERE account_id=? AND remote_id=? AND state='pending'",
                            (remote_id, account_id, 'pending:' + address))

    def alias(self, account_id, alias_id):
        row = self.db.execute('SELECT * FROM icloud_hme_aliases WHERE id=? AND account_id=?', (alias_id, account_id)).fetchone()
        if not row:
            raise ValueError('隐藏地址不属于该主号')
        return dict(row)

    def session(self, account_id, channel):
        if not isinstance(channel, str) or channel not in {'web', 'account'}:
            raise ValueError('通道无效')
        row = self.db.execute('SELECT * FROM icloud_sessions WHERE account_id=? AND channel=?', (account_id, channel)).fetchone()
        if not row:
            raise ValueError('会话不存在')
        return dict(row)

    def require_version(self, account_id, version):
        # Acquire a short write transaction before publishing a remote result.
        if not self.db.execute('UPDATE icloud_accounts SET config_version=config_version WHERE id=? AND config_version=?',
                               (account_id, version)).rowcount:
            from outlook_web.icloud_protocol import AppleProtocolError
            raise AppleProtocolError('cancelled')

    def save_session(self, account_id, channel, version, revision, snapshot=None, **status):
        allowed = {'state', 'failures', 'next_attempt', 'expires_at', 'last_success', 'last_attempt', 'last_error', 'mode'}
        if status.keys() - allowed:
            raise ValueError('会话状态字段无效')
        if snapshot is not None:
            status['snapshot_enc'] = self.seal(snapshot)
        with self.db:
            cursor = self.db.execute('UPDATE icloud_sessions SET revision=revision+1,' + ','.join(key + '=?' for key in status) +
                ' WHERE account_id=? AND channel=? AND revision=? AND EXISTS (SELECT 1 FROM icloud_accounts WHERE id=? AND config_version=?)',
                list(status.values()) + [account_id, channel, revision, account_id, version])
        return cursor.rowcount == 1

    def takeover(self, account_id, logout=False):
        with self.db:
            self.db.execute('UPDATE icloud_accounts SET config_version=config_version+1 WHERE id=?', (account_id,))
            if logout:
                self.db.execute("UPDATE icloud_sessions SET snapshot_enc='',state='signed_out',revision=revision+1,failures=0,next_attempt=NULL,expires_at=NULL,last_error='' WHERE account_id=?", (account_id,))
        return self.account(account_id)

    def delete(self, account_id):
        with self.db:
            self.account(account_id)
            self.db.execute('DELETE FROM account_aliases WHERE icloud_alias_id IN (SELECT id FROM icloud_hme_aliases WHERE account_id=?)', (account_id,))
            self.db.execute("UPDATE icloud_hme_aliases SET state='removed',account_id=NULL WHERE account_id=?", (account_id,))
            self.db.execute('DELETE FROM icloud_accounts WHERE id=?', (account_id,))

    def resolve(self, address):
        """None is ordinary; an unavailable managed address raises, never falls back."""
        rows = self.db.execute('SELECT * FROM icloud_hme_aliases WHERE LOWER(address)=LOWER(?)', (address,)).fetchall()
        if not rows:
            return None
        for row in rows:
            mapping = self.db.execute('SELECT account_id FROM account_aliases WHERE icloud_alias_id=?', (row['id'],)).fetchone()
            if row['account_id'] and row['state'] == 'active' and not row['conflict'] and mapping:
                account = self.account(row['account_id'])
                if self.allowed(account):
                    return {'mailbox_account_id': mapping['account_id'], 'icloud_alias_id': row['id'], 'icloud_address': address}
        raise ManagedAddressUnavailable('托管 iCloud 隐藏地址不可用，请检查状态与收信绑定')
