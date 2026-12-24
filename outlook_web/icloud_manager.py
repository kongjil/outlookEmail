"""Per-account coordination, persistent retries and one-shot iCloud scheduling."""

import threading
import time
from contextlib import contextmanager
from datetime import datetime, timezone
from random import SystemRandom

from outlook_web.database import connect_database
from outlook_web.icloud_client import ICloudClient
from outlook_web.icloud_codes import CodeFetchError, fetch_code_response, fresh_code
from outlook_web.icloud_protocol import AppleProtocolError
from outlook_web.icloud_store import ICloudStore


class ICloudManager:
    def __init__(self, database, cipher_factory, client_factory=ICloudClient, clock=time.time, proxy_resolver=None):
        self.database, self.cipher_factory = database, cipher_factory
        self.client_factory, self.clock = client_factory, clock
        self.proxy_resolver = proxy_resolver
        self.scheduler = None
        self.locks, self.running = {}, set()
        self.auto_create_runs, self.auto_create_stops = {}, {}
        self.guard = threading.Lock()
        self.stopped = threading.Event()
        self.epoch = 0
        self.random = SystemRandom()

    @contextmanager
    def store(self):
        db = connect_database(self.database, timeout=30, busy_timeout=10000)
        try:
            yield ICloudStore(db, self.cipher_factory())
        finally:
            db.close()

    def lock(self, account_id):
        with self.guard:
            return self.locks.setdefault(account_id, threading.Lock())

    def current(self, account_id, version, epoch, automatic=False):
        if self.stopped.is_set() or epoch != self.epoch:
            return False
        with self.store() as store:
            try:
                account = store.account(account_id)
            except ValueError:
                return False
            return (account['config_version'] == version and store.allowed(account)
                    and (not automatic or account['auto_login']))

    def next_renewal(self, channel, expires_at):
        now = self.clock()
        interval = self.random.randint(240, 360) if channel == 'account' else 12 * 60
        if expires_at:
            interval = min(interval, max(1, (expires_at - now) * .8))
        return now + interval

    def restore(self, scheduler):
        self.scheduler = scheduler
        self.stopped.clear()
        with self.store() as store:
            ids = [row[0] for row in store.db.execute('SELECT id FROM icloud_accounts')]
        return any([self.schedule(account_id) for account_id in ids])

    def schedule(self, account_id):
        if self.scheduler is None or self.stopped.is_set():
            return False
        added = False
        with self.store() as store:
            try:
                account = store.account(account_id)
            except ValueError:
                account = None
            for channel in ('web', 'account'):
                job_id = f'icloud:{account_id}:{channel}'
                job = self.scheduler.get_job(job_id)
                if job:
                    self.scheduler.remove_job(job_id)
                if account is None or not store.allowed(account):
                    continue
                session = store.session(account_id, channel)
                if session['state'] in {'manual_required', 'verification_required'}:
                    continue
                if session['state'] != 'connected' and not account['auto_login'] and session['mode'] != 'renew':
                    continue
                when = session['next_attempt'] or self.clock()
                self.scheduler.add_job(self.dispatch, 'date', run_date=datetime.fromtimestamp(max(self.clock(), when), timezone.utc),
                    args=[account_id, channel], id=job_id, replace_existing=True, misfire_grace_time=None)
                added = True

            auto_job_id = f'icloud:{account_id}:auto_create'
            auto_job = self.scheduler.get_job(auto_job_id)
            if auto_job:
                self.scheduler.remove_job(auto_job_id)
            if account is not None and store.allowed(account) and not self.is_auto_create_running(account_id):
                cfg = store.auto_create_config(account_id)
                web_session = store.session(account_id, 'web')
                if cfg.get('enabled') and web_session.get('state') == 'connected':
                    when = cfg.get('next_run_at') or (self.clock() + int(cfg.get('interval_minutes') or 65) * 60)
                    self.scheduler.add_job(
                        self.dispatch_auto_create,
                        'date',
                        run_date=datetime.fromtimestamp(max(self.clock(), when), timezone.utc),
                        args=[account_id],
                        id=auto_job_id,
                        replace_existing=True,
                        misfire_grace_time=None,
                    )
                    added = True
        return added

    def is_auto_create_running(self, account_id):
        with self.guard:
            return account_id in self.auto_create_runs

    def auto_create_runtime_status(self, account_id):
        with self.guard:
            run = self.auto_create_runs.get(account_id)
            if not run:
                return {'running': False, 'current_index': 0, 'current_total': 0, 'current_created': 0, 'started_at': None}
            return dict(run)

    def stop_auto_create_batch(self, account_id):
        with self.guard:
            event = self.auto_create_stops.get(account_id)
            if event is None:
                return False
            event.set()
            return True

    def dispatch_auto_create(self, account_id):
        if self.stopped.is_set() or self.is_auto_create_running(account_id):
            return
        try:
            with self.store() as store:
                account = store.account(account_id)
                if not store.allowed(account):
                    return
                cfg = store.auto_create_config(account_id)
                if not cfg.get('enabled'):
                    return
                if cfg.get('next_run_at') and cfg['next_run_at'] > self.clock() + 1:
                    self.schedule(account_id)
                    return
            self.start_auto_create_batch(account_id, manual=False)
        except ValueError:
            self.schedule(account_id)

    def start_auto_create_batch(self, account_id, *, overrides=None, manual=True):
        overrides = overrides if isinstance(overrides, dict) else {}
        with self.store() as store:
            account = store.account(account_id)
            if not store.allowed(account):
                raise ValueError('主号或绑定收信账号已停用')
            web_session = store.session(account_id, 'web')
            if web_session.get('state') != 'connected':
                raise ValueError('iCloud Web 管理连接未就绪，请先人工登录并验证')
            cfg = store.auto_create_config(account_id)
            batch_size = store._parse_int_field(overrides, 'batch_size', cfg['batch_size'], 1, 20, '每批生成数量')
            alias_interval = store._parse_int_field(
                overrides, 'alias_interval_seconds', cfg['alias_interval_seconds'], 2, 300, '同批单条间隔秒数'
            ) if 'alias_interval_seconds' in overrides else int(cfg['alias_interval_seconds'])
            max_active = store._parse_int_field(
                overrides, 'max_active_aliases', cfg['max_active_aliases'], 0, 750, '有效地址总量上限'
            )
            label_template = str(overrides.get('label_template', cfg['label_template']) or '').strip()
            if not label_template:
                raise ValueError('标签模板不能为空')
            if len(label_template) > 120:
                raise ValueError('标签模板不能超过 120 个字符')
            note_template = str(overrides.get('note_template', cfg['note_template']) or '').strip()[:200]
            active_count = store.count_active_aliases(account_id)
            if max_active > 0 and active_count >= max_active:
                store.update_auto_create_runtime(
                    account_id,
                    enabled=0,
                    next_run_at=None,
                    last_status='limit_reached',
                    disabled_reason=f'已达到有效地址总量上限（{active_count}/{max_active}）',
                )
                if manual:
                    raise ValueError(f'当前有效隐藏地址已达上限（{active_count}/{max_active}）')
                return self.auto_create_runtime_status(account_id)
            if max_active > 0:
                batch_size = min(batch_size, max_active - active_count)
            version = account['config_version']
            interval_minutes = int(cfg['interval_minutes'] or 65)

        stop_event = threading.Event()
        now = self.clock()
        run_state = {
            'running': True,
            'current_index': 0,
            'current_total': batch_size,
            'current_created': 0,
            'started_at': now,
        }
        with self.guard:
            if account_id in self.auto_create_runs:
                raise ValueError('该主号已有自动生成任务正在运行')
            self.auto_create_runs[account_id] = run_state
            self.auto_create_stops[account_id] = stop_event

        params = {
            'batch_size': batch_size,
            'alias_interval_seconds': alias_interval,
            'interval_minutes': interval_minutes,
            'max_active_aliases': max_active,
            'label_template': label_template,
            'note_template': note_template,
            'version': version,
            'epoch': self.epoch,
            'manual': manual,
        }
        threading.Thread(
            target=self._run_auto_create_batch,
            args=(account_id, params, stop_event),
            name=f'icloud-autocreate-{account_id}',
            daemon=True,
        ).start()
        return self.auto_create_runtime_status(account_id)

    def _run_auto_create_batch(self, account_id, params, stop_event):
        batch_size = params['batch_size']
        alias_interval = params['alias_interval_seconds']
        interval_minutes = params['interval_minutes']
        max_active = params['max_active_aliases']
        label_template = params['label_template']
        note_template = params['note_template']
        version = params['version']
        epoch = params['epoch']

        created = 0
        final_status = 'completed'
        last_error = ''
        disable_schedule = False
        disabled_reason = ''
        backoff_next_run = None
        fatal_reasons = {
            'session_expired': 'Apple 会话已失效，已自动暂停定时计划',
            'authentication_failed': 'Apple ID 认证失败，已自动暂停定时计划',
            'account_action_required': 'Apple 要求人工处理账户，已自动暂停定时计划',
            'hme_unavailable': '隐藏邮件地址服务不可用，已自动暂停定时计划',
            'configuration_required': '本地凭据异常，已自动暂停定时计划',
            'session_identity_mismatch': '主号会话身份不匹配，已自动暂停定时计划',
        }

        try:
            for index in range(1, batch_size + 1):
                if stop_event.is_set() or self.stopped.is_set() or not self.current(account_id, version, epoch):
                    final_status = 'stopped'
                    break
                with self.store() as store:
                    if max_active > 0:
                        active_count = store.count_active_aliases(account_id)
                        if active_count >= max_active:
                            final_status = 'limit_reached'
                            disable_schedule = True
                            disabled_reason = f'已达到有效地址总量上限（{active_count}/{max_active}）'
                            break
                    cfg = store.auto_create_config(account_id)
                    seq = int(cfg.get('next_seq') or 1)
                    label = store.render_auto_create_text(label_template, seq, self.clock(), fallback=f'隐私-{seq}')
                    note = store.render_auto_create_text(note_template, seq, self.clock(), fallback='')

                with self.guard:
                    run = self.auto_create_runs.get(account_id)
                    if run is not None:
                        run['current_index'] = index

                try:
                    self.aliases(account_id, action='create', label=label, note=note)
                    created += 1
                    with self.guard:
                        run = self.auto_create_runs.get(account_id)
                        if run is not None:
                            run['current_created'] = created
                    with self.store() as store:
                        store.update_auto_create_runtime(
                            account_id,
                            next_seq=seq + 1,
                            last_success_at=self.clock(),
                            last_batch_created=created,
                            last_error='',
                        )
                except AppleProtocolError as error:
                    last_error = error.kind
                    if error.kind == 'cancelled':
                        final_status = 'stopped'
                    elif error.kind in {'rate_limited', 'service_error', 'temporary_failure'}:
                        final_status = 'rate_limited' if error.kind == 'rate_limited' else 'service_error'
                        retry_after = getattr(error, 'retry_after', 0) or 0
                        backoff_next_run = self.clock() + max(interval_minutes * 60, retry_after, 3600 if error.kind == 'rate_limited' else 1800)
                    else:
                        final_status = 'paused'
                        disable_schedule = True
                        disabled_reason = fatal_reasons.get(error.kind, f'遇到异常（{error.kind}），已自动暂停定时计划')
                    break
                except ValueError as error:
                    final_status = 'error'
                    last_error = str(error)
                    break

                if index < batch_size:
                    if stop_event.is_set() or self.stopped.is_set():
                        final_status = 'stopped'
                        break
                    delay = float(alias_interval)
                    if delay >= 3:
                        delay += self.random.uniform(0, 1.5)
                    if delay > 0 and stop_event.wait(delay):
                        final_status = 'stopped'
                        break

            if final_status == 'completed' and max_active > 0:
                with self.store() as store:
                    active_count = store.count_active_aliases(account_id)
                    if active_count >= max_active:
                        final_status = 'limit_reached'
                        disable_schedule = True
                        disabled_reason = f'已达到有效地址总量上限（{active_count}/{max_active}）'
        finally:
            now = self.clock()
            try:
                with self.store() as store:
                    cfg = store.auto_create_config(account_id)
                    updates = {
                        'last_run_at': now,
                        'last_batch_requested': batch_size,
                        'last_batch_created': created,
                        'last_status': final_status,
                        'last_error': last_error,
                    }
                    if disable_schedule:
                        updates['enabled'] = 0
                        updates['next_run_at'] = None
                        updates['disabled_reason'] = disabled_reason
                    elif cfg.get('enabled'):
                        updates['next_run_at'] = backoff_next_run or (now + int(cfg.get('interval_minutes') or interval_minutes) * 60)
                    store.update_auto_create_runtime(account_id, **updates)
            except ValueError:
                pass
            with self.guard:
                self.auto_create_runs.pop(account_id, None)
                self.auto_create_stops.pop(account_id, None)
            self.schedule(account_id)

    def dispatch(self, account_id, channel):
        with self.guard:
            if account_id in self.running or self.stopped.is_set():
                # The existing worker will re-arm both channels on exit.
                return
            self.running.add(account_id)

        def run():
            try:
                with self.store() as store:
                    account = store.account(account_id)
                    row = store.session(account_id, channel)
                if row['next_attempt'] and row['next_attempt'] > self.clock():
                    return
                if row['mode'] == 'renew' and row['snapshot_enc']:
                    self.perform(account_id, channel, 'renew', expected_version=account['config_version'], expected_revision=row['revision'])
                elif account['auto_login']:
                    self.auto_login(account_id, channel)
            except (ValueError, AppleProtocolError):
                pass  # Stable status is saved by perform/auto_login; no secret exception text.
            finally:
                with self.guard:
                    self.running.discard(account_id)
                self.schedule(account_id)

        threading.Thread(target=run, name=f'icloud-{account_id}', daemon=True).start()

    def _load(self, account_id, channel, automatic=False, *, allow_unreadable_snapshot=False):
        with self.store() as store:
            account = store.account(account_id)
            if not store.allowed(account) or automatic and not account['auto_login']:
                raise ValueError('主号或绑定收信账号已停用')
            row = store.session(account_id, channel)
            try:
                snapshot = store.unseal(row['snapshot_enc']) if row['snapshot_enc'] else None
            except ValueError:
                if not allow_unreadable_snapshot:
                    store.save_session(account_id, channel, account['config_version'], row['revision'],
                        state='manual_required', next_attempt=None, last_error='configuration_required')
                    raise
                snapshot = None
            proxy = ''
            if account['mailbox_account_id']:
                mailbox = store.db.execute('SELECT * FROM accounts WHERE id=?', (account['mailbox_account_id'],)).fetchone()
                if mailbox and 'proxy_url' in mailbox.keys():
                    proxy = self.proxy_resolver(dict(mailbox), store.db) if self.proxy_resolver else mailbox['proxy_url'] or ''
            return account, row, snapshot, proxy

    def _client(self, account, channel, snapshot, proxy, automatic=False, expires_at=None):
        epoch = self.epoch
        client = self.client_factory(account['apple_id'], account['region'], channel, snapshot=snapshot, proxy=proxy,
            cancelled=lambda: not self.current(account['id'], account['config_version'], epoch, automatic))
        client.expires_at = expires_at
        return client

    def _success(self, account, row, client):
        client.check()
        now = self.clock()
        state = client.snapshot()['state']
        with self.store() as store:
            return store.save_session(account['id'], row['channel'], account['config_version'], row['revision'], client.snapshot(),
                state=state, failures=0, last_error='', last_attempt=now,
                last_success=now if state == 'connected' else row['last_success'], expires_at=client.expires_at,
                next_attempt=self.next_renewal(row['channel'], client.expires_at) if state == 'connected' else None,
                mode='renew' if state == 'connected' else 'login')

    def _failure(self, account, row, error, client=None, login=False):
        if isinstance(error, AppleProtocolError) and error.kind == 'cancelled':
            return
        kind = error.kind if isinstance(error, AppleProtocolError) else 'configuration_required'
        failures = row['failures'] + 1
        mode = 'login' if login else row['mode']
        state = row['state']
        if kind in {'authentication_failed', 'account_action_required', 'configuration_required', 'invalid_response', 'session_identity_mismatch'}:
            state, next_attempt = 'manual_required', None
        elif kind in {'session_expired', 'verification_required'}:
            state, mode = 'expired', 'login'
            next_attempt = self.clock() if account['auto_login'] else None
        elif login and not account['auto_login']:
            current_state = (client.snapshot() if client else {}).get('state') or row['state']
            state = 'verification_required' if current_state == 'verification_required' else 'manual_required'
            next_attempt = None
        else:
            if login:
                delay = min(30, 5 * 2 ** min(failures - 1, 3)) * 60 + self.random.randint(0, 60)
                state = 'retry'
            else:
                delay = (2, 4, 8, 16, 30)[min(failures - 1, 4)] * 60
            delay = max(delay, getattr(error, 'retry_after', 0))
            next_attempt = self.clock() + delay
        with self.store() as store:
            store.save_session(account['id'], row['channel'], account['config_version'], row['revision'],
                client.snapshot() if client else None, state=state, mode=mode, failures=failures,
                next_attempt=next_attempt, last_attempt=self.clock(), last_error=kind,
                expires_at=client.expires_at if client and client.expires_at else row['expires_at'])

    def perform(self, account_id, channel, action, password='', code='', expected_version=None, expected_revision=None):
        with self.lock(account_id):
            account, row, snapshot, proxy = self._load(account_id, channel, allow_unreadable_snapshot=action == 'login')
            if ((expected_version is not None and expected_version != account['config_version'])
                    or (expected_revision is not None and expected_revision != row['revision'])):
                raise AppleProtocolError('cancelled')
            client = self._client(account, channel, snapshot, proxy, expires_at=row['expires_at'])
            try:
                if action == 'login':
                    client.login(password)
                elif action == 'verify':
                    client.verify(code)
                elif action == 'renew':
                    client.renew()
                else:
                    raise ValueError('登录操作无效')
                if not self._success(account, row, client):
                    raise AppleProtocolError('cancelled')
                return client.snapshot()['state']
            except (AppleProtocolError, ValueError) as error:
                if action == 'verify' and isinstance(error, AppleProtocolError) and error.kind == 'invalid_code':
                    with self.store() as store:
                        store.save_session(account_id, channel, account['config_version'], row['revision'], client.snapshot(),
                            state='verification_required', next_attempt=None, last_error='invalid_code')
                else:
                    self._failure(account, row, error, client, login=action in {'login', 'verify'})
                raise
            finally:
                client.close()
                self.schedule(account_id)

    def auto_login(self, account_id, channel):
        account, row, snapshot, proxy = self._load(account_id, channel, automatic=True)
        client = self._client(account, channel, snapshot, proxy, automatic=True, expires_at=row['expires_at'])
        try:
            with self.store() as store:
                password, url = store.unseal(account['password_enc']), store.unseal(account['code_url_enc'])
            client.check()
            baseline = fetch_code_response(url)
            client.check()
            started = self.clock()
            with self.lock(account_id):
                client.deadline = time.monotonic() + 30
                client.check()
                client.login(password)
            if client.snapshot()['state'] == 'verification_required':
                last_code_error = None
                for _ in range(18):
                    if self.stopped.wait(5):
                        raise AppleProtocolError('cancelled')
                    # Waiting for a code never holds the account operation lock.
                    if client.cancelled():
                        raise AppleProtocolError('cancelled')
                    try:
                        current = fetch_code_response(url)
                    except (CodeFetchError, ValueError) as fetch_error:
                        last_code_error = fetch_error
                        if getattr(fetch_error, 'retry_after', 0) >= 60:
                            raise
                        continue
                    last_code_error = None
                    code = fresh_code(current, baseline, started, self.clock())
                    if code:
                        with self.lock(account_id):
                            client.deadline = time.monotonic() + 30
                            client.check()
                            client.verify(code)
                        break
                else:
                    raise AppleProtocolError(
                        'temporary_failure',
                        'verify_code',
                        retry_after=getattr(last_code_error, 'retry_after', 0) if last_code_error else 0,
                    )
            if not self._success(account, row, client):
                raise AppleProtocolError('cancelled')
        except (ValueError, AppleProtocolError) as error:
            # Retrieval failures are temporary; credential decryption is manual.
            if isinstance(error, ValueError) and not isinstance(error, AppleProtocolError) and '解密' not in str(error):
                error = AppleProtocolError('temporary_failure', 'verify_code', retry_after=getattr(error, 'retry_after', 0))
            self._failure(account, row, error, client, login=True)
            raise error from None
        finally:
            client.close()

    def aliases(self, account_id, action='sync', alias_id=None, label='', note='', confirmed=False):
        with self.lock(account_id):
            account, row, snapshot, proxy = self._load(account_id, 'web')
            client = self._client(account, 'web', snapshot, proxy, expires_at=row['expires_at'])
            try:
                if action == 'create':
                    candidate = client.generate()
                    with self.store() as store:
                        with store.db:
                            store.require_version(account_id, account['config_version'])
                            store.stage(account_id, candidate, label, note)
                    try:
                        reserved = client.mutate('reserve', {'hme': candidate, 'label': label, 'note': note})
                    except AppleProtocolError as error:
                        if error.kind not in {'temporary_failure', 'invalid_response', 'cancelled'}:
                            with self.store() as store:
                                with store.db:
                                    store.require_version(account_id, account['config_version'])
                                    store.db.execute(
                                        "DELETE FROM icloud_hme_aliases WHERE account_id=? AND remote_id=? AND state='pending'",
                                        (account_id, 'pending:' + candidate),
                                    )
                                    store.project(account_id)
                        raise
                    with self.store() as store:
                        with store.db:
                            store.require_version(account_id, account['config_version'])
                            store.reserved_identity(account_id, candidate, reserved)
                elif action in {'deactivate', 'delete'}:
                    with self.store() as store:
                        alias = store.alias(account_id, alias_id)
                    if alias['state'] == 'pending':
                        raise ValueError('待核对地址请先同步，不能重复写入')
                    if action == 'delete' and (not confirmed or alias['state'] != 'inactive'):
                        raise ValueError('请先停用地址并明确确认永久删除')
                    try:
                        client.mutate(action, {'anonymousId': alias['remote_id']})
                    except AppleProtocolError as error:
                        if error.kind in {'temporary_failure', 'invalid_response'}:
                            with self.store() as store:
                                with store.db:
                                    store.require_version(account_id, account['config_version'])
                                    store.db.execute("UPDATE icloud_hme_aliases SET state='pending',pending_action=? WHERE id=?", (action, alias_id))
                                    store.project(account_id)
                        raise
                    with self.store() as store:
                        with store.db:
                            store.require_version(account_id, account['config_version'])
                            store.db.execute('UPDATE icloud_hme_aliases SET state=? WHERE id=?', ('inactive' if action == 'deactivate' else 'removed', alias_id))
                            store.project(account_id)
                    self._success(account, row, client)
                    return
                elif action != 'sync':
                    raise ValueError('隐藏地址操作无效')
                directory = client.directory()
                client.check()
                with self.store() as store:
                    with store.db:
                        store.require_version(account_id, account['config_version'])
                        store.sync(account_id, directory)
                self._success(account, row, client)
            except AppleProtocolError as error:
                self._failure(account, row, error, client)
                raise
            finally:
                client.close()
                self.schedule(account_id)

    def stop(self):
        self.stopped.set()
        self.epoch += 1
        self.scheduler = None
        with self.guard:
            for event in list(self.auto_create_stops.values()):
                event.set()
