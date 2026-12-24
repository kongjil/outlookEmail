import importlib
import json
import os
import tempfile
import threading
import unittest
from unittest.mock import patch


_import_directory = tempfile.TemporaryDirectory(prefix='outlookEmail-parallel-refresh-import-')
with patch.dict(os.environ, {
    'SECRET_KEY': os.environ.get('SECRET_KEY', 'test-secret-key'),
    'DATABASE_PATH': os.path.join(_import_directory.name, 'import.db'),
    'WERKZEUG_RUN_MAIN': 'false',
}):
    web_outlook_app = importlib.import_module('web_outlook_app')


class ParallelTokenRefreshTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory(prefix='outlookEmail-parallel-refresh-')
        self.addCleanup(self.temp_dir.cleanup)
        self.database = os.path.join(self.temp_dir.name, 'test.db')

        db_patch = patch.object(web_outlook_app, 'DATABASE', self.database)
        db_patch.start()
        self.addCleanup(db_patch.stop)

        config_patch = patch.dict(web_outlook_app.app.config, TESTING=True, WTF_CSRF_ENABLED=False)
        config_patch.start()
        self.addCleanup(config_patch.stop)

        with web_outlook_app.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute("UPDATE settings SET value = '5' WHERE key = 'refresh_delay_seconds'")
            db.commit()

        self.client = web_outlook_app.app.test_client()
        with self.client.session_transaction() as session:
            session['logged_in'] = True

        self.account_ids = []
        with web_outlook_app.app.app_context():
            for idx in range(1, 5):
                email = f'parallel-{idx}@outlook.com'
                self.assertTrue(
                    web_outlook_app.add_account(
                        email,
                        'password123',
                        '24d9a0ed-8787-4584-883c-2fd79308940a',
                        f'0.AXEA_old_{idx}',
                    )
                )
                self.account_ids.append(web_outlook_app.get_account_by_email(email)['id'])

    def test_settings_api_roundtrips_and_validates_refresh_parallel_workers(self):
        get_resp = self.client.get('/api/settings')
        self.assertEqual(get_resp.status_code, 200)
        self.assertEqual(get_resp.get_json()['settings']['refresh_parallel_workers'], '1')

        put_resp = self.client.put('/api/settings', json={'refresh_parallel_workers': 12})
        self.assertEqual(put_resp.status_code, 200)
        self.assertTrue(put_resp.get_json()['success'])
        self.assertEqual(self.client.get('/api/settings').get_json()['settings']['refresh_parallel_workers'], '12')

        for invalid in (0, 51, 'abc'):
            bad_resp = self.client.put('/api/settings', json={'refresh_parallel_workers': invalid})
            self.assertEqual(bad_resp.status_code, 200)
            bad_payload = bad_resp.get_json()
            self.assertFalse(bad_payload['success'])
            self.assertIn('刷新并发数', bad_payload['error'])

        with web_outlook_app.app.app_context():
            self.assertEqual(web_outlook_app.normalize_refresh_parallel_workers('999'), 50)
            self.assertEqual(web_outlook_app.normalize_refresh_parallel_workers('0'), 1)
            self.assertEqual(web_outlook_app.normalize_refresh_parallel_workers('bad'), 1)

    def test_stream_full_refresh_runs_concurrently_with_independent_db_connections(self):
        self.client.put('/api/settings', json={'refresh_parallel_workers': 4})
        barrier = threading.Barrier(4, timeout=5)
        seen_threads = set()
        seen_lock = threading.Lock()
        real_open = web_outlook_app.open_refresh_db_connection
        opened_conns = []

        def tracked_open():
            conn = real_open()
            opened_conns.append(conn)
            return conn

        def fake_test_refresh(client_id, refresh_token, *_args, **_kwargs):
            with seen_lock:
                seen_threads.add(threading.get_ident())
            barrier.wait()
            suffix = refresh_token.rsplit('_', 1)[-1]
            return (True, None, f'0.AXEA_rotated_{suffix}', 'graph', 7200)

        task_all_resp = self.client.post('/api/accounts/refresh-all-task', json={})
        self.assertEqual(task_all_resp.status_code, 200)
        refresh_all_stream_url = task_all_resp.get_json()['stream_url']
        with patch.object(web_outlook_app, 'open_refresh_db_connection', side_effect=tracked_open), \
             patch.object(web_outlook_app, 'test_refresh_token', side_effect=fake_test_refresh):
            response = self.client.get(refresh_all_stream_url)
            body = response.get_data(as_text=True)

        self.assertEqual(response.status_code, 200)
        self.assertEqual(len(seen_threads), 4)
        # 1 coordinator connection + 4 worker connections
        self.assertEqual(len(opened_conns), 5)

        events = [
            json.loads(line.removeprefix('data: ').strip())
            for line in body.splitlines()
            if line.startswith('data: ')
        ]
        self.assertEqual(events[0]['type'], 'start')
        self.assertEqual(events[0]['parallel_workers'], 4)
        self.assertEqual(events[0]['delay_seconds'], 0)
        self.assertFalse(any(e['type'] == 'delay' for e in events))
        self.assertEqual(events[-1]['type'], 'complete')
        self.assertEqual(events[-1]['success_count'], 4)
        self.assertEqual(events[-1]['failed_count'], 0)
        self.assertEqual(events[-1]['parallel_workers'], 4)

        with web_outlook_app.app.app_context():
            db = web_outlook_app.get_db()
            for idx, account_id in enumerate(self.account_ids, 1):
                acc = web_outlook_app.get_account_by_id(account_id)
                self.assertEqual(acc['refresh_token'], f'0.AXEA_rotated_{idx}')
                self.assertEqual(acc['last_refresh_status'], 'success')
                self.assertEqual(acc['last_refresh_token_rotated'], 1)
            log_count = db.execute('SELECT COUNT(*) FROM account_refresh_logs').fetchone()[0]
            self.assertEqual(log_count, 4)

    def test_selected_and_failed_streams_and_batch_endpoints_support_parallel_workers(self):
        # Selected stream with per-request parallel_workers override (DB setting remains 1)
        barrier = threading.Barrier(4, timeout=5)

        def fake_selected_refresh(client_id, refresh_token, *_args, **_kwargs):
            barrier.wait()
            return (True, None, '', 'graph', None)

        task_resp = self.client.post('/api/accounts/refresh-selected-stream', json={
            'account_ids': self.account_ids,
            'parallel_workers': 4,
        })
        self.assertEqual(task_resp.status_code, 200)
        stream_url = task_resp.get_json()['stream_url']

        with patch.object(web_outlook_app, 'test_refresh_token', side_effect=fake_selected_refresh):
            stream_resp = self.client.get(stream_url)
            events = [
                json.loads(line.removeprefix('data: ').strip())
                for line in stream_resp.get_data(as_text=True).splitlines()
                if line.startswith('data: ')
            ]
        self.assertEqual(events[0]['parallel_workers'], 4)
        self.assertEqual(events[-1]['type'], 'complete')
        self.assertEqual(events[-1]['success_count'], 4)

        # Mark all 4 failed and test failed stream concurrently
        with web_outlook_app.app.app_context():
            db = web_outlook_app.get_db()
            db.execute("UPDATE accounts SET last_refresh_status = 'failed'")
            db.commit()

        failed_barrier = threading.Barrier(4, timeout=5)

        def fake_retry_refresh(client_id, refresh_token, *_args, **_kwargs):
            failed_barrier.wait()
            return (True, None, f'{refresh_token}_retry', 'imap', 3600)

        failed_task_resp = self.client.post('/api/accounts/refresh-failed-task', json={'parallel_workers': 4})
        self.assertEqual(failed_task_resp.status_code, 200)
        failed_stream_url = failed_task_resp.get_json()['stream_url']
        with patch.object(web_outlook_app, 'test_refresh_token', side_effect=fake_retry_refresh):
            failed_stream_resp = self.client.get(failed_stream_url)
            failed_events = [
                json.loads(line.removeprefix('data: ').strip())
                for line in failed_stream_resp.get_data(as_text=True).splitlines()
                if line.startswith('data: ')
            ]
        self.assertEqual(failed_events[0]['parallel_workers'], 4)
        self.assertEqual(failed_events[-1]['type'], 'complete')
        self.assertEqual(failed_events[-1]['success_count'], 4)

        # Synchronous batch endpoint with parallel_workers=4
        sync_barrier = threading.Barrier(4, timeout=5)

        def fake_sync_refresh(client_id, refresh_token, *_args, **_kwargs):
            sync_barrier.wait()
            return (True, None, '', 'graph', None)

        with patch.object(web_outlook_app, 'test_refresh_token', side_effect=fake_sync_refresh):
            sync_resp = self.client.post('/api/accounts/refresh-selected', json={
                'account_ids': self.account_ids,
                'parallel_workers': 4,
            })
        sync_payload = sync_resp.get_json()
        self.assertEqual(sync_resp.status_code, 200)
        self.assertEqual(sync_payload['success_count'], 4)
        self.assertEqual(sync_payload['unrotated_count'], 4)
        self.assertEqual(sync_payload['parallel_workers'], 4)

    def test_parallel_stream_stops_dispatching_new_accounts_when_stop_requested(self):
        with web_outlook_app.app.app_context():
            for idx in (5, 6):
                web_outlook_app.add_account(
                    f'parallel-{idx}@outlook.com',
                    'password123',
                    '24d9a0ed-8787-4584-883c-2fd79308940a',
                    f'0.AXEA_old_{idx}',
                )

        first_wave_barrier = threading.Barrier(2, timeout=5)
        dispatched = []
        dispatched_lock = threading.Lock()

        def fake_refresh(account, *_args, **_kwargs):
            with dispatched_lock:
                dispatched.append(account['email'])
                index = len(dispatched)
            if index <= 2:
                first_wave_barrier.wait()
                web_outlook_app.request_token_refresh_stop()
            return {'success': True, 'message': 'Token 刷新成功'}

        with patch.object(web_outlook_app, 'refresh_outlook_account_token', side_effect=fake_refresh):
            stream = web_outlook_app.stream_full_refresh_events('manual_all', 'manual', parallel_workers=2)
            try:
                events = [json.loads(item.removeprefix('data: ').strip()) for item in stream]
            finally:
                stream.close()

        self.assertEqual(len(dispatched), 2)
        self.assertEqual(events[-1]['type'], 'stopped')
        self.assertEqual(events[-1]['processed_count'], 2)
        self.assertEqual(events[-1]['parallel_workers'], 2)

    def test_invalid_parallel_workers_returns_400_on_post_endpoints(self):
        for url in ('/api/accounts/refresh-selected-stream', '/api/accounts/refresh-selected', '/api/accounts/refresh-failed'):
            resp = self.client.post(url, json={'account_ids': self.account_ids, 'parallel_workers': 99})
            self.assertEqual(resp.status_code, 400)
            payload = resp.get_json()
            self.assertFalse(payload['success'])
            self.assertIn('刷新并发数', payload['error'])

    def test_run_full_refresh_respects_parallel_workers_when_owning_connection(self):
        self.client.put('/api/settings', json={'refresh_parallel_workers': 4})
        barrier = threading.Barrier(4, timeout=5)

        def fake_refresh(client_id, refresh_token, *_args, **_kwargs):
            barrier.wait()
            return (True, None, '', 'graph', None)

        with patch.object(web_outlook_app, 'test_refresh_token', side_effect=fake_refresh):
            result = web_outlook_app.run_full_refresh('scheduled', 'scheduled')

        self.assertEqual(result['type'], 'complete')
        self.assertEqual(result['success_count'], 4)
        self.assertEqual(result['parallel_workers'], 4)


if __name__ == '__main__':
    unittest.main()
