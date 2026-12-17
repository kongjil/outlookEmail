import importlib.util
import os
import pathlib
import socket
import sys
import tempfile
import time
import unittest
from datetime import datetime, timedelta, timezone
from unittest.mock import MagicMock, patch

os.environ.setdefault("SECRET_KEY", "test-secret-key-for-pass2-audit")
if "DATABASE_PATH" not in os.environ:
    _tmp = tempfile.mkdtemp(prefix="outlookEmail-pass2-audit-")
    os.environ["DATABASE_PATH"] = os.path.join(_tmp, "test.db")

ROOT_DIR = pathlib.Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import web_outlook_app as app_mod


def _load_reset_script_module():
    script_path = ROOT_DIR / "scripts" / "reset_login_password.py"
    spec = importlib.util.spec_from_file_location("reset_login_password_pass2", script_path)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(mod)
    return mod


class SecondPassAuditFixesTests(unittest.TestCase):
    def setUp(self):
        self._tmpdir = tempfile.TemporaryDirectory(prefix="pass2-case-")
        self.db_path = os.path.join(self._tmpdir.name, "case.db")
        self._old_db = app_mod.DATABASE
        app_mod.DATABASE = self.db_path
        app_mod.app.config["TESTING"] = True
        app_mod.app.config["WTF_CSRF_ENABLED"] = False
        with app_mod.app.app_context():
            app_mod.init_db()
            app_mod.set_setting("login_password", app_mod.hash_password("TestPass123!"))
        app_mod.shutdown_scheduler()

    def tearDown(self):
        app_mod.shutdown_scheduler()
        app_mod.DATABASE = self._old_db
        self._tmpdir.cleanup()

    def _logged_in_client(self):
        client = app_mod.app.test_client()
        with client.session_transaction() as sess:
            sess["logged_in"] = True
            with app_mod.app.app_context():
                sess["login_session_version"] = app_mod.get_login_session_version()
        return client

    def test_p1_1_imap_proxy_connection_never_mutates_global_socket(self):
        original_socket_cls = socket.socket
        observed_global_socket = []
        created_socks = []

        class FakeSocksSocket:
            def __init__(self):
                self.proxy_args = None
                self.timeout = None
                self.connected_to = None
                created_socks.append(self)

            def settimeout(self, value):
                self.timeout = value

            def set_proxy(self, *args, **kwargs):
                observed_global_socket.append(socket.socket)
                self.proxy_args = (args, kwargs)

            def connect(self, addr):
                observed_global_socket.append(socket.socket)
                self.connected_to = addr
                raise ConnectionRefusedError("simulated proxy connect stop before IMAP greeting")

            def close(self):
                pass

        with patch.object(app_mod.socks, "socksocket", FakeSocksSocket):
            with self.assertRaises(ConnectionRefusedError):
                app_mod.open_imap_ssl_connection(
                    "outlook.office365.com",
                    993,
                    proxy_url="socks5h://u1:p1@127.0.0.1:1080",
                    timeout=12,
                )

        self.assertIs(socket.socket, original_socket_cls)
        self.assertEqual(len(created_socks), 1)
        self.assertEqual(created_socks[0].connected_to, ("outlook.office365.com", 993))
        self.assertTrue(all(cls is original_socket_cls for cls in observed_global_socket))

        with app_mod.proxy_socket_context("socks5://127.0.0.1:1080"):
            self.assertIs(socket.socket, original_socket_cls)

    def test_p1_2_sse_generator_exit_finalizes_running_snapshot_and_worker_isolates_error(self):
        with app_mod.app.app_context():
            db = app_mod.get_db()
            for idx in range(3):
                db.execute(
                    """
                    INSERT INTO accounts (email, password, client_id, refresh_token, group_id, status, account_type)
                    VALUES (?, '', 'cid', ?, 1, 'active', 'outlook')
                    """,
                    (f"u{idx}@example.com", app_mod.encrypt_data(f"rt-{idx}")),
                )
            db.commit()

        gen = app_mod.stream_full_refresh_events("manual", "manual")
        first_chunk = next(gen)
        self.assertIn('"type": "start"', first_chunk)
        gen.close()

        self.assertFalse(app_mod.token_refresh_run_lock.locked())
        with app_mod.app.app_context():
            snap = app_mod.get_token_refresh_snapshot()
            stats = app_mod.build_refresh_stats()
            self.assertNotEqual(snap.get("status"), "running")
            self.assertFalse(stats.get("running"))

            # Verify stale 'running' recovery when lock is free
            app_mod.mark_token_refresh_snapshot_running("manual", 3)
            app_mod.get_db().commit()
            self.assertTrue(app_mod.recover_stale_running_token_refresh_snapshot())
            self.assertNotEqual(app_mod.get_token_refresh_snapshot().get("status"), "running")

        # Verify worker exception isolation in parallel refresh
        def flaky_refresh(account, refresh_type, db_conn=None):
            if account["email"] == "u1@example.com":
                raise RuntimeError("unexpected sqlite/network worker crash")
            return {
                "id": account["id"],
                "email": account["email"],
                "success": True,
                "error_message": "",
                "message": "ok",
                "token_rotated": False,
            }

        with patch.object(app_mod, "refresh_outlook_account_token", side_effect=flaky_refresh):
            conn = app_mod.open_refresh_db_connection()
            try:
                accounts = app_mod.load_active_outlook_accounts_for_refresh(conn)
                after_events = [
                    step
                    for step in app_mod._iter_refresh_execution(
                        accounts, "manual", conn=conn, delay_seconds=0, parallel_workers=3
                    )
                    if step.get("_kind") == "after_account"
                ]
            finally:
                conn.close()

        self.assertEqual(len(after_events), 3)
        by_email = {item["account"]["email"]: item["result"] for item in after_events}
        self.assertFalse(by_email["u1@example.com"]["success"])
        self.assertTrue(by_email["u0@example.com"]["success"])
        self.assertTrue(by_email["u2@example.com"]["success"])

    def test_p1_3_webdav_schedule_hot_reload_and_idle_icloud_scheduler_cleanup(self):
        with app_mod.app.app_context():
            app_mod.set_setting("refresh_strategy_mode", "disabled")
            app_mod.set_setting("enable_scheduled_refresh", "false")
            app_mod.set_setting(app_mod.REFRESH_LEGACY_RETIRED_SETTING, "true")
            app_mod.set_setting("webdav_backup_enabled", "false")

        self.assertIsNone(app_mod.init_scheduler())
        self.assertIsNone(app_mod.icloud_manager.scheduler)

        client = self._logged_in_client()
        with patch.dict(os.environ, {"WERKZEUG_RUN_MAIN": "true"}, clear=False):
            resp = client.put(
                "/api/settings",
                json={
                    "webdav_backup_enabled": True,
                    "webdav_backup_url": "https://dav.example.com/backups/",
                    "webdav_backup_username": "tester",
                    "webdav_backup_password": "secret",
                    "webdav_backup_cron": "20 3 * * *",
                    "webdav_backup_verify_password": "TestPass123!",
                },
            )
            self.assertEqual(resp.status_code, 200)
            self.assertTrue(resp.get_json()["success"])
            self.assertIsNotNone(app_mod.scheduler_instance)
            self.assertIsNotNone(app_mod.scheduler_instance.get_job("webdav_backup"))

            resp_off = client.put(
                "/api/settings",
                json={
                    "webdav_backup_enabled": False,
                    "webdav_backup_verify_password": "TestPass123!",
                },
            )
            self.assertEqual(resp_off.status_code, 200)
            self.assertTrue(resp_off.get_json()["success"])
            self.assertIsNone(app_mod.scheduler_instance.get_job("webdav_backup"))

    def test_p1_4_parallel_forwarding_isolates_worker_exception_and_corrupt_cf_secret(self):
        def boom_account(row, cfg):
            if row["id"] == 1:
                raise RuntimeError("boom in account worker")
            return {
                "account_id": row["id"],
                "email": row["email"],
                "fetched_count": 2,
                "had_processing_failure": False,
                "error": "",
                "channel_send_ms": 0,
                "email_success_count": 1,
                "telegram_success_count": 0,
                "wecom_success_count": 0,
                "feishu_success_count": 0,
                "total_ms": 5,
            }

        with patch.object(app_mod, "process_forwarding_account", side_effect=boom_account):
            acc_results, cf_results = app_mod.run_forwarding_sources_parallel(
                [{"id": 1, "email": "bad@example.com"}, {"id": 2, "email": "ok@example.com"}],
                [],
                {"parallel_workers": 2},
            )

        self.assertEqual(len(cf_results), 0)
        self.assertEqual(len(acc_results), 2)
        by_id = {r["account_id"]: r for r in acc_results}
        self.assertTrue(by_id[1]["had_processing_failure"])
        self.assertFalse(by_id[2]["had_processing_failure"])

        # Corrupt encrypted admin_password must not raise secondary RuntimeError
        self.assertEqual(
            app_mod._safe_decrypt_cf_worker_password({"admin_password": "enc:corrupted-token"}),
            "",
        )

    def test_p2_1_batch_operations_handle_more_than_1000_account_ids(self):
        with app_mod.app.app_context():
            db = app_mod.get_db()
            db.executemany(
                """
                INSERT INTO accounts (email, password, client_id, refresh_token, group_id, status, account_type)
                VALUES (?, '', 'cid', 'rt', 1, 'active', 'outlook')
                """,
                [(f"bulk{i}@example.com",) for i in range(1050)],
            )
            db.commit()
            all_ids = [r["id"] for r in db.execute("SELECT id FROM accounts ORDER BY id").fetchall()]
            self.assertEqual(len(all_ids), 1050)

            selected = app_mod.load_selected_outlook_accounts_for_refresh(db, all_ids)
            self.assertEqual(len(selected), 1050)

            queried = app_mod.query_refreshable_accounts(db_conn=db, account_ids=all_ids, page=1, page_size=50)
            self.assertEqual(queried["total"], 1050)
            self.assertEqual(len(queried["items"]), 50)

            proxy_res = app_mod.update_accounts_proxy_by_ids(all_ids, proxy_url="socks5://127.0.0.1:1080")
            self.assertTrue(proxy_res["success"])
            self.assertEqual(proxy_res["updated_count"], 1050)

            fwd_res = app_mod.update_accounts_forwarding_by_ids(all_ids, True)
            self.assertTrue(fwd_res["success"])
            self.assertEqual(fwd_res["updated_count"], 1050)

            status_res = app_mod.update_accounts_status_by_ids(all_ids, "inactive")
            self.assertTrue(status_res["success"])
            self.assertEqual(status_res["updated_count"], 1050)

            del_res = app_mod.delete_accounts_by_ids(all_ids)
            self.assertTrue(del_res["success"])
            self.assertEqual(del_res["deleted_count"], 1050)

    def test_p2_2_legacy_scheduled_refresh_handles_utc_naive_and_aware_timestamps(self):
        t_naive = app_mod._parse_utc_timestamp_value("2026-11-30 01:00:00")
        t_aware = app_mod._parse_utc_timestamp_value("2026-11-30T09:00:00+08:00")
        t_z = app_mod._parse_utc_timestamp_value("2026-11-30T01:00:00Z")
        self.assertEqual(t_naive, t_aware)
        self.assertEqual(t_naive, t_z)

        with app_mod.app.app_context():
            app_mod.set_setting("refresh_strategy_mode", "legacy")
            app_mod.set_setting("enable_scheduled_refresh", "true")
            app_mod.set_setting(app_mod.REFRESH_LEGACY_RETIRED_SETTING, "false")
            app_mod.set_setting("use_cron_schedule", "false")
            app_mod.set_setting("refresh_interval_days", "not-an-int")

        recent_iso = (datetime.now(timezone.utc) - timedelta(hours=2)).isoformat()
        with patch.object(app_mod, "build_refresh_stats", return_value={"last_refresh_time": recent_iso}), \
             patch.object(app_mod, "trigger_refresh_internal") as mock_trigger:
            app_mod.scheduled_refresh_task()
            mock_trigger.assert_not_called()

    def test_p2_3_reset_login_password_dry_run_check_db_does_not_prompt_or_modify(self):
        reset_mod = _load_reset_script_module()
        with app_mod.app.app_context():
            before_hash = app_mod.get_setting("login_password")
            before_ver = app_mod.get_login_session_version()

        with patch.dict(os.environ, {"DATABASE_PATH": self.db_path}, clear=False), \
             patch.object(sys.stdin, "isatty", return_value=False), \
             patch.object(reset_mod, "prompt_new_password", side_effect=AssertionError("must not prompt")):
            exit_code = reset_mod.main(["--dry-run-check-db"])

        self.assertEqual(exit_code, 0)
        with app_mod.app.app_context():
            self.assertEqual(app_mod.get_setting("login_password"), before_hash)
            self.assertEqual(app_mod.get_login_session_version(), before_ver)

    def test_p2_4_and_p3_non_dict_json_rejected_and_graph_tasks_pruned(self):
        client = self._logged_in_client()
        for method, path in [
            ("POST", "/api/oauth/graph-extract-token"),
            ("POST", "/api/groups"),
            ("PUT", "/api/settings"),
            ("POST", "/api/emails/mark-read"),
            ("POST", "/api/temp-emails/generate"),
        ]:
            resp = client.open(path, method=method, json=[1, 2, 3])
            self.assertEqual(resp.status_code, 400, msg=f"{method} {path} returned {resp.status_code}")
            self.assertFalse(resp.get_json()["success"])

        with app_mod.GRAPH_OAUTH_TASKS_LOCK:
            app_mod.GRAPH_OAUTH_TASKS.clear()
            app_mod.GRAPH_OAUTH_TASKS["stale-task"] = {"account_id": 1, "mode": "graph", "created_at": 1.0}
            app_mod._prune_expired_graph_oauth_tasks(time.time())
            self.assertNotIn("stale-task", app_mod.GRAPH_OAUTH_TASKS)

        self.assertEqual(app_mod._parse_safe_smtp_port("bad-port", 465), 465)
        self.assertEqual(app_mod._parse_safe_smtp_port("99999", 465), 465)
        self.assertEqual(app_mod._parse_safe_smtp_port("587", 465), 587)


if __name__ == "__main__":
    unittest.main()
