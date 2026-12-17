import unittest

from tests.test_batch_account_status_frontend import run_frontend


class TokenRefreshFrontendTests(unittest.TestCase):
    def test_single_retry_shows_each_success_message(self):
        result = run_frontend('''(async () => {
            renderRefreshAccountList = () => {};
            renderRefreshRuntimeLogs = () => {};
            for (const token_rotated of [true, false]) {
                const message = token_rotated ? '刷新成功，Token 已更新' : '验证成功，Token 未轮换，继续使用原 Token';
                fetch = async () => ({json: async () => ({success: true, token_rotated, message})});
                await retrySingleAccount(1, 'user@example.com');
            }
            return {events, logs: refreshModalState.runtimeLogs};
        })()''')
        toasts = [event[1] for event in result['events'] if event[0] == 'toast']
        self.assertEqual(toasts, [
            'user@example.com 刷新成功，Token 已更新',
            'user@example.com 验证成功，Token 未轮换，继续使用原 Token',
        ])
        self.assertIn('Token 未轮换', result['logs'][0]['title'])

    def test_stream_displays_success_message_and_updates_rotation(self):
        result = run_frontend('''(async () => {
            beginRefreshTaskRuntime = () => { refreshModalState.runtimeLogs = []; };
            renderRefreshAccountList = () => {};
            renderRefreshRuntimeLogs = () => {};
            setRefreshSnapshotCounts = () => {};
            EventSource = class { close() {} };
            refreshModalState.items = [{id: 1}, {id: 2}];
            await startRefreshEventStream('/mock-stream');
            for (const [account_id, token_rotated] of [[1, true], [2, false]]) {
                const message = token_rotated ? '刷新成功，Token 已更新' : '验证成功，Token 未轮换，继续使用原 Token';
                await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                    type: 'account_result', account_id, email: 'user@example.com',
                    status: 'success', token_rotated, message, total: 2, success_count: account_id,
                })});
            }
            return {items: refreshModalState.items, logs: refreshModalState.runtimeLogs};
        })()''')
        self.assertIs(result['items'][0]['last_refresh_token_rotated'], True)
        self.assertIs(result['items'][1]['last_refresh_token_rotated'], False)
        self.assertIn('Token 未轮换', result['logs'][0]['title'])
        self.assertIn('Token 已更新', result['logs'][1]['title'])

    def test_account_list_distinguishes_persisted_and_unknown_rotation(self):
        html = run_frontend('''(() => {
            escapeHtml = value => String(value ?? '');
            formatDateTime = value => value;
            syncRefreshPaginationControls = () => {};
            refreshModalState.items = [true, false, null].map((rotated, index) => ({
                id: index + 1, email: `user${index}@example.com`, last_refresh_status: 'success',
                last_refresh_token_rotated: rotated,
            }));
            renderRefreshAccountList(refreshModalState.items, 3);
            return document.getElementById('refreshAccountList').innerHTML;
        })()''')
        self.assertIn('Token 已更新', html)
        self.assertIn('Token 未轮换', html)
        self.assertIn('轮换结果未记录', html)

    def test_batch_refresh_toast_includes_rotation_counts(self):
        events = run_frontend('''(async () => {
            fetch = async () => ({json: async () => ({
                success: true, success_count: 2, failed_count: 0, skipped_count: 0,
                rotated_count: 1, unrotated_count: 1,
            })});
            await refreshSelectedAccounts();
            return events;
        })()''')
        self.assertIn(['toast', '批量刷新完成：成功 2（Token 已更新 1，未轮换 1），失败 0，跳过 0', 'success'], events)

    def test_account_list_displays_last_success_and_rotation_times(self):
        html = run_frontend('''(() => {
            escapeHtml = value => String(value ?? '');
            formatDateTime = value => `formatted:${value}`;
            formatRefreshTokenExpiry = value => `expiry:${value}`;
            syncRefreshPaginationControls = () => {};
            refreshModalState.items = [{
                id: 1, email: 'user@example.com', last_refresh_status: 'success',
                last_refresh_token_rotated: false,
                last_refresh_at: '2026-10-21 03:00:00',
                last_refresh_success_at: '2026-10-21 03:00:00',
                refresh_token_updated_at: '2026-10-01 03:00:00',
                refresh_token_expires_at: '2027-01-01T03:00:00+08:00',
            }, {id: 2, email: 'never@example.com', last_refresh_status: 'never'}];
            renderRefreshAccountList(refreshModalState.items, 2);
            return document.getElementById('refreshAccountList').innerHTML;
        })()''')
        self.assertIn('<th>最近成功刷新</th>', html)
        self.assertIn('<th>最近轮换</th>', html)
        self.assertIn('<th>RT 到期</th>', html)
        self.assertEqual(html.count('formatted:2026-10-21 03:00:00'), 2)
        self.assertIn('formatted:2026-10-01 03:00:00', html)
        self.assertIn('expiry:2027-01-01T03:00:00+08:00', html)

    def test_stream_uses_server_times_and_preserves_them_on_failure(self):
        result = run_frontend('''(() => {
            refreshModalState.items = [{id: 1}];
            applyRefreshResultToListItem({
                account_id: 1, status: 'success', token_rotated: true,
                last_refresh_at: '2026-10-01 03:00:00',
                last_refresh_success_at: '2026-10-01 03:00:00',
                refresh_token_updated_at: '2026-10-01 03:00:00',
            });
            applyRefreshResultToListItem({
                account_id: 1, status: 'success', token_rotated: false,
                last_refresh_at: '2026-10-21 03:00:00',
                last_refresh_success_at: '2026-10-21 03:00:00',
                refresh_token_updated_at: '2026-10-01 03:00:00',
            });
            applyRefreshResultToListItem({
                account_id: 1, status: 'failed', error_message: 'refresh failed',
                last_refresh_at: '2026-10-22 03:00:00',
            });
            return refreshModalState.items[0];
        })()''')
        self.assertEqual(result['last_refresh_at'], '2026-10-22 03:00:00')
        self.assertEqual(result['last_refresh_success_at'], '2026-10-21 03:00:00')
        self.assertEqual(result['refresh_token_updated_at'], '2026-10-01 03:00:00')

    def test_parallel_stream_tracks_multiple_active_accounts_and_passes_workers(self):
        result = run_frontend('''(async () => {
            escapeHtml = value => String(value ?? '');
            formatDateTime = value => value;
            formatRefreshTokenExpiry = value => value;
            syncRefreshPaginationControls = () => {};
            renderRefreshRuntimeLogs = () => {};
            setRefreshSnapshotCounts = () => {};
            loadRefreshStatusList = async () => {};
            refreshVisibleAccountList = async () => {};
            EventSource = class {
                constructor(url) { events.push(['sse', url]); }
                close() {}
            };
            const workersInput = document.getElementById('refreshParallelWorkersInput');
            workersInput.value = '8';
            refreshModalState.items = [
                {id: 1, email: 'a@example.com', last_refresh_status: 'never'},
                {id: 2, email: 'b@example.com', last_refresh_status: 'never'},
            ];
            await startRefreshEventStream('/mock-parallel-stream');
            const inputDisabledDuring = workersInput.disabled;
            await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                type: 'start', total: 2, delay_seconds: 0, parallel_workers: 8,
            })});
            await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                type: 'progress', current: 1, total: 2, account_id: 1, email: 'a@example.com',
                success_count: 0, failed_count: 0, parallel_workers: 8,
            })});
            await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                type: 'progress', current: 2, total: 2, account_id: 2, email: 'b@example.com',
                success_count: 0, failed_count: 0, parallel_workers: 8,
            })});
            const duringIds = Array.from(refreshModalState.activeRefreshingAccountIds);
            const htmlDuringBoth = document.getElementById('refreshAccountList').innerHTML;
            await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                type: 'account_result', account_id: 1, email: 'a@example.com',
                status: 'success', token_rotated: false, message: 'ok',
                total: 2, success_count: 1, failed_count: 0, parallel_workers: 8,
            })});
            const afterOneIds = Array.from(refreshModalState.activeRefreshingAccountIds);
            await refreshModalState.eventSource.onmessage({data: JSON.stringify({
                type: 'complete', total: 2, success_count: 2, failed_count: 0, parallel_workers: 8,
            })});
            const afterDoneIds = Array.from(refreshModalState.activeRefreshingAccountIds);
            const inputDisabledAfter = workersInput.disabled;
            return {
                duringIds, afterOneIds, afterDoneIds,
                inputDisabledDuring, inputDisabledAfter,
                activeRowCountDuring: (htmlDuringBoth.match(/is-refreshing/g) || []).length,
                workers: getConfiguredRefreshParallelWorkers(),
            };
        })()''')
        self.assertEqual(result['duringIds'], [1, 2])
        self.assertEqual(result['activeRowCountDuring'], 2)
        self.assertEqual(result['afterOneIds'], [2])
        self.assertEqual(result['afterDoneIds'], [])
        self.assertTrue(result['inputDisabledDuring'])
        self.assertFalse(result['inputDisabledAfter'])
        self.assertEqual(result['workers'], 8)

    def test_parallel_workers_change_validates_and_saves_setting(self):
        result = run_frontend('''(async () => {
            const input = document.getElementById('refreshParallelWorkersInput');
            input.value = '1';
            refreshModalState.parallelWorkers = 1;
            fetch = async (url, options) => {
                events.push(['put', url, JSON.parse(options.body)]);
                return {ok: true, json: async () => ({success: true})};
            };
            await handleRefreshParallelWorkersChange('99');
            const afterInvalid = input.value;
            await handleRefreshParallelWorkersChange('6');
            const afterValid = input.value;
            return {events, afterInvalid, afterValid, stateWorkers: refreshModalState.parallelWorkers};
        })()''')
        self.assertEqual(result['afterInvalid'], '1')
        self.assertEqual(result['afterValid'], '6')
        self.assertEqual(result['stateWorkers'], 6)
        self.assertIn(['toast', '刷新并发数必须在 1-50 之间', 'error'], result['events'])
        self.assertIn(['put', '/api/settings', {'refresh_parallel_workers': 6}], result['events'])
