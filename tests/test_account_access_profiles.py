import importlib
import os
import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from concurrent.futures import ThreadPoolExecutor
from unittest.mock import MagicMock
from unittest.mock import patch


os.environ.setdefault('SECRET_KEY', 'test-secret-key')
_temp_dir = tempfile.mkdtemp(prefix='outlookEmail-access-profile-tests-')
os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')

app_module = importlib.import_module('web_outlook_app')


class FakeResponse:
    status_code = 200

    @staticmethod
    def json():
        return {'access_token': 'access-token'}


class AccountAccessProfileTests(unittest.TestCase):
    def setUp(self):
        app_module.init_db()

    def test_database_migration_adds_access_profile_columns(self):
        with sqlite3.connect(app_module.DATABASE) as conn:
            columns = {row[1] for row in conn.execute('PRAGMA table_info(accounts)')}
        self.assertIn('mail_protocol', columns)
        self.assertIn('oauth_authority', columns)
        self.assertIn('health_status', columns)
        self.assertIn('graph_status', columns)
        self.assertIn('imap_status', columns)
        self.assertIn('permission_scopes', columns)

    def test_graph_token_uses_consumers_authority(self):
        with patch.object(app_module, 'post_with_proxy_fallback', return_value=FakeResponse()) as request:
            result = app_module.get_access_token_graph_result(
                'client-id', 'refresh-token', oauth_authority='consumers'
            )
        self.assertTrue(result['success'])
        self.assertEqual(
            request.call_args.args[0],
            'https://login.microsoftonline.com/consumers/oauth2/v2.0/token',
        )

    def test_imap_token_uses_configured_common_authority(self):
        with patch.object(app_module, 'post_with_proxy_fallback', return_value=FakeResponse()) as request:
            result = app_module.get_access_token_imap_result(
                'client-id', 'refresh-token', oauth_authority='common'
            )
        self.assertTrue(result['success'])
        self.assertEqual(
            request.call_args.args[0],
            'https://login.microsoftonline.com/common/oauth2/v2.0/token',
        )

    def test_graph_only_does_not_fallback_to_imap(self):
        account = {
            'email': 'graph@example.com',
            'client_id': 'client-id',
            'refresh_token': 'refresh-token',
            'account_type': 'outlook',
            'mail_protocol': 'graph',
            'oauth_authority': 'consumers',
        }
        with patch.object(app_module, 'get_emails_graph', return_value={'success': False, 'error': 'failed'}) as graph, \
                patch.object(app_module, 'get_emails_imap_with_server') as imap:
            result = app_module.fetch_account_folder_emails(account, 'inbox', 0, 20)
        self.assertFalse(result['success'])
        self.assertEqual(graph.call_args.args[-1], 'consumers')
        imap.assert_not_called()

    def test_imap_oauth_skips_graph(self):
        account = {
            'email': 'imap@example.com',
            'client_id': 'client-id',
            'refresh_token': 'refresh-token',
            'account_type': 'outlook',
            'mail_protocol': 'imap_oauth',
            'oauth_authority': 'consumers',
        }
        with patch.object(app_module, 'get_emails_graph') as graph, \
                patch.object(app_module, 'get_emails_imap_with_server', return_value={
                    'success': True, 'emails': [], 'has_more': False
                }) as imap:
            result = app_module.fetch_account_folder_emails(account, 'inbox', 0, 20)
        self.assertTrue(result['success'])
        graph.assert_not_called()
        self.assertEqual(imap.call_args.args[-1], 'consumers')

    def test_auto_falls_back_from_graph_to_imap(self):
        account = {
            'email': 'auto@example.com',
            'client_id': 'client-id',
            'refresh_token': 'refresh-token',
            'account_type': 'outlook',
            'mail_protocol': 'auto',
            'oauth_authority': 'common',
        }
        with patch.object(app_module, 'get_emails_graph', return_value={'success': False, 'error': 'failed'}), \
                patch.object(app_module, 'get_emails_imap_with_server', return_value={
                    'success': True, 'emails': [], 'has_more': False
                }) as imap:
            result = app_module.fetch_account_folder_emails(account, 'inbox', 0, 20)
        self.assertTrue(result['success'])
        self.assertEqual(result['method'], 'IMAP (New)')
        self.assertEqual(imap.call_args.args[-1], 'common')

    def test_permission_probe_classifies_full_access(self):
        class FakeImap:
            def authenticate(self, *_args):
                return 'OK', []

            def select(self, *_args, **_kwargs):
                return 'OK', [b'1']

            def logout(self):
                return 'BYE', []

        token = {'success': True, 'access_token': 'token', 'scope': 'Mail.Read IMAP.AccessAsUser.All'}
        with patch.object(app_module, 'get_access_token_graph_result', return_value=token), \
                patch.object(app_module, 'get_access_token_imap_result', return_value=token), \
                patch.object(app_module, 'get_with_proxy_fallback', return_value=FakeResponse()), \
                patch.object(app_module.imaplib, 'IMAP4_SSL', return_value=FakeImap()):
            result = app_module.probe_account_permissions(
                'user@outlook.com', 'client-id', 'refresh-token',
                mail_protocol='auto', oauth_authority='consumers'
            )
        self.assertTrue(result['success'])
        self.assertEqual(result['health_status'], 'all')
        self.assertEqual(result['graph_status'], 'ok')
        self.assertEqual(result['imap_status'], 'ok')

    def test_permission_probe_respects_configured_protocol(self):
        graph_token = {'success': True, 'access_token': 'token', 'scope': 'Mail.Read'}
        with patch.object(app_module, 'get_access_token_graph_result', return_value=graph_token), \
                patch.object(app_module, 'get_access_token_imap_result', return_value={
                    'success': False, 'error': 'scope missing'
                }), patch.object(app_module, 'get_with_proxy_fallback', return_value=FakeResponse()):
            result = app_module.probe_account_permissions(
                'user@outlook.com', 'client-id', 'refresh-token',
                mail_protocol='imap_oauth', oauth_authority='consumers'
            )
        self.assertFalse(result['success'])
        self.assertEqual(result['health_status'], 'graph_only')


class TokenKeepaliveTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory(prefix='outlook-keepalive-')
        self.database_patch = patch.object(app_module, 'DATABASE', os.path.join(self.temp_dir.name, 'test.db'))
        self.database_patch.start()
        self.network_patch = patch.object(app_module.requests, 'request', side_effect=AssertionError('Unexpected network access'))
        self.network_patch.start()
        app_module.init_db()
        self.context = app_module.app.app_context()
        self.context.push()
        self.conn = app_module.get_db()
        app_module.set_setting('refresh_interval_days', '30')
        app_module.set_setting('refresh_delay_seconds', '0')

    def tearDown(self):
        self.context.pop()
        self.network_patch.stop()
        self.database_patch.stop()
        self.temp_dir.cleanup()

    def add_account(self, name, days_ago=31, **kwargs):
        self.assertTrue(app_module.add_account(
            f'{name}@outlook.com', 'password', 'shared-client', f'{name}-rt', **kwargs
        ))
        account = app_module.get_account_by_email(f'{name}@outlook.com')
        timestamp = (datetime.now(timezone.utc) - timedelta(days=days_ago)).isoformat()
        self.conn.execute('UPDATE accounts SET last_refresh_at = ? WHERE id = ?', (timestamp, account['id']))
        self.conn.commit()
        return account['id']

    def row(self, account_id):
        return self.conn.execute('SELECT * FROM accounts WHERE id = ?', (account_id,)).fetchone()

    def test_both_token_exchanges_encrypt_new_rt_and_leave_other_accounts_untouched(self):
        for name, token_function in (
            ('graph', app_module.get_access_token_graph_result),
            ('imap', app_module.get_access_token_imap_result),
        ):
            with self.subTest(protocol=name):
                account_id = self.add_account(name)
                other_id = self.add_account(f'{name}-other')
                response = MagicMock(status_code=200)
                response.json.return_value = {'access_token': 'at', 'refresh_token': 'rotated-rt'}
                with patch.object(app_module, 'post_with_proxy_fallback', return_value=response) as request:
                    result = token_function('shared-client', f'{name}-rt')
                self.assertIn('offline_access', request.call_args.kwargs['data']['scope'].split())
                self.assertTrue(result['success'])
                self.assertTrue(self.row(account_id)['refresh_token'].startswith('enc:'))
                self.assertEqual(app_module.decrypt_data(self.row(account_id)['refresh_token']), 'rotated-rt')
                self.assertEqual(app_module.decrypt_data(self.row(other_id)['refresh_token']), f'{name}-other-rt')
                self.assertNotIn(account_id, {row['id'] for row in app_module.load_keepalive_target_accounts(self.conn)})

    def test_exchange_without_new_rt_preserves_credentials_and_updates_activity(self):
        account_id = self.add_account('unchanged')
        original = self.row(account_id)['refresh_token']
        with patch.object(app_module, 'post_with_proxy_fallback', return_value=FakeResponse()):
            self.assertTrue(app_module.get_access_token_graph_result('shared-client', 'unchanged-rt')['success'])
        self.assertEqual(self.row(account_id)['refresh_token'], original)
        self.assertEqual(app_module.load_keepalive_target_accounts(self.conn), [])

    def test_concurrent_rotations_do_not_overwrite_newer_credentials(self):
        account_id = self.add_account('concurrent')
        with ThreadPoolExecutor(max_workers=3) as executor:
            list(executor.map(
                lambda index: app_module.save_token_exchange('shared-client', 'concurrent-rt', f'new-rt-{index}'),
                range(3),
            ))
        first_saved = self.row(account_id)['refresh_token']
        app_module.save_token_exchange('shared-client', 'concurrent-rt', 'late-old-response')
        self.assertEqual(self.row(account_id)['refresh_token'], first_saved)
        self.assertIn(app_module.decrypt_data(first_saved), {'new-rt-0', 'new-rt-1', 'new-rt-2'})

    def test_old_exchange_response_cannot_overwrite_manual_import(self):
        account_id = self.add_account('reimport')
        def exchange(*_args, **_kwargs):
            self.assertTrue(app_module.import_outlook_accounts_to_pool(
                'reimport@outlook.com----password----shared-client----manual-new-rt'
            )['success'])
            response = MagicMock(status_code=200)
            response.json.return_value = {'access_token': 'at', 'refresh_token': 'stale-new-rt'}
            return response
        with patch.object(app_module, 'post_with_proxy_fallback', side_effect=exchange):
            self.assertTrue(app_module.get_access_token_graph_result('shared-client', 'reimport-rt')['success'])
        self.assertEqual(app_module.decrypt_data(self.row(account_id)['refresh_token']), 'manual-new-rt')

    def test_deadlines_are_per_account_and_invalid_accounts_are_always_excluded(self):
        due_id = self.add_account('due')
        recent_id = self.add_account('recent', days_ago=10)
        invalid_id = self.add_account('invalid', days_ago=60)
        inactive_id = self.add_account('disabled')
        self.conn.execute("UPDATE accounts SET health_status = 'token_invalid' WHERE id = ?", (invalid_id,))
        self.conn.execute("UPDATE accounts SET status = 'inactive' WHERE id = ?", (inactive_id,))
        self.conn.execute(
            "INSERT INTO account_refresh_logs (account_id, account_email, refresh_type, status) "
            "VALUES (?, 'recent@outlook.com', 'scheduled', 'success')", (recent_id,),
        )
        self.conn.commit()
        self.assertEqual({row['id'] for row in app_module.load_keepalive_target_accounts(self.conn)}, {due_id})
        self.assertEqual({row['id'] for row in app_module.load_keepalive_target_accounts(self.conn, True)}, {due_id, recent_id})

    def test_scheduled_task_reads_one_message_and_records_result(self):
        account_id = self.add_account('light', mail_protocol='graph', oauth_authority='consumers')
        with patch.object(app_module, 'fetch_account_folder_emails', return_value={
            'success': True, 'emails': [], 'method': 'Graph API',
        }) as fetch, patch.object(app_module, 'send_forward_telegram') as forward:
            app_module.scheduled_refresh_task()
        self.assertEqual(fetch.call_count, 1)
        self.assertEqual(fetch.call_args.args[1:4], ('inbox', 0, 1))
        self.assertEqual(fetch.call_args.args[0]['oauth_authority'], 'consumers')
        forward.assert_not_called()
        self.assertEqual(app_module.load_keepalive_target_accounts(self.conn), [])
        log = self.conn.execute('SELECT * FROM account_refresh_logs WHERE account_id = ?', (account_id,)).fetchone()
        self.assertEqual((log['refresh_type'], log['status']), ('scheduled', 'success'))

    def test_expired_grant_stops_automatic_queries_until_manual_reimport(self):
        account_id = self.add_account('expired', mail_protocol='graph')
        with patch.object(app_module, 'fetch_account_folder_emails', return_value={
            'success': False,
            'details': {'graph': {'code': 'GRAPH_TOKEN_FAILED', 'details': 'refresh token has expired'}},
        }) as fetch:
            app_module.scheduled_refresh_task()
            app_module.scheduled_refresh_task()
        self.assertEqual(fetch.call_count, 1)
        self.assertEqual(self.row(account_id)['health_status'], 'token_invalid')
        self.assertEqual(app_module.load_keepalive_target_accounts(self.conn, True), [])
        original_forward_cursor = self.row(account_id)['forward_last_checked_at']
        app_module.import_outlook_accounts_to_pool(
            'expired@outlook.com----password----shared-client----replacement-rt'
        )
        row = self.row(account_id)
        self.assertEqual((row['health_status'], row['status']), ('', 'active'))
        self.assertEqual(row['forward_last_checked_at'], original_forward_cursor)
        self.assertEqual(app_module.load_keepalive_target_accounts(self.conn), [])
        self.assertEqual(len(app_module.load_keepalive_target_accounts(self.conn, True)), 1)

    def test_transient_failure_does_not_mark_authorization_invalid(self):
        account_id = self.add_account('timeout', mail_protocol='graph')
        with patch.object(app_module, 'fetch_account_folder_emails', return_value={
            'success': False, 'details': {'graph': {'code': 'GRAPH_TOKEN_EXCEPTION', 'type': 'ReadTimeout'}},
        }):
            app_module.scheduled_refresh_task()
        self.assertEqual((self.row(account_id)['health_status'], self.row(account_id)['status']), ('', 'active'))
        self.assertEqual(len(app_module.load_keepalive_target_accounts(self.conn)), 1)

    def test_rt_is_saved_even_if_subsequent_mail_read_fails(self):
        account_id = self.add_account('read-failure', mail_protocol='graph')
        token_response = MagicMock(status_code=200)
        token_response.json.return_value = {'access_token': 'at', 'refresh_token': 'rotated-rt'}
        read_response = MagicMock(status_code=503)
        read_response.json.return_value = {'error': 'Service unavailable'}
        with patch.object(app_module, 'post_with_proxy_fallback', return_value=token_response), \
                patch.object(app_module, 'get_with_proxy_fallback', return_value=read_response):
            app_module.scheduled_refresh_task()
        self.assertEqual(app_module.decrypt_data(self.row(account_id)['refresh_token']), 'rotated-rt')
        self.assertNotEqual(self.row(account_id)['health_status'], 'token_invalid')
        log = self.conn.execute('SELECT status FROM account_refresh_logs WHERE account_id = ?', (account_id,)).fetchone()
        self.assertEqual(log['status'], 'failed')

    def test_manual_credential_edit_resets_account_deadline(self):
        account_id = self.add_account('edit')
        self.conn.execute("UPDATE accounts SET health_status = 'token_invalid', status = 'inactive' WHERE id = ?", (account_id,))
        self.conn.commit()
        self.assertTrue(app_module.update_account(
            account_id, 'edit@outlook.com', 'password', 'shared-client', 'edited-rt', 1, '', 'inactive'
        ))
        self.assertEqual((self.row(account_id)['health_status'], self.row(account_id)['status']), ('', 'active'))
        self.assertEqual(app_module.load_keepalive_target_accounts(self.conn), [])

    def test_scheduled_endpoint_uses_per_account_deadlines(self):
        due_id = self.add_account('endpoint-due')
        self.add_account('endpoint-recent', days_ago=10)
        client = app_module.app.test_client()
        with client.session_transaction() as session:
            session['logged_in'] = True
        with patch.object(app_module, 'fetch_account_folder_emails', return_value={'success': True, 'emails': []}) as fetch:
            response = client.get('/api/accounts/trigger-scheduled-refresh')
            body = response.get_data(as_text=True)
        self.assertEqual(response.mimetype, 'text/event-stream')
        self.assertIn('"total": 1', body)
        self.assertEqual(fetch.call_args.args[0]['id'], due_id)

    def test_manual_test_all_still_updates_protocol_permissions(self):
        account_id = self.add_account('manual-all', days_ago=1)
        client = app_module.app.test_client()
        with client.session_transaction() as session:
            session['logged_in'] = True
        with patch.object(app_module, 'probe_account_permissions', return_value={
            'success': True, 'health_status': 'graph_only', 'graph_status': 'ok',
            'imap_status': 'fail', 'error': '',
        }) as probe, patch.object(app_module, 'fetch_account_folder_emails') as lightweight:
            response = client.get('/api/accounts/trigger-scheduled-refresh?force=true')
            response.get_data()
        self.assertEqual(probe.call_count, 1)
        lightweight.assert_not_called()
        self.assertEqual(self.row(account_id)['health_status'], 'graph_only')

    def test_old_failed_request_does_not_disable_reimported_authorization(self):
        account_id = self.add_account('race', mail_protocol='graph')
        def fail_after_import(*_args):
            app_module.import_outlook_accounts_to_pool(
                'race@outlook.com----password----shared-client----replacement-rt'
            )
            return {'success': False, 'details': {'graph': {
                'code': 'GRAPH_TOKEN_FAILED', 'details': 'refresh token has expired',
            }}}
        with patch.object(app_module, 'fetch_account_folder_emails', side_effect=fail_after_import):
            app_module.scheduled_refresh_task()
        self.assertEqual(self.row(account_id)['health_status'], '')
        self.assertEqual(self.row(account_id)['status'], 'active')


if __name__ == '__main__':
    unittest.main()
