import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import rept_report as r

class EmailTests(unittest.TestCase):
    @patch.object(r.smtplib, 'SMTP_SSL')
    def test_sender_only(self, connect):
        smtp = connect.return_value.__enter__.return_value
        smtp.send_message.return_value = {}
        with patch.object(r, 'build_report') as build:
            r.send_test_email('me@example.com', 'abcdefghijklmnop')
            build.assert_not_called()
        call = smtp.send_message.call_args
        self.assertEqual(call.kwargs['to_addrs'], ['me@example.com'])
        self.assertEqual(call.args[0]['To'], 'me@example.com')
        self.assertFalse(list(call.args[0].iter_attachments()))

    def test_settings(self):
        with TemporaryDirectory() as folder, patch.object(r, 'EMAIL_FILE', Path(folder)/'email.dat'):
            data = True, {'a@example.com': True, 'b@example.com': False}, 'test@example.com', 'abcdefghijklmnop'
            r.save_email(*data)
            self.assertEqual(r.load_email(), data)
            self.assertNotIn(data[-1].encode(), r.EMAIL_FILE.read_bytes())
            with self.assertRaises(ValueError):
                r.validate_email(False, {'A@example.com': True, 'a@example.com': False})

    @patch.object(r.smtplib, 'SMTP_SSL')
    def test_delivery(self, connect):
        path = Path(__file__)
        recipients = {'a@example.com': True, 'b@example.com': False}
        args = 'test@example.com', 'abcdefghijklmnop'
        r.email_report(path, '', False, recipients, *args)
        r.email_report(path, '', True, {}, *args)
        connect.assert_not_called()
        smtp = connect.return_value.__enter__.return_value
        smtp.send_message.return_value = {}
        r.email_report(path, '', True, recipients, *args)
        call = smtp.send_message.call_args
        self.assertEqual(call.kwargs['to_addrs'], ['a@example.com'])
        self.assertEqual(call.args[0]['To'], 'a@example.com')
        self.assertEqual(next(call.args[0].iter_attachments()).get_payload(decode=True), path.read_bytes())
        smtp.login.side_effect = r.smtplib.SMTPAuthenticationError(535, b'failed')
        with self.assertRaises(ValueError):
            r.email_report(path, '', True, recipients, *args)
