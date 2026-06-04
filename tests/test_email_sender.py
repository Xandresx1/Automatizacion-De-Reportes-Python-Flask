"""Tests for the EmailSender module."""

import os
from unittest.mock import MagicMock, patch, mock_open
import smtplib
import tempfile

import pytest

from email_sender import EmailSender


@pytest.fixture
def sender():
    return EmailSender()


@pytest.fixture
def configured_sender():
    s = EmailSender()
    s.configure_manually("test@example.com", "password123")
    return s


# --- __init__ tests ---

class TestInit:
    def test_initial_state(self, sender):
        assert sender.smtp_server is None
        assert sender.smtp_port is None
        assert sender.email_user is None
        assert sender.email_password is None
        assert sender.is_configured is False


# --- configure_from_env tests ---

class TestConfigureFromEnv:
    def test_configure_success(self, sender, monkeypatch):
        monkeypatch.setenv("EMAIL_USER", "user@gmail.com")
        monkeypatch.setenv("EMAIL_PASSWORD", "secret")
        monkeypatch.setenv("SMTP_SERVER", "smtp.gmail.com")
        monkeypatch.setenv("SMTP_PORT", "587")
        success, message = sender.configure_from_env()
        assert success is True
        assert sender.is_configured is True
        assert sender.email_user == "user@gmail.com"

    def test_configure_missing_user(self, sender, monkeypatch):
        monkeypatch.delenv("EMAIL_USER", raising=False)
        monkeypatch.delenv("EMAIL_PASSWORD", raising=False)
        success, message = sender.configure_from_env()
        assert success is False
        assert "no configuradas" in message

    def test_configure_missing_password(self, sender, monkeypatch):
        monkeypatch.setenv("EMAIL_USER", "user@gmail.com")
        monkeypatch.delenv("EMAIL_PASSWORD", raising=False)
        success, message = sender.configure_from_env()
        assert success is False

    def test_configure_invalid_email_format(self, sender, monkeypatch):
        monkeypatch.setenv("EMAIL_USER", "invalid-email")
        monkeypatch.setenv("EMAIL_PASSWORD", "secret")
        success, message = sender.configure_from_env()
        assert success is False
        assert "inválido" in message

    def test_defaults_for_smtp(self, sender, monkeypatch):
        monkeypatch.setenv("EMAIL_USER", "user@gmail.com")
        monkeypatch.setenv("EMAIL_PASSWORD", "secret")
        monkeypatch.delenv("SMTP_SERVER", raising=False)
        monkeypatch.delenv("SMTP_PORT", raising=False)
        success, _ = sender.configure_from_env()
        assert success is True
        assert sender.smtp_server == "smtp.gmail.com"
        assert sender.smtp_port == 587


# --- configure_manually tests ---

class TestConfigureManually:
    def test_configure_success(self, sender):
        success, message = sender.configure_manually("test@example.com", "pass")
        assert success is True
        assert sender.is_configured is True

    def test_configure_invalid_email(self, sender):
        success, message = sender.configure_manually("bad-email", "pass")
        assert success is False
        assert "inválido" in message

    def test_configure_custom_smtp(self, sender):
        success, _ = sender.configure_manually(
            "test@example.com", "pass", "smtp.custom.com", 465
        )
        assert success is True
        assert sender.smtp_server == "smtp.custom.com"
        assert sender.smtp_port == 465


# --- _is_valid_email tests ---

class TestIsValidEmail:
    @pytest.mark.parametrize("email,expected", [
        ("user@example.com", True),
        ("user.name+tag@domain.co", True),
        ("user@sub.domain.com", True),
        ("", False),
        ("noatsign", False),
        ("@domain.com", False),
        ("user@", False),
        ("user@domain", False),
        ("user @domain.com", False),
    ])
    def test_email_validation(self, sender, email, expected):
        assert sender._is_valid_email(email) is expected

    def test_none_email(self, sender):
        assert sender._is_valid_email(None) is False


# --- send_report tests ---

class TestSendReport:
    def test_send_not_configured(self, sender):
        success, message = sender.send_report(
            ["test@example.com"], "Subject", "Body"
        )
        assert success is False
        assert "no configurado" in message

    def test_send_no_valid_recipients(self, configured_sender):
        success, message = configured_sender.send_report(
            ["invalid-email"], "Subject", "Body"
        )
        assert success is False
        assert "válidos" in message

    def test_send_filters_invalid_recipients(self, configured_sender):
        with patch.object(configured_sender, "_send_email") as mock_send:
            success, message = configured_sender.send_report(
                ["valid@example.com", "invalid", "other@test.com"],
                "Subject",
                "Body",
            )
            assert success is True
            # Should only contain valid recipients in the call
            call_args = mock_send.call_args
            assert call_args is not None

    @patch("email_sender.EmailSender._send_email")
    def test_send_success(self, mock_send, configured_sender):
        success, message = configured_sender.send_report(
            ["test@example.com"], "Subject", "Body"
        )
        assert success is True
        assert "exitosamente" in message
        mock_send.assert_called_once()

    @patch("email_sender.EmailSender._send_email")
    def test_send_with_attachment(self, mock_send, configured_sender, tmp_path):
        attachment = tmp_path / "report.xlsx"
        attachment.write_bytes(b"fake excel content")
        success, message = configured_sender.send_report(
            ["test@example.com"], "Subject", "Body",
            attachment_path=str(attachment),
        )
        assert success is True

    @patch("email_sender.EmailSender._send_email")
    def test_send_with_missing_attachment(self, mock_send, configured_sender):
        success, message = configured_sender.send_report(
            ["test@example.com"], "Subject", "Body",
            attachment_path="/nonexistent/file.xlsx",
        )
        # Should still succeed (attachment is optional / skipped if missing)
        assert success is True

    @patch("email_sender.EmailSender._send_email", side_effect=Exception("SMTP error"))
    def test_send_smtp_error(self, mock_send, configured_sender):
        success, message = configured_sender.send_report(
            ["test@example.com"], "Subject", "Body"
        )
        assert success is False
        assert "Error" in message


# --- _send_email tests ---

class TestSendEmailSMTP:
    @patch("smtplib.SMTP")
    def test_send_email_success(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server

        from email.mime.multipart import MIMEMultipart
        from email.mime.text import MIMEText

        msg = MIMEMultipart()
        msg["From"] = "test@example.com"
        msg["To"] = "recipient@example.com"
        msg["Subject"] = "Test"
        msg.attach(MIMEText("Body", "html"))

        configured_sender._send_email(msg, ["recipient@example.com"])
        mock_server.starttls.assert_called_once()
        mock_server.login.assert_called_once()
        mock_server.sendmail.assert_called_once()
        mock_server.quit.assert_called_once()

    @patch("smtplib.SMTP")
    def test_send_email_auth_error(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        mock_server.login.side_effect = smtplib.SMTPAuthenticationError(535, b"Auth failed")

        from email.mime.multipart import MIMEMultipart

        msg = MIMEMultipart()
        with pytest.raises(Exception, match="autenticación"):
            configured_sender._send_email(msg, ["test@example.com"])

    @patch("smtplib.SMTP")
    def test_send_email_recipients_refused(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        mock_server.sendmail.side_effect = smtplib.SMTPRecipientsRefused(
            {"test@example.com": (550, b"User unknown")}
        )

        from email.mime.multipart import MIMEMultipart

        msg = MIMEMultipart()
        with pytest.raises(Exception, match="rechazados"):
            configured_sender._send_email(msg, ["test@example.com"])

    @patch("smtplib.SMTP")
    def test_send_email_disconnected(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        mock_server.login.side_effect = smtplib.SMTPServerDisconnected("Disconnected")

        from email.mime.multipart import MIMEMultipart

        msg = MIMEMultipart()
        with pytest.raises(Exception, match="perdida"):
            configured_sender._send_email(msg, ["test@example.com"])


# --- _add_attachment tests ---

class TestAddAttachment:
    def test_add_attachment(self, configured_sender, tmp_path):
        from email.mime.multipart import MIMEMultipart

        msg = MIMEMultipart()
        attachment = tmp_path / "test.txt"
        attachment.write_text("hello world")
        configured_sender._add_attachment(msg, str(attachment))
        # Message should have an attachment payload
        payloads = msg.get_payload()
        assert len(payloads) >= 1

    def test_add_attachment_nonexistent(self, configured_sender):
        from email.mime.multipart import MIMEMultipart

        msg = MIMEMultipart()
        with pytest.raises(FileNotFoundError):
            configured_sender._add_attachment(msg, "/nonexistent/file.txt")


# --- create_email_body tests ---

class TestCreateEmailBody:
    def test_body_contains_title(self, sender):
        body = sender.create_email_body(
            "My Report",
            {"filas_originales": 100, "filas_finales": 95, "filas_eliminadas": 5,
             "columnas_totales": 4, "columnas_numericas": 2, "columnas_fecha": 1},
        )
        assert "My Report" in body
        assert "html" in body.lower()

    def test_body_contains_data_summary(self, sender):
        body = sender.create_email_body(
            "Report",
            {"filas_originales": 100, "filas_finales": 90, "filas_eliminadas": 10,
             "columnas_totales": 5, "columnas_numericas": 3, "columnas_fecha": 1},
        )
        assert "100" in body
        assert "90" in body

    def test_body_with_charts(self, sender):
        body = sender.create_email_body(
            "Report",
            {"filas_originales": 50, "filas_finales": 50, "filas_eliminadas": 0,
             "columnas_totales": 3, "columnas_numericas": 1, "columnas_fecha": 0},
            charts_created=["Bar chart", "Pie chart"],
        )
        assert "Bar chart" in body
        assert "Pie chart" in body

    def test_body_without_charts(self, sender):
        body = sender.create_email_body(
            "Report",
            {"filas_originales": 50, "filas_finales": 50, "filas_eliminadas": 0,
             "columnas_totales": 3, "columnas_numericas": 1, "columnas_fecha": 0},
        )
        assert "html" in body.lower()


# --- _create_charts_section tests ---

class TestCreateChartsSection:
    def test_with_charts(self, sender):
        result = sender._create_charts_section(["Chart A", "Chart B"])
        assert "Chart A" in result
        assert "Chart B" in result

    def test_without_charts(self, sender):
        result = sender._create_charts_section([])
        assert result == ""

    def test_none_charts(self, sender):
        result = sender._create_charts_section(None)
        assert result == ""


# --- test_connection tests ---

class TestTestConnection:
    def test_not_configured(self, sender):
        success, message = sender.test_connection()
        assert success is False
        assert "no configurado" in message

    @patch("smtplib.SMTP")
    def test_connection_success(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        success, message = configured_sender.test_connection()
        assert success is True
        assert "exitosa" in message

    @patch("smtplib.SMTP")
    def test_connection_auth_failure(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        mock_server.login.side_effect = smtplib.SMTPAuthenticationError(535, b"Bad credentials")
        success, message = configured_sender.test_connection()
        assert success is False
        assert "autenticación" in message

    @patch("smtplib.SMTP")
    def test_connection_generic_error(self, mock_smtp_class, configured_sender):
        mock_server = MagicMock()
        mock_smtp_class.return_value = mock_server
        mock_server.starttls.side_effect = Exception("Network error")
        success, message = configured_sender.test_connection()
        assert success is False
        assert "Error" in message


# --- get_configuration_info tests ---

class TestGetConfigurationInfo:
    def test_unconfigured(self, sender):
        info = sender.get_configuration_info()
        assert info["is_configured"] is False
        assert info["has_password"] is False

    def test_configured(self, configured_sender):
        info = configured_sender.get_configuration_info()
        assert info["is_configured"] is True
        assert info["email_user"] == "test@example.com"
        assert info["has_password"] is True
        assert info["smtp_server"] == "smtp.gmail.com"
        assert info["smtp_port"] == 587
