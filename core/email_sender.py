"""
core/email_sender.py — Remetente de E-mail via Outlook (SRP).

Responsabilidade única: despachar e-mails usando a API COM do Outlook
(win32com), sem saber nada sobre o conteúdo ou a lógica de negócio.
"""

from __future__ import annotations

import logging

logger = logging.getLogger(__name__)


class EmailSender:
    """
    Envia e-mails via Outlook usando a API COM (win32com).

    Responsabilidade única: receber html, destinatários e assunto
    e despachar o e-mail — sem conhecimento do conteúdo gerado.
    """

    def enviar(
        self,
        html: str,
        destinatarios: list[str],
        assunto: str,
    ) -> None:
        """
        Envia o e-mail via Outlook.

        Args:
            html: Corpo do e-mail em formato HTML.
            destinatarios: Lista de endereços de e-mail.
            assunto: Assunto do e-mail.

        Raises:
            RuntimeError: Se o Outlook não estiver disponível ou
                          se ocorrer erro no envio.
        """
        try:
            import pythoncom  # noqa: PLC0415
            import win32com.client as win32  # noqa: PLC0415
        except ImportError as exc:
            raise RuntimeError(
                "pywin32 não disponível. Execute: pip install pywin32"
            ) from exc

        destinatarios_str = ";".join(destinatarios)

        # CoInitialize é obrigatório quando win32com é chamado fora da
        # thread principal (ex.: threading.Thread). Sem isso, o Windows
        # lança COM error -2147221008 ("CoInitialize não foi chamado").
        pythoncom.CoInitialize()
        try:
            outlook = win32.Dispatch("outlook.application")
            mail = outlook.CreateItem(0)
            mail.To = destinatarios_str
            mail.Subject = assunto
            mail.HTMLBody = html
            mail.Send()
            logger.info(
                "E-mail enviado — assunto: '%s' | destinatários: %s",
                assunto,
                destinatarios_str,
            )
        except Exception as exc:
            logger.error("Falha ao enviar e-mail via Outlook: %s", exc)
            raise RuntimeError(f"Erro ao enviar e-mail: {exc}") from exc
        finally:
            # Libera o COM da thread, independentemente de sucesso ou falha
            pythoncom.CoUninitialize()
