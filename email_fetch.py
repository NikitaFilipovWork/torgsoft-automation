"""
Забирает с почты письма с вложениями Excel от известных поставщиков.
"""

import email
import imaplib
from dataclasses import dataclass
from email.header import decode_header
from pathlib import Path


@dataclass
class FetchedInvoice:
    file_path: str
    sender_email: str
    subject: str
    message_uid: str


def _decode(value) -> str:
    if not value:
        return ""
    parts = decode_header(value)
    return "".join(
        (p.decode(enc or "utf-8", errors="ignore") if isinstance(p, bytes) else p)
        for p, enc in parts
    )


def fetch_invoices(cfg: dict, incoming_dir: str) -> list[FetchedInvoice]:
    """
    cfg: содержимое блока `email` из settings.yaml
    Возвращает список скачанных файлов (только .xls/.xlsx вложения).
    Письма помечаются прочитанными после обработки (стандартное поведение
    IMAP при выборке через SEARCH+FETCH, ничего дополнительно делать не нужно
    при search_criteria="UNSEEN" - непрочитанные не будут выбраны повторно).
    """
    Path(incoming_dir).mkdir(parents=True, exist_ok=True)
    results: list[FetchedInvoice] = []

    conn = imaplib.IMAP4_SSL(cfg["imap_server"], cfg.get("imap_port", 993))
    conn.login(cfg["login"], cfg["password"])
    conn.select(cfg.get("mailbox", "INBOX"))

    status, msg_ids = conn.search(None, cfg.get("search_criteria", "UNSEEN"))
    if status != "OK":
        conn.logout()
        return results

    for msg_id in msg_ids[0].split():
        status, msg_data = conn.fetch(msg_id, "(RFC822)")
        if status != "OK":
            continue

        msg = email.message_from_bytes(msg_data[0][1])
        sender = email.utils.parseaddr(msg.get("From"))[1]
        subject = _decode(msg.get("Subject"))

        for part in msg.walk():
            filename = part.get_filename()
            if not filename:
                continue
            filename = _decode(filename)
            if not filename.lower().endswith((".xls", ".xlsx")):
                continue

            safe_name = f"{msg_id.decode()}_{filename}"
            file_path = str(Path(incoming_dir) / safe_name)
            with open(file_path, "wb") as f:
                f.write(part.get_payload(decode=True))

            results.append(FetchedInvoice(
                file_path=file_path,
                sender_email=sender,
                subject=subject,
                message_uid=msg_id.decode(),
            ))

    conn.logout()
    return results
