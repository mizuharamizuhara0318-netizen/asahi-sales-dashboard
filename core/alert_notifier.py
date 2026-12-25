# -*- coding: utf-8 -*-
"""
Phase 2-3: 差し替え可能な2段階通知アダプタ（Streamlit非依存）

- 既定は LogFileNotificationAdapter（ダッシュボード内アラート＋JSONログファイル保存のみ）。
- 将来 Google Chat Webhook URL や Gmail SMTP 設定を追加するだけで、呼び出し側を変えずに
  🔴 critical アラート（＋復旧通知）の即プッシュ通知を有効化できるアダプタ構成。
"""
from __future__ import annotations

import json
import os
import smtplib
import ssl
import urllib.request
from email.mime.text import MIMEText
from typing import Any, Dict, List, Optional

from core.normalizers import _now_jst_safe


class NotificationAdapter:
    """通知チャネルの基底クラス"""
    name = "base"

    def send(self, event_type: str, item: Dict[str, Any]) -> TupleResult:
        raise NotImplementedError


TupleResult = tuple  # (ok: bool, detail: str)


class LogFileNotificationAdapter(NotificationAdapter):
    """JSONログファイルへ通知履歴を安全追記する既定アダプタ（外部送信なし）"""
    name = "log_file"

    def __init__(self, log_path: str, max_entries: int = 200):
        self.log_path = str(log_path or "")
        self.max_entries = max(10, int(max_entries))

    def send(self, event_type: str, item: Dict[str, Any]) -> tuple:
        if not self.log_path:
            return False, "log_path empty"
        try:
            os.makedirs(os.path.dirname(os.path.abspath(self.log_path)), exist_ok=True)
            entries: List[dict] = []
            if os.path.exists(self.log_path):
                try:
                    with open(self.log_path, "r", encoding="utf-8") as fr:
                        loaded = json.load(fr)
                        if isinstance(loaded, list):
                            entries = loaded
                except Exception:
                    entries = []
            entries.insert(0, {
                "ts": _now_jst_safe().strftime("%Y-%m-%d %H:%M:%S"),
                "event": str(event_type),
                "severity": str(item.get("severity") or "warning"),
                "alert_key": str(item.get("alert_key") or ""),
                "title": str(item.get("title") or ""),
                "detail": str(item.get("detail") or ""),
            })
            entries = entries[:self.max_entries]
            tmp_p = self.log_path + ".tmp"
            with open(tmp_p, "w", encoding="utf-8") as fw:
                json.dump(entries, fw, ensure_ascii=False, indent=2)
            os.replace(tmp_p, self.log_path)
            return True, "logged"
        except Exception as e:
            return False, str(e)


class GoogleChatWebhookAdapter(NotificationAdapter):
    """Google Chat Incoming Webhook 通知アダプタ（URL設定時のみ稼働・critical専用）"""
    name = "google_chat"

    def __init__(self, webhook_url: str, timeout: int = 10):
        self.webhook_url = str(webhook_url or "").strip()
        self.timeout = int(timeout)

    def send(self, event_type: str, item: Dict[str, Any]) -> tuple:
        if not self.webhook_url:
            return False, "webhook_url not configured"
        if str(item.get("severity") or "") != "critical":
            return True, "skipped non-critical"
        text = f"*{item.get('title', '')}*\n{item.get('detail', '')}"
        body = json.dumps({"text": text}, ensure_ascii=False).encode("utf-8")
        try:
            req = urllib.request.Request(
                self.webhook_url,
                data=body,
                headers={"Content-Type": "application/json; charset=UTF-8"},
                method="POST",
            )
            ctx = ssl.create_default_context()
            with urllib.request.urlopen(req, timeout=self.timeout, context=ctx) as resp:
                return (200 <= resp.status < 300), f"http {resp.status}"
        except Exception as e:
            return False, str(e)


class GmailSmtpAdapter(NotificationAdapter):
    """Gmail SMTP 通知アダプタ（設定投入時のみ稼働・critical専用）"""
    name = "gmail_smtp"

    def __init__(self, sender_email: str, app_password: str, to_email: str, smtp_host: str = "smtp.gmail.com", smtp_port: int = 465):
        self.sender_email = str(sender_email or "").strip()
        self.app_password = str(app_password or "").strip()
        self.to_email = str(to_email or "").strip()
        self.smtp_host = smtp_host
        self.smtp_port = int(smtp_port)

    def send(self, event_type: str, item: Dict[str, Any]) -> tuple:
        if not (self.sender_email and self.app_password and self.to_email):
            return False, "gmail smtp not configured"
        if str(item.get("severity") or "") != "critical":
            return True, "skipped non-critical"
        try:
            msg = MIMEText(str(item.get("detail") or ""), "plain", "utf-8")
            msg["Subject"] = str(item.get("title") or "ダッシュボード異常通知")
            msg["From"] = self.sender_email
            msg["To"] = self.to_email
            ctx = ssl.create_default_context()
            with smtplib.SMTP_SSL(self.smtp_host, self.smtp_port, context=ctx, timeout=15) as server:
                server.login(self.sender_email, self.app_password)
                server.sendmail(self.sender_email, [self.to_email], msg.as_string())
            return True, "sent"
        except Exception as e:
            return False, str(e)


def dispatch_alerts(
    adapters: List[NotificationAdapter],
    to_notify_alerts: List[Dict[str, Any]],
    recovered_alerts: Optional[List[Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """
    2段階通知をアダプタ群へ安全配信する。
    - severity == "critical" の新規/再通知アラートおよび復旧通知は全アダプタへ配信
    - severity == "warning" はログファイル系アダプタのみへ記録（外部プッシュしない）
    """
    results: List[Dict[str, Any]] = []
    for ev_type, items in (("alert", to_notify_alerts or []), ("recovered", recovered_alerts or [])):
        for it in items:
            sev = str(it.get("severity") or "warning")
            for ad in (adapters or []):
                if sev != "critical" and getattr(ad, "name", "") != "log_file":
                    continue
                try:
                    ok, msg = ad.send(ev_type, it)
                except Exception as e:
                    ok, msg = False, str(e)
                results.append({
                    "adapter": getattr(ad, "name", "unknown"),
                    "event": ev_type,
                    "alert_key": it.get("alert_key", ""),
                    "ok": bool(ok),
                    "detail": str(msg),
                })
    return results
