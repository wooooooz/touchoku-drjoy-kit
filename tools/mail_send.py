# -*- coding: utf-8 -*-
r"""mail_send.py — 自動メール（警報・お知らせ・所属の変更）を SMTP で1通送る。20261122

設定は同じフォルダの mail_settings.json（無ければ既定のまま＝送らない）:
  smtp_host     SMTP サーバー（院内の中継サーバーなど）。空ならメールは送らず、送る側のログに「送れない」と残る
  smtp_port     既定 25
  starttls      true なら STARTTLS（587 番など）
  from          差出人のアドレス
  user          認証が要るときのユーザー名（空なら認証しない）
  password_env  パスワードを入れておく環境変数の名前（既定 TOUCHOKU_SMTP_PASSWORD。設定ファイルにパスワードを書かない）

Python から:  import mail_send; mail_send.send("a@example.ac.jp; b@example.ac.jp", "件名", "本文", cc="c@example.ac.jp")
コマンドから（PowerShell のタスクが使う。本文は標準入力に UTF-8 で渡す）:
  python -X utf8 tools\mail_send.py --to a@example.ac.jp --subject 件名 [--cc ...] < body.txt
  終了コード 0 = 送った／2 = 設定が無いので送っていない／1 = 送れなかった
"""
import argparse
import json
import os
import re
import smtplib
import sys
from email.header import Header
from email.mime.text import MIMEText
from email.utils import formatdate, make_msgid

SETTINGS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mail_settings.json")
DEFAULTS = {"smtp_host": "", "smtp_port": 25, "starttls": False, "from": "",
            "user": "", "password_env": "TOUCHOKU_SMTP_PASSWORD"}
TIMEOUT = 60


class MailNotConfigured(Exception):
    """mail_settings.json に smtp_host か from が無い（メールを使わない運用。送らない）。"""


def settings(path=SETTINGS):
    cfg = dict(DEFAULTS)
    try:
        with open(path, encoding="utf-8-sig") as f:
            cfg.update(json.load(f))
    except FileNotFoundError:
        pass
    return cfg


def addrs(s):
    """"a; b" / "a, b" / [a, b] -> [a, b]"""
    if isinstance(s, (list, tuple)):
        s = ";".join(s)
    return [x.strip() for x in re.split(r"[;,]", s or "") if x.strip()]


def send(to, subject, body, cc=None, cfg=None):
    """1通送る。to・cc は「; 」区切りの文字列かリスト。設定が無ければ MailNotConfigured。"""
    cfg = cfg or settings()
    host, sender = (cfg.get("smtp_host") or "").strip(), (cfg.get("from") or "").strip()
    if not host or not sender:
        raise MailNotConfigured(f"メールの設定がありません（{SETTINGS} の smtp_host と from）")
    to_l, cc_l = addrs(to), addrs(cc)
    if not to_l:
        raise ValueError("宛先がありません")
    msg = MIMEText(body, "plain", "utf-8")
    msg["Subject"] = Header(subject, "utf-8")
    msg["From"] = sender
    msg["To"] = ", ".join(to_l)
    if cc_l:
        msg["Cc"] = ", ".join(cc_l)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid()
    with smtplib.SMTP(host, int(cfg.get("smtp_port") or 25), timeout=TIMEOUT) as s:
        if cfg.get("starttls"):
            s.starttls()
        user = (cfg.get("user") or "").strip()
        if user:
            s.login(user, os.environ.get(cfg.get("password_env") or DEFAULTS["password_env"], ""))
        s.sendmail(sender, to_l + cc_l, msg.as_string())


def main():
    ap = argparse.ArgumentParser(description="自動メールを SMTP で1通送る（本文は標準入力）")
    ap.add_argument("--to", required=True)
    ap.add_argument("--cc", default="")
    ap.add_argument("--subject", required=True)
    a = ap.parse_args()
    raw = sys.stdin.buffer.read()
    try:                                  # PowerShell 7 sends UTF-8; cmd.exe sends the console code page (cp932)
        body = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        body = raw.decode("cp932", errors="replace")
    try:
        send(a.to, a.subject, body, cc=a.cc)
    except MailNotConfigured as e:
        print(f"NOT SENT: {e}")
        return 2
    except Exception as e:
        print(f"FAILED: {type(e).__name__}: {e}")
        return 1
    print(f"SENT: {a.to}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
