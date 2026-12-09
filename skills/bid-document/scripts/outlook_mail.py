# -*- coding: utf-8 -*-
"""
outlook_mail.py — 用本机 Outlook 发信/存草稿（附件走本地路径，绕开 base64 限制）

为什么要它：QQ 邮箱等连接器只收 base64 内联附件（单件 ≤1MB，且长文本要模型逐字节
誊写，几十 KB 的扫描件根本不可行）。Outlook COM 直接读本地文件，附件大小只受邮箱
服务端限制；同时能指定发件账号、留存草稿供人工复核。

四个必踩的坑（本脚本已固化处理）：
  ① **SendUsingAccount 在草稿上不持久**：Save() 之后读回是 None，而 Outlook 的默认
     账号往往是另一个邮箱（本机默认是 hotmail）。→ 发送前必须重新指定，否则从默认
     账号发出去，收件人看到的地址是错的。
  ② **Send() 返回 ≠ 已发出**：邮件会先落到「发件箱」，若 SMTP 未提交则 `Sent=False`
     一直挂着（实测：第一次 Send 卡住，触发同步后第二次 Send 才真发出）。
     → 必须轮询「发件箱 + 已发送」，并给出明确结论。
  ③ **ns.SendAndReceive() 会报「你必须注册到电子邮件服务」**（IMAP/POP 账号常见），
     要改用 `ns.SyncObjects.Item(i).Start()` 逐组触发。
  ④ 「已发送」文件夹对 IMAP 账号是异步归档的，条数不动 ≠ 没发出。
     → 最终判据用服务器侧（如 QQ 邮箱 MCP 的 dir=sent），本脚本只给 Outlook 侧证据。

用法：
  # 先演练，不碰邮箱
  python outlook_mail.py --to a@b.com --subject "Re: X" --body-file body.txt \
         --attach 表.xlsx --attach 回单.jpg --account qq.com --dry-run

  # 存草稿并打开窗口，人工复核后点发送
  python outlook_mail.py ... --mode draft

  # 直接发（账号已显式指定，发送后自动校验）
  python outlook_mail.py ... --mode send

退出码：0=成功；2=失败（账号不匹配/附件缺失/发送卡住）
"""
import argparse
import json
import os
import sys
import time

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")


def report(**kw):
    print("REPORT_JSON " + json.dumps(kw, ensure_ascii=False))


def hook():
    try:
        import win32com.client as w
        return w
    except Exception as e:
        report(ok=False, error="win32com 不可用（需 venv 装 pywin32）: %s" % e)
        sys.exit(2)


def list_accounts(ns):
    out = []
    for a in ns.Accounts:
        try:
            out.append(a.SmtpAddress)
        except Exception:
            out.append("<?>")
    return out


def pick_account(ns, hint):
    accs = [(a, getattr(a, "SmtpAddress", "") or "") for a in ns.Accounts]
    if hint:
        hit = [x for x in accs if hint.lower() in x[1].lower()]
        if len(hit) == 1:
            return hit[0][0], hit[0][1]
        if len(hit) > 1:
            report(ok=False, error="账号匹配到多个：%s，请给更精确的 --account" % [h[1] for h in hit])
            sys.exit(2)
        report(ok=False, error="没有匹配「%s」的账号，现有：%s" % (hint, [x[1] for x in accs]))
        sys.exit(2)
    # 未指定：用默认账号（Outlook 账户列表第一个），但要大声提醒
    return accs[0][0], accs[0][1]


def folder(ns, store_hint, name):
    for st in ns.Folders:
        if store_hint and store_hint not in st.Name:
            continue
        for f in st.Folders:
            if f.Name == name:
                return f
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--to", required=True)
    ap.add_argument("--cc", default="")
    ap.add_argument("--bcc", default="")
    ap.add_argument("--subject", required=True)
    ap.add_argument("--body", default="")
    ap.add_argument("--body-file", default="")
    ap.add_argument("--html", action="store_true", help="正文按 HTML 发送")
    ap.add_argument("--attach", action="append", default=[], help="可重复，本地绝对路径")
    ap.add_argument("--account", default="", help="发件账号子串，如 qq.com / tjicpa")
    ap.add_argument("--mode", choices=["draft", "send"], default="draft")
    ap.add_argument("--no-display", action="store_true", help="草稿模式不弹窗")
    ap.add_argument("--wait", type=int, default=40, help="send 后轮询秒数")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    body = a.body
    if a.body_file:
        with open(a.body_file, encoding="utf-8-sig") as f:
            body = f.read()
    if not body.strip():
        report(ok=False, error="正文为空"); sys.exit(2)
    if not a.html:
        body = body.replace("\r\n", "\n").replace("\n", "\r\n")

    atts, bad = [], []
    for p in a.attach:
        (atts if os.path.isfile(p) else bad).append(p)
    if bad:
        report(ok=False, error="附件不存在: %s" % bad); sys.exit(2)

    w = hook()
    app = w.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    acc, smtp = pick_account(ns, a.account)

    plan = {
        "from": smtp, "to": a.to, "cc": a.cc, "subject": a.subject,
        "attachments": [{"path": p, "bytes": os.path.getsize(p)} for p in atts],
        "mode": a.mode, "body_chars": len(body),
    }
    if a.dry_run:
        report(ok=True, dry_run=True, **plan); return

    mail = app.CreateItem(0)
    mail.To = a.to
    if a.cc:
        mail.CC = a.cc
    if a.bcc:
        mail.BCC = a.bcc
    mail.Subject = a.subject
    mail.BodyFormat = 2 if a.html else 1
    mail.Body = body
    for p in atts:
        mail.Attachments.Add(p, 1, 1)
    mail.SendUsingAccount = acc

    if a.mode == "draft":
        mail.Save()
        if not a.no_display:
            mail.Display()
        res = dict(plan)
        res.update({"ok": True,
                    "note": "草稿已存。人工点发送前务必确认窗口里的“发件人”是本账号；"
                            "直接点发送会走 Outlook 默认账号。"})
        report(**res)
        return

    # ---- send 模式 ----
    sent_folder = folder(ns, None, "已发送邮件")
    before = sent_folder.Items.Count if sent_folder else -1
    mail.Send()

    outbox = folder(ns, None, "发件箱")
    deadline = time.time() + a.wait
    synced = False
    tried_sync = 0
    while time.time() < deadline:
        time.sleep(3)
        left = outbox.Items.Count if outbox else 0
        if left == 0:
            break
        if time.time() + 12 > deadline and tried_sync < 2:
            # 卡在发件箱：用 SyncObjects 手动催一次（SendAndReceive 对 IMAP 会报错）
            try:
                ns.SyncObjects.Item(1).Start()
                tried_sync += 1
            except Exception:
                pass

    app2 = w.Dispatch("Outlook.Application")
    ns2 = app2.GetNamespace("MAPI")
    outbox2 = folder(ns2, None, "发件箱")
    sent2 = folder(ns2, None, "已发送邮件")
    left = outbox2.Items.Count if outbox2 else 0
    after = sent2.Items.Count if sent2 else -1

    ok = (left == 0)
    res = dict(plan)
    res.update({"ok": ok, "mode": "send", "outbox_left": left,
                "sent_before": before, "sent_after": after,
                "manual_sync_calls": tried_sync})
    if not ok:
        res["error"] = "邮件仍停在发件箱（SMTP 未提交）。常见原因：授权码/密码失效、" \
                       "账号被排除在发送组之外。请在 Outlook 里点一次发送、按提示重新登录；" \
                       "或改用网页版邮箱发送。"
    else:
        res["note"] = ("发件箱已清空。注意：「已发送」%d→%d 若未增加属 IMAP 归档延迟，"
                       "不代表没发出；最终以服务器 sent 目录为准（如 QQ 邮箱 MCP dir=sent）。"
                       % (before, after))
    report(**res)
    sys.exit(0 if ok else 2)


if __name__ == "__main__":
    main()
