# -*- coding: utf-8 -*-
"""
브라우저 화면(index.html)에서 만든 메일을 클래식 Outlook 임시 보관함(Drafts)에 초안으로 넣는다.
web_app.py 의 /api/outlook_drafts 가 이 모듈을 부른다. 자동 발송은 하지 않는다.

메일 한 통(dict):
  to, cc      : 주소 목록
  subject     : 제목
  html        : 본문 HTML
  html_has_sig: html 안에 서명이 이미 들어 있으면 True (✏ 고친 메일 등) → Outlook 서명을 붙이지 않음
  sig_text    : Outlook 기본 서명이 없을 때 본문 끝에 넣을 서명(설정 시트 "서명")
  attachments : [{name, b64}]
"""
import base64, html as htmlmod, os, re, shutil, tempfile, threading

_LOCK = threading.Lock()



def sig_line_html(line, esc):
    """서명 한 줄 → HTML. "-----"만 있는 줄은 Outlook 서명처럼 밑줄 실선(____), **글자**는 굵게 (js/mail.js sigLine과 같은 규칙)"""
    t = line.strip()
    if len(t) >= 10 and set(t) <= {"-"}:
        return '<p style="margin:0">' + "_" * len(t) + "</p>"
    m = re.fullmatch(r"\*\*(.+)\*\*", t)
    return '<p style="margin:0">' + (f"<b>{esc(m.group(1))}</b>" if m else esc(line)) + "</p>"

def _outlook():
    try:
        import pythoncom, win32com.client
    except ImportError as e:
        import sys
        raise RuntimeError(
            f"pywin32를 불러오지 못했습니다 ({e}). 지금 쓰는 Python: {sys.executable}\n"
            f"검은 창(cmd)에서 다음 줄을 실행한 뒤 다시 해 보세요:\n"
            f'"{sys.executable}" -m pip install --upgrade --force-reinstall pywin32')
    pythoncom.CoInitialize()
    return win32com.client.Dispatch("Outlook.Application")


def _one(app, m, tmpdir):
    mail = app.CreateItem(0)  # olMailItem
    mail.To = "; ".join(m.get("to") or [])
    mail.CC = "; ".join(m.get("cc") or [])
    mail.Subject = m.get("subject") or ""
    body = m.get("html") or ""
    if m.get("html_has_sig"):
        mail.HTMLBody = body
    else:
        # GetInspector에 접근하면 Outlook 기본 서명이 HTMLBody에 들어온다 (창은 뜨지 않음).
        try:
            _ = mail.GetInspector
        except Exception:
            pass
        sig_html = mail.HTMLBody or ""
        has_sig = len(re.sub(r"<[^>]+>|&nbsp;|\s", "", sig_html)) > 0
        if has_sig and re.search(r"<body[^>]*>", sig_html, re.I):
            mail.HTMLBody = re.sub(r"(<body[^>]*>)", lambda g: g.group(1) + body, sig_html, count=1, flags=re.I)
        else:
            sig = m.get("sig_text") or ""
            extra = "".join(sig_line_html(l, htmlmod.escape) for l in sig.split("\n")) if sig else ""
            if extra and m.get("sig_size"):
                extra = f'<div style="font-size:{float(m["sig_size"]):g}pt">{extra}</div>'

            mail.HTMLBody = body + ('<p style="margin:0">&nbsp;</p>' + extra if extra else "")
    for i, a in enumerate(m.get("attachments") or []):
        name = re.sub(r'[\\/:*?"<>|]', "_", a.get("name") or f"첨부{i + 1}")
        d = os.path.join(tmpdir, str(i)); os.makedirs(d, exist_ok=True)
        p = os.path.join(d, name)
        with open(p, "wb") as f:
            f.write(base64.b64decode(a.get("b64") or ""))
        mail.Attachments.Add(p)
    mail.Save()
    try:
        mail.Close(0)  # olSave
    except Exception:
        pass


def save_drafts(mails):
    """결과: [{subject, ok, error}]"""
    out = []
    with _LOCK:
        app = _outlook()
        tmp = tempfile.mkdtemp(prefix="mailmaker_")
        try:
            for k, m in enumerate(mails):
                try:
                    _one(app, m, os.path.join(tmp, str(k)))
                    out.append({"subject": m.get("subject"), "ok": True})
                except Exception as e:
                    out.append({"subject": m.get("subject"), "ok": False, "error": str(e)})
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return out


# ---------------------------------------------------------------- 받은 메일에서 주문서 엑셀 찾기
# check.html(수주 등록 확인)이 /api/order_mails 로 부른다. 받은 편지함(하위 폴더 포함)에서
# 최근 며칠 동안 받은 메일의 엑셀 첨부를 꺼내 브라우저로 넘긴다. 주문서인지(Order No·Seq·Qty 머리글)는 브라우저가 가린다.
# 메일은 읽기만 하고 아무것도 바꾸지 않는다.
_XL_EXT = (".xls", ".xlsx", ".xlsm")


def _naive(t):
    import datetime as dt
    return dt.datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)


def _folders(root, depth=0):
    yield root
    if depth >= 4:
        return
    try:
        for f in root.Folders:
            yield from _folders(f, depth + 1)
    except Exception:
        pass


def find_order_mails(days=7, max_files=300, max_bytes=8 * 1024 * 1024):
    """결과: [{subject, sender, received, folder, attachments:[{name, b64}]}] (받은 날짜 최근 순)"""
    import datetime as dt
    cutoff = dt.datetime.now() - dt.timedelta(days=max(1, int(days)))
    out, nfiles = [], 0
    with _LOCK:
        app = _outlook()
        ns = app.GetNamespace("MAPI")
        inbox = ns.GetDefaultFolder(6)  # olFolderInbox
        tmp = tempfile.mkdtemp(prefix="mailmaker_in_")
        try:
            for fd in _folders(inbox):
                try:
                    items = fd.Items
                    items.Sort("[ReceivedTime]", True)
                except Exception:
                    continue
                it = items.GetFirst()
                while it is not None and nfiles < max_files:
                    try:
                        if getattr(it, "Class", 0) == 43:  # olMail
                            rt = _naive(it.ReceivedTime)
                            if rt < cutoff:
                                break
                            atts = []
                            for i in range(1, it.Attachments.Count + 1):
                                a = it.Attachments.Item(i)
                                name = a.FileName or ""
                                if not name.lower().endswith(_XL_EXT) or (a.Size or 0) > max_bytes:
                                    continue
                                p = os.path.join(tmp, f"{nfiles}_{re.sub(r'[^0-9A-Za-z._-]', '_', name)}")
                                a.SaveAsFile(p)
                                with open(p, "rb") as f:
                                    atts.append({"name": name, "b64": base64.b64encode(f.read()).decode()})
                                os.remove(p)
                                nfiles += 1
                            if atts:
                                out.append({"subject": it.Subject or "", "sender": it.SenderName or "",
                                            "received": rt.strftime("%Y-%m-%d %H:%M"), "folder": fd.Name,
                                            "attachments": atts})
                    except Exception:
                        pass
                    it = items.GetNext()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    out.sort(key=lambda m: m["received"], reverse=True)
    return out
