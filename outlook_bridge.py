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
            extra = "".join(f'<p style="margin:0">{htmlmod.escape(l)}</p>' for l in sig.split("\n")) if sig else ""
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
