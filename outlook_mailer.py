import win32com.client
import os
import re
import base64
import shutil
import tempfile
from mailcore import render_template

PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"


def _inline_images(mail, html_body, tmpdir):
    """Outlook desktop không hiển thị ảnh base64 -> đổi sang ảnh nhúng (cid:)."""
    counter = [0]

    def repl(m):
        ext = m.group(1).lower().replace("jpeg", "jpg")
        counter[0] += 1
        cid = f"img{counter[0]}@automailer"
        path = os.path.join(tmpdir, f"inline_{counter[0]}.{ext}")
        with open(path, "wb") as f:
            f.write(base64.b64decode(m.group(2)))
        att = mail.Attachments.Add(path)
        att.PropertyAccessor.SetProperty(PR_ATTACH_CONTENT_ID, cid)
        return f'src="cid:{cid}"'

    return re.sub(r'src="data:image/(\w+);base64,([^"]+)"', repl, html_body)


def send_outlook_email(to_email, cc_email, subject, data_dict, template_path, attachment_paths=None, draft_only=True, display=True):
    """Tạo và gửi email qua Outlook (giữ nguyên chữ ký)."""
    tmpdir = tempfile.mkdtemp(prefix="automailer_")
    try:
        if not os.path.exists(template_path):
            return False, f"Không tìm thấy file template: {template_path}"

        with open(template_path, "r", encoding="utf-8") as f:
            html_body = render_template(f.read(), data_dict)

        outlook = win32com.client.Dispatch("outlook.application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem

        inspector = mail.GetInspector  # để Outlook tự chèn chữ ký vào HTMLBody
        signature = mail.HTMLBody
        signature = re.sub(
            r'(<div class=[\'"]?WordSection1[\'"]?>)\s*(<p class=[\'"]?MsoNormal[\'"]?[^>]*>\s*<o:p>&nbsp;</o:p>\s*</p>\s*)+',
            r"\1", signature, count=1, flags=re.IGNORECASE)

        html_body = _inline_images(mail, html_body, tmpdir)
        mail.HTMLBody = html_body + signature

        mail.To = to_email
        if cc_email:
            mail.CC = cc_email
        mail.Subject = subject

        for attach in (attachment_paths or []):
            if os.path.exists(attach):
                mail.Attachments.Add(os.path.abspath(attach))

        if draft_only:
            mail.Save()
            if display:
                mail.Display()
                return True, "Đã tạo bản nháp và mở trong Outlook."
            return True, "Đã lưu bản nháp vào thư mục Drafts."
        else:
            inspector.Close(1)
            mail.Send()
            return True, "Đã gửi email thành công."

    except Exception as e:
        return False, f"Lỗi khi gửi email qua Outlook: {str(e)}"
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
