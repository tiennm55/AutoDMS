"""Chạy tay: gỡ những thứ khiến Excel Online / Office Script không mở được 2 file đích
(form control, ActiveX, ghi chú có ảnh nền). Lưu bản gốc vào Backup_GoControl/ trước."""
from urllib.parse import quote
from extract_data import TARGETS, USER_ID, get_token, remove_controls

token = get_token()
auth = {"Authorization": f"Bearer {token}"}
for target in TARGETS:
    base_url = f"https://graph.microsoft.com/v1.0/users/{USER_ID}/drive/root:/{quote(target['path'])}"
    try:
        remove_controls(base_url, auth, target)
    except Exception as e:
        print(f"[{target['path']}] Lỗi: {e}")
        if "423" in str(e):
            print(f"[{target['path']}] File đang mở ở đâu đó (Excel trên máy/web). Đóng file rồi chạy lại.")
    # Kiểm tra Excel API đã mở được chưa
    import requests
    r = requests.get(f"{base_url}:/workbook/worksheets?$select=name", headers=auth, timeout=120)
    s = requests.post(f"{base_url}:/workbook/createSession", json={"persistChanges": False}, headers=auth, timeout=120)
    print(f"[{target['path']}] Excel API đọc: HTTP {r.status_code}; mở phiên sửa: HTTP {s.status_code} {s.text[:200] if not s.ok else ''}")
