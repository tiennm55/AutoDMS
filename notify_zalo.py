import os
import requests

# Gửi 1 tin Zalo báo file nào vừa được đổi sang .xlsx (thông báo GitHub trên điện thoại không hiện tên file).
# Secrets: ZALO_BOT_TOKEN, ZALO_NOTIFY_CHAT_IDS (các chat_id nhận tin, cách nhau bởi dấu phẩy).
# Thiếu secret thì bỏ qua, không làm lỗi workflow.


def main():
    token = os.environ.get("ZALO_BOT_TOKEN", "")
    # Chưa có ZALO_NOTIFY_CHAT_IDS thì gửi tới cùng người nhận ảnh DMS (ZALO_CHAT_IDS)
    ids = os.environ.get("ZALO_NOTIFY_CHAT_IDS", "").strip() or os.environ.get("ZALO_CHAT_IDS", "")
    chat_ids = [c.strip() for c in ids.split(",") if c.strip()]
    if not token or not chat_ids:
        print("Thiếu ZALO_BOT_TOKEN hoặc người nhận (ZALO_NOTIFY_CHAT_IDS / ZALO_CHAT_IDS), bỏ qua thông báo Zalo")
        return
    path = os.environ.get("SRC_PATH", "").replace("\\", "/").strip().strip('"')
    name = path.rsplit("/", 1)[-1] or path
    ok = os.environ.get("JOB_STATUS") == "success"
    head = "✅ Đã đổi sang .xlsx" if ok else "❌ Đổi sang .xlsx bị lỗi"
    text = f"{head}: {name}\nThư mục: {path.rsplit('/', 1)[0] if '/' in path else path}\n{os.environ.get('RUN_URL', '')}"
    for chat_id in chat_ids:
        r = requests.post(f"https://bot-api.zaloplatforms.com/bot{token}/sendMessage",
                          json={"chat_id": chat_id, "text": text}, timeout=60)
        print(f"Gửi tin tới {chat_id}: HTTP {r.status_code} {r.text[:200]}")


if __name__ == "__main__":
    main()
