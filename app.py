import os
import threading
from flask import Flask, request, jsonify
from match_bot import handle_telegram_message, logger
from web import web

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024  # จำกัดขนาดไฟล์อัปโหลดรวม 30 MB
app.register_blueprint(web)


def process_telegram_update(data):
    """ประมวลผลคำสั่งจาก Telegram Webhook ใน Background Thread (ใช้ตรรกะเดียวกับโหมด Listener)"""
    try:
        msg = data.get("message") or data.get("edited_message")
        if not msg:
            return
        chat_id = msg.get("chat", {}).get("id")
        text = str(msg.get("text", "")).strip()
        if not text:
            return
        logger.info(f"ได้รับข้อความ Webhook จาก Chat ID {chat_id}: '{text}'")
        handle_telegram_message(chat_id, text)
    except Exception as e:
        logger.error(f"เกิดข้อผิดพลาดในการประมวลผล Webhook: {e}", exc_info=True)


@app.route("/health", methods=["GET"])
def health_check():
    return "N'Binto Cloud Run Webhook is Active!", 200


@app.route("/webhook", methods=["POST"])
def webhook():
    data = request.get_json(force=True, silent=True)
    if data:
        # ตอบกลับ HTTP 200 ทันที แล้วปล่อยให้ Thread แยกประมวลผลต่อ เพื่อไม่ให้ Telegram timeout
        threading.Thread(target=process_telegram_update, args=(data,), daemon=True).start()
    return jsonify({"ok": True}), 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
