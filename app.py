import os, re
from pathlib import Path
from flask import Flask, request, abort, send_from_directory
import requests
import openpyxl

app = Flask(__name__)
BASE = Path(__file__).parent
IMAGES = BASE / "images"
TOKEN = os.environ.get("CHANNEL_ACCESS_TOKEN", "")
SECRET = os.environ.get("CHANNEL_SECRET", "")

# โหลด MAT ครั้งเดียวตอนเปิดบอท
ITEMS = []
xlsx = BASE / "All_MAT.xlsx"
if xlsx.exists():
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    for r in rows:
        if not r or not r[0]:
            continue
        code = str(r[0]).strip()
        name = str(r[1] or "").strip()
        model = str(r[2] or "").strip()
        ITEMS.append({"code": code, "name": name, "model": model,
                      "search": f"{code} {name} {model}".lower()})
    print(f"เจอไฟล์ Excel: All_MAT.xlsx โหลด {len(ITEMS)} รายการ", flush=True)
else:
    print("ไม่เจอไฟล์ All_MAT.xlsx", flush=True)

print(f"โฟลเดอร์รูป: {'เจอ' if IMAGES.exists() else 'ไม่เจอ'}", flush=True)

def search(text):
    q = text.lower()
    for w in ["mat อะไร", "matอะไร", "mat", "คืออะไร", "อะไร"]:
        q = q.replace(w, " ")
    tokens = [t for t in re.split(r"\s+", q.strip()) if t]
    if not tokens:
        return []
    # ตรงรหัสเป๊ะก่อน
    exact = [i for i in ITEMS if i["code"].lower() == tokens[0] and len(tokens) == 1]
    if exact:
        return exact
    return [i for i in ITEMS if all(t in i["search"] for t in tokens)]

def image_files(code):
    folder = IMAGES / str(code)
    if not folder.is_dir():
        return []
    return sorted([p.name for p in folder.iterdir() if p.suffix.lower() in (".jpg", ".jpeg", ".png")])

@app.route("/")
def home():
    return "MAT bot is running"

@app.route("/images/<mat>/<filename>")
def serve_image(mat, filename):
    return send_from_directory(IMAGES / mat, filename)

@app.route("/callback", methods=["POST"])
def callback():
    data = request.get_json(silent=True) or {}
    proto = request.headers.get("X-Forwarded-Proto", "https")
    base_url = f"{proto}://{request.host}"
    for event in data.get("events", []):
        if event.get("type") != "message":
            continue
        if event.get("message", {}).get("type") != "text":
            continue
        text = event["message"]["text"].strip()
        results = search(text)
        messages = []
        if not results:
            messages.append({"type": "text", "text": "เช็คหน่อยว่า:\n1. พิมพ์ชื่อครบไหม?\n2. เป็นของใหม่ที่ยังไม่เข้าระบบหรือเปล่า?"})
        elif len(results) == 1:
            i = results[0]
            messages.append({"type": "text", "text": f"MAT: {i['code']}\nชื่อ: {i['name']}"})
            for fn in image_files(i["code"])[:3]:  # ส่งรูปสูงสุด 3 รูป
                url = f"{base_url}/images/{i['code']}/{fn}"
                messages.append({"type": "image", "originalContentUrl": url, "previewImageUrl": url})
        else:
            lines = [f"เจอ {len(results)} รายการ พิมพ์ MAT ที่ต้องการเพื่อดูรูปครับ", ""]
            for i in results[:10]:
                mark = " 📷" if image_files(i["code"]) else ""
                lines.append(f"{i['code']}{mark}\n{i['name']}")
            if len(results) > 10:
                lines.append(f"\n...และอีก {len(results)-10} รายการ ลองพิมพ์ให้ละเอียดกว่านี้ครับ")
            messages.append({"type": "text", "text": "\n\n".join(lines)})
        requests.post(
            "https://api.line.me/v2/bot/message/reply",
            headers={"Authorization": f"Bearer {TOKEN}", "Content-Type": "application/json"},
            json={"replyToken": event["replyToken"], "messages": messages[:5]},
            timeout=10,
        )
    return "OK"

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
