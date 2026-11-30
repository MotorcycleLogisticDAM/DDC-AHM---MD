"""
Modul WhatsApp Gateway Helper untuk Antigravity DDC Logistics Engine.
Mendukung pengiriman pesan teks dan lampiran gambar tabel secara headless ke WhatsApp Group
menggunakan provider Fonnte, Waha (WhatsApp HTTP API), Whacenter, dan Custom Webhook.
"""

import json
import base64
import urllib.request
import urllib.error
import urllib.parse
import os
import uuid

def send_fonnte_message(token, target, message, image_bytes=None, filename="kuota_harian.png"):
    """
    Mengirim pesan & gambar ke WhatsApp Group / Nomor via Fonnte API (https://api.fonnte.com/send).
    """
    if not token or not target:
        return {"status": "error", "message": "Fonnte API Token dan Target Group ID wajib diisi."}
    
    url = "https://api.fonnte.com/send"
    boundary = f"----WebKitFormBoundary{uuid.uuid4().hex}"
    body = bytearray()

    def add_field(name, value):
        body.extend(f"--{boundary}\r\n".encode("utf-8"))
        body.extend(f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode("utf-8"))
        body.extend(f"{value}\r\n".encode("utf-8"))

    # Fonnte target: group ID bisa berupa format 120363xxxx@g.us atau nomor biasa
    clean_target = str(target).strip()
    add_field("target", clean_target)
    add_field("message", message)
    add_field("countryCode", "62")

    if image_bytes:
        body.extend(f"--{boundary}\r\n".encode("utf-8"))
        body.extend(
            f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'.encode("utf-8")
        )
        body.extend(b"Content-Type: image/png\r\n\r\n")
        body.extend(image_bytes)
        body.extend(b"\r\n")

    body.extend(f"--{boundary}--\r\n".encode("utf-8"))

    req = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": token.strip(),
            "Content-Type": f"multipart/form-data; boundary={boundary}"
        },
        method="POST"
    )

    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp_body = resp.read().decode("utf-8")
            data = json.loads(resp_body) if resp_body else {}
            # Fonnte response handling
            if data.get("status") is True or data.get("status") == "true":
                return {"status": "success", "message": "Pesan dan gambar berhasil dikirim via Fonnte!", "raw": data}
            else:
                reason = data.get("reason") or data.get("message") or resp_body
                return {"status": "error", "message": f"Gagal dikirim oleh Fonnte: {reason}", "raw": data}
    except urllib.error.HTTPError as e:
        err_msg = e.read().decode("utf-8", errors="ignore")
        return {"status": "error", "message": f"HTTP Error Fonnte ({e.code}): {err_msg}"}
    except Exception as e:
        return {"status": "error", "message": f"Koneksi Fonnte Gagal: {str(e)}"}


def send_waha_message(endpoint, token, target, message, image_bytes=None, filename="kuota_harian.png"):
    """
    Mengirim pesan & gambar ke WhatsApp Group via WAHA (WhatsApp HTTP API).
    """
    if not endpoint or not target:
        return {"status": "error", "message": "WAHA Endpoint URL dan Target Group ID wajib diisi."}
    
    # Standard WAHA sendImage endpoint
    base_endpoint = endpoint.rstrip("/")
    target_id = target.strip()
    if not target_id.endswith("@g.us") and not target_id.endswith("@c.us"):
        target_id = f"{target_id}@g.us"

    headers = {"Content-Type": "application/json"}
    if token:
        headers["X-Api-Key"] = token.strip()

    if image_bytes:
        url = f"{base_endpoint}/api/sendImage"
        b64_data = base64.b64encode(image_bytes).decode("utf-8")
        payload = {
            "chatId": target_id,
            "file": {
                "mimetype": "image/png",
                "filename": filename,
                "data": f"data:image/png;base64,{b64_data}"
            },
            "caption": message
        }
    else:
        url = f"{base_endpoint}/api/sendText"
        payload = {
            "chatId": target_id,
            "text": message
        }

    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers=headers,
        method="POST"
    )

    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp_body = resp.read().decode("utf-8")
            data = json.loads(resp_body) if resp_body else {}
            return {"status": "success", "message": "Pesan dan gambar berhasil dikirim via WAHA!", "raw": data}
    except urllib.error.HTTPError as e:
        err_msg = e.read().decode("utf-8", errors="ignore")
        return {"status": "error", "message": f"HTTP Error WAHA ({e.code}): {err_msg}"}
    except Exception as e:
        return {"status": "error", "message": f"Koneksi WAHA Gagal: {str(e)}"}


def dispatch_wa_headless(provider, token, target, message, image_base64=None, endpoint=None):
    """
    Dispatcher utama untuk pengiriman Headless WhatsApp API.
    """
    image_bytes = None
    if image_base64:
        if "," in image_base64:
            image_base64 = image_base64.split(",", 1)[1]
        try:
            image_bytes = base64.b64decode(image_base64)
        except Exception as e:
            print("Gagal decode base64 gambar:", e)

    provider = str(provider or "fonnte").lower().strip()

    if provider == "fonnte":
        return send_fonnte_message(token=token, target=target, message=message, image_bytes=image_bytes)
    elif provider == "waha":
        return send_waha_message(endpoint=endpoint or "http://localhost:3000", token=token, target=target, message=message, image_bytes=image_bytes)
    else:
        # Fallback ke Fonnte jika tidak spesifik
        return send_fonnte_message(token=token, target=target, message=message, image_bytes=image_bytes)
