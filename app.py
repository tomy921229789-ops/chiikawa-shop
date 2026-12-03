import io
import os
import re
import json
import time
import hmac
import hashlib
import threading
import webbrowser
from datetime import datetime, timezone, timedelta
from urllib.parse import quote, unquote
import requests
from bs4 import BeautifulSoup
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from flask import Flask, request, jsonify, render_template_string, send_file

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

FIREBASE_URL = os.environ.get("FIREBASE_URL", "").strip().rstrip("/")
ADMIN_PIN = os.environ.get("ADMIN_PIN", "1234").strip()
SIGN_SECRET = (os.environ.get("SECRET_KEY") or f"{ADMIN_PIN}_chiikawa_sign_v1").encode("utf-8")

LOCAL_ROOMS = {}
FAILED_ADMIN_LOG = {}  # {ip: {"count": int, "until": float}}
TW_TZ = timezone(timedelta(hours=8))

def default_room_state():
    return {
        "products": [],
        "rates": {"KRW": 0.0235, "JPY": 0.215, "CNY": 4.50, "USD": 32.5, "AUD": 21.2, "TWD": 1},
        "feeChecked": False,
        "shipping": 0,
        "shippingMode": "qty",
        "freeShipThreshold": 0,
        "bankInfo": "",
        "announcement": "",
        "deadline": "",
        "paidBuyers": {},
        "locked": False,
        "allowedEditors": [],
        "roomPassword": "",
        "updatedAt": 0
    }

def sanitize_room(room_name):
    name = (room_name or "大廳").strip()
    safe = re.sub(r'[.$#\[\]/]', '_', name)
    return safe[:30] if safe else "大廳"

def sign_price(url, price, currency):
    msg = f"{url or ''}|{float(price or 0):.4f}|{str(currency or 'TWD').upper()}".encode("utf-8")
    return hmac.new(SIGN_SECRET, msg, hashlib.sha256).hexdigest()[:16]

def is_deadline_passed(deadline_str):
    if not deadline_str:
        return False
    try:
        dt = datetime.strptime(deadline_str[:16], "%Y-%m-%dT%H:%M").replace(tzinfo=TW_TZ)
        return datetime.now(TW_TZ) >= dt
    except Exception:
        return False

def get_client_ip():
    fwd = request.headers.get("X-Forwarded-For", "")
    return fwd.split(",")[0].strip() if fwd else (request.remote_addr or "unknown")

HTML_TEMPLATE = r"""
<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>吉伊卡哇多人團購神器 🛒</title>
  <style>
    * { box-sizing: border-box; font-family: "Nunito", "Noto Sans TC", -apple-system, BlinkMacSystemFont, sans-serif; }
    body {
      margin: 0;
      padding: 20px 14px 60px;
      color: #5c4742;
      background-image: url('/bg.jpg');
      background-size: cover;
      background-position: center;
      background-attachment: fixed;
      min-height: 100vh;
    }
    .container { max-width: 1340px; margin: 0 auto; }
    .top-bar {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-bottom: 12px;
    }
    .header-title {
      display: inline-block;
      background: rgba(255, 255, 255, 0.92);
      padding: 8px 20px;
      border-radius: 50px;
      font-size: 20px;
      font-weight: 800;
      color: #5c4742;
      border: 3px solid #ffb3c6;
      box-shadow: 0 4px 12px rgba(255, 143, 171, 0.25);
      margin: 0;
    }
    .user-bar {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
      background: rgba(255, 255, 255, 0.92);
      padding: 6px 14px;
      border-radius: 50px;
      border: 2px solid #ffb3c6;
      font-size: 13px;
      font-weight: 700;
    }
    .user-bar input {
      width: 82px;
      padding: 4px 8px;
      border: 1px solid #ffb3c6;
      border-radius: 10px;
      font-weight: 700;
      color: #5c4742;
      text-align: center;
    }
    .room-bar {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      background: rgba(255, 255, 255, 0.92);
      backdrop-filter: blur(8px);
      padding: 10px 16px;
      border-radius: 18px;
      border: 2px solid #ffb3c6;
      margin-bottom: 12px;
      font-size: 13px;
      font-weight: 700;
    }
    .room-controls { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
    .room-controls input {
      width: 130px;
      padding: 5px 10px;
      border: 2px solid #ffe5ec;
      border-radius: 12px;
      font-weight: 700;
      color: #5c4742;
      outline: none;
    }
    .room-controls input:focus { border-color: #ff8fab; }
    .online-box {
      display: flex;
      align-items: center;
      gap: 6px;
      background: #e8f8f5;
      color: #1b7a68;
      padding: 5px 12px;
      border-radius: 50px;
      border: 1px solid #a3e4d7;
      font-size: 12px;
      font-weight: 800;
    }
    .announce-bar {
      display: none;
      background: rgba(255, 248, 220, 0.96);
      border: 2px solid #ffd166;
      border-radius: 14px;
      padding: 10px 16px;
      margin-bottom: 12px;
      font-size: 14px;
      font-weight: 800;
      color: #6c4f3d;
    }
    .countdown-bar {
      display: none;
      background: linear-gradient(90deg, #ff8fab, #fb6f92);
      color: #fff;
      border-radius: 14px;
      padding: 9px 16px;
      margin-bottom: 12px;
      font-size: 14px;
      font-weight: 800;
      text-align: center;
      box-shadow: 0 4px 12px rgba(251, 111, 146, 0.3);
    }
    .countdown-bar.expired { background: #6c757d; box-shadow: none; }
    .admin-panel {
      display: none;
      background: rgba(92, 71, 66, 0.96);
      color: #fff;
      border: 2px solid #ffd166;
      border-radius: 18px;
      padding: 14px 18px;
      margin-bottom: 14px;
      font-size: 13px;
      font-weight: 700;
    }
    .admin-row { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin-top: 9px; }
    .admin-panel input {
      padding: 5px 10px;
      border: 1px solid #ffd166;
      border-radius: 10px;
      font-size: 13px;
      color: #5c4742;
      font-weight: 700;
    }
    .rooms-list { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 6px; }
    .room-chip {
      display: inline-flex;
