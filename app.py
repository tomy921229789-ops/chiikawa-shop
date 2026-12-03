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
      align-items: center;
      gap: 6px;
      background: rgba(255, 255, 255, 0.15);
      border: 1px solid #ffd166;
      color: #fff;
      padding: 3px 10px;
      border-radius: 50px;
      font-size: 12px;
      cursor: pointer;
    }
    .room-chip:hover { background: rgba(255, 209, 102, 0.3); }
    .room-chip-del { color: #ff8fab; font-weight: 900; margin-left: 2px; padding: 0 3px; }
    .room-chip-del:hover { color: #ff4d6d; }
    .lock-banner {
      background: #ffccd5;
      color: #800f2f;
      border: 2px solid #ff8fab;
      border-radius: 14px;
      padding: 10px 16px;
      margin-bottom: 14px;
      font-size: 14px;
      font-weight: 800;
      text-align: center;
      display: none;
    }
    .card {
      background: rgba(255, 255, 255, 0.9);
      backdrop-filter: blur(10px);
      -webkit-backdrop-filter: blur(10px);
      border: 2px solid rgba(255, 179, 198, 0.75);
      border-radius: 20px;
      padding: 16px 18px;
      box-shadow: 0 8px 24px rgba(92, 71, 66, 0.1);
      margin-bottom: 14px;
    }
    textarea {
      width: 100%;
      height: 86px;
      padding: 11px;
      border: 2px solid #ffe5ec;
      border-radius: 14px;
      font-size: 13px;
      resize: vertical;
      background: rgba(255, 255, 255, 0.95);
      color: #5c4742;
      outline: none;
    }
    textarea:focus { border-color: #ff8fab; }
    .controls { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-top: 10px; }
    button {
      background: #ff8fab;
      color: #fff;
      border: none;
      padding: 8px 14px;
      border-radius: 50px;
      cursor: pointer;
      font-size: 13px;
      font-weight: 700;
      box-shadow: 0 3px 8px rgba(255, 143, 171, 0.35);
      transition: transform 0.1s, background 0.2s;
    }
    button:hover { background: #fb6f92; transform: translateY(-1px); }
    button:disabled { background: #ccc; box-shadow: none; cursor: not-allowed; transform: none; }
    .btn-sm { padding: 6px 12px; font-size: 12px; }
    .btn-add { background: #8ecae6; box-shadow: 0 3px 8px rgba(142, 202, 230, 0.4); }
    .btn-add:hover { background: #219ebc; }
    .btn-line { background: #06c755; box-shadow: 0 3px 8px rgba(6, 199, 85, 0.35); }
    .btn-line:hover { background: #05a646; }
    .btn-export { background: #70c1b3; box-shadow: 0 3px 8px rgba(112, 193, 179, 0.4); }
    .btn-export:hover { background: #4ea898; }
    .btn-rate { background: #ffd166; color: #5c4742; box-shadow: 0 3px 8px rgba(255, 209, 102, 0.4); }
    .btn-rate:hover { background: #f4be49; }
    .btn-clear { background: #e5989b; }
    .btn-clear:hover { background: #d6686e; }
    .btn-admin { background: #5c4742; color: #ffd166; padding: 6px 12px; font-size: 12px; }
    .btn-lock-on { background: #e63946; padding: 6px 12px; font-size: 12px; }
    .btn-lock-off { background: #2a9d8f; padding: 6px 12px; font-size: 12px; }

    .rates-bar, .extra-bar {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-top: 10px;
      padding-top: 10px;
      border-top: 2px dashed #ffe5ec;
      align-items: center;
    }
    .rate-item {
      display: flex;
      align-items: center;
      gap: 5px;
      background: #fff0f3;
      padding: 4px 10px;
      border-radius: 50px;
      font-size: 12px;
      font-weight: 700;
      border: 1px solid #ffccd5;
    }
    .rate-item input[type="number"] {
      width: 62px;
      padding: 2px 4px;
      border: 1px solid #ffb3c6;
      border-radius: 8px;
      text-align: right;
      font-weight: bold;
      color: #5c4742;
      background: #fff;
    }
    .extra-item {
      display: flex;
      align-items: center;
      gap: 6px;
      background: #fef9ef;
      padding: 5px 12px;
      border-radius: 50px;
      font-size: 13px;
      font-weight: 700;
      border: 1px solid #ffd166;
    }
    .extra-item input[type="number"], .extra-item select {
      padding: 2px 6px;
      border: 1px solid #f4be49;
      border-radius: 8px;
      font-weight: bold;
      color: #5c4742;
      background: #fff;
    }
    .extra-item input[type="number"] { width: 74px; text-align: right; }

    .freeship-card {
      display: none;
      background: rgba(255, 255, 255, 0.94);
      border: 2px solid #ffd166;
      border-radius: 18px;
      padding: 12px 18px;
      margin-bottom: 14px;
    }
    .freeship-text {
      display: flex;
      justify-content: space-between;
      font-size: 13px;
      font-weight: 800;
      margin-bottom: 6px;
      color: #5c4742;
    }
    .progress-track { width: 100%; height: 14px; background: #ffe5ec; border-radius: 50px; overflow: hidden; }
    .progress-fill { height: 100%; background: linear-gradient(90deg, #ff8fab, #ffd166); border-radius: 50px; transition: width 0.4s ease; }
    .progress-fill.reached { background: linear-gradient(90deg, #2a9d8f, #70c1b3); }

    .summary {
      position: sticky;
      top: 10px;
      z-index: 10;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      background: rgba(92, 71, 66, 0.95);
      backdrop-filter: blur(8px);
      color: #fff;
      padding: 12px 22px;
      border-radius: 50px;
      margin-bottom: 14px;
      border: 2px solid #ffb3c6;
      box-shadow: 0 6px 20px rgba(92, 71, 66, 0.25);
    }
    .summary strong { font-size: 20px; color: #ffd166; margin-left: 4px; }
    .split-box { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
    .buyer-pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #fff0f3;
      border: 2px solid #ffb3c6;
      border-radius: 14px;
      padding: 6px 12px;
      font-size: 13px;
      font-weight: 700;
      color: #5c4742;
      cursor: pointer;
      transition: all 0.15s;
    }
    .buyer-pill:hover { border-color: #fb6f92; transform: translateY(-1px); }
    .buyer-pill.active-filter { background: #ff8fab; color: #fff; border-color: #fb6f92; }
    .buyer-pill.active-filter .pill-amt { color: #ffd166; }
    .pill-amt { color: #fb6f92; font-size: 15px; }
    .paid-tag { font-size: 11px; padding: 2px 7px; border-radius: 50px; font-weight: 800; background: #ffe5ec; color: #c9184a; }
    .paid-tag.is-paid { background: #d8f3dc; color: #1b7a68; }

    .table-wrap {
      background: rgba(255, 255, 255, 0.92);
      backdrop-filter: blur(10px);
      border-radius: 20px;
      border: 2px solid rgba(255, 179, 198, 0.75);
      overflow-x: auto;
      box-shadow: 0 8px 24px rgba(92, 71, 66, 0.1);
    }
    table { width: 100%; border-collapse: collapse; }
    th, td { padding: 9px 7px; border-bottom: 1px solid #ffe5ec; text-align: left; vertical-align: middle; }
    th { background: rgba(255, 240, 243, 0.95); font-size: 12px; color: #5c4742; font-weight: 800; white-space: nowrap; }
    tr.row-other { background: rgba(245, 240, 242, 0.55); }
    .thumb-box { display: flex; flex-direction: column; align-items: center; gap: 3px; }
    .thumb { width: 64px; height: 64px; object-fit: cover; border-radius: 10px; border: 2px solid #ffe5ec; background: #fff; }
    .btn-img { font-size: 11px; padding: 2px 7px; background: #ffe5ec; color: #5c4742; box-shadow: none; }
    .btn-img:hover { background: #ffb3c6; color: #fff; }
    .title-input { width: 100%; min-width: 140px; padding: 4px 6px; border: 1px solid transparent; border-radius: 8px; font-size: 13px; background: transparent; color: #5c4742; font-weight: 600; }
    .title-input:hover:not(:disabled), .title-input:focus { border-color: #ffb3c6; background: #fff; outline: none; }
    .spec-stack { display: flex; flex-direction: column; gap: 5px; }
    .spec-input, .spec-select { width: 136px; padding: 5px 6px; border: 1px solid #ffb3c6; border-radius: 8px; font-size: 12px; color: #5c4742; background: #fff; }
    .note-input { width: 136px; padding: 4px 6px; border: 1px dashed #ffb3c6; border-radius: 8px; font-size: 12px; color: #5c4742; background: #fff8fa; }
    .buyer-input { width: 64px; padding: 5px; border: 1px solid #ffb3c6; border-radius: 8px; font-size: 12px; color: #5c4742; font-weight: 700; text-align: center; background: #fff0f3; }
    .status-select { padding: 4px 5px; border: 1px solid #ffb3c6; border-radius: 8px; font-size: 12px; font-weight: 700; background: #fff; color: #5c4742; }
    .status-badge { display: inline-block; padding: 3px 8px; border-radius: 50px; font-size: 11px; font-weight: 800; white-space: nowrap; }
    .st-wait { background: #f1f3f5; color: #495057; }
    .st-ordered { background: #e7f5ff; color: #1971c2; }
    .st-arrived { background: #d8f3dc; color: #1b7a68; }
    .st-out { background: #ffe3e3; color: #c92a2a; }
    input:disabled, select:disabled { background: #f3ecee !important; border-color: #e2d5d8 !important; color: #7d6b66 !important; cursor: not-allowed; }
    .curr-select { padding: 4px 5px; border: 1px solid #ffb3c6; border-radius: 8px; font-size: 12px; font-weight: bold; background: #fff; color: #5c4742; }
    .price-input { width: 78px; padding: 5px; border: 1px solid #ffb3c6; border-radius: 8px; text-align: right; font-size: 13px; color: #5c4742; }
    .qty-input { width: 44
