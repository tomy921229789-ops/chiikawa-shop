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
    .bookmarklet-box {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
      background: rgba(255, 240, 243, 0.95);
      border: 2px dashed #ff8fab;
      border-radius: 16px;
      padding: 8px 14px;
      margin-bottom: 12px;
      font-size: 12px;
      font-weight: 700;
    }
    .bm-btn {
      display: inline-block;
      background: linear-gradient(135deg, #ff8fab, #fb6f92);
      color: #fff !important;
      text-decoration: none;
      padding: 5px 12px;
      border-radius: 50px;
      font-weight: 800;
      font-size: 12px;
      cursor: grab;
      box-shadow: 0 3px 8px rgba(251, 111, 146, 0.35);
    }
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
    .qty-input { width: 44px; padding: 5px; border: 1px solid #ffb3c6; border-radius: 8px; text-align: center; font-size: 13px; color: #5c4742; }
    .twd-price { font-weight: 800; color: #fb6f92; white-space: nowrap; font-size: 13px; }
    .action-cell { display: flex; align-items: center; gap: 4px; }
    .btn-plus1 { background: #ffd166; color: #5c4742; padding: 4px 8px; font-size: 11px; box-shadow: none; }
    .btn-plus1:hover { background: #f4be49; }
    .btn-del { background: transparent; color: #bbb; box-shadow: none; padding: 3px 6px; font-size: 14px; }
    .btn-del:hover { background: #ffe5ec; color: #fb6f92; }
    .link-sm { font-size: 11px; color: #219ebc; text-decoration: none; display: inline-block; margin-top: 2px; font-weight: 600; }
    .link-sm:hover { text-decoration: underline; }
    .status { font-size: 12px; color: #5c4742; margin-left: auto; font-weight: 700; }

    .modal-overlay {
      position: fixed;
      inset: 0;
      background: rgba(92, 71, 66, 0.82);
      backdrop-filter: blur(10px);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }
    .modal-box {
      background: #fff;
      border: 3px solid #ffb3c6;
      border-radius: 24px;
      padding: 28px 24px;
      max-width: 360px;
      width: 100%;
      text-align: center;
      box-shadow: 0 12px 32px rgba(0,0,0,0.25);
    }
    .modal-box h2 { margin: 0 0 8px; font-size: 18px; color: #5c4742; }
    .modal-box input {
      width: 100%;
      padding: 10px 14px;
      border: 2px solid #ffb3c6;
      border-radius: 12px;
      font-size: 15px;
      text-align: center;
      margin: 12px 0;
      outline: none;
    }
  </style>
</head>
<body>
  <div id="pwOverlay" class="modal-overlay" style="z-index: 1000;">
    <div class="modal-box">
      <h2>🔐 此房間設有入房密碼</h2>
      <div style="font-size:13px; color:#888;">請輸入密碼以進入「<span id="pwRoomName"></span>」</div>
      <input type="password" id="pwInput" placeholder="請輸入入房密碼" onkeydown="if(event.key==='Enter') submitRoomPassword()">
      <div id="pwError" style="color:#e63946; font-size:12px; font-weight:700; min-height:18px; margin-bottom:8px;"></div>
      <div style="display:flex; gap:8px; justify-content:center;">
        <button onclick="submitRoomPassword()">進入房間</button>
        <button class="btn-admin" onclick="toggleAdminLogin()">👑 團主登入</button>
      </div>
    </div>
  </div>

  <div id="nameOverlay" class="modal-overlay" style="z-index: 990;">
    <div class="modal-box">
      <h2>👋 請先輸入你的名字</h2>
      <div style="font-size:13px; color:#888;">系統會自動綁定你的裝置金鑰，防冒名修改你的商品</div>
      <input type="text" id="entryNameInput" placeholder="例如：小明、小美" maxlength="15" onkeydown="if(event.key==='Enter') submitEntryName()">
      <div id="nameError" style="color:#e63946; font-size:12px; font-weight:700; min-height:18px; margin-bottom:8px;"></div>
      <button onclick="submitEntryName()" style="width:100%; padding:10px;">✨ 確認並進入房間</button>
    </div>
  </div>

  <div class="container">
    <div class="top-bar">
      <h1 class="header-title">🛍️ 吉伊卡哇多人團購神器</h1>
      <div class="user-bar">
        <span>👤 你的名字：</span>
        <input type="text" id="myNameInput" placeholder="輸入暱稱" oninput="saveMyName()">
        <span id="syncBadge" style="font-size:12px; color:#2a9d8f;">☁️ 連線中...</span>
        <button id="adminBtn" class="btn-admin" onclick="toggleAdminLogin()">👑 團主管理</button>
        <button id="topLockBtn" style="display:none;" onclick="toggleLock()"></button>
      </div>
    </div>

    <div class="room-bar">
      <div class="room-controls">
        <span>🚪 目前房間：</span>
        <input type="text" id="roomInput" placeholder="輸入房名">
        <button class="btn-sm btn-add" onclick="switchRoom()">切換 / 開新房</button>
        <button class="btn-sm btn-rate" onclick="copyRoomLink()">🔗 複製此房間連結</button>
      </div>
      <div class="online-box" id="onlineBox">🟢 目前在線：讀取中...</div>
    </div>

    <div class="bookmarklet-box">
      <span>⚡ 蝦皮 / momo / PChome 100% 抓價神器：</span>
      <a id="bmLink" class="bm-btn" href="#">🛒 抓這頁進團購</a>
      <span style="color:#7d6b66;">⬅️ 把左邊粉紅按鈕拖曳到瀏覽器「書籤列」，逛蝦皮 / momo / PChome 時點一下書籤即可自動帶入品名、價格與圖片！</span>
    </div>

    <div id="announceBar" class="announce-bar"></div>
    <div id="countdownBar" class="countdown-bar"></div>

    <div id="adminPanel" class="admin-panel">
      <div style="color:#ffd166; font-size:14px;">👑 團主控制台（已啟用防冒名、防竄改價格與後端結單保護）</div>
      <div class="admin-row">
        <button id="lockToggleBtn" onclick="toggleLock()"></button>
        <span>｜ 授權名單：</span>
        <input type="text" id="allowedEditorsInput" placeholder="例：小明, 小美" style="width:150px;">
        <span>｜ 入房密碼：</span>
        <input type="text" id="roomPwSettingInput" placeholder="留空免密碼" style="width:105px;">
        <span>｜ 免運門檻 NT$：</span>
        <input type="number" id="freeShipInput" placeholder="0=關閉" min="0" step="100" style="width:88px;">
        <span>｜ 結單倒數：</span>
        <input type="datetime-local" id="deadlineInput" style="width:175px;">
      </div>
      <div class="admin-row">
        <span>📢 置頂公告：</span>
        <input type="text" id="announceInput" placeholder="例：LMC 版型偏大建議拿小一號，周五晚上10點準時收單！" style="flex:1; min-width:220px;">
      </div>
      <div class="admin-row">
        <span>🏦 匯款資訊：</span>
        <input type="text" id="bankInfoInput" placeholder="例：中信(822) 1234-5678-9012 / LINE Pay（會附在 LINE 報價）" style="flex:1; min-width:220px;">
        <button class="btn-sm btn-rate" onclick="saveAdminSettings()">💾 套用全部設定</button>
      </div>
      <div class="admin-row" style="align-items:flex-start; flex-direction:column; gap:4px; margin-top:10px; padding-top:8px; border-top:1px dashed rgba(255,209,102,0.4);">
        <div style="display:flex; align-items:center; gap:8px;">
          <span>📂 所有房間管理：</span>
          <button class="btn-sm" style="background:rgba(255,255,255,0.2); padding:2px 9px;" onclick="loadAllRooms()">🔄 重新整理</button>
        </div>
        <div class="rooms-list" id="roomsListBox">載入中...</div>
      </div>
    </div>

    <div id="lockBanner" class="lock-banner"></div>

    <div id="freeShipCard" class="freeship-card">
      <div class="freeship-text">
        <span id="freeShipMsg">🔥 湊免運進度</span>
        <span id="freeShipPct">0%</span>
      </div>
      <div class="progress-track">
        <div id="freeShipFill" class="progress-fill" style="width:0%;"></div>
      </div>
    </div>

    <div class="card">
      <textarea id="urlInput" placeholder="貼上各國商品網址（韓、日、中、台、美、澳皆可，一行一個；價格與身分均受後端安全保護）..."></textarea>
      <div class="controls">
        <button id="fetchBtn" class="edit-only" onclick="fetchProducts()">✨ 抓取並加入清單</button>
        <button class="btn-add edit-only" onclick="addManualRow()">+ 手動新增</button>
        <button class="btn-line" onclick="copyLineText()">📋 複製 LINE 報價</button>
        <button id="exportBtn" class="btn-export" onclick="exportExcel()">📊 匯出含圖 Excel</button>
        <button class="btn-rate admin-only" onclick="loadLiveRates()">🔄 更新匯率</button>
        <button class="btn-clear admin-only" onclick="clearAll()">🗑️ 清空</button>
        <span id="statusText" class="status">🛡️ 安全防護運作中</span>
      </div>

      <div class="rates-bar">
        <div class="rate-item"><span>🇰🇷 KRW</span><input type="number" class="admin-only" id="rate-KRW" value="0.0235" step="0.0005" onchange="pushState()"></div>
        <div class="rate-item"><span>🇯🇵 JPY</span><input type="number" class="admin-only" id="rate-JPY" value="0.215" step="0.005" onchange="pushState()"></div>
        <div class="rate-item"><span>🇨🇳 CNY</span><input type="number" class="admin-only" id="rate-CNY" value="4.50" step="0.05" onchange="pushState()"></div>
        <div class="rate-item"><span>🇺🇸 USD</span><input type="number" class="admin-only" id="rate-USD" value="32.5" step="0.1" onchange="pushState()"></div>
        <div class="rate-item"><span>🇦🇺 AUD</span><input type="number" class="admin-only" id="rate-AUD" value="21.2" step="0.1" onchange="pushState()"></div>
        <div class="rate-item"><span>🇹🇼 TWD</span><input type="number" id="rate-TWD" value="1" disabled></div>
      </div>

      <div class="extra-bar">
        <label class="extra-item" style="cursor:pointer;">
          <input type="checkbox" class="admin-only" id="feeCheck" onchange="pushState()">
          <span>💳 加上 1.5% 海外刷卡手續費</span>
        </label>
        <div class="extra-item">
          <span>✈️ 國際運費 NT$</span>
          <input type="number" class="admin-only" id="shippingInput" value="0" min="0" step="10" onchange="pushState()">
          <select id="shippingModeSelect" class="admin-only" onchange="pushState()">
            <option value="qty">依件數均分</option>
            <option value="amount">依金額比例</option>
          </select>
        </div>
      </div>
    </div>

    <div class="summary">
      <div>已勾選 <strong id="selectedCount">0</strong> 件商品</div>
      <div>折合台幣總計：<strong id="totalTwd">NT$0</strong></div>
    </div>

    <div class="card" id="splitCard" style="display:none; padding: 12px 18px;">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:8px;">
        <span style="font-size:13px; font-weight:800; color:#5c4742;">👥 團購自動分帳（點名字可篩選商品；團主點標籤可標記已付款）：</span>
        <button id="clearFilterBtn" class="btn-sm btn-add" style="display:none;" onclick="setFilterBuyer(null)">顯示全部商品</button>
      </div>
      <div class="split-box" id="splitBox"></div>
    </div>

    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th style="width: 30px;"><input type="checkbox" class="admin-only" id="selectAll" checked onchange="toggleAll(this)"></th>
            <th style="width: 78px; text-align:center;">商品照</th>
            <th>商品名稱</th>
            <th style="width: 146px;">規格 / 顏色備註</th>
            <th style="width: 70px; text-align:center;">買家🔒</th>
            <th style="width: 82px; text-align:center;">進度</th>
            <th style="width: 70px;">幣別🔒</th>
            <th style="width: 84px;">單價🔒</th>
            <th style="width: 84px;">台幣單價</th>
            <th style="width: 50px; text-align:center;">數量</th>
            <th style="width: 72px; text-align:center;">操作</th>
          </tr>
        </thead>
        <tbody id="productTable">
          <tr><td colspan="11" style="text-align:center; color:#999; padding:36px;">載入雲端清單中...</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <script>
    let products = [];
    let isLocked = false;
    let allowedEditors = [];
    let roomPasswordSetting = "";
    let freeShipThreshold = 0;
    let bankInfo = "";
    let announcement = "";
    let deadlineStr = "";
    let paidBuyers = {};
    let filterBuyer = null;
    let isAdmin = false;
    let adminPin = "";
    let lastUpdatedAt = 0;
    let isEditingNow = false;
    const CURRENCIES = ["KRW", "JPY", "CNY", "USD", "AUD", "TWD"];
    const ITEM_STATUSES = ["⏳ 待下單", "🛍️ 已下單", "📦 已到貨", "❌ 斷貨"];

    let userToken = localStorage.getItem("chiikawa_utoken");
    if (!userToken) {
      userToken = "tk_" + Math.random().toString(36).slice(2) + Date.now().toString(36);
      localStorage.setItem("chiikawa_utoken", userToken);
    }

    let clientId = sessionStorage.getItem("chiikawa_cid");
    if (!clientId) {
      clientId = "u_" + Math.random().toString(36).slice(2, 10);
      sessionStorage.setItem("chiikawa_cid", clientId);
    }

    const urlParams = new URLSearchParams(window.location.search);
    let currentRoom = (urlParams.get("room") || "大廳").trim();

    function getSavedRoomPw() { return sessionStorage.getItem("chiikawa_rpw_" + currentRoom) || ""; }
    function getSessionName() { return sessionStorage.getItem("chiikawa_session_name") || ""; }
    function makeId() { return "p_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 6); }

    function isDeadlineExpired() {
      if (!deadlineStr) return false;
      const t = new Date(deadlineStr).getTime();
      return !isNaN(t) && Date.now() >= t;
    }

    function initBookmarklet() {
      const origin = window.location.origin;
      const code = `(function(){
        var u=location.href, t=document.title, img='', p=0;
        var ogT=document.querySelector('meta[property="og:title"]');
        if(ogT&&ogT.content) t=ogT.content;
        var ogI=document.querySelector('meta[property="og:image"]');
        if(ogI&&ogI.content
