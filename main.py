"""
GoldTracker 黄金记账本 - 后端API
"""

import csv
import hashlib
import json
import uuid
from datetime import datetime, timedelta
from io import BytesIO, StringIO
from pathlib import Path
from typing import Optional

import jwt
from fastapi import FastAPI, Request, Response, HTTPException, Depends, UploadFile, File, Query
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse, StreamingResponse
from openpyxl import Workbook, load_workbook
from pydantic import BaseModel

# ==================== 配置 ====================

app = FastAPI(title="GoldTracker API", description="黄金记账本后端API")

# 确保数据目录存在
DATA_DIR = Path("data/users")
DATA_DIR.mkdir(parents=True, exist_ok=True)

# JWT 配置
SECRET_KEY = "your-secret-key-change-in-production"  # 生产环境应使用环境变量
TOKEN_EXPIRE_DAYS = 7
ALGORITHM = "HS256"

# 挂载静态文件
STATIC_DIR = Path("static")
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory="static"), name="static")


# ==================== Pydantic Models ====================

class LoginRequest(BaseModel):
    username: str
    password: str


class RecordCreate(BaseModel):
    date: Optional[str] = None  # yyyy/mm/dd, 默认今天
    quantity: float
    buy_price: float
    sell_price: Optional[float] = None


class RecordUpdate(BaseModel):
    date: Optional[str] = None
    quantity: Optional[float] = None
    buy_price: Optional[float] = None
    sell_price: Optional[float] = None


# ==================== 辅助函数 - 数据读写 ====================

def get_user_file_path(username: str) -> Path:
    """获取用户数据文件路径（JSONL格式）"""
    return DATA_DIR / f"{username}.jsonl"


def get_old_user_file_path(username: str) -> Path:
    """获取旧版用户数据文件路径（JSON格式，用于迁移）"""
    return DATA_DIR / f"{username}.json"


def load_user_data(username: str) -> Optional[dict]:
    """加载用户数据，不存在返回 None
    
    JSONL格式说明：
    - 第一行存储用户基本信息：{"username": "xxx", "password_hash": "xxx", "created_at": "xxx"}
    - 后续每行存储一条交易记录：{"id": "xxx", "date": "xxx", ...}
    
    兼容迁移：如果旧的 .json 文件存在，读取后转换为新格式
    """
    file_path = get_user_file_path(username)
    old_file_path = get_old_user_file_path(username)
    
    # 优先读取新格式 JSONL
    if file_path.exists():
        with open(file_path, "r", encoding="utf-8") as f:
            lines = f.readlines()
            if not lines:
                return None
            
            # 第一行是用户基本信息
            user_info = json.loads(lines[0].strip())
            data = {
                "username": user_info.get("username"),
                "password_hash": user_info.get("password_hash"),
                "created_at": user_info.get("created_at"),
                "records": []
            }
            
            # 后续行是交易记录
            for line in lines[1:]:
                line = line.strip()
                if line:
                    record = json.loads(line)
                    data["records"].append(record)
            
            return data
    
    # 兼容迁移：读取旧的 .json 格式并转换
    if old_file_path.exists():
        with open(old_file_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        
        # 自动迁移到新格式
        save_user_data(username, data)
        
        # 删除旧文件
        old_file_path.unlink()
        
        return data
    
    return None


def save_user_data(username: str, data: dict) -> None:
    """保存用户数据（JSONL格式）
    
    JSONL格式说明：
    - 第一行存储用户基本信息
    - 后续每行存储一条交易记录
    """
    file_path = get_user_file_path(username)
    
    with open(file_path, "w", encoding="utf-8") as f:
        # 第一行：用户基本信息
        user_info = {
            "username": data.get("username"),
            "password_hash": data.get("password_hash"),
            "created_at": data.get("created_at")
        }
        f.write(json.dumps(user_info, ensure_ascii=False) + "\n")
        
        # 后续行：交易记录
        for record in data.get("records", []):
            f.write(json.dumps(record, ensure_ascii=False) + "\n")


def create_user(username: str, password: str) -> dict:
    """创建新用户"""
    now = datetime.now().isoformat()
    data = {
        "username": username,
        "password_hash": hash_password(password),
        "created_at": now,
        "records": []
    }
    save_user_data(username, data)
    return data


# ==================== 辅助函数 - 认证 ====================

def hash_password(password: str) -> str:
    """使用 SHA256 哈希密码"""
    return hashlib.sha256(password.encode()).hexdigest()


def verify_password(password: str, password_hash: str) -> bool:
    """验证密码"""
    return hash_password(password) == password_hash


def create_token(username: str) -> str:
    """创建 JWT Token"""
    expire = datetime.utcnow() + timedelta(days=TOKEN_EXPIRE_DAYS)
    payload = {
        "sub": username,
        "exp": expire
    }
    return jwt.encode(payload, SECRET_KEY, algorithm=ALGORITHM)


def verify_token(token: str) -> Optional[str]:
    """验证 Token，返回 username 或 None"""
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        return payload.get("sub")
    except jwt.PyJWTError:
        return None


# ==================== 依赖注入 ====================

def get_current_user(request: Request) -> str:
    """从 Cookie 获取并验证 token，返回 username"""
    token = request.cookies.get("token")
    if not token:
        raise HTTPException(status_code=401, detail="未登录")
    
    username = verify_token(token)
    if not username:
        raise HTTPException(status_code=401, detail="Token无效或已过期")
    
    # 检查用户是否存在
    if not load_user_data(username):
        raise HTTPException(status_code=401, detail="用户不存在")
    
    return username


# ==================== 收益计算辅助函数 ====================

def calculate_profit(buy_price: float, sell_price: Optional[float], quantity: float) -> Optional[float]:
    """计算收益"""
    if sell_price is None:
        return None
    return (sell_price - buy_price) * quantity


def get_today_date() -> str:
    """获取今天的日期，格式 yyyy/mm/dd"""
    return datetime.now().strftime("%Y/%m/%d")


# ==================== 页面路由 ====================

@app.get("/login", response_class=HTMLResponse)
def login_page():
    """登录页面"""
    return """
<!DOCTYPE html>
<html>
<head>
<link rel="manifest" href="/static/manifest.json">
<meta name="theme-color" content="#d4af37">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>GoldTracker - 登录</title>

<style>
:root {
  --bg: #f5f0e1;
  --card: #ffffff;
  --primary: #d4af37;
  --primary-dark: #b8962e;
  --border: #e5e0d0;
  --text: #333;
  --text-light: #666;
  --error: #e74c3c;
}

* { box-sizing: border-box; }

body {
  margin: 0;
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  background: var(--bg);
  color: var(--text);
  min-height: 100vh;
  display: flex;
  flex-direction: column;
  justify-content: center;
  align-items: center;
  padding: 16px;
}

/* ===== Logo ===== */
.logo {
  text-align: center;
  margin-bottom: 24px;
}

.logo-icon {
  font-size: 48px;
  margin-bottom: 8px;
}

.logo-title {
  font-size: 24px;
  font-weight: 600;
  color: var(--primary-dark);
}

/* ===== Card ===== */
.card {
  background: var(--card);
  border-radius: 16px;
  padding: 24px;
  width: 100%;
  max-width: 360px;
  box-shadow: 0 4px 16px rgba(0,0,0,0.08);
}

/* ===== Form ===== */
.form-group {
  margin-bottom: 16px;
}

.form-group label {
  display: block;
  font-size: 14px;
  color: var(--text-light);
  margin-bottom: 6px;
}

.form-group input {
  width: 100%;
  height: 44px;
  padding: 0 12px;
  border: 1px solid var(--border);
  border-radius: 10px;
  font-size: 16px;
  transition: border-color 0.2s;
}

.form-group input:focus {
  outline: none;
  border-color: var(--primary);
}

/* ===== Button ===== */
.btn-login {
  width: 100%;
  height: 48px;
  background: var(--primary);
  color: #fff;
  border: none;
  border-radius: 10px;
  font-size: 16px;
  font-weight: 600;
  cursor: pointer;
  transition: background 0.2s;
  margin-top: 8px;
}

.btn-login:hover {
  background: var(--primary-dark);
}

.btn-login:disabled {
  opacity: 0.6;
  cursor: not-allowed;
}

/* ===== Error ===== */
.error-msg {
  background: #fef2f2;
  color: var(--error);
  padding: 12px;
  border-radius: 8px;
  font-size: 14px;
  margin-bottom: 16px;
  display: none;
}

.error-msg.show {
  display: block;
}

/* ===== Hint ===== */
.hint {
  text-align: center;
  font-size: 12px;
  color: var(--text-light);
  margin-top: 16px;
}
</style>
</head>

<body>

<div class="logo">
  <div class="logo-icon">🏆</div>
  <div class="logo-title">GoldTracker</div>
</div>

<div class="card">
  <div id="errorMsg" class="error-msg"></div>
  
  <form id="loginForm" onsubmit="handleLogin(event)">
    <div class="form-group">
      <label for="username">用户名</label>
      <input type="text" id="username" name="username" 
             placeholder="请输入用户名" required autocomplete="username">
    </div>
    
    <div class="form-group">
      <label for="password">密码</label>
      <input type="password" id="password" name="password" 
             placeholder="请输入密码" required autocomplete="current-password">
    </div>
    
    <button type="submit" class="btn-login" id="loginBtn">登录</button>
  </form>
  
  <div class="hint">首次登录将自动注册账号</div>
</div>

<script>
async function handleLogin(e) {
  e.preventDefault();
  
  const username = document.getElementById("username").value.trim();
  const password = document.getElementById("password").value;
  const errorMsg = document.getElementById("errorMsg");
  const loginBtn = document.getElementById("loginBtn");
  
  // 隐藏错误提示
  errorMsg.classList.remove("show");
  
  // 禁用按钮
  loginBtn.disabled = true;
  loginBtn.textContent = "登录中...";
  
  try {
    const res = await fetch("/api/login", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({ username, password })
    });
    
    const data = await res.json();
    
    if (data.success) {
      // 登录成功，跳转首页
      window.location.href = "/";
    } else {
      // 显示错误
      errorMsg.textContent = data.message || "登录失败";
      errorMsg.classList.add("show");
    }
  } catch (err) {
    errorMsg.textContent = "网络错误，请稍后重试";
    errorMsg.classList.add("show");
  } finally {
    loginBtn.disabled = false;
    loginBtn.textContent = "登录";
  }
}
</script>

<script>
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("/static/sw.js");
}
</script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
def index_page():
    """交易记录首页"""
    return """
<!DOCTYPE html>
<html>
<head>
<link rel="manifest" href="/static/manifest.json">
<meta name="theme-color" content="#d4af37">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>GoldTracker - 黄金记账本</title>

<style>
:root {
  --bg: #f5f0e1;
  --card: #ffffff;
  --primary: #d4af37;
  --primary-dark: #b8962e;
  --border: #e5e0d0;
  --text: #333;
  --text-light: #666;
  --error: #e74c3c;
  --success: #27ae60;
  --danger: #e74c3c;
}

* { box-sizing: border-box; margin: 0; padding: 0; }

body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  background: var(--bg);
  color: var(--text);
  min-height: 100vh;
  padding-bottom: 20px;
}

/* ===== Header ===== */
header {
  position: sticky;
  top: 0;
  background: var(--primary);
  color: #fff;
  padding: 12px 16px;
  display: flex;
  justify-content: space-between;
  align-items: center;
  box-shadow: 0 2px 8px rgba(0,0,0,0.1);
  z-index: 100;
}

.logo {
  font-size: 18px;
  font-weight: 600;
  display: flex;
  align-items: center;
  gap: 8px;
}

.nav-btns {
  display: flex;
  gap: 8px;
}

.nav-btns button {
  background: rgba(255,255,255,0.2);
  color: #fff;
  border: none;
  padding: 8px 12px;
  border-radius: 6px;
  font-size: 14px;
  cursor: pointer;
  transition: background 0.2s;
}

.nav-btns button:hover {
  background: rgba(255,255,255,0.3);
}

/* ===== Container ===== */
.container {
  max-width: 800px;
  margin: 0 auto;
  padding: 16px;
}

/* ===== Summary Card ===== */
.summary-card {
  background: linear-gradient(135deg, var(--primary) 0%, var(--primary-dark) 100%);
  color: #fff;
  border-radius: 16px;
  padding: 20px;
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 16px;
  margin-bottom: 16px;
  box-shadow: 0 4px 16px rgba(212, 175, 55, 0.3);
}

.summary-item {
  text-align: center;
}

.summary-item .label {
  font-size: 12px;
  opacity: 0.9;
  margin-bottom: 4px;
  display: block;
}

.summary-item .value {
  font-size: 24px;
  font-weight: 700;
}

.summary-item .unit {
  font-size: 12px;
  opacity: 0.8;
  margin-left: 2px;
}

@media (max-width: 480px) {
  .summary-item .value {
    font-size: 18px;
  }
}

/* ===== Actions Bar ===== */
.actions-bar {
  background: var(--card);
  border-radius: 12px;
  padding: 12px;
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  align-items: center;
  margin-bottom: 16px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.05);
}

.actions-bar button {
  background: var(--primary);
  color: #fff;
  border: none;
  padding: 10px 16px;
  border-radius: 8px;
  font-size: 14px;
  cursor: pointer;
  transition: background 0.2s;
  display: flex;
  align-items: center;
  gap: 4px;
}

.actions-bar button:hover {
  background: var(--primary-dark);
}

.actions-bar button.secondary {
  background: var(--bg);
  color: var(--text);
}

.actions-bar button.secondary:hover {
  background: var(--border);
}

.actions-bar select {
  padding: 10px 12px;
  border: 1px solid var(--border);
  border-radius: 8px;
  font-size: 14px;
  background: #fff;
  cursor: pointer;
  margin-left: auto;
}

/* ===== Records Container ===== */
.records-container {
  background: var(--card);
  border-radius: 12px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.05);
  overflow: hidden;
}

.records-container table {
  width: 100%;
  border-collapse: collapse;
  font-size: 14px;
}

.records-container thead {
  background: var(--bg);
}

.records-container th,
.records-container td {
  padding: 12px 16px;
  text-align: left;
  border-bottom: 1px solid var(--border);
}

.records-container th {
  font-weight: 600;
  color: var(--text-light);
  font-size: 12px;
  text-transform: uppercase;
}

.records-container tbody tr:hover {
  background: #faf9f5;
}

.records-container tbody tr:last-child td {
  border-bottom: none;
}

.profit-positive {
  color: var(--success);
  font-weight: 600;
}

.profit-negative {
  color: var(--danger);
  font-weight: 600;
}

.action-btns {
  display: flex;
  gap: 8px;
}

.action-btns button {
  background: none;
  border: none;
  cursor: pointer;
  padding: 4px 8px;
  border-radius: 4px;
  font-size: 14px;
  transition: background 0.2s;
}

.action-btns button:hover {
  background: var(--bg);
}

.action-btns .edit-btn {
  color: var(--primary-dark);
}

.action-btns .delete-btn {
  color: var(--danger);
}

.empty-tip {
  text-align: center;
  padding: 40px 20px;
  color: var(--text-light);
}

/* 移动端表格滚动 */
@media (max-width: 640px) {
  .records-container {
    overflow-x: auto;
  }
  
  .records-container table {
    min-width: 600px;
  }
}

/* ===== Modal ===== */
.modal {
  position: fixed;
  top: 0;
  left: 0;
  right: 0;
  bottom: 0;
  background: rgba(0,0,0,0.5);
  display: flex;
  justify-content: center;
  align-items: center;
  z-index: 200;
  padding: 16px;
}

.modal-content {
  background: var(--card);
  border-radius: 16px;
  padding: 24px;
  width: 100%;
  max-width: 400px;
  max-height: 90vh;
  overflow-y: auto;
}

.modal-content h3 {
  margin-bottom: 20px;
  font-size: 18px;
  color: var(--text);
}

.form-group {
  margin-bottom: 16px;
}

.form-group label {
  display: block;
  font-size: 14px;
  color: var(--text-light);
  margin-bottom: 6px;
}

.form-group input {
  width: 100%;
  height: 44px;
  padding: 0 12px;
  border: 1px solid var(--border);
  border-radius: 10px;
  font-size: 16px;
  transition: border-color 0.2s;
}

.form-group input:focus {
  outline: none;
  border-color: var(--primary);
}

.modal-actions {
  display: flex;
  gap: 12px;
  margin-top: 24px;
}

.modal-actions button {
  flex: 1;
  height: 44px;
  border: none;
  border-radius: 10px;
  font-size: 16px;
  cursor: pointer;
  transition: background 0.2s;
}

.modal-actions button:first-child {
  background: var(--primary);
  color: #fff;
}

.modal-actions button:first-child:hover {
  background: var(--primary-dark);
}

.modal-actions button.secondary {
  background: var(--bg);
  color: var(--text);
}

.modal-actions button.secondary:hover {
  background: var(--border);
}
</style>
</head>

<body>

<!-- 顶部导航 -->
<header>
  <span class="logo">🏆 GoldTracker</span>
  <div class="nav-btns">
    <button onclick="goStatistics()">📊 统计</button>
    <button onclick="logout()">退出</button>
  </div>
</header>

<div class="container">
  <!-- 汇总卡片 -->
  <div class="summary-card">
    <div class="summary-item">
      <span class="label">持仓数量</span>
      <span class="value" id="holding">0.00</span>
      <span class="unit">g</span>
    </div>
    <div class="summary-item">
      <span class="label">平均价格</span>
      <span class="value" id="avgPrice">0.00</span>
      <span class="unit">元/g</span>
    </div>
    <div class="summary-item">
      <span class="label">总收益</span>
      <span class="value" id="totalProfit">0.00</span>
      <span class="unit">元</span>
    </div>
  </div>

  <!-- 操作栏 -->
  <div class="actions-bar">
    <button onclick="showAddModal()">+ 新增</button>
    <button class="secondary" onclick="triggerImport()">📥 导入</button>
    <button class="secondary" onclick="exportData()">📤 导出</button>
    <input type="file" id="importFile" accept=".xlsx,.csv,.json,.jsonl" style="display:none" onchange="importData(this.files[0])">
    <select id="exportFormat">
      <option value="xlsx">Excel</option>
      <option value="csv">CSV</option>
      <option value="json">JSON</option>
      <option value="jsonl">JSONL</option>
    </select>
    <select id="monthSelect" onchange="loadData()">
      <option value="">全部月份</option>
    </select>
    <select id="statusSelect" onchange="loadData()">
      <option value="all">全部</option>
      <option value="completed">已完成</option>
      <option value="pending">未完成</option>
    </select>
  </div>

  <!-- 记录列表 -->
  <div class="records-container">
    <table>
      <thead>
        <tr>
          <th>交易时间</th>
          <th>数量(g)</th>
          <th>买入价</th>
          <th>卖出价</th>
          <th>收益</th>
          <th>操作</th>
        </tr>
      </thead>
      <tbody id="recordsList">
        <tr>
          <td colspan="6" class="empty-tip">暂无交易记录</td>
        </tr>
      </tbody>
    </table>
  </div>
</div>

<!-- 新增/编辑弹窗 -->
<div id="modal" class="modal" style="display:none;">
  <div class="modal-content">
    <h3 id="modalTitle">新增记录</h3>
    <input type="hidden" id="editRecordId">
    <div class="form-group">
      <label>交易时间</label>
      <input type="date" id="recordDate">
    </div>
    <div class="form-group">
      <label>交易数量 (g)</label>
      <input type="number" id="recordQuantity" step="0.01" placeholder="请输入交易数量">
    </div>
    <div class="form-group">
      <label>买入价格 (元/g)</label>
      <input type="number" id="recordBuyPrice" step="0.01" placeholder="请输入买入价格">
    </div>
    <div class="form-group">
      <label>卖出价格 (元/g，可选)</label>
      <input type="number" id="recordSellPrice" step="0.01" placeholder="未卖出则留空">
    </div>
    <div class="modal-actions">
      <button onclick="saveRecord()">保存</button>
      <button onclick="closeModal()" class="secondary">取消</button>
    </div>
  </div>
</div>

<script>
// 当前选择的月份
let currentYear = null;
let currentMonth = null;

// 页面加载
document.addEventListener('DOMContentLoaded', async () => {
  // 检查登录状态
  const authRes = await fetch('/api/check-auth');
  const authData = await authRes.json();
  
  if (!authData.authenticated) {
    window.location.href = '/login';
    return;
  }
  
  // 已登录，加载数据
  loadData();
});

// 加载数据
async function loadData() {
  try {
    // 获取月份选择
    const monthSelect = document.getElementById('monthSelect');
    const selectedValue = monthSelect.value;
    const status = document.getElementById('statusSelect').value;
    
    if (selectedValue) {
      const [y, m] = selectedValue.split('/');
      currentYear = parseInt(y);
      currentMonth = parseInt(m);
    } else {
      currentYear = null;
      currentMonth = null;
    }
    
    // 加载汇总数据
    const summaryRes = await fetch('/api/summary');
    const summary = await summaryRes.json();
    
    document.getElementById('holding').textContent = summary.holding_quantity.toFixed(2);
    document.getElementById('avgPrice').textContent = summary.average_price.toFixed(2);
    document.getElementById('totalProfit').textContent = summary.total_profit.toFixed(2);
    
    // 加载记录列表
    let recordsUrl = '/api/records';
    if (currentYear && currentMonth) {
      recordsUrl += `?year=${currentYear}&month=${currentMonth}`;
    }
    
    const recordsRes = await fetch(recordsUrl);
    const recordsData = await recordsRes.json();
    
    // 更新月份选择器
    updateMonthSelect(recordsData.available_months, selectedValue);
    
    // 更新记录列表
    const filteredRecords = recordsData.records.filter(record => {
      if (status === 'completed') return record.sell_price !== null;
      if (status === 'pending') return record.sell_price === null;
      return true;
    });
    renderRecords(filteredRecords);
    
  } catch (err) {
    console.error('加载数据失败:', err);
  }
}

// 更新月份选择器
function updateMonthSelect(availableMonths, currentValue) {
  const monthSelect = document.getElementById('monthSelect');
  const oldValue = currentValue || monthSelect.value;
  
  monthSelect.innerHTML = '<option value="">全部月份</option>';
  
  availableMonths.forEach(month => {
    const option = document.createElement('option');
    option.value = month;
    option.textContent = month.replace('/', '年') + '月';
    monthSelect.appendChild(option);
  });
  
  // 恢复选中值
  if (oldValue && availableMonths.includes(oldValue)) {
    monthSelect.value = oldValue;
  }
}

// 渲染记录列表
function renderRecords(records) {
  const tbody = document.getElementById('recordsList');
  
  if (records.length === 0) {
    tbody.innerHTML = '<tr><td colspan="6" class="empty-tip">暂无交易记录</td></tr>';
    return;
  }
  
  tbody.innerHTML = records.map(record => {
    const profitClass = record.profit === null ? '' : 
                        (record.profit >= 0 ? 'profit-positive' : 'profit-negative');
    const profitText = record.profit === null ? '-' : record.profit.toFixed(2);
    const sellPriceText = record.sell_price === null ? '-' : record.sell_price.toFixed(2);
    
    return `
      <tr>
        <td>${record.date}</td>
        <td>${record.quantity.toFixed(2)}</td>
        <td>${record.buy_price.toFixed(2)}</td>
        <td>${sellPriceText}</td>
        <td class="${profitClass}">${profitText}</td>
        <td class="action-btns">
          <button class="edit-btn" onclick="showEditModal('${record.id}')">✏️ 编辑</button>
          <button class="delete-btn" onclick="deleteRecord('${record.id}')">🗑️ 删除</button>
        </td>
      </tr>
    `;
  }).join('');
}

// 显示新增弹窗
function showAddModal() {
  document.getElementById('modalTitle').textContent = '新增记录';
  document.getElementById('editRecordId').value = '';
  
  // 设置默认日期为今天
  const today = new Date().toISOString().split('T')[0];
  document.getElementById('recordDate').value = today;
  document.getElementById('recordQuantity').value = '';
  document.getElementById('recordBuyPrice').value = '';
  document.getElementById('recordSellPrice').value = '';
  
  document.getElementById('modal').style.display = 'flex';
}

// 显示编辑弹窗
async function showEditModal(recordId) {
  document.getElementById('modalTitle').textContent = '编辑记录';
  document.getElementById('editRecordId').value = recordId;
  
  // 获取所有记录找到当前记录
  const recordsRes = await fetch('/api/records');
  const recordsData = await recordsRes.json();
  const record = recordsData.records.find(r => r.id === recordId);
  
  if (!record) {
    alert('记录不存在');
    return;
  }
  
  // 将 yyyy/mm/dd 转换为 yyyy-mm-dd 用于 date input
  const dateValue = record.date.replace(/\\//g, '-');
  document.getElementById('recordDate').value = dateValue;
  document.getElementById('recordQuantity').value = record.quantity;
  document.getElementById('recordBuyPrice').value = record.buy_price;
  document.getElementById('recordSellPrice').value = record.sell_price || '';
  
  document.getElementById('modal').style.display = 'flex';
}

// 关闭弹窗
function closeModal() {
  document.getElementById('modal').style.display = 'none';
}

// 点击遮罩层关闭弹窗
document.getElementById('modal').addEventListener('click', function(e) {
  if (e.target === this) {
    closeModal();
  }
});

// 获取表单数据
function getFormData() {
  const dateInput = document.getElementById('recordDate').value;
  // 将 yyyy-mm-dd 转换为 yyyy/mm/dd
  const date = dateInput.replace(/-/g, '/');
  
  const quantity = parseFloat(document.getElementById('recordQuantity').value);
  const buyPrice = parseFloat(document.getElementById('recordBuyPrice').value);
  const sellPriceInput = document.getElementById('recordSellPrice').value;
  const sellPrice = sellPriceInput ? parseFloat(sellPriceInput) : null;
  
  return { date, quantity, buy_price: buyPrice, sell_price: sellPrice };
}

// 保存记录
async function saveRecord() {
  const recordId = document.getElementById('editRecordId').value;
  const data = getFormData();
  
  // 简单验证
  if (!data.date || isNaN(data.quantity) || isNaN(data.buy_price)) {
    alert('请填写完整信息');
    return;
  }
  
  try {
    let res;
    if (recordId) {
      // 编辑
      res = await fetch(`/api/records/${recordId}`, {
        method: 'PUT',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify(data)
      });
    } else {
      // 新增
      res = await fetch('/api/records', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify(data)
      });
    }
    
    if (res.ok) {
      closeModal();
      loadData();
    } else {
      const errData = await res.json();
      alert(errData.detail || '保存失败');
    }
  } catch (err) {
    alert('网络错误，请稍后重试');
  }
}

// 删除记录
async function deleteRecord(id) {
  if (!confirm('确定删除这条记录吗？')) return;
  
  try {
    const res = await fetch(`/api/records/${id}`, { method: 'DELETE' });
    if (res.ok) {
      loadData();
    } else {
      alert('删除失败');
    }
  } catch (err) {
    alert('网络错误，请稍后重试');
  }
}

// 触发导入
function triggerImport() {
  document.getElementById('importFile').click();
}

// 导入数据（覆盖模式，支持 xlsx/csv/json/jsonl）
async function importData(file) {
  if (!file) return;
  
  if (!confirm('导入将覆盖现有全部交易记录，确定继续？')) {
    document.getElementById('importFile').value = '';
    return;
  }
  
  const fd = new FormData();
  fd.append('file', file);
  
  try {
    const res = await fetch('/api/import', { method: 'POST', body: fd });
    const data = await res.json();
    
    if (res.ok && data.success) {
      const count = data.imported_count ?? data.count ?? 0;
      alert(`成功导入 ${count} 条记录（已覆盖原有数据）`);
      loadData();
    } else {
      const message = data.message || data.detail?.message || data.detail || '导入失败';
      const errors = data.errors || data.detail?.errors;
      if (errors && errors.length > 0) {
        alert(message + '\\n' + errors.slice(0, 5).join('\\n'));
      } else {
        alert(message);
      }
    }
  } catch (err) {
    alert('导入失败，请检查文件格式');
  }
  
  // 清空文件选择，允许重复选择同一文件
  document.getElementById('importFile').value = '';
}

// 导出数据（支持 xlsx/csv/json/jsonl）
function exportData() {
  const format = document.getElementById('exportFormat').value;
  window.location.href = `/api/export?format=${format}`;
}

// 跳转统计页
function goStatistics() {
  window.location.href = '/statistics';
}

// 退出登录
async function logout() {
  await fetch('/api/logout', { method: 'POST' });
  window.location.href = '/login';
}
</script>

<script>
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("/static/sw.js");
}
</script>
</body>
</html>
"""


@app.get("/statistics", response_class=HTMLResponse)
def statistics_page():
    """收益统计页面"""
    return """
<!DOCTYPE html>
<html>
<head>
<link rel="manifest" href="/static/manifest.json">
<meta name="theme-color" content="#d4af37">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>GoldTracker - 收益统计</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>

<style>
:root {
  --bg: #f5f0e1;
  --card: #ffffff;
  --primary: #d4af37;
  --primary-dark: #b8962e;
  --border: #e5e0d0;
  --text: #333;
  --text-light: #666;
  --error: #e74c3c;
  --success: #27ae60;
  --danger: #e74c3c;
}

* { box-sizing: border-box; margin: 0; padding: 0; }

body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  background: var(--bg);
  color: var(--text);
  min-height: 100vh;
  padding-bottom: 20px;
}

/* ===== Header ===== */
header {
  position: sticky;
  top: 0;
  background: var(--primary);
  color: #fff;
  padding: 12px 16px;
  display: flex;
  justify-content: space-between;
  align-items: center;
  box-shadow: 0 2px 8px rgba(0,0,0,0.1);
  z-index: 100;
}

.header-left button,
.header-right button {
  background: rgba(255,255,255,0.2);
  color: #fff;
  border: none;
  padding: 8px 12px;
  border-radius: 6px;
  font-size: 14px;
  cursor: pointer;
  transition: background 0.2s;
}

.header-left button:hover,
.header-right button:hover {
  background: rgba(255,255,255,0.3);
}

.header-title {
  font-size: 18px;
  font-weight: 600;
}

/* ===== Container ===== */
.container {
  max-width: 900px;
  margin: 0 auto;
  padding: 16px;
}

/* ===== Filter Bar ===== */
.filter-bar {
  background: var(--card);
  border-radius: 12px;
  padding: 16px;
  margin-bottom: 16px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.05);
  display: flex;
  flex-wrap: wrap;
  gap: 16px;
  align-items: center;
}

.filter-group {
  display: flex;
  align-items: center;
  gap: 8px;
}

.filter-group label {
  font-size: 14px;
  color: var(--text-light);
  white-space: nowrap;
}

.btn-group {
  display: flex;
  gap: 4px;
}

.btn-group button {
  background: var(--bg);
  color: var(--text);
  border: 1px solid var(--border);
  padding: 8px 12px;
  border-radius: 6px;
  font-size: 13px;
  cursor: pointer;
  transition: all 0.2s;
}

.btn-group button:hover {
  background: var(--border);
}

.btn-group button.active {
  background: var(--primary);
  color: #fff;
  border-color: var(--primary);
}

.filter-group select {
  padding: 8px 12px;
  border: 1px solid var(--border);
  border-radius: 6px;
  font-size: 14px;
  background: #fff;
  cursor: pointer;
  min-width: 80px;
}

/* ===== Stats Container ===== */
.stats-container {
  background: var(--card);
  border-radius: 12px;
  padding: 20px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.05);
  min-height: 400px;
}

/* ===== Grid View ===== */
.grid-view {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(140px, 1fr));
  gap: 12px;
}

.stat-card {
  background: var(--bg);
  border-radius: 10px;
  padding: 16px;
  text-align: center;
  transition: transform 0.2s, box-shadow 0.2s;
}

.stat-card:hover {
  transform: translateY(-2px);
  box-shadow: 0 4px 12px rgba(0,0,0,0.1);
}

.stat-card .label {
  font-size: 14px;
  color: var(--text-light);
  margin-bottom: 8px;
  display: block;
}

.stat-card .value {
  font-size: 20px;
  font-weight: 700;
}

.stat-card .value.positive {
  color: var(--success);
}

.stat-card .value.negative {
  color: var(--danger);
}

.stat-card .value.zero {
  color: var(--text-light);
}

/* ===== Chart View ===== */
.chart-view {
  height: 300px;
  position: relative;
}

.chart-view canvas {
  max-height: 100%;
}

/* ===== Empty State ===== */
.empty-tip {
  text-align: center;
  padding: 60px 20px;
  color: var(--text-light);
}

/* ===== Responsive ===== */
@media (max-width: 640px) {
  .filter-bar {
    flex-direction: column;
    align-items: flex-start;
  }
  
  .filter-group {
    width: 100%;
    flex-wrap: wrap;
  }
  
  .btn-group {
    flex-wrap: wrap;
  }
  
  .grid-view {
    grid-template-columns: repeat(3, 1fr);
  }
  
  .stat-card .value {
    font-size: 16px;
  }
}
</style>
</head>

<body>

<!-- 顶部导航 -->
<header>
  <div class="header-left">
    <button onclick="goBack()">← 返回</button>
  </div>
  <span class="header-title">收益统计</span>
  <div class="header-right">
    <button onclick="logout()">退出</button>
  </div>
</header>

<div class="container">
  <!-- 筛选控制栏 -->
  <div class="filter-bar">
    <div class="filter-group">
      <label>统计维度：</label>
      <div class="btn-group" id="dimensionBtns">
        <button class="active" onclick="setDimension('year')">年</button>
        <button onclick="setDimension('month')">月</button>
        <button onclick="setDimension('week')">周</button>
        <button onclick="setDimension('day')">日</button>
      </div>
    </div>
    
    <div class="filter-group">
      <label>显示格式：</label>
      <div class="btn-group" id="formatBtns">
        <button class="active" onclick="setFormat('grid')">网格</button>
        <button onclick="setFormat('bar')">柱状图</button>
        <button onclick="setFormat('line')">折线图</button>
      </div>
    </div>
    
    <div class="filter-group" id="yearSelector" style="display:none;">
      <label>年份：</label>
      <select id="yearSelect" onchange="selectYear(this.value)"></select>
    </div>
    
    <div class="filter-group" id="monthSelector" style="display:none;">
      <label>月份：</label>
      <select id="monthSelect" onchange="selectMonth(this.value)">
        <option value="1">1月</option>
        <option value="2">2月</option>
        <option value="3">3月</option>
        <option value="4">4月</option>
        <option value="5">5月</option>
        <option value="6">6月</option>
        <option value="7">7月</option>
        <option value="8">8月</option>
        <option value="9">9月</option>
        <option value="10">10月</option>
        <option value="11">11月</option>
        <option value="12">12月</option>
      </select>
    </div>
  </div>

  <!-- 统计展示区域 -->
  <div class="stats-container">
    <!-- 网格视图 -->
    <div id="gridView" class="grid-view"></div>
    
    <!-- 图表视图 -->
    <div id="chartView" class="chart-view" style="display:none;">
      <canvas id="statsChart"></canvas>
    </div>
  </div>
</div>

<script>
// 统计维度
const dimensions = ['year', 'month', 'week', 'day'];
let currentDimension = 'year';
let currentFormat = 'grid';  // grid | bar | line
let selectedYear = new Date().getFullYear();
let selectedMonth = new Date().getMonth() + 1;
let chartInstance = null;

// 页面加载
document.addEventListener('DOMContentLoaded', async () => {
  // 检查登录状态
  const authRes = await fetch('/api/check-auth');
  const authData = await authRes.json();
  
  if (!authData.authenticated) {
    window.location.href = '/login';
    return;
  }
  
  // 设置月份选择器默认值
  document.getElementById('monthSelect').value = selectedMonth;
  
  // 加载统计数据
  loadStatistics();
});

// 加载统计数据
async function loadStatistics() {
  let url = `/api/statistics?dimension=${currentDimension}`;
  
  if (currentDimension === 'month') {
    url += `&year=${selectedYear}`;
  } else if (currentDimension === 'week' || currentDimension === 'day') {
    url += `&year=${selectedYear}&month=${selectedMonth}`;
  }
  
  try {
    const res = await fetch(url);
    const data = await res.json();
    
    // 更新可用年份选择器
    updateYearSelector(data.available_years);
    
    // 根据显示格式渲染
    if (currentFormat === 'grid') {
      renderGrid(data);
    } else {
      renderChart(data);
    }
  } catch (err) {
    console.error('加载统计数据失败:', err);
  }
}

// 更新年份选择器
function updateYearSelector(availableYears) {
  const yearSelect = document.getElementById('yearSelect');
  yearSelect.innerHTML = '';
  
  // 如果没有可用年份，添加当前年份
  if (!availableYears || availableYears.length === 0) {
    availableYears = [new Date().getFullYear()];
  }
  
  availableYears.forEach(year => {
    const option = document.createElement('option');
    option.value = year;
    option.textContent = year + '年';
    yearSelect.appendChild(option);
  });
  
  // 确保selectedYear在可用年份中
  if (!availableYears.includes(selectedYear)) {
    selectedYear = availableYears[availableYears.length - 1] || new Date().getFullYear();
  }
  yearSelect.value = selectedYear;
}

// 设置统计维度
function setDimension(dimension) {
  currentDimension = dimension;
  
  // 更新按钮状态
  const btns = document.querySelectorAll('#dimensionBtns button');
  btns.forEach((btn, index) => {
    btn.classList.toggle('active', dimensions[index] === dimension);
  });
  
  // 显示/隐藏选择器
  const yearSelector = document.getElementById('yearSelector');
  const monthSelector = document.getElementById('monthSelector');
  
  if (dimension === 'year') {
    yearSelector.style.display = 'none';
    monthSelector.style.display = 'none';
  } else if (dimension === 'month') {
    yearSelector.style.display = 'flex';
    monthSelector.style.display = 'none';
  } else {
    yearSelector.style.display = 'flex';
    monthSelector.style.display = 'flex';
  }
  
  loadStatistics();
}

// 设置显示格式
function setFormat(format) {
  currentFormat = format;
  
  // 更新按钮状态
  const formats = ['grid', 'bar', 'line'];
  const btns = document.querySelectorAll('#formatBtns button');
  btns.forEach((btn, index) => {
    btn.classList.toggle('active', formats[index] === format);
  });
  
  // 显示/隐藏视图
  const gridView = document.getElementById('gridView');
  const chartView = document.getElementById('chartView');
  
  if (format === 'grid') {
    gridView.style.display = 'grid';
    chartView.style.display = 'none';
  } else {
    gridView.style.display = 'none';
    chartView.style.display = 'block';
  }
  
  loadStatistics();
}

// 选择年份
function selectYear(year) {
  selectedYear = parseInt(year);
  loadStatistics();
}

// 选择月份
function selectMonth(month) {
  selectedMonth = parseInt(month);
  loadStatistics();
}

// 渲染网格视图
function renderGrid(data) {
  const gridView = document.getElementById('gridView');
  
  if (!data.labels || data.labels.length === 0) {
    gridView.innerHTML = '<div class="empty-tip">暂无统计数据</div>';
    return;
  }
  
  gridView.innerHTML = data.labels.map((label, index) => {
    const value = data.data[index];
    let valueClass = 'zero';
    if (value > 0) valueClass = 'positive';
    else if (value < 0) valueClass = 'negative';
    
    // 格式化标签
    let displayLabel = label;
    if (currentDimension === 'month') {
      displayLabel = label + '月';
    } else if (currentDimension === 'day') {
      displayLabel = label + '日';
    } else if (currentDimension === 'year') {
      displayLabel = label + '年';
    }
    
    return `
      <div class="stat-card">
        <span class="label">${displayLabel}</span>
        <span class="value ${valueClass}">${value.toFixed(2)}</span>
      </div>
    `;
  }).join('');
}

// 渲染图表
function renderChart(data) {
  // 销毁旧图表
  if (chartInstance) {
    chartInstance.destroy();
    chartInstance = null;
  }
  
  const chartType = currentFormat === 'bar' ? 'bar' : 'line';
  
  if (!data.labels || data.labels.length === 0) {
    document.getElementById('chartView').innerHTML = '<div class="empty-tip">暂无统计数据</div><canvas id="statsChart" style="display:none;"></canvas>';
    return;
  }
  
  // 确保canvas存在
  let canvas = document.getElementById('statsChart');
  if (!canvas) {
    document.getElementById('chartView').innerHTML = '<canvas id="statsChart"></canvas>';
    canvas = document.getElementById('statsChart');
  }
  
  // 格式化标签
  const formattedLabels = data.labels.map(label => {
    if (currentDimension === 'month') return label + '月';
    if (currentDimension === 'day') return label + '日';
    if (currentDimension === 'year') return label + '年';
    return label;
  });
  
  // 根据数值正负设置颜色
  const backgroundColors = data.data.map(value => {
    if (value > 0) return 'rgba(39, 174, 96, 0.7)';
    if (value < 0) return 'rgba(231, 76, 60, 0.7)';
    return 'rgba(153, 153, 153, 0.7)';
  });
  
  const borderColors = data.data.map(value => {
    if (value > 0) return '#27ae60';
    if (value < 0) return '#e74c3c';
    return '#999999';
  });
  
  chartInstance = new Chart(canvas.getContext('2d'), {
    type: chartType,
    data: {
      labels: formattedLabels,
      datasets: [{
        label: '收益 (元)',
        data: data.data,
        backgroundColor: chartType === 'bar' ? backgroundColors : 'rgba(212, 175, 55, 0.2)',
        borderColor: chartType === 'bar' ? borderColors : '#d4af37',
        borderWidth: chartType === 'bar' ? 1 : 2,
        fill: chartType === 'line',
        tension: 0.3,
        pointBackgroundColor: chartType === 'line' ? borderColors : undefined,
        pointBorderColor: chartType === 'line' ? borderColors : undefined,
        pointRadius: chartType === 'line' ? 4 : undefined
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          display: false
        },
        tooltip: {
          callbacks: {
            label: function(context) {
              return '收益: ' + context.parsed.y.toFixed(2) + ' 元';
            }
          }
        }
      },
      scales: {
        y: {
          beginAtZero: true,
          grid: {
            color: 'rgba(0,0,0,0.05)'
          }
        },
        x: {
          grid: {
            display: false
          }
        }
      }
    }
  });
}

// 返回上一页
function goBack() {
  window.location.href = '/';
}

// 退出登录
async function logout() {
  await fetch('/api/logout', { method: 'POST' });
  window.location.href = '/login';
}
</script>

<script>
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("/static/sw.js");
}
</script>
</body>
</html>
"""


# ==================== API 端点 - 用户认证模块 ====================

@app.post("/api/login")
async def login(request: LoginRequest, response: Response):
    """登录/注册"""
    username = request.username.strip()
    password = request.password
    
    if not username or not password:
        return {"success": False, "message": "用户名和密码不能为空"}
    
    user_data = load_user_data(username)
    
    if user_data is None:
        # 用户不存在，创建新用户
        create_user(username, password)
        message = "注册成功"
    else:
        # 用户存在，验证密码
        if not verify_password(password, user_data["password_hash"]):
            return {"success": False, "message": "密码错误"}
        message = "登录成功"
    
    # 创建 token 并设置 Cookie
    token = create_token(username)
    response.set_cookie(
        key="token",
        value=token,
        httponly=True,
        max_age=TOKEN_EXPIRE_DAYS * 24 * 60 * 60,  # 7天
        samesite="lax"
    )
    
    return {"success": True, "message": message}


@app.post("/api/logout")
async def logout(response: Response):
    """退出登录"""
    response.delete_cookie(key="token")
    return {"success": True}


@app.get("/api/check-auth")
async def check_auth(request: Request):
    """检查登录状态"""
    token = request.cookies.get("token")
    if not token:
        return {"authenticated": False, "username": None}
    
    username = verify_token(token)
    if not username:
        return {"authenticated": False, "username": None}
    
    # 检查用户数据是否存在
    if not load_user_data(username):
        return {"authenticated": False, "username": None}
    
    return {"authenticated": True, "username": username}


# ==================== API 端点 - 交易记录 CRUD 模块 ====================

@app.get("/api/records")
async def get_records(
    username: str = Depends(get_current_user),
    year: Optional[int] = Query(None),
    month: Optional[int] = Query(None)
):
    """获取交易记录（按月分页）"""
    user_data = load_user_data(username)
    records = user_data.get("records", [])
    
    # 收集所有可用月份
    available_months = set()
    for record in records:
        date_parts = record["date"].split("/")
        if len(date_parts) >= 2:
            available_months.add(f"{date_parts[0]}/{date_parts[1]}")
    
    available_months = sorted(list(available_months), reverse=True)
    
    # 按月筛选
    if year is not None and month is not None:
        month_prefix = f"{year}/{month:02d}"
        filtered_records = [
            r for r in records 
            if r["date"].startswith(month_prefix)
        ]
    else:
        filtered_records = records
    
    # 按时间倒序排列（先按日期，同日期按创建时间倒序，最新的在最上面）
    sorted_records = sorted(
        filtered_records,
        key=lambda r: (r["date"], r.get("created_at", "")),
        reverse=True
    )
    
    return {
        "records": sorted_records,
        "available_months": available_months
    }


@app.post("/api/records")
async def create_record(
    record: RecordCreate,
    username: str = Depends(get_current_user)
):
    """新增交易记录"""
    user_data = load_user_data(username)
    
    now = datetime.now().isoformat()
    date = record.date if record.date else get_today_date()
    
    # 计算收益
    profit = calculate_profit(record.buy_price, record.sell_price, record.quantity)
    
    new_record = {
        "id": str(uuid.uuid4()),
        "date": date,
        "quantity": record.quantity,
        "buy_price": record.buy_price,
        "sell_price": record.sell_price,
        "profit": profit,
        "created_at": now,
        "updated_at": now
    }
    
    user_data["records"].append(new_record)
    save_user_data(username, user_data)
    
    return new_record


@app.put("/api/records/{record_id}")
async def update_record(
    record_id: str,
    record: RecordUpdate,
    username: str = Depends(get_current_user)
):
    """编辑交易记录"""
    user_data = load_user_data(username)
    
    # 查找记录
    target_record = None
    for r in user_data["records"]:
        if r["id"] == record_id:
            target_record = r
            break
    
    if not target_record:
        raise HTTPException(status_code=404, detail="记录不存在")
    
    # 更新字段
    if record.date is not None:
        target_record["date"] = record.date
    if record.quantity is not None:
        target_record["quantity"] = record.quantity
    if record.buy_price is not None:
        target_record["buy_price"] = record.buy_price
    if record.sell_price is not None or "sell_price" in record.model_dump(exclude_unset=False):
        target_record["sell_price"] = record.sell_price
    
    # 重新计算收益
    target_record["profit"] = calculate_profit(
        target_record["buy_price"],
        target_record["sell_price"],
        target_record["quantity"]
    )
    target_record["updated_at"] = datetime.now().isoformat()
    
    save_user_data(username, user_data)
    
    return target_record


@app.delete("/api/records/{record_id}")
async def delete_record(
    record_id: str,
    username: str = Depends(get_current_user)
):
    """删除交易记录"""
    user_data = load_user_data(username)
    
    # 查找并删除记录
    original_len = len(user_data["records"])
    user_data["records"] = [r for r in user_data["records"] if r["id"] != record_id]
    
    if len(user_data["records"]) == original_len:
        raise HTTPException(status_code=404, detail="记录不存在")
    
    save_user_data(username, user_data)
    
    return {"success": True}


# ==================== API 端点 - 统计汇总模块 ====================

@app.get("/api/summary")
async def get_summary(username: str = Depends(get_current_user)):
    """获取汇总数据"""
    user_data = load_user_data(username)
    records = user_data.get("records", [])
    
    # 未卖出交易 (sell_price 为 null)
    unsold_records = [r for r in records if r.get("sell_price") is None]
    # 已卖出交易
    sold_records = [r for r in records if r.get("sell_price") is not None]
    
    # 持仓数量 = 未卖出交易的数量之和
    holding_quantity = sum(r["quantity"] for r in unsold_records)
    
    # 平均价格 = 未卖出交易的加权平均买入价
    if holding_quantity > 0:
        total_cost = sum(r["buy_price"] * r["quantity"] for r in unsold_records)
        average_price = total_cost / holding_quantity
    else:
        average_price = 0.0
    
    # 总收益 = 所有已卖出交易的收益之和
    total_profit = sum(r.get("profit", 0) or 0 for r in sold_records)
    
    return {
        "holding_quantity": holding_quantity,
        "average_price": round(average_price, 2),
        "total_profit": round(total_profit, 2)
    }


@app.get("/api/statistics")
async def get_statistics(
    username: str = Depends(get_current_user),
    dimension: str = Query("month", regex="^(year|month|week|day)$"),
    year: Optional[int] = Query(None),
    month: Optional[int] = Query(None)
):
    """获取收益统计"""
    user_data = load_user_data(username)
    records = user_data.get("records", [])
    
    # 只统计已卖出的记录
    sold_records = [r for r in records if r.get("sell_price") is not None]
    
    # 收集所有可用年份
    available_years = set()
    for r in records:
        try:
            record_year = int(r["date"].split("/")[0])
            available_years.add(record_year)
        except (ValueError, IndexError):
            pass
    available_years = sorted(list(available_years))
    
    labels = []
    data = []
    
    if dimension == "year":
        # 按年统计
        year_profits = {}
        for r in sold_records:
            try:
                record_year = r["date"].split("/")[0]
                year_profits[record_year] = year_profits.get(record_year, 0) + (r.get("profit") or 0)
            except (ValueError, IndexError):
                pass
        
        for y in sorted(year_profits.keys()):
            labels.append(y)
            data.append(round(year_profits[y], 2))
    
    elif dimension == "month":
        # 按月统计（需要指定年份）
        if year is None:
            year = datetime.now().year
        
        month_profits = {f"{i:02d}": 0 for i in range(1, 13)}
        for r in sold_records:
            try:
                parts = r["date"].split("/")
                if int(parts[0]) == year:
                    month_profits[parts[1]] = month_profits.get(parts[1], 0) + (r.get("profit") or 0)
            except (ValueError, IndexError):
                pass
        
        for m in sorted(month_profits.keys()):
            labels.append(m)
            data.append(round(month_profits[m], 2))
    
    elif dimension == "week":
        # 按周统计（需要指定年份和月份）
        if year is None:
            year = datetime.now().year
        if month is None:
            month = datetime.now().month
        
        week_profits = {f"第{i}周": 0 for i in range(1, 6)}
        for r in sold_records:
            try:
                parts = r["date"].split("/")
                if int(parts[0]) == year and int(parts[1]) == month:
                    day = int(parts[2])
                    week_num = min((day - 1) // 7 + 1, 5)
                    week_key = f"第{week_num}周"
                    week_profits[week_key] = week_profits.get(week_key, 0) + (r.get("profit") or 0)
            except (ValueError, IndexError):
                pass
        
        for w in [f"第{i}周" for i in range(1, 6)]:
            labels.append(w)
            data.append(round(week_profits[w], 2))
    
    elif dimension == "day":
        # 按日统计（需要指定年份和月份）
        if year is None:
            year = datetime.now().year
        if month is None:
            month = datetime.now().month
        
        # 获取该月天数
        if month == 12:
            next_month = datetime(year + 1, 1, 1)
        else:
            next_month = datetime(year, month + 1, 1)
        days_in_month = (next_month - datetime(year, month, 1)).days
        
        day_profits = {f"{i:02d}": 0 for i in range(1, days_in_month + 1)}
        for r in sold_records:
            try:
                parts = r["date"].split("/")
                if int(parts[0]) == year and int(parts[1]) == month:
                    day_profits[parts[2]] = day_profits.get(parts[2], 0) + (r.get("profit") or 0)
            except (ValueError, IndexError):
                pass
        
        for d in sorted(day_profits.keys()):
            labels.append(d)
            data.append(round(day_profits[d], 2))
    
    return {
        "dimension": dimension,
        "labels": labels,
        "data": data,
        "available_years": available_years
    }


# ==================== API 端点 - 导入导出模块（支持 xlsx/csv/json/jsonl） ====================

def parse_record_from_row(row_idx: int, date_val, quantity_val, buy_price_val, sell_price_val):
    """从一行数据解析记录，返回 (record, error)"""
    # 验证必填字段
    if date_val is None or date_val == "":
        return None, f"第 {row_idx} 行: 交易时间不能为空"
    if quantity_val is None or quantity_val == "":
        return None, f"第 {row_idx} 行: 交易数量不能为空"
    if buy_price_val is None or buy_price_val == "":
        return None, f"第 {row_idx} 行: 买入价格不能为空"
    
    # 处理日期
    try:
        if isinstance(date_val, datetime):
            date_str = date_val.strftime("%Y/%m/%d")
        else:
            date_str = str(date_val).replace("-", "/")
    except Exception:
        return None, f"第 {row_idx} 行: 交易时间格式错误"
    
    # 处理数值
    try:
        quantity = float(quantity_val)
    except (ValueError, TypeError):
        return None, f"第 {row_idx} 行: 交易数量必须是数字"
    
    try:
        buy_price = float(buy_price_val)
    except (ValueError, TypeError):
        return None, f"第 {row_idx} 行: 买入价格必须是数字"
    
    # 处理可选的卖出价格
    sell_price = None
    if sell_price_val is not None and sell_price_val != "" and str(sell_price_val).strip() != "":
        try:
            sell_price = float(sell_price_val)
        except (ValueError, TypeError):
            return None, f"第 {row_idx} 行: 卖出价格必须是数字"
    
    # 计算收益
    profit = calculate_profit(buy_price, sell_price, quantity)
    
    now = datetime.now().isoformat()
    record = {
        "id": str(uuid.uuid4()),
        "date": date_str,
        "quantity": quantity,
        "buy_price": buy_price,
        "sell_price": sell_price,
        "profit": profit,
        "created_at": now,
        "updated_at": now
    }
    
    return record, None


def parse_json_item(row_idx: int, item: dict):
    """从 JSON 对象解析记录（兼容中英文字段名）"""
    date_val = item.get("交易时间")
    if date_val is None:
        date_val = item.get("date")
    quantity_val = item.get("交易数量")
    if quantity_val is None:
        quantity_val = item.get("quantity")
    buy_price_val = item.get("买入价格")
    if buy_price_val is None:
        buy_price_val = item.get("buy_price")
    sell_price_val = item.get("卖出价格")
    if sell_price_val is None:
        sell_price_val = item.get("sell_price")
    return parse_record_from_row(row_idx, date_val, quantity_val, buy_price_val, sell_price_val)


@app.post("/api/import")
async def import_records(
    file: UploadFile = File(...),
    username: str = Depends(get_current_user)
):
    """批量导入交易记录（覆盖模式，支持 xlsx/csv/json/jsonl 格式）"""
    filename = (file.filename or "").lower()
    content = await file.read()
    
    records_to_import = []
    errors = []
    
    try:
        if filename.endswith(".xlsx"):
            # Excel 格式
            wb = load_workbook(filename=BytesIO(content))
            ws = wb.active
            
            # 跳过表头
            for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                if all(cell is None for cell in row):
                    continue
                
                date_val, quantity_val, buy_price_val, sell_price_val, _ = (list(row) + [None] * 5)[:5]
                record, error = parse_record_from_row(row_idx, date_val, quantity_val, buy_price_val, sell_price_val)
                
                if error:
                    errors.append(error)
                else:
                    records_to_import.append(record)
        
        elif filename.endswith(".csv"):
            # CSV 格式
            text_content = content.decode("utf-8-sig")
            reader = csv.reader(StringIO(text_content))
            
            # 跳过表头
            next(reader, None)
            
            for row_idx, row in enumerate(reader, start=2):
                if not row or all(cell.strip() == "" for cell in row):
                    continue
                
                row_data = (row + [""] * 5)[:5]
                date_val, quantity_val, buy_price_val, sell_price_val, _ = row_data
                record, error = parse_record_from_row(row_idx, date_val, quantity_val, buy_price_val, sell_price_val)
                
                if error:
                    errors.append(error)
                else:
                    records_to_import.append(record)
        
        elif filename.endswith(".json"):
            # JSON 数组格式
            data = json.loads(content.decode("utf-8"))
            if not isinstance(data, list):
                return {"success": False, "message": "JSON 格式错误：应为数组格式"}
            
            for row_idx, item in enumerate(data, start=1):
                record, error = parse_json_item(row_idx, item)
                
                if error:
                    errors.append(error)
                else:
                    records_to_import.append(record)
        
        elif filename.endswith(".jsonl"):
            # JSONL 格式（每行一个 JSON 对象）
            lines = content.decode("utf-8").strip().split("\n")
            
            for row_idx, line in enumerate(lines, start=1):
                line = line.strip()
                if not line:
                    continue
                
                try:
                    item = json.loads(line)
                except json.JSONDecodeError:
                    errors.append(f"第 {row_idx} 行: JSON 解析错误")
                    continue
                
                record, error = parse_json_item(row_idx, item)
                
                if error:
                    errors.append(error)
                else:
                    records_to_import.append(record)
        
        else:
            return {"success": False, "message": "不支持的文件格式，请上传 xlsx/csv/json/jsonl 文件"}
        
    except Exception as e:
        return {"success": False, "message": f"文件解析错误: {str(e)}"}
    
    # 整体校验：有任何错误则拒绝全部
    if errors:
        return {"success": False, "message": "导入失败，数据校验错误:\n" + "\n".join(errors[:10])}
    
    if not records_to_import:
        return {"success": False, "message": "文件中没有有效数据"}
    
    # 覆盖模式：用导入数据替换全部交易记录
    user_data = load_user_data(username)
    user_data["records"] = records_to_import
    save_user_data(username, user_data)
    
    imported_count = len(records_to_import)
    return {
        "success": True,
        "imported_count": imported_count,
        "count": imported_count,
        "message": f"成功导入 {imported_count} 条记录"
    }


@app.get("/api/export")
async def export_records(
    username: str = Depends(get_current_user),
    format: str = Query("xlsx", regex="^(xlsx|csv|json|jsonl)$")
):
    """批量导出交易记录（支持 xlsx/csv/json/jsonl 格式）"""
    user_data = load_user_data(username)
    records = user_data.get("records", [])
    
    # 按时间倒序排列
    sorted_records = sorted(records, key=lambda r: r["date"], reverse=True)
    
    if format == "xlsx":
        # Excel 格式
        wb = Workbook()
        ws = wb.active
        ws.title = "交易记录"
        
        # 表头
        headers = ["交易时间", "交易数量", "买入价格", "卖出价格", "收益"]
        ws.append(headers)
        
        # 数据行
        for record in sorted_records:
            ws.append([
                record["date"],
                record["quantity"],
                record["buy_price"],
                record.get("sell_price") or "",
                record.get("profit") or ""
            ])
        
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        return StreamingResponse(
            output,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename=goldtracker_records.xlsx"}
        )
    
    elif format == "csv":
        # CSV 格式
        output = StringIO()
        writer = csv.writer(output)
        
        # 表头
        writer.writerow(["交易时间", "交易数量", "买入价格", "卖出价格", "收益"])
        
        # 数据行
        for record in sorted_records:
            writer.writerow([
                record["date"],
                record["quantity"],
                record["buy_price"],
                record.get("sell_price") or "",
                record.get("profit") or ""
            ])
        
        csv_content = output.getvalue()
        
        return StreamingResponse(
            BytesIO(csv_content.encode("utf-8-sig")),
            media_type="text/csv; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename=goldtracker_records.csv"}
        )
    
    elif format == "json":
        # JSON 数组格式
        export_data = []
        for record in sorted_records:
            export_data.append({
                "交易时间": record["date"],
                "交易数量": record["quantity"],
                "买入价格": record["buy_price"],
                "卖出价格": record.get("sell_price"),
                "收益": record.get("profit")
            })
        
        json_content = json.dumps(export_data, ensure_ascii=False, indent=2)
        
        return StreamingResponse(
            BytesIO(json_content.encode("utf-8")),
            media_type="application/json; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename=goldtracker_records.json"}
        )
    
    elif format == "jsonl":
        # JSONL 格式
        lines = []
        for record in sorted_records:
            item = {
                "交易时间": record["date"],
                "交易数量": record["quantity"],
                "买入价格": record["buy_price"],
                "卖出价格": record.get("sell_price"),
                "收益": record.get("profit")
            }
            lines.append(json.dumps(item, ensure_ascii=False))
        
        jsonl_content = "\n".join(lines)
        
        return StreamingResponse(
            BytesIO(jsonl_content.encode("utf-8")),
            media_type="application/x-ndjson; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename=goldtracker_records.jsonl"}
        )


# ==================== 主程序入口 ====================

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
