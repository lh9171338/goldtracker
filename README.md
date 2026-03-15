# 💰 GoldTracker（黄金记账本）

一个基于 **FastAPI** 的黄金交易记录管理 Web 应用，支持 **交易记录管理、收益统计、数据可视化**，可部署在 Render 上在线使用。

---

## ✨ 功能特性

- 📝 **交易记录管理**
  - 添加、编辑、删除黄金交易记录
  - 记录买入/卖出时间、价格、重量等信息
- 📊 **收益统计**
  - 自动计算持仓成本和当前市值
  - 统计总收益和收益率
- 📈 **数据可视化**
  - 收益趋势图表展示
  - 交易历史统计分析
- 👥 **多用户支持**
  - 用户注册登录
  - 数据隔离存储
- 📱 **PWA 支持**
  - 可添加到手机桌面
  - 离线访问支持
- 📤 **数据导出**
  - 支持导出 Excel 格式

---

## 🧱 技术栈

### 后端
- **FastAPI** - 高性能 Python Web 框架
- **uvicorn** - ASGI 服务器
- **PyJWT** - JWT 用户认证
- **openpyxl** - Excel 文件处理

### 前端
- 原生 HTML / CSS / JavaScript
- Chart.js（图表可视化）
- 移动端优先布局（Mobile-first）

### 部署
- **Render** - Web Service 部署

---

## 📂 项目结构

```text
goldtracker/
├── main.py              # FastAPI 后端入口
├── static/
│   ├── manifest.json    # PWA 配置
│   ├── sw.js            # Service Worker
│   ├── icon-192.png     # PWA 图标
│   └── icon-512.png     # PWA 图标
├── data/
│   └── users/           # 用户数据存储目录
├── requirements.txt     # Python 依赖
└── README.md            # 项目说明
```

---

## 🚀 本地运行

### 1️⃣ 克隆项目

```bash
git clone https://github.com/lh9171338/goldtracker.git
cd goldtracker
```

### 2️⃣ 安装依赖

```bash
pip install -r requirements.txt
```

### 3️⃣ 启动服务

```bash
uvicorn main:app --reload --host 0.0.0.0 --port 8000
```

### 4️⃣ 访问应用

打开浏览器访问：http://localhost:8000

---

## ☁️ Render 部署说明

### 1️⃣ 准备工作

- 确保项目已推送到 GitHub/GitLab
- 注册 Render 账号：https://render.com

### 2️⃣ 创建 Web Service

1. 登录 Render Dashboard
2. 点击 "New" → "Web Service"
3. 连接你的 Git 仓库

### 3️⃣ 配置部署

- **Name**: goldtracker（或自定义名称）
- **Region**: 选择离你最近的区域
- **Branch**: main
- **Runtime**: Python 3
- **Build Command**: `pip install -r requirements.txt`
- **Start Command**: `uvicorn main:app --host 0.0.0.0 --port $PORT`

### 4️⃣ 部署完成

点击 "Create Web Service"，等待部署完成后即可通过分配的 URL 访问应用。

---

## 📝 许可证

MIT License