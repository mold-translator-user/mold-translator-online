# 模具行业专属翻译系统 - 在线版

> 无需下载，无需安装，打开网址即可使用
> 无需登录，直接访问

## 🌐 访问地址

部署后访问：`https://mold-translator.onrender.com`

---

## 📦 部署步骤（Render 免费版）

### 第一步：创建 GitHub 仓库

1. 打开 [github.com](https://github.com)，登录账号（没有则免费注册）
2. 点击右上角 **+ → New repository**
3. 仓库名填写：`mold-translator-online`
4. 选择 **Private**（私有）或 **Public**（公开）均可
5. 点击 **Create repository**

### 第二步：上传代码

在新建的仓库页面：

1. 点击 **uploading an existing file**
2. 将本文件夹中以下 **6 个文件** 全部拖入上传区：

```
app.py
wsgi.py
translator_engine.py
file_translator.py
terminology.json
static/index.html
requirements.txt
render.yaml
.gitignore
```

3. 点击 **Commit changes**

### 第三步：连接 Render 部署

1. 打开 [render.com](https://render.com)，用 GitHub 账号登录
2. 点击 **New → Web Service**
3. 点击 **Connect GitHub**，授权访问仓库
4. 选择仓库 `mold-translator-online`
5. 填写配置：

| 配置项 | 值 |
|--------|-----|
| Name | `mold-translator` |
| Region | Singapore（亚太） |
| Branch | `main` |
| Root Directory | （留空） |
| Runtime | `Python 3` |
| Build Command | `pip install -r requirements.txt` |
| Start Command | `python wsgi.py` |
| Plan | `Free` |

6. 点击 **Create Web Service**
7. 等待构建（约 2-3 分钟）→ 自动获得网址

### 第四步：获取网址

部署成功后，Render 会显示：
```
Your service is live at: https://mold-translator-xxxx.onrender.com
```

这就是你的在线网址！直接分享给同事即可。

---

## 🔄 更新术语库的方法

### 方法一：GitHub 更新（推荐，正式更新）

1. 修改本地 `terminology.json`
2. 在 GitHub 仓库页面直接编辑文件，或上传新文件覆盖
3. Render 会**自动检测到变更，自动重新部署**（约 2-3 分钟生效）

> ⚠️ Render 免费版在闲置 15 分钟后会休眠，冷启动约需 30 秒，之后恢复正常。

### 方法二：API 热重载（临时生效）

部署后访问以下网址即可触发热重载（无需重启）：

```
https://你的网址/api/terms/reload
```

> 返回 `{"success": true, "term_count": xxx}` 即表示重载成功

---

## 📋 分享方式

只需告诉同事：

> 打开以下网址即可使用：
> **https://mold-translator-xxxx.onrender.com**

无需注册账号、无需下载任何东西。

---

## ⚙️ 技术说明

- **平台**：Render（美国云服务，亚太区域节点）
- **框架**：Flask + Waitress
- **免费额度**：每月 750 小时（约够 1 个服务全月运行）
- **冷启动**：闲置 15 分钟后首次访问约需 30 秒，之后正常
- **文件翻译**：支持 docx/xlsx/pptx/pdf 等格式

---

## 🛠️ 本地开发

```bash
pip install -r requirements.txt
python wsgi.py
# 访问 http://localhost:5000
```
