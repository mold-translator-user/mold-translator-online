"""
模具翻译系统 - 在线版启动入口
适配 Render / Railway / PythonAnywhere 等云平台
"""
import os
from pathlib import Path

BASE_DIR = Path(__file__).parent
os.chdir(BASE_DIR)

# 导入 Flask 应用（app.py 中已定义 app）
from app import app

if __name__ == "__main__":
    # 云平台通过环境变量 PORT 注入端口
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
