"""
模具行业专属翻译系统 - Flask 后端 API v3.2 纯净版
功能：文本翻译 + 文件翻译 + 术语库管理（无登录验证）
"""
import sys
import os
import json
import io
import csv
import socket
from pathlib import Path
from flask import (
    Flask, request, jsonify, send_file, send_from_directory, redirect
)
from flask_cors import CORS
import werkzeug

# ─── 启动配置 ─────────────────────────────────────────────────
DEFAULT_PORT = 5600
MAX_PORT_CHECK = 10  # 最多向后扫描10个端口找空闲端口

# ─── Flask 应用 ────────────────────────────────────────────────

BASE_DIR = Path(__file__).parent
app = Flask(__name__, static_folder=str(BASE_DIR / "static"))

CORS(app)  # 允许跨域访问

UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# ─── 静态文件路由 ─────────────────────────────────────────────

@app.route("/")
def index():
    """主页面"""
    return send_from_directory("static", "index.html")


@app.route("/<path:filename>")
def static_files(filename):
    """静态文件服务"""
    return send_from_directory("static", filename)


# ─── 系统状态 API ─────────────────────────────────────────────

@app.route("/api/status", methods=["GET"])
def get_status():
    """获取系统状态"""
    from translator_engine import load_terminology
    from file_translator import SUPPORTED_EXTENSIONS
    data = load_terminology()
    return jsonify({
        "success": True,
        "system": "模具行业专属翻译系统",
        "version": "3.2",
        "term_count": len(data["terms"]),
        "last_updated": data["metadata"]["updated"],
        "supported_formats": SUPPORTED_EXTENSIONS,
        "supported_formats_desc": "docx/doc/xlsx/xls/pptx/ppt/pdf/rtf"
    })


# ─── 术语库 API ────────────────────────────────────────────────

@app.route("/api/terms", methods=["GET"])
def get_terms():
    """获取所有术语"""
    from translator_engine import search_terms, get_all_terms, load_terminology
    category = request.args.get("category")
    keyword = request.args.get("keyword", "")

    if keyword:
        terms = search_terms(keyword)
    else:
        terms = get_all_terms()

    if category:
        terms = [t for t in terms if t.get("category") == category]

    data = load_terminology()
    return jsonify({
        "success": True,
        "total": len(terms),
        "terms": terms,
        "metadata": data["metadata"]
    })


@app.route("/api/terms", methods=["POST"])
def create_term():
    """添加新术语"""
    from translator_engine import add_term
    body = request.get_json()
    if not body or not body.get("zh") or not body.get("en"):
        return jsonify({"success": False, "message": "请提供中文(zh)和英文(en)"}), 400

    result = add_term(
        zh=body["zh"],
        en=body["en"],
        category=body.get("category", "自定义"),
        source=body.get("source", "用户添加")
    )
    return jsonify(result), 201 if result["success"] else 400


@app.route("/api/terms/<int:term_id>", methods=["PUT"])
def update_term_api(term_id):
    """更新术语"""
    from translator_engine import update_term
    body = request.get_json()
    result = update_term(
        term_id=term_id,
        zh=body.get("zh"),
        en=body.get("en"),
        category=body.get("category")
    )
    return jsonify(result)


@app.route("/api/terms/<int:term_id>", methods=["DELETE"])
def delete_term_api(term_id):
    """删除术语"""
    from translator_engine import delete_term
    result = delete_term(term_id)
    return jsonify(result)


@app.route("/api/terms/categories", methods=["GET"])
def get_categories():
    """获取所有分类"""
    from translator_engine import get_all_terms
    terms = get_all_terms()
    categories = sorted(set(t.get("category", "其他") for t in terms))
    return jsonify({"success": True, "categories": categories})


@app.route("/api/terms/reload", methods=["POST"])
def reload_terminology():
    """
    热重载术语库：清除内存缓存，强制从文件重新读取
    用于：更新 terminology.json 后，不需要重启服务即可生效
    """
    from translator_engine import invalidate_cache, load_terminology
    invalidate_cache()
    data = load_terminology()
    return jsonify({
        "success": True,
        "message": "术语库已重新加载",
        "term_count": len(data["terms"]),
        "last_updated": data["metadata"].get("updated", "")
    })


@app.route("/api/terms/import", methods=["POST"])
def import_terms():
    """批量导入术语（JSON格式）"""
    from translator_engine import add_term
    body = request.get_json()
    if not body or not isinstance(body, list):
        return jsonify({"success": False, "message": "请提供术语数组"}), 400

    success_count = 0
    errors = []
    for item in body:
        if item.get("zh") and item.get("en"):
            result = add_term(item["zh"], item["en"],
                              item.get("category", "导入"),
                              item.get("source", "批量导入"))
            if result["success"]:
                success_count += 1
            else:
                errors.append(result["message"])

    return jsonify({
        "success": True,
        "imported": success_count,
        "errors": errors,
        "message": f"成功导入 {success_count} 条术语"
    })


# ─── 文件解析核心函数 ────────────────────────────────────────

def _parse_excel_rows(file_stream, ext: str):
    """
    解析 xlsx / csv 文件，返回标准化行列表。
    自动识别中文/英文/分类列。
    """
    rows = []

    # 列名映射（不区分大小写）
    ZH_ALIASES = {"zh", "中文", "中文术语", "术语（中文）", "chinese", "中文名"}
    EN_ALIASES = {"en", "英文", "英文术语", "术语（英文）", "english", "英文名", "术语（EN）"}
    CAT_ALIASES = {
        "category", "分类", "类别", "type", "class",
        "分类（category）", "类别（category）"
    }

    def normalise(v):
        return v.strip() if isinstance(v, str) else ""

    if ext == "xlsx":
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_stream, data_only=True, read_only=True)
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
        except Exception as e:
            raise ValueError(f"无法读取 Excel 文件：{e}")

    elif ext == "csv":
        try:
            raw = file_stream if isinstance(file_stream, bytes) else file_stream.read()
            for enc in ("utf-8-sig", "utf-8", "gbk", "gb2312"):
                try:
                    raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            text = raw.decode("utf-8-sig", errors="replace")
            reader = csv.reader(io.StringIO(text))
            rows_iter = list(reader)
        except Exception as e:
            raise ValueError(f"无法读取 CSV 文件：{e}")
    else:
        raise ValueError(f"不支持的文件格式：.{ext}，仅支持 .xlsx 和 .csv")

    rows_iter = list(rows_iter)
    if not rows_iter:
        return [], {}

    header = [normalise(str(h)) for h in rows_iter[0]]

    # 找关键列索引
    zh_col = en_col = cat_col = -1
    for i, h in enumerate(header):
        if zh_col < 0 and h in ZH_ALIASES:
            zh_col = i
        if en_col < 0 and h in EN_ALIASES:
            en_col = i
        if cat_col < 0 and h in CAT_ALIASES:
            cat_col = i

    # 备用：模糊匹配
    for i, h in enumerate(header):
        if zh_col < 0 and ("中文" in h or "zh" in h.lower()):
            zh_col = i
        if en_col < 0 and ("英文" in h or "en" in h.lower()):
            en_col = i
        if cat_col < 0 and ("分类" in h or "category" in h.lower()):
            cat_col = i

    return rows_iter[1:], {
        "zh": zh_col,
        "en": en_col,
        "cat": cat_col,
        "header": header
    }


@app.route("/api/terms/parse-file", methods=["POST"])
def parse_terms_file():
    """解析上传的 xlsx / csv 文件，仅预览（不写入）"""
    import io
    import csv as _csv_mod

    if "file" not in request.files:
        return jsonify({"success": False, "message": "请上传文件"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"success": False, "message": "文件名不能为空"}), 400

    filename = file.filename.lower()
    if not (filename.endswith(".xlsx") or filename.endswith(".csv")):
        return jsonify({
            "success": False,
            "message": "仅支持 .xlsx 和 .csv 格式，请重新选择文件"
        }), 400

    ext = "xlsx" if filename.endswith(".xlsx") else "csv"

    try:
        raw_bytes = file.read()
        raw_io = io.BytesIO(raw_bytes)

        if ext == "xlsx":
            rows_iter, col_map = _parse_excel_rows(raw_io, "xlsx")
        else:
            rows_iter, col_map = _parse_excel_rows(raw_bytes, "csv")

        zh_col = col_map["zh"]
        en_col = col_map["en"]
        cat_col = col_map["cat"]

        if zh_col < 0 and en_col < 0:
            return jsonify({
                "success": False,
                "message": "未识别到中文术语列和英文术语列。"
                              "请确保表头包含以下任一列名：\n"
                              "中文列：zh / 中文 / 术语（中文）\n"
                              "英文列：en / 英文 / 术语（英文）"
            }), 400

        if zh_col < 0:
            return jsonify({
                "success": False,
                "message": "未识别到中文术语列，请确保表头包含：zh / 中文 / 术语（中文）"
            }), 400

        if en_col < 0:
            return jsonify({
                "success": False,
                "message": "未识别到英文术语列，请确保表头包含：en / 英文 / 术语（英文）"
            }), 400

        parsed = []
        errors = []
        for row_idx, row in enumerate(rows_iter, start=2):
            zh = (row[zh_col] or "").strip() if zh_col < len(row) else ""
            en = (row[en_col] or "").strip() if en_col < len(row) else ""
            cat = (row[cat_col] or "").strip() if cat_col >= 0 and cat_col < len(row) else "导入"

            if not zh and not en:
                continue
            if not zh:
                errors.append(f"第 {row_idx} 行：缺少中文术语")
                continue
            if not en:
                errors.append(f"第 {row_idx} 行：缺少英文术语")
                continue

            parsed.append({"zh": zh, "en": en, "category": cat})

        if not parsed:
            return jsonify({
                "success": False,
                "message": "文件中没有找到有效术语行（所有行均为空，或缺少中文/英文列）"
            }), 400

        return jsonify({
            "success": True,
            "preview": parsed[:50],
            "total": len(parsed),
            "errors": errors[:20],
            "has_more": len(parsed) > 50
        })

    except ValueError as e:
        return jsonify({"success": False, "message": str(e)}), 400
    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"解析文件时出错：{e}"
        }), 500


@app.route("/api/terms/import-file", methods=["POST"])
def import_terms_file():
    """将已解析的术语数据批量写入术语库"""
    from translator_engine import add_term
    body = request.get_json()
    if not body or not body.get("terms"):
        return jsonify({"success": False, "message": "请提供要导入的术语数据"}), 400

    terms = body["terms"]
    if not isinstance(terms, list):
        return jsonify({"success": False, "message": "terms 必须是数组"}), 400

    success_count = 0
    skipped = []

    for item in terms:
        zh = (item.get("zh") or "").strip()
        en = (item.get("en") or "").strip()
        cat = (item.get("category") or "导入").strip()

        if not zh or not en:
            skipped.append(f"缺少字段：{item}")
            continue

        result = add_term(zh, en, cat, "文件导入")
        if result["success"]:
            success_count += 1
        else:
            skipped.append(result.get("message", str(item)))

    return jsonify({
        "success": True,
        "imported": success_count,
        "skipped": skipped,
        "message": f"成功导入 {success_count} 条术语"
    })


# ─── 文本翻译 API ─────────────────────────────────────────────

@app.route("/api/translate/text", methods=["POST"])
def translate_text_api():
    """
    翻译文本
    规则：
      1. 术语库优先：命中术语库词汇时优先使用术语库
      2. 兜底通用翻译：未命中任何术语时，自动调用通用翻译引擎完整翻译
    """
    from translator_engine import apply_terminology, generic_translate
    body = request.get_json()
    if not body or not body.get("text"):
        return jsonify({"success": False, "message": "请提供文本内容"}), 400

    text = body["text"]
    target_lang = body.get("target", "en")
    direction = "zh2en" if target_lang == "en" else "en2zh"

    translated, used_terms = apply_terminology(text, direction)

    if used_terms:
        mode = "术语库优先翻译"
    else:
        mode = "通用翻译（术语库未命中）"

    if not translated or not translated.strip():
        src_lang = "zh" if direction == "zh2en" else "en"
        tgt_lang = "en" if direction == "zh2en" else "zh"
        translated = generic_translate(text, src_lang, tgt_lang) or text
        mode = "通用翻译（兜底）"

    return jsonify({
        "success": True,
        "original": text,
        "translated": translated,
        "used_terms": used_terms,
        "used_count": len(used_terms),
        "mode": mode
    })


# ─── 文件翻译 API ─────────────────────────────────────────────

@app.route("/api/translate/file", methods=["POST"])
def translate_file_api():
    """上传并翻译文件"""
    from file_translator import translate_file, detect_file_type, SUPPORTED_FORMATS_DESC

    if "file" not in request.files:
        return jsonify({"success": False, "message": "请上传文件"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"success": False, "message": "文件名不能为空"}), 400

    target_lang = request.form.get("target", "en")
    filename = werkzeug.utils.secure_filename(file.filename)
    safe_name = filename if filename else "upload_file"
    upload_path = UPLOAD_DIR / safe_name
    file.save(str(upload_path))

    # 预先检测文件类型
    file_info = detect_file_type(str(upload_path))

    if not file_info['success']:
        return jsonify({
            "success": False,
            "message": f"不支持的文件格式。{file_info['message']}\n支持格式：{SUPPORTED_FORMATS_DESC}"
        }), 400

    result = translate_file(str(upload_path), target_lang, str(OUTPUT_DIR))

    if result["success"]:
        output_file = Path(result["output"])
        return jsonify({
            "success": True,
            "message": "翻译完成",
            "detected_format": file_info['ext'],
            "format_note": file_info['message'],
            "download_name": output_file.name,
            "download_url": f"/api/download/{output_file.name}"
        })
    else:
        return jsonify(result), 500


@app.route("/api/download/<filename>")
def download_file(filename):
    """下载翻译后的文件"""
    safe_name = werkzeug.utils.secure_filename(filename)
    file_path = OUTPUT_DIR / safe_name
    if not file_path.exists():
        return jsonify({"success": False, "message": "文件不存在"}), 404
    return send_file(str(file_path), as_attachment=True, download_name=filename)


# ─── 端口检测 + 启动 ───────────────────────────────────────────

def is_port_available(port: int) -> bool:
    """检测端口是否可用"""
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.settimeout(1)
    try:
        sock.bind(("0.0.0.0", port))
        sock.close()
        return True
    except (OSError, socket.error):
        return False


def find_available_port(start: int) -> int:
    """从 start 开始找第一个可用端口"""
    for port in range(start, start + MAX_PORT_CHECK + 1):
        if is_port_available(port):
            return port
    return -1


if __name__ == "__main__":
    print("=" * 52)
    print("  模具行业专属翻译系统  v3.2  [纯净版]")
    print("=" * 52)

    target_port = DEFAULT_PORT
    if not is_port_available(target_port):
        print(f"  ⚠️  端口 {target_port} 已被占用，正在搜索可用端口...")
        found = find_available_port(target_port)
        if found == -1:
            print(f"  ❌ 错误：从 {target_port} 起的 {MAX_PORT_CHECK} 个端口均被占用")
            sys.exit(1)
        target_port = found
        print(f"  ✅ 找到可用端口：{target_port}")
    else:
        print(f"  ✅ 端口 {target_port} 可用")

    print()
    print(f"  🌐 访问地址：http://localhost:{target_port}")
    print(f"  ✅  直接使用，无需登录")
    print("=" * 52)

    app.run(host="0.0.0.0", port=target_port, debug=False)
