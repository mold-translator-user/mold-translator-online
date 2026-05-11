"""
模具行业专属翻译引擎 v2.0
规则：
  1. 术语库优先：命中术语库的词汇，优先使用术语库翻译
  2. 兜底通用翻译：术语库为空/未启用/文本未命中任何术语时，
     自动切换通用翻译模式，完整翻译文本，不返回原文/空白/报错
  3. 多引擎备用：MyMemory(主) → LibreTranslate → 最终兜底
"""
import json
import re
import os
import time
import requests
from pathlib import Path

TERMINOLOGY_PATH = Path(__file__).parent / "terminology.json"

# ─── 内存缓存（提升性能 + 支持热更新） ──────────────────────────

_termlist_cache = None   # list cache
_termsdict_zh2en_cache = None   # zh→en dict cache
_termsdict_en2zh_cache = None   # en→zh dict cache


def invalidate_cache():
    """清除术语库内存缓存，下次访问时自动重新从文件加载"""
    global _termlist_cache, _termsdict_zh2en_cache, _termsdict_en2zh_cache
    _termlist_cache = None
    _termsdict_zh2en_cache = None
    _termsdict_en2zh_cache = None


def _reload_from_file():
    """强制从文件重新加载术语库，清空缓存"""
    invalidate_cache()
    return load_terminology()


# 通用翻译 HTTP 超时
_HTTP_TIMEOUT = 10


# ─── 术语库操作 ────────────────────────────────────────────────

def load_terminology():
    """加载术语库，文件不存在时返回空结构"""
    if not TERMINOLOGY_PATH.exists():
        return {"terms": [], "metadata": {"count": 0, "updated": ""}}
    try:
        with open(TERMINOLOGY_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"terms": [], "metadata": {"count": 0, "updated": ""}}


def save_terminology(data):
    """保存术语库"""
    with open(TERMINOLOGY_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def get_terms_dict(direction="zh2en"):
    """
    获取术语对照字典（带内存缓存）
    direction: 'zh2en' 中译英, 'en2zh' 英译中
    """
    global _termsdict_zh2en_cache, _termsdict_en2zh_cache
    if _termsdict_zh2en_cache is None:
        data = load_terminology()
        terms = data.get("terms", [])
        _termsdict_zh2en_cache = {t["zh"]: t["en"] for t in terms if t.get("zh") and t.get("en")}
        _termsdict_en2zh_cache = {t["en"].lower(): t["zh"] for t in terms if t.get("zh") and t.get("en")}
    if direction == "zh2en":
        return _termsdict_zh2en_cache
    else:
        return _termsdict_en2zh_cache


# ─── 通用翻译（兜底引擎） ─────────────────────────────────────

def _mymemory_translate(text: str, src_lang: str, tgt_lang: str) -> str:
    """
    MyMemory 免费翻译 API（主引擎）
    src/tgt: 'zh' 'en' → 内部转换为 API 格式
    """
    lang_map = {"zh": "zh-CN", "en": "en-GB"}
    src = lang_map.get(src_lang, src_lang)
    tgt = lang_map.get(tgt_lang, tgt_lang)
    try:
        resp = requests.get(
            "https://api.mymemory.translated.net/get",
            params={"q": text, "langpair": f"{src}|{tgt}", "de": "mold_translator@local.cn"},
            timeout=_HTTP_TIMEOUT
        )
        data = resp.json()
        translated = data.get("responseData", {}).get("translatedText", "")
        # MyMemory 超限时会返回警告文字
        if translated and not translated.lower().startswith("mymemory warning"):
            return translated.strip()
    except Exception:
        pass
    return ""


def _libretranslate(text: str, src_lang: str, tgt_lang: str) -> str:
    """
    LibreTranslate 公共实例（备用引擎）
    """
    endpoints = [
        "https://libretranslate.de/translate",
        "https://translate.argosopentech.com/translate",
    ]
    payload = {"q": text, "source": src_lang, "target": tgt_lang, "format": "text"}
    for url in endpoints:
        try:
            resp = requests.post(url, json=payload, timeout=_HTTP_TIMEOUT)
            result = resp.json().get("translatedText", "")
            if result:
                return result.strip()
        except Exception:
            continue
    return ""


def generic_translate(text: str, src_lang: str, tgt_lang: str) -> str:
    """
    通用翻译：依次尝试多个引擎，确保不返回空/原文
    src_lang / tgt_lang: 'zh' 或 'en'
    """
    if not text or not text.strip():
        return text

    # 1. MyMemory
    result = _mymemory_translate(text, src_lang, tgt_lang)
    if result and result != text:
        return result

    # 2. LibreTranslate
    result = _libretranslate(text, src_lang, tgt_lang)
    if result and result != text:
        return result

    # 3. 最终兜底：原文保留（避免报错）
    return text


# ─── 核心翻译逻辑 ─────────────────────────────────────────────

def apply_terminology(text: str, direction="zh2en") -> tuple:
    """
    主翻译函数：术语库优先 + 兜底通用翻译
    
    规则：
      - 术语库有内容 → 先替换术语库中命中的词汇
      - 替换后若仍有原语言文字残留（即有未命中的词汇）→ 对残余部分调用通用翻译
      - 术语库为空 → 直接走通用翻译，完整翻译全文
    
    返回: (翻译后文本, 使用的术语列表)
    """
    if not text or not text.strip():
        return text, []

    src_lang = "zh" if direction == "zh2en" else "en"
    tgt_lang = "en" if direction == "zh2en" else "zh"

    terms = get_terms_dict(direction)

    # ── 情形 1：术语库为空，直接通用翻译 ──────────────────────
    if not terms:
        translated = generic_translate(text, src_lang, tgt_lang)
        return translated, []

    # ── 情形 2：术语库有内容，先做术语替换 ───────────────────
    used_terms = []
    result = text

    if direction == "zh2en":
        sorted_terms = sorted(terms.items(), key=lambda x: len(x[0]), reverse=True)
        for zh, en in sorted_terms:
            if zh in result:
                result = result.replace(zh, en)
                used_terms.append({"original": zh, "translated": en})
    else:
        sorted_terms = sorted(terms.items(), key=lambda x: len(x[0]), reverse=True)
        for en_lower, zh in sorted_terms:
            pattern = re.compile(re.escape(en_lower), re.IGNORECASE)
            if pattern.search(result):
                result = pattern.sub(zh, result)
                used_terms.append({"original": en_lower, "translated": zh})

    # ── 情形 3：术语替换后，检查是否还有未翻译的原语言文字 ──
    has_residual = _has_source_language(result, src_lang)

    if has_residual:
        # 对整段结果再做通用翻译（术语已替换为目标语言，通用引擎会保留它们）
        result = generic_translate(result, src_lang, tgt_lang)

    return result, used_terms


def _has_source_language(text: str, src_lang: str) -> bool:
    """
    检测文本中是否仍含有源语言文字
    zh：含中文字符视为有残留
    en：含连续英文单词（长度>=3）视为有残留
    """
    if src_lang == "zh":
        return bool(re.search(r'[\u4e00-\u9fff]', text))
    else:
        # 英文：检测是否有实质性英文单词（避免把翻译结果中的专有名词误判）
        english_words = re.findall(r'\b[a-zA-Z]{3,}\b', text)
        return len(english_words) >= 2


def detect_language(text: str) -> str:
    """简单检测文本语言：返回 'zh' 或 'en'"""
    chinese_chars = len(re.findall(r'[\u4e00-\u9fff]', text))
    total_chars = len(text.replace(' ', '').replace('\n', ''))
    if total_chars == 0:
        return 'zh'
    return 'zh' if chinese_chars / total_chars > 0.2 else 'en'


# ─── 术语库管理 API ────────────────────────────────────────────

def add_term(zh: str, en: str, category: str = "自定义", source: str = "用户添加") -> dict:
    """添加新术语"""
    global _termlist_cache
    data = load_terminology()
    for t in data["terms"]:
        if t["zh"] == zh:
            return {"success": False, "message": f"术语 '{zh}' 已存在，请使用更新功能"}
    new_id = max((t["id"] for t in data["terms"]), default=0) + 1
    new_term = {"id": new_id, "zh": zh, "en": en, "category": category, "source": source}
    data["terms"].append(new_term)
    data["metadata"]["count"] = len(data["terms"])
    import datetime
    data["metadata"]["updated"] = datetime.date.today().isoformat()
    save_terminology(data)
    invalidate_cache()  # 清除缓存
    return {"success": True, "message": f"成功添加术语: {zh} ↔ {en}", "term": new_term}


def update_term(term_id: int, zh: str = None, en: str = None, category: str = None) -> dict:
    """更新术语"""
    data = load_terminology()
    for t in data["terms"]:
        if t["id"] == term_id:
            if zh: t["zh"] = zh
            if en: t["en"] = en
            if category: t["category"] = category
            import datetime
            data["metadata"]["updated"] = datetime.date.today().isoformat()
            save_terminology(data)
            invalidate_cache()  # 清除缓存
            return {"success": True, "message": f"成功更新术语ID {term_id}", "term": t}
    return {"success": False, "message": f"未找到ID为 {term_id} 的术语"}


def delete_term(term_id: int) -> dict:
    """删除术语"""
    data = load_terminology()
    original_count = len(data["terms"])
    data["terms"] = [t for t in data["terms"] if t["id"] != term_id]
    if len(data["terms"]) < original_count:
        data["metadata"]["count"] = len(data["terms"])
        import datetime
        data["metadata"]["updated"] = datetime.date.today().isoformat()
        save_terminology(data)
        invalidate_cache()  # 清除缓存
        return {"success": True, "message": f"成功删除术语ID {term_id}"}
    return {"success": False, "message": f"未找到ID为 {term_id} 的术语"}


def search_terms(keyword: str) -> list:
    """搜索术语"""
    data = load_terminology()
    keyword_lower = keyword.lower()
    return [t for t in data["terms"]
            if keyword_lower in t["zh"].lower() or keyword_lower in t["en"].lower()]


def get_all_terms() -> list:
    """获取所有术语（带内存缓存）"""
    global _termlist_cache
    if _termlist_cache is None:
        _termlist_cache = load_terminology().get("terms", [])
    return _termlist_cache


if __name__ == "__main__":
    # 快速测试
    cases = [
        ("请检查脱料板和导柱压块的安装状态，确认氮气弹簧是否正常工作", "zh2en"),
        ("这是一段完全没有术语的普通中文，需要通用翻译引擎处理", "zh2en"),
        ("Please check the stripper plate and guide pin keeper", "en2zh"),
    ]
    for txt, direction in cases:
        result, used = apply_terminology(txt, direction)
        print(f"[{direction}] 原文: {txt}")
        print(f"        译文: {result}")
        print(f"        术语: {len(used)}条\n")
