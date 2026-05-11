"""
文件翻译处理模块 v3.1
支持: PDF, Word(.docx/.doc), Excel(.xlsx/.xls), PPT(.pptx/.ppt)

新增功能：
  1. 放宽文件格式限制 - 支持 .ppt(旧版), .doc(旧版) 等
  2. 实际类型检测 - 通过文件魔数(Magic Bytes)判断真实格式
  3. 增强兼容性 - 支持WPS生成的文件、尝试读取加密文件
  4. 清晰错误提示 - 损坏/不兼容文件给出友好提示
  5. PPT字体智能调整 - 根据文本框宽度自动缩小字号（v3.1）

规则：
  1. 术语库优先 - 命中的词汇使用术语库翻译
  2. 兜底通用翻译 - 未命中术语的文本段落自动调用通用翻译
  3. 格式完全保持 - 仅替换文字，排版/图片/样式不变
  4. 字体自动调整 - 译文过长时按文本框宽度缩小字号，最小不低于原字号50%
"""
import os
import io
import struct
from pathlib import Path
from translator_engine import apply_terminology, detect_language, generic_translate


# ─── 文件类型检测（魔数/Magic Bytes）───────────────────────────────

# 文件魔数对照表 (文件头字节 -> 真实格式)
FILE_SIGNATURES = {
    # Office文档 (ZIP-based)
    b'PK\x03\x04': {
        'name': 'office_zip',
        'desc': 'Office文档（docx/xlsx/pptx）或WPS文档',
        'subtypes': {
            'word/document.xml': '.docx',
            'xl/workbook.xml': '.xlsx',
            'ppt/presentation.xml': '.pptx',
        }
    },
    # 旧版 Office 文档 (Binary)
    b'\xd0\xcf\x11\xe0': {
        'name': 'office_binary',
        'desc': '旧版Office文档（doc/xls/ppt）',
        'subtypes': {
            'Microsoft Word': '.doc',
            'Microsoft Excel': '.xls',
            'Microsoft PowerPoint': '.ppt',
        }
    },
    # PDF
    b'%PDF': {
        'name': 'pdf',
        'desc': 'PDF文档',
    },
    # RTF
    b'{\\rtf': {
        'name': 'rtf',
        'desc': 'RTF富文本格式',
    },
}


def detect_file_type(file_path: str) -> dict:
    """
    通过文件魔数和内容分析检测真实文件类型
    返回: {'format': str, 'ext': str, 'message': str, 'success': bool}
    """
    path = Path(file_path)

    if not path.exists():
        return {
            'success': False,
            'format': 'unknown',
            'ext': path.suffix.lower(),
            'message': '文件不存在'
        }

    try:
        # 先读取文件内容
        with open(file_path, 'rb') as f:
            file_bytes = f.read()

        header = file_bytes[:512]

        if len(header) == 0:
            return {
                'success': False,
                'format': 'unknown',
                'ext': path.suffix.lower(),
                'message': '文件为空'
            }

        # 1. 检测ZIP-based Office文档 (docx/xlsx/pptx)
        if header[:4] == b'PK\x03\x04':
            # 读取ZIP内部文件列表来确定具体类型
            import zipfile
            try:
                with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                    names = zf.namelist()
                    # 检查具体子类型
                    for name in names:
                        for key, ext in FILE_SIGNATURES[b'PK\x03\x04']['subtypes'].items():
                            if key in name:
                                return {
                                    'success': True,
                                    'format': 'office_zip',
                                    'ext': ext,
                                    'message': f'检测为{ext.upper()[1:]}格式（Office Open XML）'
                                }
                    # WPS文档也使用ZIP格式，检查WPS特定标记
                    for name in names:
                        if 'wps' in name.lower() or 'et' in name.lower():
                            if 'document' in name or 'word' in name:
                                return {
                                    'success': True,
                                    'format': 'office_zip',
                                    'ext': '.docx',
                                    'message': '检测为WPS文档（兼容docx格式）'
                                }
                            if 'sheet' in name or 'excel' in name:
                                return {
                                    'success': True,
                                    'format': 'office_zip',
                                    'ext': '.xlsx',
                                    'message': '检测为WPS表格（兼容xlsx格式）'
                                }
                            if 'presentation' in name or 'powerpnt' in name:
                                return {
                                    'success': True,
                                    'format': 'office_zip',
                                    'ext': '.pptx',
                                    'message': '检测为WPS演示（兼容pptx格式）'
                                }
                    # 无法确定具体类型，默认当作docx处理
                    return {
                        'success': True,
                        'format': 'office_zip',
                        'ext': '.docx',
                        'message': '检测为Office文档格式（ZIP-based）'
                    }
            except zipfile.BadZipFile:
                # ZIP格式但损坏
                return {
                    'success': False,
                    'format': 'corrupted_zip',
                    'ext': path.suffix.lower(),
                    'message': '文件格式不兼容：ZIP结构损坏，请检查文件是否完整'
                }

        # 2. 检测旧版Office文档 (doc/xls/ppt)
        if header[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
            # 检查文件中的类型标记
            try:
                header_str = header.decode('latin-1', errors='ignore')
                if 'Microsoft Word' in header_str:
                    return {
                        'success': True,
                        'format': 'office_binary',
                        'ext': '.doc',
                        'message': '检测为旧版Word文档（.doc格式）'
                    }
                elif 'Microsoft Excel' in header_str:
                    return {
                        'success': True,
                        'format': 'office_binary',
                        'ext': '.xls',
                        'message': '检测为旧版Excel文档（.xls格式）'
                    }
                elif 'Microsoft PowerPoint' in header_str:
                    return {
                        'success': True,
                        'format': 'office_binary',
                        'ext': '.ppt',
                        'message': '检测为旧版PowerPoint文档（.ppt格式）'
                    }
                else:
                    return {
                        'success': True,
                        'format': 'office_binary',
                        'ext': path.suffix.lower() or '.doc',
                        'message': '检测为旧版Office文档'
                    }
            except:
                return {
                    'success': True,
                    'format': 'office_binary',
                    'ext': path.suffix.lower() or '.doc',
                    'message': '检测为旧版Office文档'
                }

        # 3. 检测PDF
        if header[:4] == b'%PDF':
            return {
                'success': True,
                'format': 'pdf',
                'ext': '.pdf',
                'message': '检测为PDF文档'
            }

        # 4. 检测RTF
        if header[:6] == b'{\\rtf1' or header[:5] == b'{\\rtf':
            return {
                'success': True,
                'format': 'rtf',
                'ext': '.rtf',
                'message': '检测为RTF富文本格式'
            }

        # 5. 纯文本文件
        try:
            header.decode('utf-8')
            return {
                'success': True,
                'format': 'text',
                'ext': '.txt',
                'message': '检测为文本文件'
            }
        except UnicodeDecodeError:
            pass

        # 6. 无法识别
        return {
            'success': False,
            'format': 'unknown',
            'ext': path.suffix.lower(),
            'message': f'无法识别的文件格式。后缀为{path.suffix}，文件头为 {header[:16].hex()}'
        }

    except Exception as e:
        return {
            'success': False,
            'format': 'error',
            'ext': path.suffix.lower(),
            'message': f'读取文件时出错：{str(e)}'
        }


def check_file_readable(file_path: str) -> dict:
    """
    检查文件是否可读（尝试打开检测加密或损坏）
    """
    try:
        with open(file_path, 'rb') as f:
            f.read(1024)
        return {'success': True, 'message': '文件可正常读取'}
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            return {
                'success': False,
                'message': '文件已加密，请先取消密码保护后再试',
                'encrypted': True
            }
        else:
            return {
                'success': False,
                'message': f'文件无法读取：{str(e)}',
                'encrypted': False
            }


# ─── 翻译辅助函数 ─────────────────────────────────────────────────

def _translate_segment(text: str, target_lang: str) -> str:
    """
    翻译单个文本片段（术语优先 + 兜底通用翻译）
    - 空文本直接返回
    - 调用 apply_terminology，内部已包含兜底逻辑
    """
    if not text or not text.strip():
        return text

    direction = "zh2en" if target_lang == "en" else "en2zh"
    result, _ = apply_terminology(text, direction)
    return result


# ─── Word 翻译 ────────────────────────────────────────────────────

def translate_docx(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译 Word 文档，保持原格式"""
    from docx import Document

    try:
        doc = Document(input_path)
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            return {
                "success": False,
                "message": "文件已加密，请先取消密码保护后再试"
            }
        raise

    def translate_paragraph(para):
        if not para.text.strip():
            return
        # 对整段文字做一次翻译（保留 run 格式）
        full_text = para.text
        translated = _translate_segment(full_text, target_lang)
        if translated == full_text:
            return
        # 将翻译结果写入第一个 run，清空其余 run
        runs = [r for r in para.runs if r.text]
        if not runs:
            return
        runs[0].text = translated
        for r in runs[1:]:
            r.text = ""

    for para in doc.paragraphs:
        translate_paragraph(para)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    translate_paragraph(para)

    doc.save(output_path)
    return {"success": True, "output": output_path}


def translate_doc(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译旧版 Word 文档（.doc），使用win32com调用Word"""
    try:
        import win32com.client
        import pythoncom
        import tempfile
        import shutil

        # 初始化COM
        pythoncom.CoInitialize()
        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False

            # 打开文档
            try:
                doc = word.Documents.Open(os.path.abspath(input_path))
            except Exception as e:
                if 'password' in str(e).lower():
                    return {
                        "success": False,
                        "message": "文件已加密，请先取消密码保护后再试"
                    }
                raise

            # 翻译
            def translate_range(range_obj):
                if not range_obj.Text or not range_obj.Text.strip():
                    return
                original = range_obj.Text.strip()
                translated = _translate_segment(original, target_lang)
                if translated and translated != original:
                    range_obj.Text = translated

            # 处理正文
            if doc.Content:
                translate_range(doc.Content)

            # 处理表格
            for table in doc.Tables:
                for row in table.Rows:
                    for cell in row.Cells:
                        if cell.Range:
                            translate_range(cell.Range)

            # 保存为docx格式（保持格式）
            temp_path = output_path.replace('.doc', '.docx')
            doc.SaveAs(os.path.abspath(temp_path), FileFormat=16)  # 16 = wdFormatXMLDocument (docx)
            doc.Close()
            word.Quit()

            # 如果原输出路径是.doc，转换为docx
            if output_path.endswith('.doc'):
                return {"success": True, "output": temp_path}
            return {"success": True, "output": output_path}

        finally:
            pythoncom.CoUninitialize()

    except ImportError:
        return {
            "success": False,
            "message": "无法使用win32com，请确保已安装 pywin32：pip install pywin32"
        }
    except Exception as e:
        return {
            "success": False,
            "message": f"翻译.doc文件失败：{str(e)}"
        }


# ─── Excel 翻译 ──────────────────────────────────────────────────

def translate_xlsx(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译 Excel 文件，保持原格式"""
    import openpyxl

    try:
        wb = openpyxl.load_workbook(input_path)
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            return {
                "success": False,
                "message": "文件已加密，请先取消密码保护后再试"
            }
        raise

    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.strip():
                    cell.value = _translate_segment(cell.value, target_lang)

    wb.save(output_path)
    return {"success": True, "output": output_path}


def translate_xls(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译旧版 Excel 文档（.xls）"""
    try:
        import win32com.client
        import pythoncom

        pythoncom.CoInitialize()
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False

            try:
                wb = excel.Workbooks.Open(os.path.abspath(input_path))
            except Exception as e:
                if 'password' in str(e).lower():
                    return {
                        "success": False,
                        "message": "文件已加密，请先取消密码保护后再试"
                    }
                raise

            for ws in wb.Worksheets:
                for row in ws.UsedRange.Rows:
                    for cell in row.Cells:
                        if cell.Value and isinstance(cell.Value, str):
                            original = cell.Value.strip()
                            if original:
                                translated = _translate_segment(original, target_lang)
                                if translated and translated != original:
                                    cell.Value = translated

            # 保存为xlsx格式
            temp_path = output_path.replace('.xls', '.xlsx')
            wb.SaveAs(os.path.abspath(temp_path), FileFormat=51)  # 51 = xlOpenXMLWorkbook (xlsx)
            wb.Close()
            excel.Quit()

            if output_path.endswith('.xls'):
                return {"success": True, "output": temp_path}
            return {"success": True, "output": output_path}

        finally:
            pythoncom.CoUninitialize()

    except ImportError:
        return {
            "success": False,
            "message": "无法使用win32com，请确保已安装 pywin32：pip install pywin32"
        }
    except Exception as e:
        return {
            "success": False,
            "message": f"翻译.xls文件失败：{str(e)}"
        }


# ─── PPT 翻译 ────────────────────────────────────────────────────

def translate_pptx(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译 PPT 文件，保留原文，译文写在原文下方（上原文、下译文），根据文本框宽度自动调整字体大小"""
    from pptx import Presentation
    from pptx.util import Pt, Emu
    
    try:
        prs = Presentation(input_path)
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            return {
                "success": False,
                "message": "文件已加密，请先取消密码保护后再试"
            }
        raise
    
    def _calc_font_size_by_box(text_frame, translated_text: str, original_size_pt: int) -> object:
        """
        根据文本框宽度和译文长度，计算合适的字体大小
        - 读取文本框宽度
        - 估算中英文字符宽度（中文≈1.2倍字号，英文/数字≈0.5倍字号）
        - 如果译文预计宽度超出文本框，按比例缩小
        - 最小字号 = 原字号 × 50%
        """
        if not original_size_pt or original_size_pt <= 0:
            original_size_pt = 18
        
        # 获取文本框宽度（EMU转英寸）
        try:
            box_width_emu = text_frame.width
            box_width_inches = box_width_emu / 914400  # 914400 EMU = 1 英寸
        except:
            box_width_inches = 6  # 默认宽度
        
        # 估算每行可容纳的字符数
        # 中文约 1.2 字/字号，英文约 2 字/字号，混排取中值约 1.5 字/字号
        char_per_inch = 12  # 保守估计：约 12 字符/英寸
        chars_per_line = int(box_width_inches * char_per_inch)
        
        if chars_per_line <= 0:
            chars_per_line = 50  # 默认
        
        # 估算译文的显示宽度（考虑换行）
        trans_len = len(translated_text.replace('\n', '').replace(' ', ''))
        lines_needed = max(1, (trans_len + chars_per_line - 1) // chars_per_line)
        
        # 如果是双语文本（上原文、下译文），需要两行
        bilingual_lines = 2
        
        # 计算需要的相对空间（相对于原文）
        # 原文行数（粗略估算）
        orig_len = len(translated_text.split('\n')[0]) if '\n' in translated_text else trans_len
        orig_lines_needed = max(1, (orig_len + chars_per_line - 1) // chars_per_line)
        
        # 如果译文总行数超过原文，按比例缩小
        required_lines = bilingual_lines  # 固定为2行（原文+译文）
        
        # 按文本框空间估算新字号
        # 保守估计：每行文字高度约等于字号
        # 如果文本框高度充足，不缩小；如果不足，按比例缩小
        try:
            box_height_emu = text_frame.height
            box_height_inches = box_height_emu / 914400
            line_height_inch = original_size_pt / 72  # 字号转英寸
            max_lines = int(box_height_inches / line_height_inch)
        except:
            max_lines = 999  # 默认不限制
        
        # 计算需要的字号
        if required_lines <= max_lines:
            # 空间足够，使用原文空间
            if lines_needed <= chars_per_line * max_lines / bilingual_lines:
                return Pt(original_size_pt)  # 空间足够，不缩小
        
        # 需要缩小字号
        # 按字符长度比例 + 文本框限制
        orig_len_full = len(translated_text.split('\n')[0]) if '\n' in translated_text else trans_len
        ratio_by_len = orig_len_full / max(1, trans_len) if trans_len > 0 else 1
        
        # 最小字号限制：原字号的 50%
        min_size = int(original_size_pt * 0.5)
        if min_size < 8:
            min_size = 8  # 绝对最小值 8 磅
        
        # 按文本框行数限制
        ratio_by_lines = required_lines / max_lines if max_lines > 0 else 1
        
        # 取两个比例中较大的（需要更多缩小的那个）
        effective_ratio = max(ratio_by_len, ratio_by_lines)
        
        new_size = int(original_size_pt * effective_ratio)
        
        if new_size < min_size:
            new_size = min_size
        
        return Pt(new_size)
    
    def translate_text_frame(tf):
        """翻译整个 text_frame，保留原文，译文写在下方，根据文本框宽度自动调整字号"""
        for para in tf.paragraphs:
            full_text = para.text
            if not full_text.strip():
                continue
            
            # 检测是否已包含译文（避免重复翻译）
            if '\n  ' in full_text or '\n ' in full_text:
                continue
            
            translated = _translate_segment(full_text, target_lang)
            if not translated or translated == full_text:
                continue
            
            # 上原文、下译文格式：保留原文，译文另起一行缩进2空格
            bilingual_text = full_text + '\n  ' + translated
            
            # 获取原文第一个 run 的信息
            runs = [r for r in para.runs if r.text.strip()]
            if not runs:
                continue
            
            # 获取原字号
            original_size = runs[0].font.size
            try:
                orig_size_pt = int(original_size.pt)
            except:
                try:
                    orig_size_pt = int(original_size)
                except:
                    orig_size_pt = 18
            
            # 根据文本框宽度计算新字号
            new_size = _calc_font_size_by_box(tf, bilingual_text, orig_size_pt)
            
            # 写入双语文本，设置新字号
            runs[0].text = bilingual_text
            runs[0].font.size = new_size
            
            # 清空其余 run，并保持字号一致
            for r in runs[1:]:
                r.text = ""
                r.font.size = new_size
    
    def translate_shape(shape):
        if shape.has_text_frame:
            translate_text_frame(shape.text_frame)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    translate_text_frame(cell.text_frame)
        # 处理 GroupShape（形状组）
        if shape.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
            for s in shape.shapes:
                translate_shape(s)
    
    for slide in prs.slides:
        for shape in slide.shapes:
            translate_shape(shape)
    
    prs.save(output_path)
    return {"success": True, "output": output_path}


def translate_ppt(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译旧版 PowerPoint 文档（.ppt），保留原文，译文写在原文下方，根据文本框宽度自动调整字体大小"""
    try:
        import win32com.client
        import pythoncom
        
        pythoncom.CoInitialize()
        try:
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            ppt.Visible = False
            
            try:
                presentation = ppt.Presentations.Open(os.path.abspath(input_path))
            except Exception as e:
                if 'password' in str(e).lower():
                    return {
                        "success": False,
                        "message": "文件已加密，请先取消密码保护后再试"
                    }
                raise
            
            def _calc_font_size_by_box_win32(shape, translated_text: str, original_size_pt: float) -> float:
                """
                根据文本框宽度和译文长度，计算合适的字体大小（win32com版本）
                - 读取文本框宽度
                - 估算中英文字符宽度
                - 如果译文预计宽度超出文本框，按比例缩小
                - 最小字号 = 原字号 × 50%
                """
                if not original_size_pt or original_size_pt <= 0:
                    original_size_pt = 18.0
                
                # 获取文本框宽度（磅值）
                try:
                    box_width_pt = shape.Width / 12700  # PowerPoint EMU 转磅
                except:
                    box_width_pt = 6 * 72  # 默认宽度 6 英寸转磅
                
                # 估算每行可容纳的字符数
                # 中文约 1.2 字/字号，英文约 2 字/字号
                char_per_pt = 0.12  # 约 12 字符/英寸
                chars_per_line = int(box_width_pt * char_per_pt)
                
                if chars_per_line <= 0:
                    chars_per_line = 50
                
                # 估算译文的行数
                trans_len = len(translated_text.replace('\n', '').replace(' ', ''))
                lines_needed = max(1, (trans_len + chars_per_line - 1) // chars_per_line)
                
                # 双语文本固定2行
                bilingual_lines = 2
                
                # 获取文本框高度
                try:
                    box_height_pt = shape.Height / 12700
                    line_height_pt = original_size_pt
                    max_lines = int(box_height_pt / line_height_pt)
                except:
                    max_lines = 999
                
                # 如果空间足够，不缩小
                orig_len_full = len(translated_text.split('\n')[0]) if '\n' in translated_text else trans_len
                if lines_needed <= chars_per_line * max_lines / bilingual_lines:
                    return original_size_pt
                
                # 需要缩小
                ratio_by_len = orig_len_full / max(1, trans_len) if trans_len > 0 else 1
                ratio_by_lines = bilingual_lines / max_lines if max_lines > 0 else 1
                
                effective_ratio = max(ratio_by_len, ratio_by_lines)
                
                # 最小字号限制：原字号的 50%
                min_size = original_size_pt * 0.5
                if min_size < 8:
                    min_size = 8.0  # 绝对最小值 8 磅
                
                new_size = original_size_pt * effective_ratio
                
                if new_size < min_size:
                    new_size = min_size
                
                return new_size
            
            def translate_text_frame(tf, shape):
                for para in tf.Paragraphs:
                    original = para.Text.strip()
                    if not original:
                        continue
                    
                    # 检测是否已包含译文
                    full_text = para.Text
                    if '\n  ' in full_text or '\n ' in full_text:
                        continue
                    
                    translated = _translate_segment(original, target_lang)
                    if translated and translated != original:
                        # 上原文、下译文格式
                        bilingual_text = original + '\n  ' + translated
                        para.Text = bilingual_text
                        
                        # 自动调整字体大小（根据文本框宽度）
                        try:
                            original_size = para.Font.Size
                            try:
                                orig_size_pt = float(original_size)
                            except:
                                orig_size_pt = 18.0
                            
                            new_size = _calc_font_size_by_box_win32(shape, bilingual_text, orig_size_pt)
                            para.Font.Size = new_size
                        except:
                            pass
            
            for slide in presentation.Slides:
                for shape in slide.Shapes:
                    if shape.HasTextFrame:
                        try:
                            translate_text_frame(shape.TextFrame, shape)
                        except:
                            pass
                    if shape.HasTable:
                        try:
                            for row in shape.Table.Rows:
                                for cell in row.Cells:
                                    if cell.Shape.HasTextFrame:
                                        translate_text_frame(cell.Shape.TextFrame, cell.Shape)
                        except:
                            pass
            
            # 保存为pptx格式
            temp_path = output_path.replace('.ppt', '.pptx')
            presentation.SaveAs(os.path.abspath(temp_path), FileFormat=24)  # 24 = ppSaveAsOpenXMLPresentation
            presentation.Close()
            ppt.Quit()
            
            if output_path.endswith('.ppt'):
                return {"success": True, "output": temp_path}
            return {"success": True, "output": output_path}
        
        finally:
            pythoncom.CoUninitialize()
    
    except ImportError:
        return {
            "success": False,
            "message": "无法使用win32com，请确保已安装 pywin32：pip install pywin32"
        }
    except Exception as e:
        return {
            "success": False,
            "message": f"翻译.ppt文件失败：{str(e)}"
        }


# ─── PDF 翻译 ────────────────────────────────────────────────────

def translate_pdf_text(input_path: str, output_path: str, target_lang: str = "en"):
    """
    翻译可编辑 PDF 的文本内容
    - 扫描版/图片PDF：提示用户，不报错终止
    - 每个文本块走术语优先 + 兜底通用翻译
    """
    import fitz  # pymupdf

    doc = fitz.open(input_path)

    # 检查是否加密
    if doc.is_encrypted:
        doc.close()
        return {
            "success": False,
            "message": "PDF文件已加密，请先取消密码保护后再试"
        }

    has_text = any(page.get_text().strip() for page in doc)

    if not has_text:
        doc.close()
        return {
            "success": False,
            "message": "此PDF为扫描版/图片PDF，文字内嵌在图片中，无法直接替换文本。"
                       "建议：将PDF转为Word后再翻译，或使用图片翻译功能。"
        }

    for page in doc:
        blocks = page.get_text("blocks")
        for block in blocks:
            if block[6] == 0:  # 文本块
                original = block[4].strip()
                if not original:
                    continue
                translated = _translate_segment(original, target_lang)
                if translated and translated != original:
                    rect = fitz.Rect(block[:4])
                    # 白色背景覆盖原文
                    page.draw_rect(rect, color=(1, 1, 1), fill=(1, 1, 1))
                    # 写入翻译后文本
                    page.insert_text(
                        (rect.x0, rect.y0 + 10),
                        translated,
                        fontsize=10,
                        color=(0, 0, 0)
                    )

    doc.save(output_path)
    doc.close()
    return {"success": True, "output": output_path}


# ─── RTF 翻译 ────────────────────────────────────────────────────

def translate_rtf(input_path: str, output_path: str, target_lang: str = "en"):
    """翻译 RTF 富文本格式"""
    try:
        # 读取RTF文件
        with open(input_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()

        # 简单处理：只翻译纯文本部分（忽略RTF控制字）
        # 这是一个简化实现，完整实现需要更复杂的RTF解析
        import re

        def translate_rtf_text(match):
            text = match.group(1)
            if not text.strip():
                return match.group(0)
            translated = _translate_segment(text, target_lang)
            return f'{{{translated}}}'

        # 翻译 {...} 中的文本
        translated = re.sub(r'\{([^}]+)\}', translate_rtf_text, content)

        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(translated)

        return {"success": True, "output": output_path}

    except Exception as e:
        return {
            "success": False,
            "message": f"翻译RTF文件失败：{str(e)}"
        }


# ─── 统一入口 ────────────────────────────────────────────────────

# 支持的文件格式列表（用于提示）
SUPPORTED_EXTENSIONS = ['.docx', '.doc', '.xlsx', '.xls', '.pptx', '.ppt', '.pdf', '.rtf']
SUPPORTED_FORMATS_DESC = 'docx/doc/xlsx/xls/pptx/ppt/pdf/rtf'


def translate_file(input_path: str, target_lang: str = "en", output_dir: str = None) -> dict:
    """
    统一文件翻译入口

    新增功能：
    1. 自动检测文件真实格式（不依赖后缀）
    2. 支持旧版Office格式（.doc, .xls, .ppt）
    3. 加密文件友好提示
    4. 损坏文件清晰报错

    input_path : 输入文件路径
    target_lang: 目标语言 'en' 或 'zh'
    output_dir : 输出目录（默认与输入文件同目录）
    """
    input_path = Path(input_path)
    if not input_path.exists():
        return {"success": False, "message": f"文件不存在: {input_path}"}

    if output_dir is None:
        output_dir = input_path.parent
    else:
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

    # 1. 检测文件真实类型
    file_info = detect_file_type(str(input_path))

    if not file_info['success']:
        if file_info['format'] == 'corrupted_zip':
            return {
                "success": False,
                "message": f"文件格式不兼容，请检查文件是否损坏。{file_info['message']}"
            }
        return {
            "success": False,
            "message": f"不支持的文件格式。{file_info['message']}"
        }

    # 2. 检查文件可读性
    readable_check = check_file_readable(str(input_path))
    if not readable_check['success']:
        return {
            "success": False,
            "message": readable_check['message']
        }

    detected_ext = file_info['ext']
    lang_suffix = "_EN" if target_lang == "en" else "_ZH"
    output_path = output_dir / (input_path.stem + lang_suffix + detected_ext)

    try:
        # 根据检测到的格式选择翻译函数
        if detected_ext == '.docx':
            return translate_docx(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.doc':
            return translate_doc(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.xlsx':
            return translate_xlsx(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.xls':
            return translate_xls(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.pptx':
            return translate_pptx(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.ppt':
            return translate_ppt(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.pdf':
            return translate_pdf_text(str(input_path), str(output_path), target_lang)
        elif detected_ext == '.rtf':
            return translate_rtf(str(input_path), str(output_path), target_lang)
        else:
            return {
                "success": False,
                "message": f"暂不支持 {detected_ext} 格式，支持：{SUPPORTED_FORMATS_DESC}"
            }

    except Exception as e:
        error_msg = str(e)

        # 友好错误提示
        if 'BadZipFile' in error_msg or 'Invalid ZIP' in error_msg:
            return {
                "success": False,
                "message": "文件格式不兼容，请检查文件是否损坏或由WPS生成（如是请尝试另存为标准Office格式）"
            }
        elif 'password' in error_msg.lower() or 'encrypted' in error_msg.lower():
            return {
                "success": False,
                "message": "文件已加密，请先取消密码保护后再试"
            }
        elif 'Permission' in error_msg:
            return {
                "success": False,
                "message": "文件访问被拒绝，请确保文件未被其他程序占用"
            }
        elif 'not enough values to unpack' in error_msg or 'tuple index' in error_msg:
            return {
                "success": False,
                "message": "文件内容解析失败，可能是WPS生成的文件与标准Office格式有差异。请尝试：1）用WPS另存为标准格式；2）用Word/Ecel/PowerPoint重新保存"
            }
        else:
            # 技术错误，隐藏堆栈但给出提示
            return {
                "success": False,
                "message": f"翻译失败：{error_msg}。如持续失败，请尝试用对应软件重新保存文件。"
            }
