#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import re
import sys
import io
from docx import Document
from pptx import Presentation
from hawaiian_dict import HawaiianDict
import openpyxl


def process_text_content(text, dict_agent):
    """
    处理纯文本内容，实现类似 DeepL 的实时纠错功能
    
    核心逻辑：
    1. 使用正则表达式将文本拆分为"单词"和"非单词（标点、空格）"的列表
    2. 保留原文格式（换行、空格、标点）
    3. 对单词进行查表纠错
    4. 返回纠错后的文本和修改记录列表
    
    Args:
        text: 用户输入的原始字符串
        dict_agent: HawaiianDict 实例
        
    Returns:
        tuple: (corrected_text, changes)
            - corrected_text (str): 纠错后的完整字符串
            - changes (list): 修改记录列表，每个记录包含：
                - original: 原始单词
                - suggestion: 建议单词
                - index: 在原文中的位置（可选）
                - context: 上下文（可选）
    """
    if not text or not text.strip():
        return text, []
    
    # 使用正则表达式拆分文本，保留格式
    # 匹配单词（包括夏威夷语特殊字符：ā, ē, ī, ō, ū, ʻokina）
    # 使用捕获组来保留分隔符（标点、空格、换行等）
    pattern = r'([a-zA-Z\u00C0-\u024F\u1E00-\u1EFF\u2C60-\u2C7F\u02BB\u0100-\u02AF]+)'
    
    # 拆分文本，保留所有部分（单词和非单词）
    tokens = re.split(pattern, text)
    
    corrected_tokens = []
    changes = []
    current_index = 0
    
    for token in tokens:
        if not token:
            # 空字符串，直接保留
            corrected_tokens.append(token)
            continue
        
        # 检查是否是单词（匹配正则表达式）
        if re.match(r'^[a-zA-Z\u00C0-\u024F\u1E00-\u1EFF\u2C60-\u2C7F\u02BB\u0100-\u02AF]+$', token):
            # 这是一个单词，进行查表纠错
            original_word = token
            
            # 清理单词：转为小写，用于查表
            clean_word = _clean_word(original_word)
            
            # 在字典中查找
            if clean_word in dict_agent.cache:
                correct_word = dict_agent.cache[clean_word]
                
                # 只有当原词与字典中的正确拼写不一致时，才进行替换
                if original_word != correct_word:
                    # 检查是否真的需要替换（可能只是大小写不同，但变音符号不同）
                    if original_word.lower() != correct_word.lower() or _has_diacritics_difference(original_word, correct_word):
                        # 保留原文的大小写格式
                        if _is_title_case(original_word):
                            correct_word = _to_title_case(correct_word)
                        elif original_word.isupper():
                            correct_word = correct_word.upper()
                        elif original_word[0].isupper() and len(original_word) > 1 and original_word[1:].islower():
                            # 首字母大写
                            correct_word = correct_word[0].upper() + correct_word[1:].lower() if correct_word else correct_word
                        
                        # 记录修改
                        change = {
                            'original': original_word,
                            'suggestion': correct_word,
                            'index': current_index,
                            'context': _get_context_from_text(text, current_index, len(original_word))
                        }
                        changes.append(change)
                        
                        # 使用纠错后的单词
                        corrected_tokens.append(correct_word)
                    else:
                        # 拼写已正确，保留原样
                        corrected_tokens.append(original_word)
                else:
                    # 拼写已正确，保留原样
                    corrected_tokens.append(original_word)
            else:
                # 字典中找不到，保留原样
                corrected_tokens.append(original_word)
            
            # 更新索引位置
            current_index += len(original_word)
        else:
            # 非单词（标点、空格、换行等），直接保留
            corrected_tokens.append(token)
            current_index += len(token)
    
    # 拼接所有 Token 成完整字符串
    corrected_text = ''.join(corrected_tokens)
    
    return corrected_text, changes


def _get_context_from_text(text, start_pos, length, context_length=50):
    """
    从文本中获取指定位置的上下文
    
    Args:
        text: 完整文本
        start_pos: 开始位置
        length: 单词长度
        context_length: 上下文长度（字符数）
        
    Returns:
        str: 上下文文本
    """
    # 计算上下文范围
    context_start = max(0, start_pos - context_length)
    context_end = min(len(text), start_pos + length + context_length)
    
    # 尝试找到句子边界
    for i in range(start_pos, max(0, start_pos - 100), -1):
        if i < len(text) and text[i] in '.!?\n':
            context_start = i + 1
            break
    
    for i in range(start_pos + length, min(len(text), start_pos + length + 100)):
        if i < len(text) and text[i] in '.!?\n':
            context_end = i
            break
    
    context = text[context_start:context_end].strip()
    
    # 如果上下文太短，使用固定长度
    if len(context) < 20:
        context_start = max(0, start_pos - 30)
        context_end = min(len(text), start_pos + length + 30)
        context = text[context_start:context_end].strip()
    
    return context


def scan_docx(file_path, dict_agent):
    """
    扫描 Word 文档，返回修改建议列表（不直接修改文件）
    
    极速纠错逻辑：
    1. 遍历文档中的每个单词
    2. 清理单词（去掉标点，转小写）得到 clean_word
    3. 直接查询：if clean_word in dict_agent.cache
    4. 只有当文档里的原词与字典里的正确拼写不一致时，才加入修改建议列表
    
    Args:
        file_path: Word 文档文件路径
        dict_agent: HawaiianDict 实例
        
    Returns:
        List[dict]: 修改建议列表，每个建议包含：
            - original: 原始单词
            - suggestion: 建议单词
            - context: 上下文（整句或整段文本）
            - location: 定位信息（用于后续替换）
    """
    print("=" * 60, flush=True)
    print("scan_docx 函数被调用！", flush=True)
    print(f"文件路径: {file_path}", flush=True)
    sys.stdout.flush()
    
    # 全局异常捕获（最外层）
    try:
        print("打开 Word 文档...", flush=True)
        sys.stdout.flush()
        doc = Document(file_path)
        print(f"文档已打开，准备处理...", flush=True)
        sys.stdout.flush()
        
        suggestions = []
        
        try:
            # 处理所有段落
            total_paragraphs = len(doc.paragraphs)
            print(f"开始扫描文档，共 {total_paragraphs} 个段落...", flush=True)
            sys.stdout.flush()
            
            for para_idx, paragraph in enumerate(doc.paragraphs):
                if paragraph.text.strip():
                    print(f"--- Processing Paragraph {para_idx + 1} ---", flush=True)
                    sys.stdout.flush()
                    try:
                        para_suggestions = _scan_text(
                            paragraph.text, 
                            dict_agent,
                            location={
                                'type': 'paragraph',
                                'paragraph_index': para_idx,
                                'file_path': file_path
                            }
                        )
                        suggestions.extend(para_suggestions)
                    except Exception as e:
                        print(f"CRITICAL ERROR in paragraph {para_idx + 1}: {e}", flush=True)
                        sys.stdout.flush()
                        import traceback
                        traceback.print_exc()
                        continue
            
            # 处理所有表格
            total_tables = len(doc.tables)
            print(f"开始处理表格，共 {total_tables} 个表格...", flush=True)
            sys.stdout.flush()
            
            for table_idx, table in enumerate(doc.tables):
                print(f"Processing table {table_idx + 1}/{total_tables}...", flush=True)
                sys.stdout.flush()
                for row_idx, row in enumerate(table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        for para_idx, paragraph in enumerate(cell.paragraphs):
                            if paragraph.text.strip():
                                try:
                                    para_suggestions = _scan_text(
                                        paragraph.text,
                                        dict_agent,
                                        location={
                                            'type': 'table_cell',
                                            'table_index': table_idx,
                                            'row_index': row_idx,
                                            'cell_index': cell_idx,
                                            'paragraph_index': para_idx,
                                            'file_path': file_path
                                        }
                                    )
                                    suggestions.extend(para_suggestions)
                                except Exception as e:
                                    print(f"CRITICAL ERROR in table {table_idx + 1}, cell ({row_idx}, {cell_idx}), paragraph {para_idx}: {e}", flush=True)
                                    sys.stdout.flush()
                                    import traceback
                                    traceback.print_exc()
                                    continue
            
            print(f"扫描完成，共发现 {len(suggestions)} 个建议", flush=True)
            sys.stdout.flush()
            
        except Exception as e:
            print(f"CRITICAL ERROR in scan_docx inner loop: {e}", flush=True)
            sys.stdout.flush()
            import traceback
            traceback.print_exc()
            raise
        
        return suggestions
        
    except Exception as e:
        # 全局异常捕获：打印完整的错误堆栈
        print(f"CRITICAL ERROR in scan_docx (global): {e}", flush=True)
        sys.stdout.flush()
        import traceback
        traceback.print_exc()
        # 返回空列表，避免程序崩溃
        return []


def scan_pptx(file_path, dict_agent):
    """
    扫描 PowerPoint 文档，返回修改建议列表（不直接修改文件）
    
    Args:
        file_path: PowerPoint 文档文件路径
        dict_agent: HawaiianDict 实例
        
    Returns:
        List[dict]: 修改建议列表，每个建议包含：
            - original: 原始单词
            - suggestion: 建议单词
            - context: 上下文（整句或整段文本）
            - location: 定位信息（用于后续替换）
    """
    print("=" * 60, flush=True)
    print("scan_pptx 函数被调用！", flush=True)
    print(f"文件路径: {file_path}", flush=True)
    sys.stdout.flush()
    
    try:
        prs = Presentation(file_path)
        suggestions = []
        
        try:
            total_slides = len(prs.slides)
            print(f"开始扫描演示文稿，共 {total_slides} 张幻灯片...", flush=True)
            sys.stdout.flush()
            
            # 遍历所有幻灯片
            for slide_idx, slide in enumerate(prs.slides):
                print(f"Processing slide {slide_idx + 1}/{total_slides}...", flush=True)
                sys.stdout.flush()
                # 遍历所有形状
                for shape_idx, shape in enumerate(slide.shapes):
                    # 检查是否有文本框架
                    if hasattr(shape, "text_frame"):
                        # 处理文本框架中的所有段落
                        for para_idx, paragraph in enumerate(shape.text_frame.paragraphs):
                            if paragraph.text.strip():
                                try:
                                    para_suggestions = _scan_text(
                                        paragraph.text,
                                        dict_agent,
                                        location={
                                            'type': 'slide_text',
                                            'slide_index': slide_idx,
                                            'shape_index': shape_idx,
                                            'paragraph_index': para_idx,
                                            'file_path': file_path
                                        }
                                    )
                                    suggestions.extend(para_suggestions)
                                except Exception as e:
                                    print(f"CRITICAL ERROR in slide {slide_idx + 1}, shape {shape_idx}, paragraph {para_idx}: {e}", flush=True)
                                    sys.stdout.flush()
                                    import traceback
                                    traceback.print_exc()
                                    continue
                    
                    # 检查表格
                    if hasattr(shape, "table"):
                        for row_idx, row in enumerate(shape.table.rows):
                            for cell_idx, cell in enumerate(row.cells):
                                if cell.text.strip():
                                    try:
                                        cell_suggestions = _scan_text(
                                            cell.text,
                                            dict_agent,
                                            location={
                                                'type': 'slide_table_cell',
                                                'slide_index': slide_idx,
                                                'shape_index': shape_idx,
                                                'row_index': row_idx,
                                                'cell_index': cell_idx,
                                                'file_path': file_path
                                            }
                                        )
                                        suggestions.extend(cell_suggestions)
                                    except Exception as e:
                                        print(f"CRITICAL ERROR in slide {slide_idx + 1}, table cell ({row_idx}, {cell_idx}): {e}", flush=True)
                                        sys.stdout.flush()
                                        import traceback
                                        traceback.print_exc()
                                        continue
            
            print(f"扫描完成，共发现 {len(suggestions)} 个建议", flush=True)
            sys.stdout.flush()
            
        except Exception as e:
            print(f"CRITICAL ERROR in scan_pptx inner loop: {e}", flush=True)
            sys.stdout.flush()
            import traceback
            traceback.print_exc()
            raise
        
        return suggestions
        
    except Exception as e:
        print(f"CRITICAL ERROR in scan_pptx (global): {e}", flush=True)
        sys.stdout.flush()
        import traceback
        traceback.print_exc()
        return []


def scan_excel(file, dict_agent):
    """
    扫描 Excel 文件，返回修改后的文件字节流和检测到的错误列表
    
    函数逻辑：
    1. 使用 openpyxl.load_workbook(file) 加载 Excel 文件
    2. 遍历每一个 Sheet (工作表)
    3. 遍历每一个 Cell (单元格)
    4. 检查单元格的值，如果是字符串，则进行检查
    5. 使用与 text 处理类似的逻辑（基于 regex 拆分单词）去匹配 dict_agent
    6. 如果发现错误，记录错误信息并在内存中修改单元格的值
    7. 保存到 BytesIO 对象并返回
    
    Args:
        file: Excel 文件对象（可以是文件路径或文件对象）
        dict_agent: HawaiianDict 实例
        
    Returns:
        tuple: (processed_file_bytes, detected_errors)
            - processed_file_bytes: BytesIO 对象，包含修改后的 Excel 文件
            - detected_errors: 检测到的错误列表，每个错误包含：
                - original: 原始单词
                - suggestion: 建议单词
                - context: 上下文（格式：[Sheet名: 单元格坐标] 原文内容）
                - location: 定位信息
    """
    print("=" * 60, flush=True)
    print("scan_excel 函数被调用！", flush=True)
    sys.stdout.flush()
    
    try:
        # 处理文件路径（用于错误记录）
        if isinstance(file, str):
            file_path_str = file
        elif hasattr(file, 'name'):
            file_path_str = file.name
        else:
            file_path_str = str(file)
        
        # 如果 file 是文件对象，确保指针在开头
        if hasattr(file, 'seek'):
            file.seek(0)
        
        # 加载 Excel 工作簿
        print("打开 Excel 文件...", flush=True)
        sys.stdout.flush()
        workbook = openpyxl.load_workbook(file)
        print(f"Excel 文件已打开，共 {len(workbook.sheetnames)} 个工作表", flush=True)
        sys.stdout.flush()
        
        detected_errors = []
        
        # 遍历每一个工作表
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            print(f"处理工作表: {sheet_name}...", flush=True)
            sys.stdout.flush()
            
            # 遍历每一个单元格
            for row in sheet.iter_rows():
                for cell in row:
                    # 检查单元格的值是否为字符串
                    if cell.value is not None and isinstance(cell.value, str):
                        cell_text = cell.value
                        
                        # 如果单元格为空字符串，跳过
                        if not cell_text.strip():
                            continue
                        
                        # 使用与 process_text_content 类似的逻辑处理文本
                        # 使用正则表达式拆分文本，保留格式
                        pattern = r'([a-zA-Z\u00C0-\u024F\u1E00-\u1EFF\u2C60-\u2C7F\u02BB\u0100-\u02AF]+)'
                        tokens = re.split(pattern, cell_text)
                        
                        corrected_tokens = []
                        cell_has_changes = False
                        
                        for token in tokens:
                            if not token:
                                corrected_tokens.append(token)
                                continue
                            
                            # 检查是否是单词
                            if re.match(r'^[a-zA-Z\u00C0-\u024F\u1E00-\u1EFF\u2C60-\u2C7F\u02BB\u0100-\u02AF]+$', token):
                                original_word = token
                                clean_word = _clean_word(original_word)
                                
                                # 在字典中查找
                                if clean_word in dict_agent.cache:
                                    correct_word = dict_agent.cache[clean_word]
                                    
                                    # 只有当原词与字典中的正确拼写不一致时，才进行替换
                                    if original_word != correct_word:
                                        # 检查是否真的需要替换
                                        if original_word.lower() != correct_word.lower() or _has_diacritics_difference(original_word, correct_word):
                                            # 保留原文的大小写格式
                                            if _is_title_case(original_word):
                                                correct_word = _to_title_case(correct_word)
                                            elif original_word.isupper():
                                                correct_word = correct_word.upper()
                                            elif original_word[0].isupper() and len(original_word) > 1 and original_word[1:].islower():
                                                correct_word = correct_word[0].upper() + correct_word[1:].lower() if correct_word else correct_word
                                            
                                            # 记录错误信息
                                            cell_coordinate = cell.coordinate  # 例如: "A5"
                                            context = f"[{sheet_name}: {cell_coordinate}] {cell_text}"
                                            
                                            error = {
                                                'original': original_word,
                                                'suggestion': correct_word,
                                                'context': context,
                                                'location': {
                                                    'type': 'excel_cell',
                                                    'sheet_name': sheet_name,
                                                    'cell_coordinate': cell_coordinate,
                                                    'file_path': file_path_str
                                                }
                                            }
                                            detected_errors.append(error)
                                            
                                            # 使用纠错后的单词
                                            corrected_tokens.append(correct_word)
                                            cell_has_changes = True
                                            
                                            print(f"  -> 建议修改: '{original_word}' -> '{correct_word}' (位置: {sheet_name}:{cell_coordinate})", flush=True)
                                            sys.stdout.flush()
                                        else:
                                            corrected_tokens.append(original_word)
                                    else:
                                        corrected_tokens.append(original_word)
                                else:
                                    corrected_tokens.append(original_word)
                            else:
                                # 非单词（标点、空格等），直接保留
                                corrected_tokens.append(token)
                        
                        # 如果有修改，更新单元格的值
                        if cell_has_changes:
                            corrected_text = ''.join(corrected_tokens)
                            cell.value = corrected_text
        
        print(f"扫描完成，共发现 {len(detected_errors)} 个错误", flush=True)
        sys.stdout.flush()
        
        # 保存修改后的工作簿到 BytesIO
        print("保存修改后的 Excel 文件到内存...", flush=True)
        sys.stdout.flush()
        processed_file_bytes = io.BytesIO()
        workbook.save(processed_file_bytes)
        processed_file_bytes.seek(0)  # 重置指针到开头
        
        print("Excel 文件处理完成", flush=True)
        sys.stdout.flush()
        
        return processed_file_bytes, detected_errors
        
    except Exception as e:
        print(f"CRITICAL ERROR in scan_excel: {e}", flush=True)
        sys.stdout.flush()
        import traceback
        traceback.print_exc()
        # 返回空 BytesIO 和空错误列表
        return io.BytesIO(), []


def _scan_text(text, dict_agent, location):
    """
    扫描文本，返回修改建议列表（极速查表模式）
    
    核心逻辑：
    1. 遍历文档中的每个单词
    2. 清理单词（去掉标点，转小写）得到 clean_word
    3. 直接查询：if clean_word in dict_agent.cache
    4. 只有当文档里的原词与字典里的正确拼写不一致时，才加入修改建议列表
    
    Args:
        text: 要扫描的文本
        dict_agent: HawaiianDict 实例
        location: 位置信息字典（会被添加到每个建议中）
        
    Returns:
        List[dict]: 修改建议列表
    """
    if not text or not text.strip():
        return []
    
    suggestions = []
    
    # 正则表达式：匹配大写开头的单词或短语
    # 匹配模式：大写字母开头，后跟小写字母、空格、连字符、单引号等
    # 例如：Waikiki, Na Pali, Oahu, Haleakala
    pattern = r'\b[A-Z][a-z]+(?:\s+[A-Z][a-z]+)*(?:[\'\-][a-z]+)?\b'
    
    # 查找所有匹配的单词
    matches = list(re.finditer(pattern, text))
    
    for match in matches:
        original_word = match.group()
        start_pos, end_pos = match.span()
        
        print(f"Checking: [{original_word}]", flush=True)
        sys.stdout.flush()
        
        # 清理单词：去掉标点，转小写
        clean_word = _clean_word(original_word)
        
        # 直接查询字典
        if clean_word in dict_agent.cache:
            correct_word = dict_agent.cache[clean_word]
            
            # 只有当文档里的原词与字典里的正确拼写不一致时，才加入修改建议列表
            # 如果文档里已经是正确的拼写，则跳过
            if original_word != correct_word:
                # 检查是否真的需要替换（可能只是大小写不同，但变音符号不同）
                if original_word.lower() != correct_word.lower() or _has_diacritics_difference(original_word, correct_word):
                    # 保留原文的大小写格式（Title Case）
                    if _is_title_case(original_word):
                        correct_word = _to_title_case(correct_word)
                    
                    # 获取上下文（整句或整段）
                    context = _get_context(text, start_pos, end_pos)
                    
                    # 创建建议对象
                    suggestion = {
                        'original': original_word,
                        'suggestion': correct_word,
                        'context': context,
                        'location': {
                            **location,
                            'text_position': start_pos,
                            'text_length': len(original_word)
                        }
                    }
                    suggestions.append(suggestion)
                    print(f"  -> 建议修改: '{original_word}' -> '{correct_word}'", flush=True)
                    sys.stdout.flush()
                else:
                    print(f"  -> 跳过（已正确）: '{original_word}'", flush=True)
                    sys.stdout.flush()
            else:
                print(f"  -> 跳过（已正确）: '{original_word}'", flush=True)
                sys.stdout.flush()
        else:
            # 字典中找不到，跳过
            print(f"  -> 跳过（不在词库中）: '{original_word}'", flush=True)
            sys.stdout.flush()
    
    return suggestions


def _clean_word(word):
    """
    清理单词：去掉标点，转小写
    
    Args:
        word: 原始单词
        
    Returns:
        清理后的单词（小写，无标点）
    """
    if not word:
        return ""
    
    # 转为小写
    word = word.lower()
    
    # 移除标点符号（保留字母、数字、空格、连字符、单引号）
    # 使用正则表达式移除所有非字母、非空格、非连字符、非单引号的字符
    word = re.sub(r'[^a-z\s\-\']+', '', word)
    
    # 去除首尾空格
    word = word.strip()
    
    return word


def _get_context(text, start_pos, end_pos, context_length=100):
    """
    获取单词的上下文（整句或指定长度的文本）
    
    Args:
        text: 完整文本
        start_pos: 单词开始位置
        end_pos: 单词结束位置
        context_length: 上下文长度（字符数）
        
    Returns:
        str: 上下文文本
    """
    # 尝试找到句子的开始和结束
    sentence_start = max(0, start_pos - context_length)
    sentence_end = min(len(text), end_pos + context_length)
    
    # 尝试找到句号、问号、感叹号作为句子边界
    for i in range(start_pos, max(0, start_pos - 200), -1):
        if text[i] in '.!?\n':
            sentence_start = i + 1
            break
    
    for i in range(end_pos, min(len(text), end_pos + 200)):
        if text[i] in '.!?\n':
            sentence_end = i
            break
    
    context = text[sentence_start:sentence_end].strip()
    
    # 如果上下文太短，使用固定长度
    if len(context) < 20:
        context_start = max(0, start_pos - 50)
        context_end = min(len(text), end_pos + 50)
        context = text[context_start:context_end].strip()
    
    return context


def apply_changes(file_path, approved_changes):
    """
    应用审核通过的修改列表到文件
    
    Args:
        file_path: 文件路径
        approved_changes: 审核通过的修改列表（从 scan_docx 或 scan_pptx 返回的建议中筛选）
        
    Returns:
        Document 或 Presentation 对象（修改后的文件对象）
    """
    if not approved_changes:
        # 如果没有修改，直接打开并返回
        if file_path.lower().endswith('.docx'):
            return Document(file_path)
        elif file_path.lower().endswith('.pptx'):
            return Presentation(file_path)
        else:
            raise ValueError(f"不支持的文件格式: {file_path}")
    
    # 按文件路径分组
    changes_by_file = {}
    for change in approved_changes:
        file_path_key = change['location']['file_path']
        if file_path_key not in changes_by_file:
            changes_by_file[file_path_key] = []
        changes_by_file[file_path_key].append(change)
    
    # 处理当前文件
    if file_path not in changes_by_file:
        # 如果没有修改，直接打开并返回
        if file_path.lower().endswith('.docx'):
            return Document(file_path)
        elif file_path.lower().endswith('.pptx'):
            return Presentation(file_path)
    
    file_changes = changes_by_file[file_path]
    
    # 根据文件类型选择处理函数
    if file_path.lower().endswith('.docx'):
        return _apply_changes_docx(file_path, file_changes)
    elif file_path.lower().endswith('.pptx'):
        return _apply_changes_pptx(file_path, file_changes)
    else:
        raise ValueError(f"不支持的文件格式: {file_path}")


def _apply_changes_docx(file_path, changes):
    """应用修改到 Word 文档"""
    doc = Document(file_path)
    
    # 按位置分组修改（按段落索引或表格位置）
    changes_by_location = {}
    for change in changes:
        loc = change['location']
        if loc['type'] == 'paragraph':
            key = ('paragraph', loc['paragraph_index'])
        elif loc['type'] == 'table_cell':
            key = ('table_cell', loc['table_index'], loc['row_index'], loc['cell_index'], loc['paragraph_index'])
        else:
            continue
        
        if key not in changes_by_location:
            changes_by_location[key] = []
        changes_by_location[key].append(change)
    
    # 处理段落修改
    for key, changes_list in changes_by_location.items():
        if key[0] == 'paragraph':
            para_idx = key[1]
            if para_idx < len(doc.paragraphs):
                paragraph = doc.paragraphs[para_idx]
                _apply_changes_to_text(paragraph, changes_list, is_paragraph=True)
        
        elif key[0] == 'table_cell':
            table_idx, row_idx, cell_idx, para_idx = key[1], key[2], key[3], key[4]
            if table_idx < len(doc.tables):
                table = doc.tables[table_idx]
                if row_idx < len(table.rows):
                    row = table.rows[row_idx]
                    if cell_idx < len(row.cells):
                        cell = row.cells[cell_idx]
                        if para_idx < len(cell.paragraphs):
                            paragraph = cell.paragraphs[para_idx]
                            _apply_changes_to_text(paragraph, changes_list, is_paragraph=True)
    
    return doc


def _apply_changes_pptx(file_path, changes):
    """应用修改到 PowerPoint 文档"""
    prs = Presentation(file_path)
    
    # 按位置分组修改
    changes_by_location = {}
    for change in changes:
        loc = change['location']
        if loc['type'] == 'slide_text':
            key = ('slide_text', loc['slide_index'], loc['shape_index'], loc['paragraph_index'])
        elif loc['type'] == 'slide_table_cell':
            key = ('slide_table_cell', loc['slide_index'], loc['shape_index'], loc['row_index'], loc['cell_index'])
        else:
            continue
        
        if key not in changes_by_location:
            changes_by_location[key] = []
        changes_by_location[key].append(change)
    
    # 处理修改
    for key, changes_list in changes_by_location.items():
        if key[0] == 'slide_text':
            slide_idx, shape_idx, para_idx = key[1], key[2], key[3]
            if slide_idx < len(prs.slides):
                slide = prs.slides[slide_idx]
                if shape_idx < len(slide.shapes):
                    shape = slide.shapes[shape_idx]
                    if hasattr(shape, "text_frame"):
                        if para_idx < len(shape.text_frame.paragraphs):
                            paragraph = shape.text_frame.paragraphs[para_idx]
                            _apply_changes_to_text(paragraph, changes_list, is_paragraph=False)
        
        elif key[0] == 'slide_table_cell':
            slide_idx, shape_idx, row_idx, cell_idx = key[1], key[2], key[3], key[4]
            if slide_idx < len(prs.slides):
                slide = prs.slides[slide_idx]
                if shape_idx < len(slide.shapes):
                    shape = slide.shapes[shape_idx]
                    if hasattr(shape, "table"):
                        if row_idx < len(shape.table.rows):
                            row = shape.table.rows[row_idx]
                            if cell_idx < len(row.cells):
                                cell = row.cells[cell_idx]
                                # PowerPoint 表格单元格直接设置文本
                                cell_text = cell.text
                                for change in sorted(changes_list, key=lambda x: x['location']['text_position'], reverse=True):
                                    original = change['original']
                                    suggestion = change['suggestion']
                                    pos = change['location']['text_position']
                                    if pos < len(cell_text) and cell_text[pos:pos+len(original)] == original:
                                        cell_text = cell_text[:pos] + suggestion + cell_text[pos+len(original):]
                                cell.text = cell_text
    
    return prs


def _apply_changes_to_text(text_element, changes_list, is_paragraph=True):
    """
    将修改应用到文本元素（段落或 PowerPoint 段落）
    
    Args:
        text_element: 段落对象（docx.paragraph 或 pptx.text_frame.paragraph）
        changes_list: 修改列表（按位置从后往前排序）
        is_paragraph: 是否为 Word 段落（True）或 PowerPoint 段落（False）
    """
    # 获取原始文本
    original_text = text_element.text
    
    # 按位置从后往前排序，避免索引偏移
    sorted_changes = sorted(changes_list, key=lambda x: x['location']['text_position'], reverse=True)
    
    # 应用修改
    modified_text = original_text
    for change in sorted_changes:
        original = change['original']
        suggestion = change['suggestion']
        pos = change['location']['text_position']
        
        # 验证位置是否匹配
        if pos < len(modified_text) and modified_text[pos:pos+len(original)] == original:
            modified_text = modified_text[:pos] + suggestion + modified_text[pos+len(original):]
    
    # 更新文本
    if is_paragraph:
        # Word 段落：保留格式
        if text_element.runs:
            first_run = text_element.runs[0]
            text_element.clear()
            new_run = text_element.add_run(modified_text)
            # 复制格式
            if first_run.font:
                if first_run.font.name:
                    new_run.font.name = first_run.font.name
                if first_run.font.size:
                    new_run.font.size = first_run.font.size
                if first_run.font.bold is not None:
                    new_run.font.bold = first_run.font.bold
                if first_run.font.italic is not None:
                    new_run.font.italic = first_run.font.italic
        else:
            text_element.clear()
            text_element.add_run(modified_text)
    else:
        # PowerPoint 段落
        text_element.clear()
        run = text_element.add_run()
        run.text = modified_text


def _is_title_case(text):
    """检查文本是否为 Title Case"""
    words = text.split()
    if not words:
        return False
    
    for word in words:
        word_clean = re.sub(r'[^\w]', '', word)
        if word_clean and not (word_clean[0].isupper() and word_clean[1:].islower()):
            return False
    return True


def _to_title_case(text):
    """将文本转换为 Title Case"""
    words = text.split()
    result = []
    for word in words:
        if word:
            first_letter_idx = None
            for i, char in enumerate(word):
                if char.isalpha():
                    first_letter_idx = i
                    break
            
            if first_letter_idx is not None:
                word_title = word[:first_letter_idx] + word[first_letter_idx].upper() + word[first_letter_idx+1:].lower()
                result.append(word_title)
            else:
                result.append(word)
    
    return ' '.join(result)


def _has_diacritics_difference(text1, text2):
    """检查两个文本是否有变音符号的差异"""
    def strip_diacritics(t):
        mapping = {
            "Ā": "A", "ā": "a",
            "Ē": "E", "ē": "e",
            "Ī": "I", "ī": "i",
            "Ō": "O", "ō": "o",
            "Ū": "U", "ū": "u",
            "ʻ": "", "'": "", "'": ""
        }
        return "".join(mapping.get(c, c) for c in t)
    
    return strip_diacritics(text1.lower()) == strip_diacritics(text2.lower()) and text1 != text2


# 保留旧的函数以保持向后兼容（可选）
def process_docx(file_path, dict_agent):
    """旧版函数：直接处理并修改文档（保持向后兼容）"""
    suggestions = scan_docx(file_path, dict_agent)
    if suggestions:
        # 自动应用所有建议
        approved_changes = suggestions
        return apply_changes(file_path, approved_changes)
    else:
        return Document(file_path)


def process_pptx(file_path, dict_agent):
    """旧版函数：直接处理并修改文档（保持向后兼容）"""
    suggestions = scan_pptx(file_path, dict_agent)
    if suggestions:
        # 自动应用所有建议
        approved_changes = suggestions
        return apply_changes(file_path, approved_changes)
    else:
        return Presentation(file_path)


if __name__ == '__main__':
    import sys
    import os
    
    if len(sys.argv) < 2:
        print("用法: python file_processor.py <文件路径>")
        print("示例: python file_processor.py document.docx")
        print("示例: python file_processor.py presentation.pptx")
        sys.exit(1)
    
    file_path = sys.argv[1]
    
    if not os.path.exists(file_path):
        print(f"错误: 文件不存在: {file_path}")
        sys.exit(1)
    
    # 创建字典代理
    dict_agent = HawaiianDict()
    
    # 使用旧版函数（保持向后兼容）
    if file_path.lower().endswith('.docx'):
        doc = process_docx(file_path, dict_agent)
        output_path = file_path.replace('.docx', '_corrected.docx')
        doc.save(output_path)
        print(f"已保存修正后的文档到: {output_path}")
    elif file_path.lower().endswith('.pptx'):
        prs = process_pptx(file_path, dict_agent)
        output_path = file_path.replace('.pptx', '_corrected.pptx')
        prs.save(output_path)
        print(f"已保存修正后的演示文稿到: {output_path}")
    else:
        print(f"错误: 不支持的文件格式。请使用 .docx 或 .pptx 文件")
        sys.exit(1)
