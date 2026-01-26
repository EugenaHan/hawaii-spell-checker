#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import streamlit as st
import tempfile
import os
import re
from file_processor import scan_docx, scan_pptx, scan_excel, apply_changes, process_text_content
from hawaiian_dict import HawaiianDict

# 页面配置
st.set_page_config(
    page_title="Mālama 'Ōlelo | Official Spell Checker",
    page_icon="🌺",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ========== 全局 CSS 样式注入 (HTA Official Style) ==========
st.markdown("""
<style>
    /* 隐藏 Streamlit 默认的 header 和 footer */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    /* 不隐藏 header，因为它可能影响侧边栏布局 */
    /* header {visibility: hidden;} */
    
    /* 自定义 Header */
    .custom-header {
        background-color: #1A1A1A;
        color: white;
        padding: 1rem 2rem;
        margin: 0;
        margin-bottom: 2rem;
        font-size: 1.5rem;
        font-weight: 600;
        border-bottom: 3px solid #2E5A35;
        width: 100%;
        box-sizing: border-box;
    }
    
    /* 主容器背景 */
    .main .block-container {
        padding-top: 1rem;
        padding-bottom: 2rem;
        background-color: #F4F4F4;
    }
    
    /* 页面标题样式 */
    h1 {
        color: #2E5A35;
        font-weight: 700;
        margin-bottom: 0.5rem;
    }
    
    /* 卡片样式 (专业、官方) */
    .correction-card {
        background-color: #FFFFFF;
        border: 1px solid #E0E0E0;
        border-left: 6px solid #2E5A35;
        border-radius: 8px;
        padding: 1.5rem;
        margin-bottom: 1.5rem;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    
    .correction-card:hover {
        box-shadow: 0 4px 8px rgba(0,0,0,0.15);
    }
    
    /* 错误词高亮 */
    .error-word {
        background-color: #d32f2f;
        color: white;
        padding: 2px 6px;
        border-radius: 4px;
        font-weight: 600;
    }
    
    /* 建议词高亮 */
    .suggestion-word {
        color: #2E5A35;
        font-weight: bold;
        font-size: 1.1em;
    }
    
    /* 文本输入框样式 */
    .stTextArea textarea {
        border: 2px solid #E0E0E0;
        border-radius: 6px;
        background-color: #FFFFFF;
    }
    
    .stTextArea textarea:focus {
        border-color: #2E5A35;
        box-shadow: 0 0 0 3px rgba(46, 90, 53, 0.1);
    }
    
    /* 按钮样式 (HTA Forest Green) */
    .stButton > button {
        background-color: #2E5A35;
        color: white;
        border: none;
        border-radius: 6px;
        padding: 0.75rem 2rem;
        font-weight: 600;
        transition: background-color 0.3s ease;
    }
    
    .stButton > button:hover {
        background-color: #1e3d23;
    }
    
    /* 输出容器 */
    .output-container {
        background-color: #FFFFFF;
        border: 2px solid #E0E0E0;
        border-radius: 6px;
        padding: 1.5rem;
        min-height: 400px;
        line-height: 1.8;
    }
    
    /* 差异高亮样式 (更优雅) */
    .diff-removed {
        color: #666;
        text-decoration: line-through;
        background-color: #f5f5f5;
        padding: 2px 4px;
        border-radius: 3px;
    }
    
    .diff-added {
        color: #2E5A35;
        font-weight: bold;
        background-color: #e8f5e9;
        padding: 2px 4px;
        border-radius: 3px;
    }
    
    /* 标签页样式 */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0;
        border-bottom: 2px solid #E0E0E0;
    }
    
    .stTabs [data-baseweb="tab"] {
        border-radius: 0;
        padding: 0.75rem 1.5rem;
        color: #666;
        font-weight: 500;
    }
    
    .stTabs [aria-selected="true"] {
        color: #2E5A35;
        border-bottom: 3px solid #2E5A35;
    }
    
    /* 侧边栏样式 - 完全移除干预，让 Streamlit 使用默认样式 */
    /* 不添加任何侧边栏相关的 CSS，让 Streamlit 自己处理 */
    
    /* 页脚样式 */
    .footer {
        text-align: center;
        padding: 2rem 0;
        margin-top: 3rem;
        color: #666;
        font-size: 0.9rem;
        border-top: 1px solid #E0E0E0;
    }
    
    .footer strong {
        color: #2E5A35;
        font-weight: 600;
    }
    
    /* 统计信息 */
    .stat-info {
        background-color: #2E5A35;
        color: white;
        padding: 1rem;
        border-radius: 6px;
        text-align: center;
        margin: 1rem 0;
    }
    
    /* 上下文句子样式 */
    .context-sentence {
        font-size: 1.05rem;
        line-height: 1.8;
        color: #333;
        margin-bottom: 1rem;
    }
    
    /* 修正公式样式 */
    .correction-formula {
        display: flex;
        align-items: center;
        gap: 0.5rem;
        font-size: 1.1rem;
        margin: 1rem 0;
        padding: 0.75rem;
        background-color: #f9f9f9;
        border-radius: 6px;
    }
    
    /* 针对下载按钮的特定样式（红色长条） */
    [data-testid="stDownloadButton"] button {
        background-color: #D32F2F !important; /* 醒目的红色 */
        color: white !important;
        border: none !important;
        width: 100% !important; /* 让按钮变成全宽长条 */
        padding: 12px 20px !important;
        font-weight: bold !important;
        font-size: 1rem !important;
        border-radius: 8px !important;
        transition: background-color 0.3s ease;
        box-shadow: 0 2px 4px rgba(211, 47, 47, 0.3) !important;
    }
    
    [data-testid="stDownloadButton"] button:hover {
        background-color: #B71C1C !important; /* 悬停时变深红 */
        color: white !important;
        box-shadow: 0 4px 8px rgba(211, 47, 47, 0.4) !important;
    }
    
    /* 针对"确认修改并生成文档"按钮的红色样式 */
    /* 覆盖所有 primary 按钮的默认绿色，改为红色 */
    /* 使用多种选择器确保覆盖 Streamlit 的所有按钮变体 */
    .stButton > button[kind="primary"],
    button[kind="primary"],
    .stButton button[data-baseweb="button"],
    div[data-testid="stButton"] > button {
        background-color: #D32F2F !important; /* 醒目的红色 */
        color: white !important;
        border: none !important;
        width: 100% !important; /* 让按钮变成全宽长条 */
        padding: 12px 20px !important;
        font-weight: bold !important;
        font-size: 1rem !important;
        border-radius: 8px !important;
        transition: background-color 0.3s ease !important;
        box-shadow: 0 2px 4px rgba(211, 47, 47, 0.3) !important;
    }
    
    .stButton > button[kind="primary"]:hover,
    button[kind="primary"]:hover,
    .stButton button[data-baseweb="button"]:hover,
    div[data-testid="stButton"] > button:hover {
        background-color: #B71C1C !important; /* 悬停时变深红 */
        color: white !important;
        box-shadow: 0 4px 8px rgba(211, 47, 47, 0.4) !important;
    }
    
    /* 但是要排除下载按钮（下载按钮有自己的样式） */
    [data-testid="stDownloadButton"] button {
        /* 下载按钮样式已在上面定义，这里不需要覆盖 */
    }
    
    /* st.code 样式优化 (DeepL 风格) */
    .stCodeBlock {
        background-color: #FFFFFF !important;
        border: 1px solid #E0E0E0 !important;
        border-radius: 6px !important;
        padding: 1rem !important;
        box-shadow: none !important;
    }
    
    .stCodeBlock code {
        background-color: transparent !important;
        color: #333 !important;
        font-family: inherit !important;
        font-size: 1rem !important;
        line-height: 1.8 !important;
        padding: 0 !important;
        border: none !important;
    }
    
    /* 高亮样式 (DeepL 风格) */
    .correction-highlight {
        color: #2E5A35;
        font-weight: bold;
        background-color: #e8f5e9;
        border-bottom: 2px solid #2E5A35;
        padding: 2px 4px;
        border-radius: 3px;
    }
</style>
""", unsafe_allow_html=True)

# ========== 自定义 Header ==========
st.markdown("""
<div class="custom-header">
    Mālama 'Ōlelo | Official Spell Checker
</div>
""", unsafe_allow_html=True)

# 页面标题
try:
    st.title("夏威夷语拼写自动纠错工具")
    st.markdown("基于官方词库 (maemae-hawaiian-list.docx) 的拼写检查服务")
    st.markdown("---")
except Exception as e:
    st.error(f"页面渲染错误: {e}")
    import traceback
    st.code(traceback.format_exc())

# ========== 初始化 session state ==========
# Tab 1 (文档模式) 相关状态
if 'dict_agent' not in st.session_state:
    st.session_state.dict_agent = None

if 'current_state' not in st.session_state:
    st.session_state.current_state = 'upload'

if 'uploaded_file_path' not in st.session_state:
    st.session_state.uploaded_file_path = None

if 'uploaded_filename' not in st.session_state:
    st.session_state.uploaded_filename = None

if 'detected_errors' not in st.session_state:
    st.session_state.detected_errors = []

if 'approved_changes' not in st.session_state:
    st.session_state.approved_changes = []

if 'processed_file' not in st.session_state:
    st.session_state.processed_file = None

if 'processed_filename' not in st.session_state:
    st.session_state.processed_filename = None

if 'file_type' not in st.session_state:
    st.session_state.file_type = None

if 'excel_processed_bytes' not in st.session_state:
    st.session_state.excel_processed_bytes = None

# Tab 2 (实时文本模式) 相关状态
if 'input_text' not in st.session_state:
    st.session_state.input_text = ""

if 'text_correction_data' not in st.session_state:
    st.session_state.text_correction_data = None  # 存储 (corrected_text, changes) 元组

# 初始化字典代理
if st.session_state.dict_agent is None:
    try:
        with st.spinner("正在加载字典..."):
            st.session_state.dict_agent = HawaiianDict()
            st.session_state.dict_loaded = True
    except Exception as e:
        st.error(f"❌ 字典加载失败: {e}")
        st.session_state.dict_loaded = False
        import traceback
        st.code(traceback.format_exc())
        st.stop()  # 如果字典加载失败，停止应用


def reset_document_state():
    """重置文档处理状态"""
    st.session_state.current_state = 'upload'
    st.session_state.uploaded_file_path = None
    st.session_state.uploaded_filename = None
    st.session_state.detected_errors = []
    st.session_state.approved_changes = []
    st.session_state.processed_file = None
    st.session_state.processed_filename = None
    st.session_state.file_type = None
    st.session_state.excel_processed_bytes = None


def calculate_accepted_changes():
    """
    动态计算 Tab 1 中已采纳的修改数量
    遍历所有以 doc_toggle_ 开头的 session_state key
    """
    count = sum(
        1 for k, v in st.session_state.items() 
        if k.startswith('doc_toggle_') and v is True
    )
    return count


def reconstruct_text_with_multiselect(original_text, changes, options, selected_tags):
    """
    根据 multiselect 的选择，动态重组文本，生成 clean_text 和 rich_html 两个版本
    
    Args:
        original_text: 原始文本
        changes: 修改记录列表
        options: multiselect 选项列表
        selected_tags: 用户选中的选项列表
        
    Returns:
        tuple: (clean_text, rich_html)
    """
    if not original_text or not changes:
        html_text = original_text.replace('\n', '<br>') if original_text else ""
        return original_text or "", html_text
    
    # 创建选中修改的索引集合（用于快速查找）
    selected_indices = set()
    for tag in selected_tags:
        # 从 tag 中提取位置信息，例如 "Waikiki -> Waikīkī (Pos: 12)"
        try:
            if "(Pos:" in tag:
                pos_str = tag.split("(Pos:")[1].strip().rstrip(")")
                pos = int(pos_str)
                # 找到对应的 change
                for idx, change in enumerate(changes):
                    if isinstance(change, dict) and change.get('index') == pos:
                        selected_indices.add(idx)
                        break
        except (ValueError, IndexError):
            continue
    
    # 按位置从后往前排序，避免索引偏移
    sorted_changes = sorted(changes, key=lambda x: x.get('index', 0), reverse=True)
    
    clean_text = original_text
    rich_html_parts = []
    last_pos = len(original_text)
    
    # 从后往前处理，构建 rich_html
    for change in sorted_changes:
        if not isinstance(change, dict):
            continue
        
        original = change.get('original', '')
        suggestion = change.get('suggestion', '')
        index = change.get('index', -1)
        
        if not original or not suggestion or index < 0:
            continue
        
        # 找到原始 changes 列表中的索引
        try:
            original_index = changes.index(change)
        except ValueError:
            continue
        
        # 检查是否被选中
        is_selected = original_index in selected_indices
        
        # 处理 rich_html（从后往前）
        if index + len(original) < last_pos:
            # 添加中间的文本
            text_segment = original_text[index + len(original):last_pos]
            text_segment = text_segment.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            text_segment = text_segment.replace('\n', '<br>')
            rich_html_parts.insert(0, text_segment)
        
        # 添加修改标记
        if is_selected:
            # 被采纳：显示新词（绿色高亮）
            original_escaped = original.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            suggestion_escaped = suggestion.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            rich_html_parts.insert(0, f'<span class="correction-highlight">{suggestion_escaped}</span>')
        else:
            # 被拒绝：显示原词
            original_escaped = original.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            rich_html_parts.insert(0, original_escaped)
        
        last_pos = index
    
    # 添加剩余文本
    if last_pos > 0:
        text_segment = original_text[:last_pos]
        text_segment = text_segment.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        text_segment = text_segment.replace('\n', '<br>')
        rich_html_parts.insert(0, text_segment)
    
    rich_html = ''.join(rich_html_parts)
    
    # 处理 clean_text（从后往前替换）
    for change in sorted_changes:
        if not isinstance(change, dict):
            continue
        
        original = change.get('original', '')
        suggestion = change.get('suggestion', '')
        index = change.get('index', -1)
        
        if not original or not suggestion or index < 0:
            continue
        
        try:
            original_index = changes.index(change)
        except ValueError:
            continue
        
        # 检查是否被选中
        is_selected = original_index in selected_indices
        
        if is_selected:
            # 验证位置并替换
            if index < len(clean_text) and clean_text[index:index+len(original)] == original:
                # 检查单词边界
                is_at_word_boundary = (
                    (index == 0 or not clean_text[index-1].isalnum()) and
                    (index + len(original) >= len(clean_text) or not clean_text[index + len(original)].isalnum())
                )
                
                if is_at_word_boundary:
                    clean_text = clean_text[:index] + suggestion + clean_text[index+len(original):]
    
    return clean_text, rich_html


def reconstruct_text_robust(original_text, changes, session_state):
    """
    鲁棒的重组文本函数：根据用户在 toggle 中的选择，动态重组文本
    
    Args:
        original_text: 原始文本
        changes: 修改记录列表
        session_state: Streamlit session_state 对象
        
    Returns:
        str: 重组后的文本
    """
    if not original_text or not changes:
        return original_text or ""
    
    # 按位置从后往前排序，避免索引偏移
    sorted_changes = sorted(changes, key=lambda x: x.get('index', 0), reverse=True)
    
    result_text = original_text
    
    for i, change in enumerate(sorted_changes):
        # 安全检查
        if not isinstance(change, dict):
            continue
        
        original = change.get('original', '')
        suggestion = change.get('suggestion', '')
        index = change.get('index', -1)
        
        # 验证数据有效性
        if not original or not suggestion or index < 0:
            continue
        
        # 找到原始 changes 列表中的索引
        try:
            original_index = changes.index(change)
        except ValueError:
            continue
        
        # 检查对应的 toggle 状态（默认为 True）
        toggle_key = f"txt_toggle_{original_index}"
        is_accepted = session_state.get(toggle_key, True)
        
        if is_accepted:
            # 用户选择了应用此修改
            # 转义特殊字符用于正则表达式
            escaped_original = re.escape(original)
            
            # 使用单词边界匹配
            pattern = r'\b' + escaped_original + r'\b'
            
            # 替换（只替换第一个匹配，因为我们已经按位置排序了）
            # 但为了更精确，我们使用位置信息
            if index < len(result_text) and index >= 0:
                # 验证位置是否匹配
                if result_text[index:index+len(original)] == original:
                    # 检查单词边界
                    is_at_word_boundary = (
                        (index == 0 or not result_text[index-1].isalnum()) and
                        (index + len(original) >= len(result_text) or not result_text[index + len(original)].isalnum())
                    )
                    
                    if is_at_word_boundary:
                        # 替换文本
                        result_text = result_text[:index] + suggestion + result_text[index+len(original):]
    
    return result_text


def build_diff_html(original_text, corrected_text, changes):
    """
    构建带差异高亮的 HTML 字符串（优雅样式）
    
    Args:
        original_text: 原始文本
        corrected_text: 纠错后文本
        changes: 修改记录列表
        
    Returns:
        str: HTML 字符串
    """
    if not changes:
        # 没有修改，直接返回纠错后的文本（转义 HTML）
        html_text = corrected_text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        return html_text.replace('\n', '<br>')
    
    # 在原文基础上标记修改
    html_parts = []
    last_pos = 0
    
    # 按位置从前往后排序
    sorted_changes = sorted(changes, key=lambda x: x['index'])
    
    for change in sorted_changes:
        original = change['original']
        suggestion = change['suggestion']
        index = change['index']
        
        # 添加修改前的文本（转义 HTML 特殊字符）
        if index > last_pos:
            text_segment = original_text[last_pos:index]
            # 转义 HTML 特殊字符
            text_segment = text_segment.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            text_segment = text_segment.replace('\n', '<br>')
            html_parts.append(text_segment)
        
        # 添加修改标记：删除线 + 新增（优雅样式）
        original_escaped = original.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        suggestion_escaped = suggestion.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        
        removed_span = f'<span class="diff-removed">{original_escaped}</span>'
        added_span = f'<span class="diff-added">{suggestion_escaped}</span>'
        html_parts.append(f'{removed_span} {added_span}')
        
        last_pos = index + len(original)
    
    # 添加剩余文本
    if last_pos < len(original_text):
        text_segment = original_text[last_pos:]
        text_segment = text_segment.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        text_segment = text_segment.replace('\n', '<br>')
        html_parts.append(text_segment)
    
    return ''.join(html_parts)


# ========== 主界面：使用 Tabs ==========
tab1, tab2 = st.tabs(["📄 批量文档审核", "✍️ 实时文本纠错"])

# ========== Tab 1: 批量文档审核 ==========
with tab1:
    st.subheader("批量文档审核")
    st.markdown("上传 Word、PowerPoint 或 Excel 文档，系统将自动检测并修正夏威夷地名拼写。")
    
    # 状态1：上传页
    if st.session_state.current_state == 'upload':
        st.markdown("### 上传文件")
        
        uploaded_file = st.file_uploader(
            "请选择要处理的文件",
            type=['docx', 'pptx', 'xlsx'],
            help="支持 .docx (Word)、.pptx (PowerPoint) 和 .xlsx (Excel) 格式",
            key="doc_uploader"
        )
        
        if uploaded_file is not None:
            st.info(f"✅ 已选择文件: **{uploaded_file.name}** (大小: {uploaded_file.size / 1024:.2f} KB)")
            
            if st.button("开始扫描", type="primary", use_container_width=True):
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                try:
                    # 创建临时文件
                    with tempfile.NamedTemporaryFile(delete=False, suffix=f".{uploaded_file.name.split('.')[-1]}") as tmp_file:
                        tmp_file.write(uploaded_file.getvalue())
                        tmp_file_path = tmp_file.name
                    
                    st.session_state.uploaded_file_path = tmp_file_path
                    st.session_state.uploaded_filename = uploaded_file.name
                    
                    status_text.text("正在扫描文档...")
                    progress_bar.progress(30)
                    
                    # 根据文件类型扫描
                    file_ext = uploaded_file.name.split('.')[-1].lower()
                    
                    if file_ext == 'docx':
                        suggestions = scan_docx(tmp_file_path, st.session_state.dict_agent)
                        st.session_state.file_type = 'docx'
                    elif file_ext == 'pptx':
                        suggestions = scan_pptx(tmp_file_path, st.session_state.dict_agent)
                        st.session_state.file_type = 'pptx'
                    elif file_ext == 'xlsx':
                        # Excel 文件：scan_excel 返回 (processed_file_bytes, detected_errors)
                        processed_bytes, suggestions = scan_excel(tmp_file_path, st.session_state.dict_agent)
                        st.session_state.file_type = 'xlsx'
                        st.session_state.excel_processed_bytes = processed_bytes
                    else:
                        st.error("不支持的文件格式")
                        progress_bar.empty()
                        status_text.empty()
                        st.stop()
                    
                    progress_bar.progress(90)
                    status_text.text("扫描完成！")
                    progress_bar.progress(100)
                    
                    st.session_state.detected_errors = suggestions
                    st.session_state.current_state = 'review'
                    
                    st.success(f"✅ 扫描完成！发现 {len(suggestions)} 个潜在拼写错误")
                    st.rerun()
                    
                except Exception as e:
                    st.error(f"❌ 扫描文件时出错: {str(e)}")
                    import traceback
                    with st.expander("错误详情"):
                        st.code(traceback.format_exc())
                finally:
                    progress_bar.empty()
                    status_text.empty()
    
    # 状态2：审核页（上下文沉浸式展示）
    elif st.session_state.current_state == 'review':
        st.markdown("### 审核修改建议")
        
        if len(st.session_state.detected_errors) == 0:
            st.info("✅ 未发现需要修正的拼写。文档可以直接使用。")
            
            if st.button("返回上传", use_container_width=True):
                reset_document_state()
                st.rerun()
        else:
            st.markdown(f"**发现 {len(st.session_state.detected_errors)} 个潜在拼写错误，请审核以下修改建议：**")
            
            # 遍历每个错误，生成上下文沉浸式卡片
            approved_indices = []
            
            for idx, error in enumerate(st.session_state.detected_errors):
                context = error['context']
                original = error['original']
                suggestion = error['suggestion']
                
                # 在上下文中高亮错误词（红色背景，白色文字）
                highlighted_context = context.replace(
                    original,
                    f'<span class="error-word">{original}</span>'
                )
                
                # 构建卡片 HTML
                card_html = f"""
                <div class="correction-card">
                    <div class="context-sentence">
                        {highlighted_context}
                    </div>
                    <div class="correction-formula">
                        <span>❌</span>
                        <span style="color:#d32f2f; font-weight:600;">{original}</span>
                        <span>➡️</span>
                        <span class="suggestion-word">✅ {suggestion}</span>
                    </div>
                </div>
                """
                
                st.markdown(card_html, unsafe_allow_html=True)
                
                # 在卡片右侧放置 toggle（使用列布局）
                col1, col2 = st.columns([4, 1])
                with col1:
                    st.markdown("")  # 占位
                with col2:
                    # 使用 doc_toggle_ 前缀，便于动态计数
                    # 初始化默认值：如果 toggle 不存在，默认为 True
                    toggle_key = f"doc_toggle_{idx}"
                    
                    # 只在第一次初始化时设置默认值
                    if toggle_key not in st.session_state:
                        st.session_state[toggle_key] = True
                    
                    # Streamlit 的 toggle 会自动更新 session_state，不需要手动设置
                    approved = st.toggle(
                        "应用此修改",
                        value=st.session_state[toggle_key],
                        key=toggle_key
                    )
                
                if approved:
                    approved_indices.append(idx)
                
                st.markdown("---")
            
            # ========== 关键修复：在渲染所有 Toggle 之后，动态计算已采纳的修改数量 ==========
            # 计算已采纳的数量
            # 逻辑：遍历 session_state，找到所有以 'doc_toggle_' 开头的键，统计值为 True 的个数
            accepted_count = sum(
                1 for k, v in st.session_state.items() 
                if k.startswith('doc_toggle_') and v is True
            )
            total_errors = len(st.session_state['detected_errors'])
            
            # 初始化默认值处理：如果计算出的 accepted_count 为 0 且刚刚完成扫描
            # 说明还没有任何 toggle 被设置，默认全部采纳
            if accepted_count == 0 and total_errors > 0:
                # 检查是否有任何 doc_toggle_ 键存在
                has_any_toggle = any(k.startswith('doc_toggle_') for k in st.session_state.keys())
                if not has_any_toggle:
                    # 如果没有任何 toggle 键，说明是第一次加载，默认全部采纳
                    accepted_count = total_errors
                    # 初始化所有 toggle 为 True
                    for idx in range(total_errors):
                        st.session_state[f"doc_toggle_{idx}"] = True
            
            # 统计信息（动态更新）
            st.markdown(f"""
            <div class="stat-info">
                <strong>已采纳 {accepted_count} / {total_errors} 个修改</strong>
            </div>
            """, unsafe_allow_html=True)
            
            # 提交按钮（红色长条样式）
            if st.button("确认修改并生成文档", type="primary", use_container_width=True, key="confirm_changes_button"):
                # 根据 toggle 状态收集已采纳的修改
                final_approved = []
                for idx in range(len(st.session_state.detected_errors)):
                    toggle_key = f"doc_toggle_{idx}"
                    if toggle_key in st.session_state and st.session_state[toggle_key]:
                        final_approved.append(st.session_state.detected_errors[idx])
                
                st.session_state.approved_changes = final_approved
                st.session_state.current_state = 'download'
                st.rerun()
            
            # 返回按钮
            if st.button("返回上传", use_container_width=True):
                reset_document_state()
                st.rerun()
    
    # 状态3：下载页
    elif st.session_state.current_state == 'download':
        st.markdown("### 生成并下载文档")
        
        if st.session_state.approved_changes:
            st.info(f"将应用 {len(st.session_state.approved_changes)} 个修改")
        else:
            st.info("未选择任何修改，将生成原样文档")
        
        # 应用修改
        if st.button("生成文档", type="primary", use_container_width=True):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            try:
                status_text.text("正在应用修改...")
                progress_bar.progress(30)
                
                file_ext = st.session_state.uploaded_filename.split('.')[-1].lower()
                
                if file_ext == 'docx':
                    doc = apply_changes(st.session_state.uploaded_file_path, st.session_state.approved_changes)
                    output_path = st.session_state.uploaded_file_path.replace('.docx', '_corrected.docx')
                    doc.save(output_path)
                    
                    with open(output_path, 'rb') as f:
                        processed_data = f.read()
                    
                    st.session_state.processed_file = processed_data
                    st.session_state.processed_filename = st.session_state.uploaded_filename.replace('.docx', '_corrected.docx')
                    
                elif file_ext == 'pptx':
                    prs = apply_changes(st.session_state.uploaded_file_path, st.session_state.approved_changes)
                    output_path = st.session_state.uploaded_file_path.replace('.pptx', '_corrected.pptx')
                    prs.save(output_path)
                    
                    with open(output_path, 'rb') as f:
                        processed_data = f.read()
                    
                    st.session_state.processed_file = processed_data
                    st.session_state.processed_filename = st.session_state.uploaded_filename.replace('.pptx', '_corrected.pptx')
                
                elif file_ext == 'xlsx':
                    # Excel 文件：scan_excel 已经在内存中修改了文件
                    # 如果用户选择了部分修改，我们需要重新处理
                    # 为了简化，我们使用 scan_excel 返回的字节流（已应用所有检测到的修改）
                    # 注意：这里假设用户想要应用所有检测到的修改
                    # 如果需要支持部分应用，需要修改 scan_excel 函数
                    if st.session_state.excel_processed_bytes is not None:
                        processed_data = st.session_state.excel_processed_bytes.getvalue()
                        st.session_state.processed_file = processed_data
                        st.session_state.processed_filename = st.session_state.uploaded_filename.replace('.xlsx', '_corrected.xlsx')
                    else:
                        # 如果没有预先处理的字节流，重新处理
                        processed_bytes, _ = scan_excel(st.session_state.uploaded_file_path, st.session_state.dict_agent)
                        processed_data = processed_bytes.getvalue()
                        st.session_state.processed_file = processed_data
                        st.session_state.processed_filename = st.session_state.uploaded_filename.replace('.xlsx', '_corrected.xlsx')
                
                progress_bar.progress(90)
                status_text.text("生成完成！")
                progress_bar.progress(100)
                
                # 清理临时输出文件（仅对 docx 和 pptx）
                if file_ext in ['docx', 'pptx']:
                    try:
                        if os.path.exists(output_path):
                            os.unlink(output_path)
                    except:
                        pass
                
                st.success("✅ 文档生成完成！")
                
            except Exception as e:
                st.error(f"❌ 生成文档时出错: {str(e)}")
                import traceback
                with st.expander("错误详情"):
                    st.code(traceback.format_exc())
            finally:
                progress_bar.empty()
                status_text.empty()
        
        # 显示下载按钮
        if st.session_state.processed_file is not None:
            st.markdown("---")
            st.subheader("下载已修正文件")
            
            file_ext = st.session_state.processed_filename.split('.')[-1].lower()
            if file_ext == "docx":
                mime_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            elif file_ext == "pptx":
                mime_type = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            elif file_ext == "xlsx":
                mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            else:
                mime_type = "application/octet-stream"
            
            st.download_button(
                label="下载已修正文件",
                data=st.session_state.processed_file,
                file_name=st.session_state.processed_filename,
                mime=mime_type,
                type="primary",
                use_container_width=True
            )
        
        # 重新开始按钮
        if st.button("重新开始", use_container_width=True):
            # 清理临时文件
            try:
                if st.session_state.uploaded_file_path and os.path.exists(st.session_state.uploaded_file_path):
                    os.unlink(st.session_state.uploaded_file_path)
            except:
                pass
            
            reset_document_state()
            st.rerun()


# ========== Tab 2: 实时文本纠错 (DeepL 极简风格) ==========
with tab2:
    st.subheader("实时文本纠错")
    
    # ========== 布局结构：严格的左右两栏 ==========
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown("### 输入原文")
        input_text = st.text_area(
            "Paste English Text Here",
            height=400,
            placeholder="例如：Welcome to Waikiki beach. Visit Oahu and see the Haleakala volcano.",
            key="input_text"
        )
        
        if st.button("Check", type="primary", use_container_width=True):
            if st.session_state.input_text and st.session_state.input_text.strip():
                try:
                    # 调用后端处理函数
                    corrected_text, changes = process_text_content(
                        st.session_state.input_text,
                        st.session_state.dict_agent
                    )
                    
                    # 存储到 session_state
                    st.session_state.text_correction_data = (corrected_text, changes)
                    
                    # 初始化 multiselect 选项（所有修改默认选中）
                    if changes:
                        options = []
                        for idx, change in enumerate(changes):
                            if isinstance(change, dict):
                                original = change.get('original', '')
                                suggestion = change.get('suggestion', '')
                                index = change.get('index', 0)
                                if original and suggestion:
                                    option_text = f"{original} -> {suggestion} (Pos: {index})"
                                    options.append(option_text)
                        
                        st.session_state.text_multiselect_options = options
                        st.session_state.text_multiselect_selected = options.copy()  # 默认全选
                    
                    st.rerun()
                except Exception as e:
                    st.error(f"❌ 处理文本时出错: {str(e)}")
                    import traceback
                    with st.expander("错误详情"):
                        st.code(traceback.format_exc())
            else:
                st.warning("请输入要纠错的文本")
    
    with col2:
        st.markdown("### 结果与控制")
        
        # 检查是否有数据
        if st.session_state.text_correction_data is not None:
            corrected_text, changes = st.session_state.text_correction_data
            
            if changes and len(changes) > 0:
                # ========== 多选框控制 (The Filter) ==========
                options = st.session_state.get('text_multiselect_options', [])
                default_selected = st.session_state.get('text_multiselect_selected', options)
                
                selected_tags = st.multiselect(
                    "检测到的修改 (点击 x 拒绝修改)",
                    options=options,
                    default=default_selected,
                    key="text_multiselect"
                )
                
                # 更新 session_state
                st.session_state.text_multiselect_selected = selected_tags
                
                # ========== 动态文本重组 ==========
                original_text = st.session_state.input_text
                clean_text, rich_html = reconstruct_text_with_multiselect(
                    original_text, 
                    changes, 
                    options, 
                    selected_tags
                )
                
                # ========== 右侧展示 ==========
                # 1. 带高亮的预览
                st.markdown("**预览：**")
                st.markdown(f'<div class="output-container">{rich_html}</div>', unsafe_allow_html=True)
                
                # 2. 纯净文本（用于复制）
                st.markdown("**纯净结果（点击复制）：**")
                st.code(clean_text, language=None)
                
                # 统计信息
                st.info(f"📊 已采纳 {len(selected_tags)} / {len(changes)} 个修改")
            else:
                # 没有修改
                st.info("✅ 未发现需要修正的拼写")
                st.code(st.session_state.input_text, language=None)
        else:
            # 初始状态提示
            st.markdown("""
            <div class="output-container" style="display:flex; align-items:center; justify-content:center; color:#999;">
                <div style="text-align:center;">
                    <p style="font-size:1.2rem; margin-bottom:0.5rem;">✨</p>
                    <p>在左侧输入文本，点击"Check"按钮查看结果</p>
                </div>
            </div>
            """, unsafe_allow_html=True)


# ========== 侧边栏 ==========
with st.sidebar:
    st.header("关于")
    
    st.markdown("""
    ### 服务说明
    
    本工具基于 **maemae-hawaiian-list.docx** 官方词库，提供夏威夷语拼写自动纠错服务。
    
    ### 功能特性
    
    - 📄 **批量文档审核**：支持 Word、PowerPoint 和 Excel 文档
    - ✍️ **实时文本纠错**：即时检查文本拼写
    - ✅ **官方词库**：基于 HTA 官方拼写对照表
    
    ### 使用流程
    
    1. 上传文档或输入文本
    2. 系统自动检测拼写错误
    3. 审核并确认修改建议
    4. 下载修正后的文档
    
    ---
    
    **Hawaii Tourism Authority**  
    **HTA China Office**
    """)
    
    st.markdown("---")
    
    # 显示当前状态
    st.markdown("### 当前状态")
    
    if st.session_state.current_state == 'upload':
        st.info("📤 **上传文件**")
    elif st.session_state.current_state == 'review':
        st.info("📝 **审核修改**")
        if st.session_state.detected_errors:
            st.metric("检测到的错误", len(st.session_state.detected_errors))
    elif st.session_state.current_state == 'download':
        st.info("📥 **下载文档**")
        if st.session_state.approved_changes:
            st.metric("已批准的修改", len(st.session_state.approved_changes))

# ========== 页脚 ==========
st.markdown("---")
st.markdown("""
<div class="footer">
    <p style="margin: 0;">Developed by <strong>Eugena</strong></p>
</div>
""", unsafe_allow_html=True)
