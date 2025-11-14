#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
手动导出报告为 Word 和 PDF 格式
"""

import sys
import os
import re
from pathlib import Path
from datetime import datetime
from typing import Optional

# 导入 Word 相关的库
try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("❌ python-docx 未安装，请运行: pip install python-docx")

# 导入 PDF 相关的库（延迟导入以避免系统依赖问题）
# 设置库路径以便找到系统依赖
import os
os.environ.setdefault('DYLD_LIBRARY_PATH', '/opt/homebrew/lib')
os.environ.setdefault('PKG_CONFIG_PATH', '/opt/homebrew/lib/pkgconfig')

PDF_AVAILABLE = False
try:
    from weasyprint import HTML
    PDF_AVAILABLE = True
except ImportError:
    pass
except Exception as e:
    # 尝试设置库路径后重新导入
    try:
        import sys
        if '/opt/homebrew/lib' not in os.environ.get('DYLD_LIBRARY_PATH', ''):
            os.environ['DYLD_LIBRARY_PATH'] = '/opt/homebrew/lib:' + os.environ.get('DYLD_LIBRARY_PATH', '')
        if '/opt/homebrew/lib/pkgconfig' not in os.environ.get('PKG_CONFIG_PATH', ''):
            os.environ['PKG_CONFIG_PATH'] = '/opt/homebrew/lib/pkgconfig:' + os.environ.get('PKG_CONFIG_PATH', '')
        from weasyprint import HTML
        PDF_AVAILABLE = True
    except:
        pass


def markdown_to_text(md_content: str) -> str:
    """将 Markdown 转换为纯文本"""
    # 移除 Markdown 标记
    text = md_content
    # 移除标题标记
    text = re.sub(r'^#+\s+', '', text, flags=re.MULTILINE)
    # 移除加粗和斜体
    text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
    text = re.sub(r'\*(.+?)\*', r'\1', text)
    # 移除表格标记
    text = re.sub(r'\|', ' ', text)
    # 清理多余空白
    text = re.sub(r'\n\s*\n\s*\n+', '\n\n', text)
    return text.strip()


def export_markdown_to_word(md_file: str, output_dir: str = "reports", 
                            query_id: Optional[str] = None, report_id: Optional[str] = None) -> str:
    """将 Markdown 文件导出为 Word"""
    md_path = Path(md_file)
    
    if not md_path.exists():
        raise FileNotFoundError(f"文件不存在: {md_file}")
    
    # 读取 Markdown 内容
    with open(md_path, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    # 创建 Word 文档
    doc = Document()
    
    # 设置中文字体
    doc.styles['Normal'].font.name = '宋体'
    doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    
    # 提取标题（优先从文件名提取，因为文件名包含更完整的信息）
    lines = md_content.split('\n')
    # 从文件名提取标题（去除前缀和时间戳）
    filename_title = md_path.stem.replace('deep_search_report_', '').replace('_', ' ')
    # 如果文件名包含有用信息（不是通用标题），优先使用文件名
    if filename_title and filename_title != "深度研究报告" and len(filename_title) > 5:
        title = filename_title
    else:
        # 否则使用文件第一行的标题
        title = lines[0].replace('#', '').strip() if lines else "舆情分析报告"
        if not title or title.startswith('【') or title == "深度研究报告":
            title = filename_title if filename_title else "舆情分析报告"
    
    # 添加标题
    title_para = doc.add_heading(title, 0)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加生成时间
    time_para = doc.add_paragraph(f"生成时间: {datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}")
    time_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    time_para.runs[0].font.size = Pt(10)
    time_para.runs[0].font.color.rgb = RGBColor(128, 128, 128)
    
    doc.add_paragraph()  # 空行
    
    # 处理内容
    current_heading_level = 0
    in_table = False
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
        
        # 检测标题
        if line.startswith('#'):
            level = len(line) - len(line.lstrip('#'))
            heading_text = line.lstrip('#').strip()
            
            if heading_text:
                doc.add_heading(heading_text, level=min(level, 3))
                current_heading_level = level
        
        # 检测表格
        elif '|' in line and line.count('|') >= 2:
            if not in_table:
                # 开始表格
                parts = [p.strip() for p in line.split('|') if p.strip()]
                if parts and not all(p.startswith('-') for p in parts):
                    # 表头
                    table = doc.add_table(rows=1, cols=len(parts))
                    table.style = 'Light Grid Accent 1'
                    header_cells = table.rows[0].cells
                    for i, part in enumerate(parts):
                        header_cells[i].text = part
                    in_table = True
            else:
                # 表格数据行
                parts = [p.strip() for p in line.split('|') if p.strip()]
                if parts and not all(p.startswith('-') for p in parts):
                    row_cells = table.add_row().cells
                    for i, part in enumerate(parts[:len(row_cells)]):
                        # 处理链接：将 [文本](URL) 转换为 文本 (URL)
                        cell_text = re.sub(r'\[([^\]]+)\]\(([^\)]+)\)', r'\1 (\2)', part)
                        row_cells[i].text = cell_text
        
        # 普通段落
        elif not line.startswith('|'):
            in_table = False
            # 移除 Markdown 标记，但保留链接信息
            para_text = re.sub(r'\*\*(.+?)\*\*', r'\1', line)
            para_text = re.sub(r'\*(.+?)\*', r'\1', para_text)
            para_text = re.sub(r'^[-*]\s+', '', para_text)
            
            # 处理链接：将 [文本](URL) 转换为 文本 (URL) 格式
            para_text = re.sub(r'\[([^\]]+)\]\(([^\)]+)\)', r'\1 (\2)', para_text)
            
            if para_text:
                para = doc.add_paragraph(para_text)
                para.style.font.size = Pt(12)
    
    # 保存文档
    output_dir_path = Path(output_dir)
    output_dir_path.mkdir(parents=True, exist_ok=True)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    query_safe = "".join(c for c in title if c.isalnum() or c in (' ', '-', '_')).rstrip()
    query_safe = query_safe.replace(' ', '_')[:30]
    
    filename = f"report_{query_safe}_{timestamp}.docx"
    filepath = output_dir_path / filename
    
    doc.save(str(filepath))
    
    # 保存导出记录到数据库
    if query_id and report_id:
        try:
            from utils.history_manager import get_history_manager
            history_mgr = get_history_manager()
            history_mgr.save_export(report_id, query_id, 'word', str(filepath))
        except Exception as e:
            print(f"⚠️ 保存导出记录失败: {e}")
    
    return str(filepath)


def export_markdown_to_pdf(md_file: str, output_dir: str = "reports",
                           query_id: Optional[str] = None, report_id: Optional[str] = None) -> str:
    """将 Markdown 文件导出为 PDF"""
    if not PDF_AVAILABLE:
        raise RuntimeError("PDF 导出功能不可用，请安装 weasyprint 和系统依赖")
    
    md_path = Path(md_file)
    
    if not md_path.exists():
        raise FileNotFoundError(f"文件不存在: {md_file}")
    
    # 读取 Markdown 内容
    with open(md_path, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    # 简单的 Markdown 转 HTML
    html_content = markdown_to_html(md_content)
    
    # 添加 PDF 样式
    styled_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <style>
            @page {{
                size: A4;
                margin: 2cm;
            }}
            body {{
                font-family: "SimSun", "宋体", serif;
                font-size: 12pt;
                line-height: 1.6;
                color: #333;
            }}
            h1 {{ font-size: 24pt; margin-top: 1em; margin-bottom: 0.5em; }}
            h2 {{ font-size: 20pt; margin-top: 0.8em; margin-bottom: 0.4em; }}
            h3 {{ font-size: 16pt; margin-top: 0.6em; margin-bottom: 0.3em; }}
            h4 {{ font-size: 14pt; margin-top: 0.5em; margin-bottom: 0.3em; }}
            p {{ margin-bottom: 0.5em; text-align: justify; }}
            table {{
                border-collapse: collapse;
                width: 100%;
                margin: 1em 0;
            }}
            table th, table td {{
                border: 1px solid #ddd;
                padding: 8px;
                text-align: left;
            }}
            table th {{
                background-color: #f2f2f2;
                font-weight: bold;
            }}
            a {{
                color: #0066cc;
                text-decoration: underline;
            }}
        </style>
    </head>
    <body>
        {html_content}
    </body>
    </html>
    """
    
    # 生成 PDF
    output_dir_path = Path(output_dir)
    output_dir_path.mkdir(parents=True, exist_ok=True)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    lines = md_content.split('\n')
    # 优先从文件名提取标题
    filename_title = md_path.stem.replace('deep_search_report_', '').replace('_', ' ')
    if filename_title and filename_title != "深度研究报告" and len(filename_title) > 5:
        title = filename_title
    else:
        title = lines[0].replace('#', '').strip() if lines else filename_title
    query_safe = "".join(c for c in title if c.isalnum() or c in (' ', '-', '_')).rstrip()
    query_safe = query_safe.replace(' ', '_')[:30]
    
    filename = f"report_{query_safe}_{timestamp}.pdf"
    filepath = output_dir_path / filename
    
    HTML(string=styled_html).write_pdf(str(filepath))
    
    # 保存导出记录到数据库
    if query_id and report_id:
        try:
            from utils.history_manager import get_history_manager
            history_mgr = get_history_manager()
            history_mgr.save_export(report_id, query_id, 'pdf', str(filepath))
        except Exception as e:
            print(f"⚠️ 保存导出记录失败: {e}")
    
    return str(filepath)


def markdown_to_html(md_content: str) -> str:
    """将 Markdown 转换为 HTML"""
    html = md_content
    
    # 标题转换
    html = re.sub(r'^# (.+)$', r'<h1>\1</h1>', html, flags=re.MULTILINE)
    html = re.sub(r'^## (.+)$', r'<h2>\1</h2>', html, flags=re.MULTILINE)
    html = re.sub(r'^### (.+)$', r'<h3>\1</h3>', html, flags=re.MULTILINE)
    html = re.sub(r'^#### (.+)$', r'<h4>\1</h4>', html, flags=re.MULTILINE)
    
    # 链接转换
    html = re.sub(r'\[([^\]]+)\]\(([^\)]+)\)', r'<a href="\2">\1</a>', html)
    
    # 段落转换
    paragraphs = html.split('\n\n')
    html_paragraphs = []
    for para in paragraphs:
        para = para.strip()
        if not para:
            continue
        # 如果已经是HTML标签，跳过
        if para.startswith('<'):
            html_paragraphs.append(para)
        else:
            # 处理换行
            para = para.replace('\n', '<br>')
            html_paragraphs.append(f'<p>{para}</p>')
    
    html = '\n'.join(html_paragraphs)
    
    # 列表转换
    html = re.sub(r'^\* (.+)$', r'<li>\1</li>', html, flags=re.MULTILINE)
    html = re.sub(r'^- (.+)$', r'<li>\1</li>', html, flags=re.MULTILINE)
    
    # 加粗和斜体
    html = re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', html)
    html = re.sub(r'\*(.+?)\*', r'<em>\1</em>', html)
    
    return f'<div>{html}</div>'


def main():
    """主函数"""
    import argparse
    
    parser = argparse.ArgumentParser(description='导出报告为 Word 和 PDF 格式')
    parser.add_argument('file', nargs='?', help='报告文件路径（.md）')
    parser.add_argument('--output', '-o', default='reports', help='输出目录（默认: reports）')
    parser.add_argument('--format', '-f', choices=['word', 'pdf', 'both'], default='both', help='导出格式（默认: both）')
    parser.add_argument('--list', '-l', action='store_true', help='列出可用的报告文件')
    
    args = parser.parse_args()
    
    # 列出可用文件
    if args.list:
        print("\n📋 可用的报告文件:\n")
        
        query_dir = Path("query_engine_streamlit_reports")
        if query_dir.exists():
            print("Query Engine 报告:")
            for f in sorted(query_dir.glob("*.md"), key=lambda x: x.stat().st_mtime, reverse=True)[:5]:
                print(f"  - {f}")
        
        print()
        return
    
    # 如果没有指定文件，使用最新的
    if not args.file:
        query_dir = Path("query_engine_streamlit_reports")
        if query_dir.exists():
            latest_file = max(query_dir.glob("*.md"), key=lambda x: x.stat().st_mtime, default=None)
            if latest_file:
                args.file = str(latest_file)
                print(f"📄 使用最新的报告文件: {latest_file.name}\n")
            else:
                print("❌ 未找到报告文件")
                print("💡 使用 --list 参数查看可用文件")
                return
        else:
            print("❌ 未找到报告目录")
            return
    
    # 导出报告
    try:
        print(f"📝 正在导出: {args.file}")
        
        results = {}
        
        # 导出 Word
        if args.format in ['word', 'both']:
            if not DOCX_AVAILABLE:
                print("❌ Word 导出不可用，请安装 python-docx")
            else:
                try:
                    word_path = export_markdown_to_word(args.file, args.output)
                    results['word'] = word_path
                    print(f"✅ Word 文档已导出: {word_path}")
                    print(f"📁 文件大小: {Path(word_path).stat().st_size / 1024:.2f} KB")
                except Exception as e:
                    print(f"❌ Word 导出失败: {e}")
        
        # 导出 PDF
        if args.format in ['pdf', 'both']:
            if not PDF_AVAILABLE:
                print("⚠️ PDF 导出不可用")
                print("💡 请安装系统依赖: brew install cairo pango gdk-pixbuf libffi")
                print("💡 然后重新安装: pip install weasyprint")
            else:
                try:
                    pdf_path = export_markdown_to_pdf(args.file, args.output)
                    results['pdf'] = pdf_path
                    print(f"✅ PDF 文档已导出: {pdf_path}")
                    print(f"📁 文件大小: {Path(pdf_path).stat().st_size / 1024:.2f} KB")
                except Exception as e:
                    print(f"❌ PDF 导出失败: {e}")
                    import traceback
                    traceback.print_exc()
        
        if results:
            print(f"\n✅ 导出完成！文件保存在: {args.output}/")
        else:
            print("\n❌ 没有成功导出任何文件")
            
    except Exception as e:
        print(f"❌ 导出失败: {e}")
        import traceback
        traceback.print_exc()


if __name__ == '__main__':
    main()

