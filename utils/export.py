"""
报告导出工具模块
支持将 HTML 报告导出为 Word 和 PDF 格式
"""

import os
import re
from pathlib import Path
from typing import Optional
from datetime import datetime
from loguru import logger

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    logger.warning("python-docx 未安装，Word 导出功能不可用")

try:
    from weasyprint import HTML, CSS
    WEYASPRINT_AVAILABLE = True
except (ImportError, OSError) as e:
    WEYASPRINT_AVAILABLE = False
    logger.warning(f"weasyprint 不可用: {e}")

try:
    from playwright.sync_api import sync_playwright
    PLAYWRIGHT_AVAILABLE = True
except ImportError:
    PLAYWRIGHT_AVAILABLE = False
    logger.warning("playwright 未安装，完整PDF导出功能不可用")

# 优先使用playwright，如果不可用则使用weasyprint
PDF_AVAILABLE = PLAYWRIGHT_AVAILABLE or WEYASPRINT_AVAILABLE


class ReportExporter:
    """报告导出器"""
    
    def __init__(self, output_dir: str = "reports"):
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
    
    def html_to_text(self, html_content: str) -> str:
        """将 HTML 转换为纯文本"""
        # 移除 script 和 style 标签
        html_content = re.sub(r'<script[^>]*>.*?</script>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        html_content = re.sub(r'<style[^>]*>.*?</style>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        
        # 替换常见 HTML 标签
        html_content = re.sub(r'<br\s*/?>', '\n', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r'</p>', '\n\n', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r'</div>', '\n', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r'</h[1-6]>', '\n\n', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r'<li>', '• ', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r'</li>', '\n', html_content, flags=re.IGNORECASE)
        
        # 移除所有 HTML 标签
        text = re.sub(r'<[^>]+>', '', html_content)
        
        # 清理多余空白
        text = re.sub(r'\n\s*\n\s*\n+', '\n\n', text)
        text = text.strip()
        
        return text
    
    def export_to_word(self, html_content: str, query: str = "舆情分析报告") -> Optional[str]:
        """导出为 Word 文档"""
        if not DOCX_AVAILABLE:
            logger.error("python-docx 未安装，无法导出 Word 文档")
            return None
        
        try:
            # 创建 Word 文档
            doc = Document()
            
            # 设置中文字体
            doc.styles['Normal'].font.name = '宋体'
            doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            
            # 添加标题
            title = doc.add_heading(query, 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加生成时间
            time_para = doc.add_paragraph(f"生成时间: {datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}")
            time_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            time_para.runs[0].font.size = Pt(10)
            time_para.runs[0].font.color.rgb = RGBColor(128, 128, 128)
            
            doc.add_paragraph()  # 空行
            
            # 将 HTML 转换为文本并添加内容
            text_content = self.html_to_text(html_content)
            
            # 按段落分割并添加
            paragraphs = text_content.split('\n\n')
            for para_text in paragraphs:
                para_text = para_text.strip()
                if not para_text:
                    continue
                
                # 检查是否是标题（以 # 开头或全大写）
                if para_text.startswith('#') or (len(para_text) < 50 and para_text.isupper()):
                    # 移除 # 标记
                    heading_text = re.sub(r'^#+\s*', '', para_text)
                    doc.add_heading(heading_text, level=1)
                else:
                    # 普通段落
                    para = doc.add_paragraph(para_text)
                    para.style.font.size = Pt(12)
            
            # 保存文档
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            query_safe = "".join(c for c in query if c.isalnum() or c in (' ', '-', '_')).rstrip()
            query_safe = query_safe.replace(' ', '_')[:30]
            
            filename = f"report_{query_safe}_{timestamp}.docx"
            filepath = self.output_dir / filename
            
            doc.save(str(filepath))
            logger.info(f"Word 文档已保存到: {filepath}")
            
            return str(filepath)
            
        except Exception as e:
            logger.error(f"导出 Word 文档失败: {e}")
            return None
    
    def export_to_pdf(self, html_content: str, query: str = "舆情分析报告") -> Optional[str]:
        """导出为 PDF 文档（优先使用Playwright渲染JavaScript内容）"""
        if not PDF_AVAILABLE:
            logger.error("PDF导出工具未安装，无法导出 PDF 文档")
            return None
        
        try:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            query_safe = "".join(c for c in query if c.isalnum() or c in (' ', '-', '_')).rstrip()
            query_safe = query_safe.replace(' ', '_')[:30]
            
            filename = f"report_{query_safe}_{timestamp}.pdf"
            filepath = self.output_dir / filename
            
            # 优先使用Playwright渲染（支持JavaScript和图表）
            if PLAYWRIGHT_AVAILABLE:
                return self._export_pdf_with_playwright(html_content, filepath, query)
            # 降级使用WeasyPrint（不支持JavaScript）
            elif WEYASPRINT_AVAILABLE:
                return self._export_pdf_with_weasyprint(html_content, filepath, query)
            else:
                logger.error("没有可用的PDF导出工具")
                return None
            
        except Exception as e:
            logger.error(f"导出 PDF 文档失败: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return None
    
    def _export_pdf_with_playwright(self, html_content: str, filepath: Path, query: str) -> Optional[str]:
        """使用Playwright渲染HTML并导出PDF（支持JavaScript和图表）"""
        try:
            from playwright.sync_api import sync_playwright
            
            # 确保HTML内容是完整的HTML文档
            if not html_content.strip().startswith('<!DOCTYPE'):
                # 如果不是完整HTML，包装成完整文档
                html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{query}</title>
</head>
<body>
{html_content}
</body>
</html>"""
            
            with sync_playwright() as p:
                # 启动浏览器
                browser = p.chromium.launch(headless=True)
                page = browser.new_page()
                
                # 设置内容并等待加载
                page.set_content(html_content, wait_until='networkidle')
                
                # 等待JavaScript执行完成（特别是图表渲染）
                page.wait_for_timeout(3000)  # 等待3秒确保图表渲染完成
                
                # 等待所有canvas元素渲染完成
                try:
                    page.wait_for_function("""
                        () => {
                            const canvases = document.querySelectorAll('canvas');
                            if (canvases.length === 0) return true;
                            return Array.from(canvases).every(canvas => {
                                return canvas.width > 0 && canvas.height > 0;
                            });
                        }
                    """, timeout=10000)
                except:
                    logger.warning("等待图表渲染超时，继续导出...")
                
                # 导出PDF
                page.pdf(
                    path=str(filepath),
                    format='A4',
                    margin={
                        'top': '2cm',
                        'right': '2cm',
                        'bottom': '2cm',
                        'left': '2cm'
                    },
                    print_background=True,  # 包含背景色和图片
                    prefer_css_page_size=True
                )
                
                browser.close()
            
            logger.info(f"PDF 文档已保存到: {filepath} (使用Playwright渲染)")
            return str(filepath)
            
        except Exception as e:
            logger.error(f"使用Playwright导出PDF失败: {e}")
            import traceback
            logger.error(traceback.format_exc())
            # 如果Playwright失败，尝试使用WeasyPrint
            if WEYASPRINT_AVAILABLE:
                logger.info("尝试使用WeasyPrint作为备选方案...")
                return self._export_pdf_with_weasyprint(html_content, filepath, query)
            return None
    
    def _export_pdf_with_weasyprint(self, html_content: str, filepath: Path, query: str) -> Optional[str]:
        """使用WeasyPrint导出PDF（不支持JavaScript，但作为备选方案）"""
        try:
            # 清理HTML内容，移除JavaScript和外部资源
            cleaned_html = self._clean_html_for_weasyprint(html_content)
            
            # 添加基本样式
            styled_html = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <meta charset="UTF-8">
                <title>{query}</title>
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
                    h1, h2, h3, h4, h5, h6 {{
                        color: #2c3e50;
                        margin-top: 1em;
                        margin-bottom: 0.5em;
                    }}
                    h1 {{ font-size: 24pt; }}
                    h2 {{ font-size: 20pt; }}
                    h3 {{ font-size: 16pt; }}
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
                </style>
            </head>
            <body>
                {cleaned_html}
            </body>
            </html>
            """
            
            HTML(string=styled_html).write_pdf(str(filepath))
            logger.info(f"PDF 文档已保存到: {filepath} (使用WeasyPrint渲染，注意：JavaScript内容可能无法显示)")
            
            return str(filepath)
            
        except Exception as e:
            logger.error(f"使用WeasyPrint导出PDF失败: {e}")
            return None
    
    def _clean_html_for_weasyprint(self, html_content: str) -> str:
        """清理HTML内容，移除JavaScript和外部资源（用于WeasyPrint备选方案）"""
        import re
        
        # 移除script标签
        html_content = re.sub(r'<script[^>]*>.*?</script>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        
        # 移除canvas元素（因为无法渲染）
        html_content = re.sub(r'<canvas[^>]*>.*?</canvas>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        
        # 移除onclick等事件处理器
        html_content = re.sub(r'\s+on\w+="[^"]*"', '', html_content, flags=re.IGNORECASE)
        html_content = re.sub(r"\s+on\w+='[^']*'", '', html_content, flags=re.IGNORECASE)
        
        # 添加提示信息
        if '<canvas' in html_content.lower() or 'chart.js' in html_content.lower():
            notice = '<div style="background: #fff3cd; border: 1px solid #ffc107; padding: 10px; margin: 10px 0; border-radius: 4px;"><strong>注意：</strong>本PDF使用基础渲染引擎生成，部分JavaScript图表可能无法显示。建议使用Playwright导出以获得完整内容。</div>'
            html_content = html_content.replace('<body>', f'<body>{notice}', 1)
        
        return html_content
    
    def export_both(self, html_content: str, query: str = "舆情分析报告") -> dict:
        """同时导出 Word 和 PDF"""
        result = {
            'word': None,
            'pdf': None,
            'success': False
        }
        
        word_path = self.export_to_word(html_content, query)
        pdf_path = self.export_to_pdf(html_content, query)
        
        result['word'] = word_path
        result['pdf'] = pdf_path
        result['success'] = word_path is not None or pdf_path is not None
        
        return result

