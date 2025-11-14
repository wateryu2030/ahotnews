"""
阶段性成果展示和恢复工具
提供查询任务的阶段性成果展示和手动恢复功能
"""

import os
import json
from pathlib import Path
from typing import Optional, Dict, Any, List
from datetime import datetime
from loguru import logger


class ProgressManager:
    """进度管理器 - 负责展示阶段性成果和管理恢复"""
    
    def __init__(self, output_dir: str = "query_engine_streamlit_reports"):
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.checkpoint_dir = self.output_dir / "checkpoints"
        self.checkpoint_dir.mkdir(parents=True, exist_ok=True)
    
    def get_latest_checkpoints(self, limit: int = 10) -> List[Dict[str, Any]]:
        """获取最新的检查点列表"""
        try:
            checkpoint_files = sorted(
                self.checkpoint_dir.glob("checkpoint_*.json"),
                key=lambda p: p.stat().st_mtime,
                reverse=True
            )[:limit]
            
            checkpoints = []
            for checkpoint_file in checkpoint_files:
                try:
                    with open(checkpoint_file, 'r', encoding='utf-8') as f:
                        data = json.load(f)
                    
                    # 获取进度信息
                    state_data = data.get('state', {})
                    paragraphs = state_data.get('paragraphs', [])
                    completed_count = sum(1 for p in paragraphs if p.get('research', {}).get('is_completed', False))
                    total_count = len(paragraphs)
                    
                    checkpoints.append({
                        'file_path': str(checkpoint_file),
                        'file_name': checkpoint_file.name,
                        'query': data.get('query', ''),
                        'current_step': data.get('current_step', ''),
                        'paragraph_index': data.get('paragraph_index'),
                        'timestamp': data.get('timestamp', ''),
                        'progress': {
                            'completed_paragraphs': completed_count,
                            'total_paragraphs': total_count,
                            'percentage': (completed_count / total_count * 100) if total_count > 0 else 0
                        },
                        'modified_time': checkpoint_file.stat().st_mtime
                    })
                except Exception as e:
                    logger.warning(f"读取检查点失败 {checkpoint_file}: {e}")
                    continue
            
            return checkpoints
        except Exception as e:
            logger.error(f"获取检查点列表失败: {e}")
            return []
    
    def get_checkpoint_details(self, checkpoint_path: str) -> Optional[Dict[str, Any]]:
        """获取检查点详细信息"""
        try:
            checkpoint_file = Path(checkpoint_path)
            if not checkpoint_file.exists():
                return None
            
            with open(checkpoint_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            state_data = data.get('state', {})
            paragraphs = state_data.get('paragraphs', [])
            
            # 构建详细的段落信息
            paragraph_details = []
            for i, para in enumerate(paragraphs):
                research = para.get('research', {})
                paragraph_details.append({
                    'index': i,
                    'title': para.get('title', ''),
                    'content': para.get('content', ''),
                    'is_completed': research.get('is_completed', False),
                    'latest_summary': research.get('latest_summary', '')[:200] + '...' if len(research.get('latest_summary', '')) > 200 else research.get('latest_summary', ''),
                    'search_count': len(research.get('search_history', [])),
                    'reflection_iteration': research.get('reflection_iteration', 0)
                })
            
            return {
                'query': data.get('query', ''),
                'current_step': data.get('current_step', ''),
                'paragraph_index': data.get('paragraph_index'),
                'timestamp': data.get('timestamp', ''),
                'paragraphs': paragraph_details,
                'progress': {
                    'completed_paragraphs': sum(1 for p in paragraphs if p.get('research', {}).get('is_completed', False)),
                    'total_paragraphs': len(paragraphs),
                }
            }
        except Exception as e:
            logger.error(f"获取检查点详情失败: {e}")
            return None
    
    def get_latest_reports(self, limit: int = 10) -> List[Dict[str, Any]]:
        """获取最新的报告文件列表"""
        try:
            report_files = sorted(
                self.output_dir.glob("deep_search_report_*.md"),
                key=lambda p: p.stat().st_mtime,
                reverse=True
            )[:limit]
            
            reports = []
            for report_file in report_files:
                try:
                    # 读取报告的前几行作为预览
                    with open(report_file, 'r', encoding='utf-8') as f:
                        preview_lines = f.readlines()[:10]
                        preview = ''.join(preview_lines)
                    
                    reports.append({
                        'file_path': str(report_file),
                        'file_name': report_file.name,
                        'preview': preview[:500] + '...' if len(preview) > 500 else preview,
                        'size': report_file.stat().st_size,
                        'modified_time': report_file.stat().st_mtime,
                        'modified_date': datetime.fromtimestamp(report_file.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S')
                    })
                except Exception as e:
                    logger.warning(f"读取报告文件失败 {report_file}: {e}")
                    continue
            
            return reports
        except Exception as e:
            logger.error(f"获取报告列表失败: {e}")
            return []

