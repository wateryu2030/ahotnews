"""
断点续传工具模块
提供查询任务的自动保存和恢复功能
"""

import os
import json
from pathlib import Path
from typing import Optional, Dict, Any
from datetime import datetime
from loguru import logger


class CheckpointManager:
    """检查点管理器 - 负责保存和恢复查询状态"""
    
    def __init__(self, output_dir: str = "query_engine_streamlit_reports"):
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.checkpoint_dir = self.output_dir / "checkpoints"
        self.checkpoint_dir.mkdir(parents=True, exist_ok=True)
    
    def get_checkpoint_path(self, query: str, use_latest: bool = False) -> Path:
        """获取检查点文件路径
        
        Args:
            query: 查询字符串
            use_latest: 如果为True，尝试返回最新的检查点文件路径（用于更新），否则创建新文件
        """
        # 生成查询的哈希值作为文件名
        query_safe = "".join(c for c in query if c.isalnum() or c in (' ', '-', '_')).rstrip()
        query_safe = query_safe.replace(' ', '_')[:50]
        
        # 如果使用最新文件，尝试查找现有的最新检查点
        if use_latest:
            existing_checkpoint = self.find_latest_checkpoint(query)
            if existing_checkpoint:
                return existing_checkpoint
        
        # 否则创建新的检查点文件
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return self.checkpoint_dir / f"checkpoint_{query_safe}_{timestamp}.json"
    
    def save_checkpoint(self, agent, query: str, current_step: str, paragraph_index: Optional[int] = None, update_latest: bool = True):
        """保存检查点
        
        Args:
            agent: Agent实例
            query: 查询字符串
            current_step: 当前步骤名称
            paragraph_index: 段落索引
            update_latest: 如果为True，更新最新的检查点文件而不是创建新文件（默认True，减少文件数量）
        """
        try:
            # 默认更新最新检查点，避免创建过多文件
            checkpoint_path = self.get_checkpoint_path(query, use_latest=update_latest)
            
            checkpoint_data = {
                "query": query,
                "current_step": current_step,
                "paragraph_index": paragraph_index,
                "timestamp": datetime.now().isoformat(),
                "state": agent.state.to_dict(),
                "config": {
                    "max_reflections": agent.config.MAX_REFLECTIONS,
                    "max_paragraphs": agent.config.MAX_PARAGRAPHS,
                }
            }
            
            with open(checkpoint_path, 'w', encoding='utf-8') as f:
                json.dump(checkpoint_data, f, ensure_ascii=False, indent=2)
            
            logger.info(f"✅ 检查点已保存: {checkpoint_path}")
            return checkpoint_path
            
        except Exception as e:
            logger.error(f"❌ 保存检查点失败: {e}")
            return None
    
    def find_latest_checkpoint(self, query: str) -> Optional[Path]:
        """查找最新的检查点文件"""
        try:
            query_safe = "".join(c for c in query if c.isalnum() or c in (' ', '-', '_')).rstrip()
            query_safe = query_safe.replace(' ', '_')[:50]
            
            # 查找匹配的检查点文件
            checkpoint_files = list(self.checkpoint_dir.glob(f"checkpoint_{query_safe}_*.json"))
            
            if not checkpoint_files:
                return None
            
            # 按修改时间排序，返回最新的
            latest = max(checkpoint_files, key=lambda p: p.stat().st_mtime)
            return latest
            
        except Exception as e:
            logger.error(f"查找检查点失败: {e}")
            return None
    
    def load_checkpoint(self, checkpoint_path: Path) -> Optional[Dict[str, Any]]:
        """加载检查点"""
        try:
            with open(checkpoint_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            logger.info(f"✅ 检查点已加载: {checkpoint_path}")
            return data
        except Exception as e:
            logger.error(f"❌ 加载检查点失败: {e}")
            return None
    
    def cleanup_old_checkpoints(self, keep_recent: int = 5):
        """清理旧的检查点，只保留最近的几个"""
        try:
            checkpoint_files = sorted(
                self.checkpoint_dir.glob("checkpoint_*.json"),
                key=lambda p: p.stat().st_mtime,
                reverse=True
            )
            
            if len(checkpoint_files) > keep_recent:
                for old_file in checkpoint_files[keep_recent:]:
                    old_file.unlink()
                    logger.info(f"🗑️  已删除旧检查点: {old_file.name}")
        except Exception as e:
            logger.error(f"清理检查点失败: {e}")

