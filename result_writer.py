"""结果写入模块

将判断结果和判断原因写入 Excel 文件。
"""

import openpyxl
from pathlib import Path
from typing import Dict, Any, List, Tuple, Optional
import shutil
import time
from datetime import datetime


# Excel 列索引（1-based）
RESULT_COLUMN = 18  # 第18列：判断结果
REASON_COLUMN = 19   # 第19列：判断原因


class ResultWriter:
    """结果写入器"""

    def __init__(self, file_path: str, sheet_name: str = "待分析工单", save_interval: int = 100):
        """初始化结果写入器

        Args:
            file_path: Excel 文件路径
            sheet_name: Sheet 名称
            save_interval: 每处理多少个机器保存一次（默认100）
        """
        self.file_path = Path(file_path)
        self.sheet_name = sheet_name
        self.save_interval = save_interval
        self.wb = None
        self.ws = None
        self.processed_count = 0  # 已处理的机器数量

    def __enter__(self):
        """上下文管理器入口"""
        self.wb = openpyxl.load_workbook(self.file_path, data_only=False)
        self.ws = self.wb[self.sheet_name]
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """上下文管理器出口"""
        if self.wb:
            self.wb.close()

    def write_result(self, row_index: int, judgment_result: str, judgment_reason: str):
        """写入单条结果

        Args:
            row_index: Excel 行索引（0-based）
            judgment_result: 判断结果
            judgment_reason: 判断原因
        """
        # row_index 是 0-based 的工单索引，需要 +2 转换为 Excel 行号
        excel_row = row_index + 2

        try:
            self.ws.cell(row=excel_row, column=RESULT_COLUMN).value = judgment_result
            self.ws.cell(row=excel_row, column=REASON_COLUMN).value = judgment_reason
        except Exception as e:
            print(f"写入结果失败 (行 {excel_row}): {str(e)}")

    def save_if_needed(self, force: bool = False):
        """检查是否需要保存

        Args:
            force: 是否强制保存
        """
        self.processed_count += 1
        if force or self.processed_count % self.save_interval == 0:
            self.save()

    def save(self):
        """保存文件"""
        try:
            self.wb.save(self.file_path)
        except Exception as e:
            print(f"保存文件失败: {str(e)}")
            raise


def backup_file(file_path: str) -> str:
    """备份原始文件

    Args:
        file_path: 文件路径

    Returns:
        备份文件路径
    """
    path = Path(file_path)
    if not path.exists():
        return file_path

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = path.parent / f"{path.stem}_backup_{timestamp}{path.suffix}"

    shutil.copy2(file_path, backup_path)
    print(f"已备份文件到: {backup_path}")

    return str(backup_path)
