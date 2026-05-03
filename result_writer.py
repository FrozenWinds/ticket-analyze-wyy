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

    def __init__(self, file_path: str, sheet_name: str = "待分析工单", max_retries: int = 3):
        """初始化结果写入器

        Args:
            file_path: Excel 文件路径
            sheet_name: Sheet 名称
            max_retries: 最大重试次数
        """
        self.file_path = Path(file_path)
        self.sheet_name = sheet_name
        self.max_retries = max_retries
        self.wb = None
        self.ws = None

    def __enter__(self):
        """上下文管理器入口"""
        self.wb = openpyxl.load_workbook(self.file_path)
        self.ws = self.wb[self.sheet_name]
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """上下文管理器出口"""
        if self.wb:
            self.wb.close()

    def write_result(self, row_index: int, judgment_result: str, judgment_reason: str):
        """写入单条结果

        Args:
            row_index: Excel 行索引（1-based，不包含表头）
            judgment_result: 判断结果
            judgment_reason: 判断原因
        """
        # row_index 是 0-based 的工单索引，需要 +2 转换为 Excel 行号（1是表头，2是第一行数据）
        excel_row = row_index + 2

        try:
            self.ws.cell(row=excel_row, column=RESULT_COLUMN).value = judgment_result
            self.ws.cell(row=excel_row, column=REASON_COLUMN).value = judgment_reason
        except Exception as e:
            print(f"写入结果失败 (行 {excel_row}): {str(e)}")

    def write_batch_results(
        self,
        results: List[Tuple[int, str, str]]
    ):
        """批量写入结果

        Args:
            results: 结果列表，每项为 (工单索引, 判断结果, 判断原因)
        """
        for row_index, judgment_result, judgment_reason in results:
            self.write_result(row_index, judgment_result, judgment_reason)

    def save(self):
        """保存文件（带重试机制）"""
        for attempt in range(self.max_retries):
            try:
                self.wb.save(self.file_path)
                return
            except PermissionError as e:
                if attempt < self.max_retries - 1:
                    print(f"文件被占用，等待重试 ({attempt + 1}/{self.max_retries})...")
                    time.sleep(1)
                else:
                    print(f"保存文件失败: {str(e)}")
                    raise
            except Exception as e:
                print(f"保存文件失败: {str(e)}")
                raise

    def close(self):
        """关闭工作簿"""
        if self.wb:
            self.wb.close()
            self.wb = None


def write_results_to_excel(
    file_path: str,
    results: Dict[int, Dict[str, str]],
    sheet_name: str = "待分析工单"
):
    """将结果写入 Excel 文件（便捷函数）

    Args:
        file_path: Excel 文件路径
        results: 结果字典，键为工单索引（0-based），值为包含判断结果和判断原因的字典
        sheet_name: Sheet 名称
    """
    with ResultWriter(file_path, sheet_name) as writer:
        for row_index, result in results.items():
            writer.write_result(
                row_index,
                result.get("判断结果", ""),
                result.get("判断原因", "")
            )
        writer.save()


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


if __name__ == "__main__":
    # 测试代码
    import tempfile

    # 创建测试文件
    with tempfile.NamedTemporaryFile(mode='w', suffix='.xlsx', delete=False) as f:
        temp_path = f.name

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "待分析工单"

    # 添加表头
    headers = [f"列{i}" for i in range(1, 20)]
    ws.append(headers)

    # 添加测试数据
    for i in range(5):
        ws.append([f"数据{i}_{j}" for j in range(1, 20)])

    wb.save(temp_path)
    wb.close()

    print(f"Created test file: {temp_path}")

    # 测试写入
    test_results = {
        0: {"判断结果": "有责_安装未完成", "判断原因": "测试原因1"},
        2: {"判断结果": "无责", "判断原因": "测试原因2"},
    }

    write_results_to_excel(temp_path, test_results)

    # 验证
    wb = openpyxl.load_workbook(temp_path)
    ws = wb.active
    print(f"Row 2, Col 18: {ws.cell(row=2, column=18).value}")
    print(f"Row 2, Col 19: {ws.cell(row=2, column=19).value}")
    print(f"Row 4, Col 18: {ws.cell(row=4, column=18).value}")
    print(f"Row 4, Col 19: {ws.cell(row=4, column=19).value}")
    wb.close()
