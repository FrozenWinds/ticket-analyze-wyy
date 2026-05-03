"""数据处理模块

流式读取Excel数据，筛选疑似错误工单，按机器唯一码分批处理。
"""

import openpyxl
from datetime import datetime
from typing import List, Dict, Any, Tuple, Iterator, Optional, Generator
from pathlib import Path


def parse_date(date_val) -> Optional[datetime]:
    """解析日期值"""
    if date_val is None:
        return None
    if isinstance(date_val, datetime):
        return date_val
    if isinstance(date_val, str):
        try:
            for fmt in ["%Y/%m/%d", "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y"]:
                try:
                    return datetime.strptime(date_val, fmt)
                except ValueError:
                    continue
        except Exception:
            pass
    return None


def days_between(date1, date2) -> Optional[int]:
    """计算两个日期之间的天数"""
    d1 = parse_date(date1)
    d2 = parse_date(date2)
    if d1 and d2:
        return abs((d2 - d1).days)
    return None


def read_orders_by_machine_code(
    file_path: str,
    sheet_name: str = "待分析工单",
    limit: Optional[int] = None
) -> Generator[Tuple[str, List[Tuple[int, Dict[str, Any]]], List[Tuple[int, int]]], None, None]:
    """流式读取工单，按机器唯一码分批返回

    由于Excel已按机器唯一码排序，同一个机器唯一码的工单都在一起，
    因此可以边读边处理，读完一个机器唯一码的所有工单就是一批。

    Args:
        file_path: Excel文件路径
        sheet_name: Sheet名称
        limit: 可选，限制读取的行数

    Yields:
        (machine_code, orders, suspicious_pairs)
        - machine_code: 机器唯一码
        - orders: 该机器唯一码的所有工单，格式为 [(行索引, 工单数据), ...]
        - suspicious_pairs: 该机器唯一码的疑似错误工单对，格式为 [(索引1, 索引2), ...]
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb[sheet_name]

    current_machine_code = None
    current_orders = []  # [(excel_row, order_dict)]
    current_row_index = 0  # Excel行号（不含表头，从1开始）
    processed_rows = 0

    for excel_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
        if limit and processed_rows >= limit:
            break

        # 构建工单字典
        order = {
            "单号": row[0],
            "分部": row[1],
            "自有网点": row[2],
            "工程师": row[3],
            "申请日期": row[4],
            "服务日期": row[5],
            "服务主代码": row[6],
            "visits": row[7],
            "第N次RIS": row[8],
            "累积RIS数": row[9],
            "产品组": row[10],
            "机器唯一码": row[11],
            "诊断代码描述": row[12] if len(row) > 12 else None,
            "申请备注": row[13] if len(row) > 13 else None,
            "技术员备注": row[14] if len(row) > 14 else None,
            "故障配件代码": row[15] if len(row) > 15 else None,
            "故障配件名称": row[16] if len(row) > 16 else None,
            "判断结果": row[17] if len(row) > 17 else None,
            "判断原因": row[18] if len(row) > 18 else None,
        }

        machine_code = order.get("机器唯一码")
        current_row_index += 1
        processed_rows += 1

        # 机器唯一码变了，说明上一个机器的所有工单已经读完
        if current_machine_code and machine_code != current_machine_code:
            # 处理上一个机器的工单
            if current_orders:
                # 找出疑似错误工单对
                suspicious_pairs = find_suspicious_pairs_in_group(current_orders)
                if suspicious_pairs:
                    yield (current_machine_code, current_orders, suspicious_pairs)
            # 重置
            current_orders = []

        current_machine_code = machine_code
        # 行索引从0开始（用于定位Excel行）
        current_orders.append((current_row_index - 1, order))

    # 处理最后一个机器的工单
    if current_orders:
        suspicious_pairs = find_suspicious_pairs_in_group(current_orders)
        if suspicious_pairs:
            yield (current_machine_code, current_orders, suspicious_pairs)

    wb.close()


def find_suspicious_pairs_in_group(orders: List[Tuple[int, Dict[str, Any]]]) -> List[Tuple[int, int]]:
    """在一组工单中找出疑似错误工单对

    条件：上一条工单的服务日期距离下一条工单的申请日期 ≤ 7天

    Args:
        orders: 工单列表，格式为 [(excel_row_index, order_dict), ...]

    Returns:
        疑似错误工单对列表，格式为 [(index1, index2), ...]
        index 是 orders 列表中的位置（0-based）
    """
    suspicious_pairs = []

    for i in range(len(orders) - 1):
        _, current_order = orders[i]
        _, next_order = orders[i + 1]

        # 检查日期间隔
        service_date = current_order.get("服务日期")
        next_apply_date = next_order.get("申请日期")

        days = days_between(service_date, next_apply_date)
        if days is not None and days <= 7:
            suspicious_pairs.append((i, i + 1))

    return suspicious_pairs


def get_suspicious_indices_from_pairs(pairs: List[Tuple[int, int]]) -> set:
    """从疑似错误对获取所有涉及的工单索引（orders列表中的位置）"""
    indices = set()
    for i1, i2 in pairs:
        indices.add(i1)
        indices.add(i2)
    return indices


if __name__ == "__main__":
    # 测试代码
    file_path = "多次维修异常判断.xlsx"

    print("测试流式读取...")
    count = 0
    for machine_code, orders, suspicious_pairs in read_orders_by_machine_code(file_path, limit=100):
        count += 1
        print(f"机器: {machine_code}, 工单数: {len(orders)}, 疑似错误对: {len(suspicious_pairs)}")
        if count >= 5:
            break
