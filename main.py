"""工单异常判断系统主入口

流式处理工单数据，逐个机器唯一码调用大模型判断疑似错误工单的责任归属。
"""

import sys
import time
from pathlib import Path

# 添加项目根目录到路径
sys.path.insert(0, str(Path(__file__).parent))

from data_processor import (
    read_orders_by_machine_code,
    get_suspicious_indices_from_pairs,
)
from model_caller import ModelCaller
from result_writer import ResultWriter, backup_file


# Excel 文件路径常量
EXCEL_FILE_PATH = "多次维修异常判断.xlsx"
SHEET_NAME = "待分析工单"
# 每处理多少个机器保存一次（30000条数据约1000-2000个机器）
SAVE_INTERVAL = 100


def process_batch(machine_code, orders, suspicious_pairs, model_caller, writer, dry_run=False):
    """处理一批工单

    Args:
        machine_code: 机器唯一码
        orders: 该机器的所有工单 [(index, order), ...]
        suspicious_pairs: 疑似错误工单对
        model_caller: 模型调用器
        writer: ResultWriter 实例
        dry_run: 是否模拟运行
    """
    # 获取所有疑似错误工单的索引
    suspicious_indices = get_suspicious_indices_from_pairs(suspicious_pairs)

    # 提取工单数据
    work_orders = [orders[i][1] for i in sorted(suspicious_indices)]
    excel_indices = [orders[i][0] for i in sorted(suspicious_indices)]

    if dry_run:
        print(f"  [DRY RUN] 模拟调用模型分析 {len(work_orders)} 条工单")
        for idx in excel_indices:
            writer.write_result(idx, "有责_维修不彻底，遗留显性问题", "[模拟] 这是测试运行")
        return

    try:
        # 调用模型分析
        result = model_caller.call_model(work_orders)
        judgment_result = result.get("判断结果", "")
        judgment_reason = result.get("判断原因", "")

        print(f"  判断结果: {judgment_result}")

        # 将结果写入 Excel
        for idx in excel_indices:
            writer.write_result(idx, judgment_result, judgment_reason)

    except Exception as e:
        print(f"  错误: {str(e)}")
        for idx in excel_indices:
            writer.write_result(idx, "处理失败", str(e))


def main():
    """主函数"""
    import argparse

    parser = argparse.ArgumentParser(description="工单异常判断系统")
    parser.add_argument("--limit", "-l", type=int, default=None, help="限制处理的工单数量（用于测试）")
    parser.add_argument("--dry-run", action="store_true", help="仅模拟运行，不实际调用模型")
    args = parser.parse_args()

    input_path = Path(EXCEL_FILE_PATH)
    if not input_path.exists():
        print(f"错误: 输入文件不存在 - {input_path}")
        sys.exit(1)

    print("=" * 60)
    print("工单异常判断系统")
    print("=" * 60)
    print(f"输入文件: {input_path}")
    if args.limit:
        print(f"处理限制: 前 {args.limit} 条工单")
    print()

    # 备份原文件
    print("备份原文件...")
    backup_path = backup_file(str(input_path))

    # 初始化模型调用器
    if not args.dry_run:
        print("初始化模型调用器...")
        try:
            model_caller = ModelCaller()
            print(f"模型: {model_caller.model_name}")
        except Exception as e:
            print(f"初始化模型失败: {str(e)}")
            sys.exit(1)
    else:
        model_caller = None

    # 流式处理工单
    print("\n开始流式处理...")

    total_machines = 0
    total_suspicious = 0

    # 使用 ResultWriter，每100个机器保存一次
    with ResultWriter(str(input_path), SHEET_NAME, save_interval=SAVE_INTERVAL) as writer:
        for machine_code, orders, suspicious_pairs in read_orders_by_machine_code(
            str(input_path), SHEET_NAME, args.limit
        ):
            total_machines += 1
            total_suspicious += len(suspicious_pairs)

            print(f"[{total_machines}] 机器唯一码: {machine_code}, 疑似错误对: {len(suspicious_pairs)}")

            process_batch(
                machine_code, orders, suspicious_pairs, model_caller, writer, args.dry_run
            )

            # 每处理完一个机器检查是否需要保存
            writer.save_if_needed()

            # 避免请求过快
            time.sleep(0.5)

        # 最后强制保存一次
        print("\n保存最终结果...")
        writer.save()

    print(f"\n处理完成!")
    print(f"共处理 {total_machines} 个机器唯一码")
    print(f"共发现 {total_suspicious} 对疑似错误工单")
    print(f"结果已保存到: {input_path}")
    print(f"原文件已备份到: {backup_path}")


if __name__ == "__main__":
    main()
