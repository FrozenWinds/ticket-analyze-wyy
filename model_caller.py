"""大模型调用模块

使用 OpenAI SDK 调用大模型进行工单分析。
"""

import os
import sys
from pathlib import Path
from typing import Dict, Any, Optional
from dotenv import load_dotenv
from openai import OpenAI

# 添加项目根目录到路径
sys.path.insert(0, str(Path(__file__).parent))

from prompt_template import generate_prompt, extract_judgment_from_response, VALID_JUDGMENT_RESULTS


def load_env_config() -> Dict[str, str]:
    """从 .env 文件加载配置"""
    env_path = Path(__file__).parent / ".env"
    load_dotenv(env_path)

    return {
        "api_key": os.getenv("OPENAI_API_KEY", ""),
        "base_url": os.getenv("OPENAI_BASE_URL", ""),
        "model_name": os.getenv("MODEL_NAME", ""),
    }


class ModelCaller:
    """大模型调用器"""

    def __init__(self):
        """初始化模型调用器"""
        self.config = load_env_config()

        if not self.config["api_key"]:
            raise ValueError("未找到 OPENAI_API_KEY 配置")

        self.client = OpenAI(
            api_key=self.config["api_key"],
            base_url=self.config["base_url"] or None,
        )
        self.model_name = self.config["model_name"] or "gpt-4"

    def call_model(
        self,
        work_orders: list,
        temperature: float = 0.1,
        max_tokens: int = 2000
    ) -> Dict[str, Any]:
        """调用大模型分析工单

        Args:
            work_orders: 工单列表
            temperature: 温度参数
            max_tokens: 最大 token 数

        Returns:
            包含判断结果和判断原因的字典
        """
        # 生成提示词（few-shot 示例已内置在 prompt_template 中）
        prompt = generate_prompt(work_orders)

        try:
            response = self.client.chat.completions.create(
                model=self.model_name,
                messages=[
                    {
                        "role": "system",
                        "content": "你是一个专业的家电维修工单分析专家，擅长判断多次上门服务中的责任归属。"
                    },
                    {
                        "role": "user",
                        "content": prompt
                    }
                ],
                temperature=temperature,
                max_tokens=max_tokens,
            )

            result_text = response.choices[0].message.content

            # 解析结果
            result = extract_judgment_from_response(result_text)

            # 验证判断结果
            if result["判断结果"] not in VALID_JUDGMENT_RESULTS:
                print(f"警告：模型返回的判断结果 '{result['判断结果']}' 不在有效列表中")
                print(f"有效结果列表：{VALID_JUDGMENT_RESULTS}")

            return result

        except Exception as e:
            error_msg = f"模型API调用失败: {str(e)}"
            print(error_msg)
            return {
                "判断结果": "API调用失败",
                "判断原因": error_msg
            }


def analyze_work_orders(work_orders: list) -> Dict[str, Any]:
    """分析工单（便捷函数）

    Args:
        work_orders: 工单列表

    Returns:
        分析结果
    """
    caller = ModelCaller()
    return caller.call_model(work_orders)


if __name__ == "__main__":
    # 测试代码
    test_orders = [
        {
            "单号": "TEST001",
            "申请日期": "2024/01/01",
            "服务日期": "2024/01/02",
            "服务主代码": "LA84",
            "机器唯一码": "M001",
            "诊断代码描述": "无",
            "申请备注": "新机安装",
            "技术员备注": "已完成安装",
            "故障配件代码": "A001",
            "故障配件名称": "底脚",
        },
        {
            "单号": "TEST002",
            "申请日期": "2024/01/05",
            "服务日期": "2024/01/06",
            "服务主代码": "LA85",
            "机器唯一码": "M001",
            "诊断代码描述": "机器不稳",
            "申请备注": "机器晃动",
            "技术员备注": "调节底脚",
            "故障配件代码": "A001",
            "故障配件名称": "底脚",
        }
    ]

    print("Testing model caller...")
    caller = ModelCaller()
    result = caller.call_model(test_orders)
    print(f"Result: {result}")
