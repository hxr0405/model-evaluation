# -*- coding: utf-8 -*-
"""
配置文件 - API和路径配置
切换模型只需修改 LLM_CONFIG 即可。
"""

# ===================== LLM API 配置 =====================
# 当前使用：通义千问 (DashScope OpenAI兼容模式)
# 切换模型只需修改下方配置

LLM_CONFIG = {
    "api_key": "sk-55c7f3bb8a784ecdbd19ea4809d9f5fc",
    "base_url": "https://dashscope.aliyuncs.com/compatible-mode/v1",
    "model": "qwen-plus",
    "temperature": 0.1,
    "max_tokens": 8192,
}

# --- 切换到 OpenAI GPT 示例 ---
# LLM_CONFIG = {
#     "api_key": "sk-your-openai-key",
#     "base_url": "https://api.openai.com/v1",
#     "model": "gpt-4o",
#     "temperature": 0.1,
#     "max_tokens": 4096,
# }

# --- 切换到其他 OpenAI 兼容 API 示例 ---
# LLM_CONFIG = {
#     "api_key": "your-key",
#     "base_url": "https://your-api-endpoint/v1",
#     "model": "model-name",
#     "temperature": 0.1,
#     "max_tokens": 4096,
# }

# ===================== 文件路径配置 =====================
DEFAULT_EVAL_EXCEL = r"C:\Users\29716\Desktop\SOP\公式agent模型评测0225.xlsx"
DEFAULT_SAMPLES_ZIP = r"C:\Users\29716\Desktop\SOP\参数推荐标注.zip"
DEFAULT_OUTPUT_DIR = r"C:\Users\29716\Desktop\SOP"

# ===================== Excel 结构常量 =====================
HEADER_ROW = 3
DATA_START_ROW = 4

# ===================== 上下文提取设置 =====================
MAX_ROWS_ACTIVE_SHEET = 200
MAX_COLS_DISPLAY = 15
MAX_ROWS_REF_SHEET = 100
MAX_ROWS_CROSS_SHEET = 50
MAX_CELL_WIDTH = 50
CONTEXT_OVERFLOW_THRESHOLD = 200
CONTEXT_MAX_CHARS = 80000
