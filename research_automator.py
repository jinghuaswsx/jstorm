import os
import json
import base64
from openai import OpenAI
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from PIL import Image as PilImage
import io

def encode_image_base64(image_path):
    """读取图片并转换为 Base64 编码字符串"""
    with open(image_path, "rb") as image_file:
        return base64.b64encode(image_file.read()).decode('utf-8')

def resize_image_for_excel(image_path, max_width=150, max_height=150):
    """调整图片大小以便插入 Excel"""
    img = PilImage.open(image_path)
    img.thumbnail((max_width, max_height))
    # 将调整后的图片保存到内存中，方便 openpyxl 读取
    img_byte_arr = io.BytesIO()
    img_format = img.format if img.format else 'JPEG'
    img.save(img_byte_arr, format=img_format)
    img_byte_arr.seek(0)
    return img_byte_arr

def analyze_product(image_path, title, prompt):
    """
    调用 OpenRouter API 使用 gemini-3.1-pro 分析产品
    """
    api_key = os.environ.get("OPENROUTER_API_KEY")
    if not api_key:
        raise ValueError("请设置环境变量 OPENROUTER_API_KEY")

    client = OpenAI(
        base_url="https://openrouter.ai/api/v1",
        api_key=api_key,
    )
    
    # 获取图片的 Base64 编码
    base64_image = encode_image_base64(image_path)
    # 根据文件扩展名确定 mime_type
    file_ext = os.path.splitext(image_path)[1].lower()
    img_mimetypes = {
        '.png': 'image/png',
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.gif': 'image/gif',
        '.webp': 'image/webp'
    }
    mime_type = img_mimetypes.get(file_ext, 'image/jpeg')

    messages = [
        {
            "role": "user",
            "content": [
                {
                    "type": "text",
                    "text": f"商品标题：{title}\n\n请求：{prompt}"
                },
                {
                    "type": "image_url",
                    "image_url": {
                        "url": f"data:{mime_type};base64,{base64_image}"
                    }
                }
            ]
        }
    ]

    print("正在调用 OpenRouter API 分析图片，请稍候...")
    response = client.chat.completions.create(
        model="google/gemini-3.1-pro",
        messages=messages,
        # 提示模型返回 JSON 格式
        response_format={"type": "json_object"}
    )
    
    response_content = response.choices[0].message.content
    
    # 尝试解析 JSON
    try:
        # 有时模型即使设置了 response_format，也会包含 markdown 代码块包裹
        if response_content.startswith('```json'):
             response_content = response_content.split('```json')[1].split('```')[0].strip()
        elif response_content.startswith('```'):
             response_content = response_content.split('```')[1].split('```')[0].strip()
             
        parsed_json = json.loads(response_content)
        return parsed_json
    except json.JSONDecodeError as e:
        print("解析 JSON 失败。原始返回结果：")
        print(response_content)
        raise e

def save_to_excel(image_path, title, json_data, excel_filename="research_results.xlsx"):
    """
    将分析结果保存到 Excel 文件中。
    第一列：图片
    第二列：商品标题
    后续列：JSON 字段
    """
    # 定义表头
    headers = [
        "商品图片", 
        "商品标题",
        "suitable_for_us_market", 
        "suitable_for_tiktok_us",
        "suitable_for_dtc_us",
        "tiktok_has_similar_product",
        "amazon_has_similar_product",
        "amazon_similar_product_highest_reviews",
        "recommendation_score",
        "core_recommendation_reasons"
    ]

    # 检查文件是否存在
    file_exists = os.path.exists(excel_filename)
    
    if file_exists:
        wb = load_workbook(excel_filename)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Research Results"
        # 写入表头
        ws.append(headers)
        
    next_row = ws.max_row + 1

    # 处理 core_recommendation_reasons 列表，转为多行文本
    reasons = json_data.get("core_recommendation_reasons", [])
    if isinstance(reasons, list):
        formatted_reasons = "\n".join([f"- {r}" for r in reasons])
    else:
        formatted_reasons = str(reasons)

    # 准备写入行的数据（跳过图片列，因为图片需要单独插入）
    row_data = [
        "",  # 图片占位符
        title,
        json_data.get("suitable_for_us_market", ""),
        json_data.get("suitable_for_tiktok_us", ""),
        json_data.get("suitable_for_dtc_us", ""),
        json_data.get("tiktok_has_similar_product", ""),
        json_data.get("amazon_has_similar_product", ""),
        json_data.get("amazon_similar_product_highest_reviews", ""),
        json_data.get("recommendation_score", ""),
        formatted_reasons
    ]
    
    # 写入文本数据
    for col_idx, value in enumerate(row_data, 1):
        cell = ws.cell(row=next_row, column=col_idx, value=value)
        # 为第一行和含有多行文本的单元格设置自动换行和垂直居中
        cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='center')

    # 处理图片插入
    try:
        # 调整图片大小以适应 Excel
        resized_img_io = resize_image_for_excel(image_path, max_width=120, max_height=120)
        img_for_excel = OpenpyxlImage(resized_img_io)
        
        # 插入到对应的单元格 (第一列，A 列)
        cell_ref = f"A{next_row}"
        ws.add_image(img_for_excel, cell_ref)
        
        # 调整行高和列宽以适应图片
        ws.row_dimensions[next_row].height = 100 # 大致对应 120px
        ws.column_dimensions['A'].width = 18    # 大致对应 120px
        
    except Exception as e:
        print(f"插入图片失败: {e}")
        ws.cell(row=next_row, column=1, value="[图片加载失败]")

    # 稍微调整第二列（商品标题）和最后一列（推荐理由）的宽度
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['J'].width = 60

    # 保存工作簿
    wb.save(excel_filename)
    print(f"数据已成功保存至 {excel_filename}")


if __name__ == "__main__":
    # 示例调用 (在实际运行前，请确保设置了环境变量和提供了正确的测试图片)
    # 请将下面路径替换为你本地真实存在的图片路径
    TEST_IMAGE_PATH = "test_image.jpg" 
    TEST_TITLE = "测试商品标题：儿童磁性拼图玩具"
    TEST_PROMPT = \"\"\"
帮我调研这个产品是否适合做美国市场，tiktok us以及DTC us。返回结构化的json数据给我，包括字段 tiktok是否有同款，亚马逊是否有同款，亚马逊同款最高评价数量，推荐分（1-10分），核心推荐理由。需要用到联网搜索，查找最新的信息。

返回json数据严格按照如下格式：
{
  "suitable_for_us_market": true,
  "suitable_for_tiktok_us": true,
  "suitable_for_dtc_us": true,
  "tiktok_has_similar_product": true,
  "amazon_has_similar_product": true,
  "amazon_similar_product_highest_reviews": 4499,
  "recommendation_score": 8.5,
  "core_recommendation_reasons": [
    "短视频展示性极强（TikTok友好）：磁吸拼图的互动性很高，非常容易制作出‘定格动画’等"
  ]
}
\"\"\"
    
    print("=== 选品自动化调研脚本启动 ===")
    if not os.path.exists(TEST_IMAGE_PATH):
        print(f"提示：找不到测试图片 {TEST_IMAGE_PATH}，如需测试运行逻辑，请在当前目录放一张名为 '{TEST_IMAGE_PATH}' 的图片。")
        print("你也可以直接运行下面的测试安装依赖命令，然后使用你真实的图片数据执行。")
    else:
        try:
            result_json = analyze_product(TEST_IMAGE_PATH, TEST_TITLE, TEST_PROMPT)
            print("API 返回 JSON 解析成功：")
            print(json.dumps(result_json, indent=2, ensure_ascii=False))
            
            save_to_excel(TEST_IMAGE_PATH, TEST_TITLE, result_json, excel_filename="d:/Code/product_research/research_results.xlsx")
        except Exception as e:
            print(f"执行过程中发生错误: {e}")
