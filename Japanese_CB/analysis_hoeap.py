import pandas as pd
import os
import glob
from openai import OpenAI
import time
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from datetime import datetime
from config import OPENAI_API_KEY, JCB_OUTPUT_DIR

# 设置输出目录
HOEAP_DIR = os.path.join(JCB_OUTPUT_DIR, "HOEAP")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def convert_md_to_txt_in_special_day():
    """
    将Special Day文件夹中的full.md文件内容追加到Special Day.txt文件中
    """
    special_day_path = os.path.join(HOEAP_DIR, "Special Day")
    
    if not os.path.exists(special_day_path):
        print(f"Special Day文件夹不存在: {special_day_path}")
        return
    
    # 指定源文件和目标文件
    md_file_path = os.path.join(special_day_path, "full.md")
    txt_file_path = os.path.join(special_day_path, "Special Day.txt")
    
    # 检查full.md文件是否存在
    if not os.path.exists(md_file_path):
        print(f"源文件不存在: {md_file_path}")
        return
    
    # 检查Special Day.txt文件是否存在
    if not os.path.exists(txt_file_path):
        print(f"目标文件不存在: {txt_file_path}")
        return
    
    # 读取full.md文件内容
    with open(md_file_path, "r", encoding="utf-8") as f:
        md_content = f.read()
    
    # 将内容追加到Special Day.txt文件（保留原有内容）
    with open(txt_file_path, "a", encoding="utf-8") as f:
        f.write("\n\n")  # 添加换行符分隔原有内容和新内容
        f.write(md_content)
    
    print(f"已将 full.md 内容追加到 Special Day.txt")
    # 递归处理所有 YYYY-MM/Special Day 目录
    processed = 0
    for root, dirs, files in os.walk(HOEAP_DIR):
        if os.path.basename(root) == "Special Day":
            md_file_path = os.path.join(root, "full.md")
            txt_file_path = os.path.join(root, "Special Day.txt")
            if not os.path.exists(md_file_path):
                print(f"源文件不存在: {md_file_path}")
                continue
            if not os.path.exists(txt_file_path):
                print(f"目标文件不存在: {txt_file_path}")
                continue
            with open(md_file_path, "r", encoding="utf-8") as f:
                md_content = f.read()
            with open(txt_file_path, "a", encoding="utf-8") as f:
                f.write("\n\n")
                f.write(md_content)
            processed += 1
    print(f"已处理 Special Day 目录数: {processed}")

def process_special_day_with_llm(text_content):
    """
    使用大模型处理Special Day的内容，格式化输出
    """
    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    # 构建提示词
    prompt = f"""
    You are tasked with extracting key information from the Bank of Japan's document. 
    Please extract the relevant information and format your response using tab-separated values like this example:
    
    Example return format:
    Date	May 19, 2025
    Economic developments	Japan's economic growth is likely to moderate, as trade and other policies in each jurisdiction lead to a slowdown in overseas economies. Thereafter, Japan's economic growth rate is likely to rise, along with growth in overseas economies.
    Prices	Inflation is likely to be at around 2 percent from fiscal 2025. The year-on-year rate of increase in the CPI is likely to decelerate to the range of 1.5-2.0 percent for fiscal 2026, due to the waning effects of price rises, mainly in food, and the deceleration in the economy; the rate is then likely to be at around 2 percent for fiscal 2027.
    Uncertainties	There are high uncertainties surrounding Japan's economic activity and prices. It is extremely uncertain how trade and other policies in each jurisdiction will evolve and how overseas economic activity and prices will react to them. In addition, it is necessary to pay due attention to the impact of these developments on financial and foreign exchange markets and on Japan's economic activity and prices.
    Interest rate decision and monetary policy stance	The Bank will conduct monetary policy with the 2 percent target. As for the conduct of monetary policy, if its outlook for economic activity and prices will be realized, the Bank, in accordance with improvement in economic activity and prices, will continue to raise the policy interest rate and adjust the degree of monetary accommodation. In this regard, it is important for the Bank to carefully examine and judge whether the outlook will be realized, without any preconceptions.
    
    IMPORTANT RULES:
    1. Organize the article content into four sections: Economic developments, Prices, Uncertainties, and Interest rate decision and monetary policy stance, with length and expression style following the Example return format.
    2. Each section should contain no more than 2 sentences to keep the content concise and focused.
    3. Format strictly according to the Example return format.
    4. Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).

    Here is the document text:
    {text_content}
    """
    
    for attempt in range(max_retries):
        try:
            # 调用GPT-4.1模型
            response = client.chat.completions.create(
                model="gpt-4.1",  # 使用GPT-4.1模型
                messages=[
                    {"role": "system", "content": "You are a helpful assistant that extracts information from Bank of Japan documents."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0  # 低温度以获得更确定性的输出
            )
            
            # 解析响应
            gpt_response = response.choices[0].message.content.strip()
            
            # 将响应解析为字典
            result = {}
            for line in gpt_response.split("\n"):
                if "\t" in line:
                    key, value = line.split("\t", 1)
                    if key == "Date":
                        result["Date"] = value
                    elif key == "Economic developments":
                        result["Economic developments"] = value
                    elif key == "Prices":
                        result["Prices"] = value
                    elif key == "Uncertainties":
                        result["Uncertainties"] = value
                    elif key == "Interest rate decision and monetary policy stance":
                        result["Interest rate decision and monetary policy stance"] = value
            
            return result
            
        except Exception as e:
            print(f"调用GPT-4.1时出错 (尝试 {attempt+1}/{max_retries}): {str(e)}")
            if attempt < max_retries - 1:
                print(f"等待 {retry_delay} 秒后重试...")
                time.sleep(retry_delay)
            else:
                print("达到最大重试次数，返回空结果")
                return {
                    "Economic developments": "",
                    "Prices": "",
                    "Uncertainties": "",
                    "Interest rate decision and monetary policy stance": ""
                }

def process_content_with_llm(text_content):

    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    # 构建提示词
    prompt = f"""
    You are tasked with extracting key information from the Bank of Japan's Outlook for Economic Activity and Prices document. 
    Please extract the relevant information and format your response using tab-separated values like this example:
    
    Date	May 19, 2025
    Economic developments	Japan's economy is likely to keep growing at a pace above its potential growth rate, with overseas economies growing moderately, as well as financial conditions being accommodative.
    Prices	Inflation is likely to be at around 2 percent from fiscal 2025. The year-on-year rate of increase in the CPI is likely to be in the range of 2.5-3.0 percent for fiscal 2024.
    Uncertainties	There are high uncertainties surrounding Japan's economic activity and prices. There remain high uncertainties surrounding Japan's economic activity and prices.
    Interest rate decision and monetary policy stance	The Bank will conduct monetary policy with the 2 percent target. With the price stability target of 2 percent, the Bank will conduct monetary policy as appropriate.
    
    IMPORTANT RULES:
    1. For each category, directly copy the relevant text from the document. Do not summarize or paraphrase.
    2. Each category in the document typically includes an opening sentence and an explanatory paragraph - you must copy both completely.
    3. Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).

    Here is the document text:
    {text_content}
    """
    
    for attempt in range(max_retries):
        try:
            # 调用GPT-4.1模型
            response = client.chat.completions.create(
                model="gpt-4.1",  # 使用GPT-4.1模型
                messages=[
                    {"role": "system", "content": "You are a helpful assistant that extracts information from Bank of Japan documents."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0  # 低温度以获得更确定性的输出
            )
            
            # 解析响应
            gpt_response = response.choices[0].message.content.strip()
            
            # 将响应解析为字典
            result = {}
            for line in gpt_response.split("\n"):
                if "\t" in line:
                    key, value = line.split("\t", 1)
                    if key == "Date":
                        result["Date"] = value
                    elif key == "Economic developments":
                        result["Economic developments"] = value
                    elif key == "Prices":
                        result["Prices"] = value
                    elif key == "Uncertainties":
                        result["Uncertainties"] = value
                    elif key == "Interest rate decision and monetary policy stance":
                        result["Interest rate decision and monetary policy stance"] = value
            
            return result
            
        except Exception as e:
            print(f"调用GPT-4.1时出错 (尝试 {attempt+1}/{max_retries}): {str(e)}")
            if attempt < max_retries - 1:
                print(f"等待 {retry_delay} 秒后重试...")
                time.sleep(retry_delay)
            else:
                print("达到最大重试次数，返回空结果")
                return {
                    "Economic developments": "",
                    "Prices": "",
                    "Uncertainties": "",
                    "Interest rate decision and monetary policy stance": ""
                }

def parse_date(date_str):
    """将日期字符串解析为datetime对象，用于排序"""
    # 尝试多种日期格式
    formats = [
        "%b %d, %Y",    # Jul 31, 2024 (缩写月份)
        "%B %d, %Y",    # July 31, 2024 (完整月份名)
        "%Y-%m-%d",     # 2024-07-31 (ISO格式)
        "%m/%d/%Y"      # 07/31/2024 (美式格式)
    ]
    
    for fmt in formats:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    
    # 如果所有格式都解析失败，返回一个很早的日期作为默认值
    print(f"警告：无法解析日期格式: {date_str}")
    return datetime(1900, 1, 1)

def process_hoeap_data():
    # 首先处理Special Day中的.md文件
    convert_md_to_txt_in_special_day()
    
    # 创建一个空的DataFrame来存储所有结果（用于汇总）
    all_results_df = pd.DataFrame(columns=["Date", "Economic developments", "Prices", "Uncertainties", "Interest rate decision and monetary policy stance"])
    
    # 确保HOEAP目录存在
    if not os.path.exists(HOEAP_DIR):
        print(f"错误：目录 {HOEAP_DIR} 不存在")
        return
    
    # 遍历 HOEAP/ YYYY-MM / <文件夹>
    for ym in sorted(os.listdir(HOEAP_DIR)):
        ym_path = os.path.join(HOEAP_DIR, ym)
        if not os.path.isdir(ym_path):
            continue

        for folder_name in os.listdir(ym_path):
            folder_path = os.path.join(ym_path, folder_name)
            if not os.path.isdir(folder_path):
                continue

            folder_results_df = pd.DataFrame(columns=[
                "Date", "Economic developments", "Prices", "Uncertainties",
                "Interest rate decision and monetary policy stance"
            ])

            txt_files = [f for f in os.listdir(folder_path) if f.endswith(".txt")]
            for txt_file in txt_files:
                txt_path = os.path.join(folder_path, txt_file)
                with open(txt_path, "r", encoding="utf-8") as f:
                    content = f.read()
                print("\n" + "=" * 80)
                print(f"文件: {txt_path}")
                print("-" * 80)
                print(content[:500] + "..." if len(content) > 500 else content)
                print("-" * 80)

                if "Special Day" in txt_file:
                    result = process_special_day_with_llm(content)
                else:
                    result = process_content_with_llm(content)

                print("大模型输出结果:")
                for key, value in result.items():
                    print(f"{key}: {value[:200]}..." if len(value) > 200 else f"{key}: {value}")
                print("=" * 80 + "\n")

                folder_results_df = pd.concat([folder_results_df, pd.DataFrame([result])], ignore_index=True)

            # 为当前子文件夹创建Excel文件
            folder_excel_path = os.path.join(folder_path, f"{folder_name}.xlsx")
            folder_results_df.to_excel(folder_excel_path, index=False)

            # 新增：额外保存到 output/japanese_cb/individual analysis/YYYY/MM/，命名 YYYY-MM-DD_标题.xlsx
            try:
                year, month = (ym.split('-') if '-' in ym else (ym[:4], ym[5:7]))
            except Exception:
                year, month = (ym[:4], ym[5:7])
            date_part, doc_part = (folder_name.split('_', 1) if '_' in folder_name else (folder_name[:10], folder_name))
            doc_part_sanitized = re.sub(r'[\\/*?:"<>|]', "_", doc_part).strip()

            target_dir = os.path.join(JCB_OUTPUT_DIR, "individual analysis", year, month)
            os.makedirs(target_dir, exist_ok=True)
            extra_excel_path = os.path.join(target_dir, f"{date_part}_{doc_part_sanitized}.xlsx")
            with pd.ExcelWriter(extra_excel_path, engine='openpyxl') as writer:
                folder_results_df.to_excel(writer, index=False)
    
    # 汇总文件保持原位置
    summary_excel_path = os.path.join(HOEAP_DIR, "HOEAP summary.xlsx")
    
    # 添加临时列用于排序
    all_results_df['DateObj'] = all_results_df['Date'].apply(parse_date)
    
    # 按日期排序
    all_results_df = all_results_df.sort_values('DateObj', ascending=False)
    
    # 删除临时列
    all_results_df = all_results_df.drop('DateObj', axis=1)
    
    # 转置DataFrame（行列互换）
    transposed_df = all_results_df.T
    
    # 保存转置后的DataFrame到Excel
    transposed_df.to_excel(summary_excel_path)
    
    # 设置Excel列宽并删除索引行
    set_column_widths_and_fix_index(summary_excel_path)
    
    print(f"处理完成，汇总结果已保存到: {summary_excel_path}")
    return summary_excel_path

def set_column_widths_and_fix_index(excel_path):
    """设置Excel文件的列宽并删除索引行"""
    # 加载工作簿
    wb = load_workbook(excel_path)
    ws = wb.active
    
    # 设置第一列宽度为20
    ws.column_dimensions['A'].width = 20
    
    # 设置其他所有列宽度为40
    for col_idx in range(2, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 40
    
    # 删除第一行（索引行）
    ws.delete_rows(1)
    
    # 保存工作簿
    wb.save(excel_path)
    print(f"已设置Excel列宽并删除索引行: {excel_path}")

# 如果直接运行此脚本
if __name__ == "__main__":
    # 处理HOEAP数据
    process_hoeap_data()