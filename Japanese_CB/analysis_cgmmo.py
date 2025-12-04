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
CGMMO_DIR = os.path.join(JCB_OUTPUT_DIR, "CGMMO")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def process_content_with_llm(text_content):

    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    # 构建提示词
    prompt = f"""
    You are tasked with extracting key information from the Bank of Japan's Outlook for Economic Activity and Prices document. 
    Please extract the relevant information and format your response using tab-separated values like this example:
    
    Date	May 19, 2025
    Uncollateralized overnight call rate	0.5
    Interest rate applied to the complementary deposit facility	0.5
    Basic loan rate	0.75
    Other measures	Regarding the Fund-Provisioning Measure to Stimulate Bank Lending, new loan disbursements will not be made after June 30, 2025, as scheduled. With the aim of facilitating the smooth termination of the measure, the Bank decided, as a transitional measure, to allow counterparties to roll over up to 50 percent of the amount of loans maturing between July 1 and December 31, 2025, into one-year loans.
    
    IMPORTANT RULES:
    1. For Uncollateralized overnight call rate, Interest rate applied to the complementary deposit facility, and Basic loan rate, ONLY extract the numerical value (e.g., "0.5", "0.75", "1.0"). Do NOT include words like "percent", "per cent", or any other text. If you see "0.5 percent", return only "0.5".
    2. For Other measures, directly copy the relevant text from the document. Do not summarize or paraphrase. The content in the original text is typically located adjacent to Uncollateralized overnight call rate, interest rate applied to the complementary deposit facility, or Basic loan rate, and appears as an independent paragraph, usually before the text mentions "outlook presented in the previous Outlook for Economic Activity and Prices (Outlook Report)".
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
                    elif key == "Uncollateralized overnight call rate":
                        result["Uncollateralized overnight call rate"] = value
                    elif key == "Interest rate applied to the complementary deposit facility":
                        result["Interest rate applied to the complementary deposit facility"] = value
                    elif key == "Basic loan rate":
                        result["Basic loan rate"] = value
                    elif key == "Other measures":
                        result["Other measures"] = value
            
            return result
            
        except Exception as e:
            print(f"调用GPT-4.1时出错 (尝试 {attempt+1}/{max_retries}): {str(e)}")
            if attempt < max_retries - 1:
                print(f"等待 {retry_delay} 秒后重试...")
                time.sleep(retry_delay)
            else:
                print("达到最大重试次数，返回空结果")
                return {
                    "Uncollateralized overnight call rate": "",
                    "Interest rate applied to the complementary deposit facility": "",
                    "Basic loan rate": "",
                    "Other measures": ""
                }

def parse_date(date_str):
    """将日期字符串解析为datetime对象，用于排序"""
    try:
        return datetime.strptime(date_str, "%b %d, %Y")
    except:
        # 如果解析失败，返回一个很早的日期作为默认值
        return datetime(1900, 1, 1)

def process_cgmmo_data():
    # 创建一个空的DataFrame来存储所有结果（用于汇总）
    all_results_df = pd.DataFrame(columns=["Date", "Uncollateralized overnight call rate", "Interest rate applied to the complementary deposit facility", "Basic loan rate", "Other measures"])
    
    # 确保CGMMO目录存在
    if not os.path.exists(CGMMO_DIR):
        print(f"错误：目录 {CGMMO_DIR} 不存在")
        return
    
    # 遍历 CGMMO/ YYYY-MM / <文件夹>
    for ym in sorted(os.listdir(CGMMO_DIR)):
        ym_path = os.path.join(CGMMO_DIR, ym)
        if not os.path.isdir(ym_path):
            continue

        for folder_name in os.listdir(ym_path):
            folder_path = os.path.join(ym_path, folder_name)
            if not os.path.isdir(folder_path):
                continue

            folder_results_df = pd.DataFrame(columns=[
                "Date", "Uncollateralized overnight call rate",
                "Interest rate applied to the complementary deposit facility",
                "Basic loan rate", "Other measures"
            ])

            txt_files = [f for f in os.listdir(folder_path) if f.endswith(".txt")]
            for txt_file in txt_files:
                txt_path = os.path.join(folder_path, txt_file)
                with open(txt_path, "r", encoding="utf-8") as f:
                    content = f.read()
                result = process_content_with_llm(content)
                folder_results_df = pd.concat([folder_results_df, pd.DataFrame([result])], ignore_index=True)
                all_results_df = pd.concat([all_results_df, pd.DataFrame([result])], ignore_index=True)

            folder_excel_path = os.path.join(folder_path, f"{folder_name}.xlsx")
            folder_results_df.to_excel(folder_excel_path, index=False)

            # 新增：额外保存到 output/japanese_cb/individual analysis/YYYY/MM/，命名 YYYY-MM-DD_标题.xlsx
            ym = os.path.basename(os.path.dirname(folder_path))  # 'YYYY-MM'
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
    summary_excel_path = os.path.join(CGMMO_DIR, "CGMMO summary.xlsx")
    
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
    # 处理CGMMO数据
    process_cgmmo_data()