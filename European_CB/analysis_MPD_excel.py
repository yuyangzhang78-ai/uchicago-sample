import os
import glob
import pandas as pd
from openai import OpenAI
import time
from datetime import datetime
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl import Workbook, load_workbook
from config import OPENAI_API_KEY, ECB_OUTPUT_DIR

# 设置目录
MPD_DIR = os.path.join(ECB_OUTPUT_DIR, "MPD")
EXCEL_FILE_PATH = os.path.join(ECB_OUTPUT_DIR, "ECB.xlsx")

# 初始化OpenAI客户端
client = OpenAI(api_key=OPENAI_API_KEY)

# 大模型提示词
INTEREST_RATE_PROMPT = """
You are an expert financial analyst. Please find the paragraph in the following ECB monetary policy document that details the latest interest rate decisions. This paragraph usually starts with a phrase like 'The Governing Council today decided to lower/raise/keep unchanged the three key ECB interest rates...' and will mention rates for the 'deposit facility', 'main refinancing operations', and 'marginal lending facility'.

Once you find this paragraph, extract the information and format it EXACTLY as a tab-separated table like the example below. Do not include any other text, explanations, or markdown.

Example Output Format:
Effective date	April-23-2025
interest rate on the deposit facility	2.25 (-0.25)
interest rate on the main refinancing operations	2.40 (-0.25)
interest rate on the marginal lending facility	2.65 (-0.25)

IMPORTANT RULES:
1. Where X.XX is the new rate and (Y.YY) is the change in basis points (e.g., -0.25 or +0.50 or unchanged). If a specific rate or change is not mentioned, leave that part blank but maintain the tab separation.
2. The 'Effective date' MUST be in the format 'Month-DD-YYYY' (e.g., April-23-2025).
3. Return only the raw data in the specified tab-separated format without any additional commentary or formatting. Do not include Any markdown formatting (such as bold text, or headings), Any explanatory notes, and Any formatting symbols like asterisks (**) for emphasis

Document content:
{text_content}
"""

def read_txt_content(file_path):
    """读取txt文件内容"""
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        print(f"Error reading file {file_path}: {e}")
        return None

def extract_data_with_llm(text_content):
    """使用大模型提取数据"""
    if not text_content:
        return None
        
    try:
        response = client.chat.completions.create(
            model="gpt-4.1",  # 修正模型名称
            messages=[
                {"role": "system", "content": "You are a helpful assistant designed to extract specific financial data from text and format it as a tab-separated table."},
                {"role": "user", "content": INTEREST_RATE_PROMPT.format(text_content=text_content)}
            ],
            temperature=0.0  # 为了结果的确定性
        )
        extracted_text = response.choices[0].message.content
        if isinstance(extracted_text, str):
            return extracted_text.strip()
        else:
            print(f"LLM returned non-string data: {extracted_text}")
            return None
            
    except Exception as e:
        print(f"Error calling OpenAI API: {e}")
        return None

def parse_date_for_sorting(date_str):
    """解析日期字符串用于排序"""
    try:
        # 将"July-18-2024"格式转换为datetime对象
        return datetime.strptime(date_str, "%B-%d-%Y")
    except:
        try:
            # 尝试其他可能的格式
            return datetime.strptime(date_str, "%b-%d-%Y")
        except:
            # 如果解析失败，返回一个很早的日期
            return datetime(1900, 1, 1)

def parse_llm_output(llm_output, source_file):
    """解析大模型输出为结构化数据"""
    if not llm_output:
        return None
        
    try:
        lines = llm_output.strip().split('\n')
        data = {}
        
        for line in lines:
            if '\t' in line:
                key, value = line.split('\t', 1)
                data[key.strip()] = value.strip()
        
        return data
    except Exception as e:
        print(f"Error parsing LLM output: {e}")
        return None

def save_to_excel(data_list):
    """将数据保存到Excel文件（转置格式，按日期排序，设置列宽）"""
    if not data_list:
        print("No data to save")
        return
        
    try:
        # 转换为DataFrame
        df = pd.DataFrame(data_list)
        
        # 按日期排序（从近到远）
        if 'Effective date' in df.columns:
            # 创建排序键
            df['sort_date'] = df['Effective date'].apply(parse_date_for_sorting)
            # 按日期降序排序（最新的在前）
            df = df.sort_values('sort_date', ascending=False)
            # 删除临时排序列
            df = df.drop('sort_date', axis=1)
        
        # 转置数据
        df_transposed = df.T
        
        # 创建最终数据结构
        final_data = []
        
        # 第一行：标题行
        title_row = ['Key ECB interest rates (%)'] + [''] * (df_transposed.shape[1])
        final_data.append(title_row)
        
        # 添加转置后的数据行
        for idx, row in df_transposed.iterrows():
            final_data.append([idx] + row.tolist())
        
        # 检查ECB.xlsx文件是否存在
        if os.path.exists(EXCEL_FILE_PATH):
            # 文件存在，加载现有工作簿
            wb = load_workbook(EXCEL_FILE_PATH)
            # 如果step2工作表已存在，删除它
            if 'step2' in wb.sheetnames:
                wb.remove(wb['step2'])
        else:
            # 文件不存在，创建新工作簿
            wb = Workbook()
            # 删除默认的Sheet
            if 'Sheet' in wb.sheetnames:
                wb.remove(wb['Sheet'])
        
        # 创建step2工作表
        ws = wb.create_sheet('step2')
        
        # 写入数据
        for row_data in final_data:
            ws.append(row_data)
        
        # 设置列宽
        # 第一列宽度为60
        ws.column_dimensions['A'].width = 60
        
        # 其他列宽度为20
        for col_num in range(2, len(final_data[0]) + 1):
            col_letter = chr(64 + col_num)  # B, C, D, ...
            ws.column_dimensions[col_letter].width = 20
        
        # 保存文件
        wb.save(EXCEL_FILE_PATH)
        
    except Exception as e:
        print(f"Error saving to Excel: {e}")

def process_all_mpd_files():
    """处理MPD目录下所有子文件夹中的txt文件"""
    all_data = []
    
    # 查找所有子文件夹中的txt文件（包含YYYY-MM月份层级）
    txt_pattern = os.path.join(MPD_DIR, "*", "*", "*.txt")
    txt_files = glob.glob(txt_pattern)
    
    print(f"Found {len(txt_files)} txt files to process")
    
    for txt_file in txt_files:
        content = read_txt_content(txt_file)
        if not content:
            print(f"Skipping {txt_file} due to read error")
            continue
            
        llm_output = extract_data_with_llm(content)
        if not llm_output:
            print(f"Skipping {txt_file} due to LLM processing error")
            continue
            
        parsed_data = parse_llm_output(llm_output, os.path.basename(txt_file))
        if parsed_data:
            all_data.append(parsed_data)
            # 新增：保存每个文件的单独 Excel 到 individual analysis（命名规则与 CES 一致）
            save_individual_excel_to_separate_analysis(parsed_data, txt_file)
        else:
            print(f"Failed to parse LLM output for: {txt_file}")
            
        time.sleep(1)
    
    return all_data

def save_individual_excel_to_separate_analysis(parsed_data, txt_file):
    """将单个解析结果保存到 individual analysis/YYYY/MM/YYYY-MM-DD_文章名.xlsx"""
    try:
        # 解析月份目录与文件夹名
        # txt_file: MPD/YYYY-MM/YYYY-MM-DD_文章名/xxx.txt
        month_dir = os.path.dirname(os.path.dirname(txt_file))  # MPD/YYYY-MM
        month_str = os.path.basename(month_dir)                 # YYYY-MM
        try:
            year, month = month_str.split('-')
        except Exception:
            year, month = (month_str[:4], month_str[5:7])
        
        folder_path = os.path.dirname(txt_file)                 # MPD/YYYY-MM/YYYY-MM-DD_文章名
        folder_name = os.path.basename(folder_path)             # YYYY-MM-DD_文章名
        
        date_part, doc_part = (folder_name.split('_', 1) if '_' in folder_name else (folder_name, folder_name))
        
        # 转置写入（与 CES/SAFE 一致：A 列指标名称，B 列值）
        df = pd.DataFrame([parsed_data])
        df_transposed = df.T
        
        wb = Workbook()
        ws = wb.active
        title = f'MPD_{folder_name}'
        if len(title) > 31:
            title = title[:31]
        ws.title = title
        
        for idx, row in df_transposed.iterrows():
            row_data = [idx] + row.tolist()
            ws.append(row_data)
        
        ws.column_dimensions['A'].width = 80
        ws.column_dimensions['B'].width = 20
        
        # 目标目录与文件名
        target_dir = os.path.join(ECB_OUTPUT_DIR, "individual analysis", year, month)
        os.makedirs(target_dir, exist_ok=True)
        excel_path = os.path.join(target_dir, f"{date_part}_{doc_part}.xlsx")
        wb.save(excel_path)
    except Exception as e:
        print(f"Error saving individual MPD Excel for {txt_file}: {e}")

def main():
    """主函数：处理所有MPD文件并汇总到Excel"""
    print("Starting MPD files processing...")
    
    # 确保输出目录存在
    os.makedirs(ECB_OUTPUT_DIR, exist_ok=True)
    
    # 处理所有文件
    processed_data = process_all_mpd_files()
    
    # 保存到Excel
    save_to_excel(processed_data)
    
    print("Processing completed!")

if __name__ == "__main__":
    main()