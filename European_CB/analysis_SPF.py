import os
import glob
import pandas as pd
from openai import OpenAI
import time
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from config import OPENAI_API_KEY, ECB_OUTPUT_DIR

# 设置目录
SPF_DIR = os.path.join(ECB_OUTPUT_DIR, "SPF")
ECB_EXCEL_PATH = os.path.join(ECB_OUTPUT_DIR, "ECB.xlsx")

# 初始化OpenAI客户端
client = OpenAI(api_key=OPENAI_API_KEY)

# 大模型提示词
SPF_PROMPT = """
Extract Survey of Professional Forecasters (SPF) data from the ECB document's tables and format as tab-separated table:

1. Date (Quarter format, e.g., 2Q2025, 1Q2024, etc.) - When multiple dates appear in the tables, always select the latest one, not the previous one
2. Expectations for headline inflation (HICP) for available years and Longer term
3. Expectations for core HICP inflation (excluding energy, food, alcohol and tobacco) for available years and Longer term
4. Expectations for real GDP growth for available years and Longer term
5. Expectations for unemployment rate for available years and Longer term

IMPORTANT RULES: 
- Extract data from the tables in the document
- The years are NOT fixed. Extract the actual years mentioned in the document's tables
- If the document mentions "Longer-term expectations refer to 2028 or 2029" (or any specific future years), use "Longer term" instead of listing those specific years
- Extract numerical values only (no % symbols)
- Leave blank if unavailable

Output format (tab-separated):
Date\t2Q2025
Expectations for headline inflation (HICP)\t
HICP_2023\t[value]
HICP_2024\t[value]
HICP_2025\t[value]
HICP_Longer term\t[value]

Expectations for core HICP inflation (excluding energy, food, alcohol and tobacco)\t
Core_2023\t[value]
Core_2024\t[value]
Core_2025\t[value]
Core_Longer term\t[value]

Expectations for real GDP growth\t
GDP_2023\t[value]
GDP_2024\t[value]
GDP_2025\t[value]
GDP_Longer term\t[value]

Expectations for unemployment rate\t
Unemp_2023\t[value]
Unemp_2024\t[value]
Unemp_2025\t[value]
Unemp_Longer term\t[value]

Document: {text_content}
"""

def extract_data_with_llm(text_content):
    """使用大模型提取数据"""
    if not text_content:
        return None
        
    try:
        response = client.chat.completions.create(
            model="gpt-4.1",
            messages=[
                {"role": "system", "content": "You are a helpful assistant designed to extract specific financial survey data from text and format it as a tab-separated table. You must identify the actual years mentioned in the document and not assume predetermined years."},
                {"role": "user", "content": SPF_PROMPT.format(text_content=text_content)}
            ],
            temperature=0.0
        )
        extracted_text = response.choices[0].message.content
        
        # 打印大模型返回的结果
        print("=== LLM Response ===")
        print(extracted_text)
        print("====================")
        
        if isinstance(extracted_text, str):
            return extracted_text.strip()
        else:
            print(f"Error: LLM returned non-string data: {extracted_text}")
            return None
            
    except Exception as e:
        print(f"Error calling OpenAI API: {e}")
        return None

def parse_date_for_sorting(date_str):
    """解析日期字符串用于排序"""
    try:
        # 将"2Q2025"格式转换为datetime对象
        if 'Q' in date_str:
            year = int(date_str[-4:])
            quarter = int(date_str[0])
            month = quarter * 3  # 简单映射：1Q->3月, 2Q->6月, 3Q->9月, 4Q->12月
            return datetime(year, month, 1)
        else:
            # 如果不是季度格式，尝试其他格式
            return datetime.strptime(date_str + "-01", "%Y-%m-%d")
    except:
        # 如果解析失败，返回一个很早的日期
        return datetime(1900, 1, 1)

def save_individual_excel(data, folder_path, folder_name):
    """保存单个文件夹的数据到Excel"""
    if not data:
        print(f"Error: No data to save for folder: {folder_name}")
        return
        
    try:
        # 创建DataFrame
        df = pd.DataFrame([data])
        
        # 转置数据
        df_transposed = df.T
        
        # 使用openpyxl创建工作簿
        wb = Workbook()
        ws = wb.active
        
        # 限制工作表标题长度，避免超过31字符的警告
        title = f'SPF_{folder_name}'
        if len(title) > 31:
            title = title[:31]
        ws.title = title
        
        # 写入数据（不包含标题行，直接从指标开始）
        for idx, row in df_transposed.iterrows():
            row_data = [idx] + row.tolist()
            ws.append(row_data)
        
        # 设置列宽
        ws.column_dimensions['A'].width = 80
        ws.column_dimensions['B'].width = 20
        
        # 保存文件到对应文件夹（原逻辑，保留）
        excel_path = os.path.join(folder_path, f"SPF_{folder_name}.xlsx")
        wb.save(excel_path)
        
        # 新增：再保存一份到 individual analysis/YYYY/MM/YYYY-MM-DD_文章名.xlsx
        month_str = os.path.basename(os.path.dirname(folder_path))  # e.g., '2024-09'
        try:
            year, month = month_str.split('-')
        except Exception:
            year, month = (month_str[:4], month_str[5:7])
        date_part, doc_part = (folder_name.split('_', 1) if '_' in folder_name else (folder_name, folder_name))
        target_dir = os.path.join(ECB_OUTPUT_DIR, "individual analysis", year, month)
        os.makedirs(target_dir, exist_ok=True)
        extra_excel_path = os.path.join(target_dir, f"{date_part}_{doc_part}.xlsx")
        wb.save(extra_excel_path)
        
    except Exception as e:
        print(f"Error saving individual Excel for {folder_name}: {e}")

def save_to_ecb_excel(data_list):
    """保存汇总数据到ECB.xlsx的step4工作表"""
    if not data_list:
        print("Error: No data to save")
        return
        
    try:
        # 转换为DataFrame
        df = pd.DataFrame(data_list)
        
        # 按日期排序（从近到远）
        if 'Date' in df.columns:
            df['sort_date'] = df['Date'].apply(parse_date_for_sorting)
            df = df.sort_values('sort_date', ascending=False)
            df = df.drop('sort_date', axis=1)
        
        # 检查ECB.xlsx文件是否存在
        if os.path.exists(ECB_EXCEL_PATH):
            # 文件存在，加载现有工作簿
            wb = load_workbook(ECB_EXCEL_PATH)
            # 如果step4工作表已存在，删除它
            if 'step4' in wb.sheetnames:
                wb.remove(wb['step4'])
        else:
            # 文件不存在，创建新工作簿
            wb = Workbook()
            # 删除默认的Sheet
            if 'Sheet' in wb.sheetnames:
                wb.remove(wb['Sheet'])
        
        # 创建step4工作表
        ws = wb.create_sheet('step4')
        
        # 重新组织数据结构
        # 1. 首先添加日期行
        date_row = ['Date'] + df['Date'].tolist()
        ws.append(date_row)
        
        # 2. 添加各个指标类别和年份
        categories = [
            'Expectations for headline inflation (HICP)',
            'Expectations for core HICP inflation (excluding energy, food, alcohol and tobacco)',
            'Expectations for real GDP growth',
            'Expectations for unemployment rate'
        ]
        
        prefixes = {
            'Expectations for headline inflation (HICP)': 'HICP_',
            'Expectations for core HICP inflation (excluding energy, food, alcohol and tobacco)': 'Core_',
            'Expectations for real GDP growth': 'GDP_',
            'Expectations for unemployment rate': 'Unemp_'
        }
        
        for category in categories:
            # 添加类别标题
            ws.append([category] + [''] * len(df))
            
            # 获取该类别的所有年份
            prefix = prefixes[category]
            years = set()
            for col in df.columns:
                if col.startswith(prefix):
                    year = col.replace(prefix, '')
                    years.add(year)
            
            # 按年份排序（数字年份在前，Longer term在最后）
            sorted_years = sorted([y for y in years if y != 'Longer term'])
            if 'Longer term' in years:
                sorted_years.append('Longer term')
            
            # 添加每个年份的数据行
            for year in sorted_years:
                col_name = f"{prefix}{year}"
                if col_name in df.columns:
                    row_data = [year] + df[col_name].tolist()
                    ws.append(row_data)
            
            # 在每个类别后添加空行
            ws.append([''] * (len(df) + 1))
        
        # 设置列宽
        ws.column_dimensions['A'].width = 80
        for col_num in range(2, len(df) + 2):
            col_letter = chr(64 + col_num)
            ws.column_dimensions[col_letter].width = 20
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        print(f"成功保存数据到 {ECB_EXCEL_PATH} 的 step4 工作表")
        
    except Exception as e:
        print(f"Error saving to ECB Excel: {e}")

def parse_llm_output(llm_output, source_file):
    """解析大模型输出为结构化数据"""
    if not llm_output:
        return None
        
    try:
        lines = llm_output.strip().split('\n')
        data = {}
        
        for i, line in enumerate(lines):
            
            # 跳过空行
            if not line.strip():
                continue
                
            if '\t' in line:
                parts = line.split('\t')
                
                if len(parts) >= 2:
                    key = parts[0].strip()
                    value = parts[1].strip() if len(parts) > 1 and parts[1].strip() else ''
                    
                    # 只有当key不为空且value不为空时才添加
                    if key and value:
                        data[key] = value
                    elif key and not value:
                        # 这是一个分组标题，也要保留
                        data[key] = ''
                else:
                    print(f"Error: 分割后少于2部分")
            else:
                print(f"Error: 没有制表符")
        
        return data
    except Exception as e:
        print(f"Error parsing LLM output: {e}")
        return None

def process_all_spf_files():
    """处理SPF目录下所有子文件夹中的txt文件"""
    all_data = []
    
    # 获取月份目录下的所有二级子文件夹
    try:
        subfolder_paths = [p for p in glob.glob(os.path.join(SPF_DIR, "*", "*")) if os.path.isdir(p)]
    except Exception as e:
        print(f"Error accessing SPF directory: {e}")
        return []
    
    for subfolder_path in subfolder_paths:
        subfolder = os.path.basename(subfolder_path)
        
        # 查找当前子文件夹中的txt文件
        txt_files = glob.glob(os.path.join(subfolder_path, "*.txt"))
        
        folder_data = []
        
        for txt_file in txt_files:
            content = read_txt_content(txt_file)
            if not content:
                continue
                
            llm_output = extract_data_with_llm(content)
            if not llm_output:
                continue
                
            parsed_data = parse_llm_output(llm_output, os.path.basename(txt_file))
            if parsed_data:
                folder_data.append(parsed_data)
                all_data.append(parsed_data)
                
            time.sleep(1)
        
        if folder_data:
            save_individual_excel(folder_data[0], subfolder_path, subfolder)
    
    return all_data

def read_txt_content(file_path):
    """读取txt文件内容"""
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        print(f"Error reading file {file_path}: {e}")
        return None

def apply_conditional_formatting_to_saved_file():
    """为已保存的ECB.xlsx文件中step4工作表应用条件格式化"""
    try:
        # 检查文件是否存在
        if not os.path.exists(ECB_EXCEL_PATH):
            print(f"错误：文件 {ECB_EXCEL_PATH} 不存在")
            return
        
        # 加载工作簿
        wb = load_workbook(ECB_EXCEL_PATH)
        
        # 检查step4工作表是否存在
        if 'step4' not in wb.sheetnames:
            print("错误：step4工作表不存在")
            return
        
        # 获取step4工作表
        ws = wb['step4']
        
        # 定义颜色
        light_red = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        light_green = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        
        # 获取工作表的总行数和列数
        total_rows = ws.max_row
        total_cols = ws.max_column
                
        colored_count = 0
        
        # 找到失业率部分的起始行和结束行
        unemployment_start_row = None
        unemployment_end_row = None
        
        for row in range(1, total_rows + 1):
            cell_value = ws.cell(row=row, column=1).value
            if cell_value == "Expectations for unemployment rate":
                unemployment_start_row = row
            elif unemployment_start_row is not None and not unemployment_end_row:
                # 如果已经找到失业率部分，并且遇到空行或新的指标类别，则标记为结束
                if not cell_value or cell_value in ["Expectations for headline inflation (HICP)", 
                                                  "Expectations for core HICP inflation (excluding energy, food, alcohol and tobacco)", 
                                                  "Expectations for real GDP growth"]:
                    unemployment_end_row = row - 1
        
        # 如果找到了失业率部分的起始行但没有找到结束行，则设置为最后一行
        if unemployment_start_row and not unemployment_end_row:
            unemployment_end_row = total_rows
                
        # 遍历每一行（从第2行开始，跳过标题行）
        for row in range(2, total_rows + 1):
            # 判断当前行是否在失业率部分的年份行（不包括标题行）
            is_unemployment_year_row = False
            if unemployment_start_row and unemployment_end_row:
                # 只有在失业率部分的起始行之后，且第一列是年份（不是标题）时才应用相反逻辑
                cell_value = ws.cell(row=row, column=1).value
                if row > unemployment_start_row and row <= unemployment_end_row and cell_value:
                    # 检查是否是年份行（而不是标题行）
                    if cell_value != "Expectations for unemployment rate":
                        is_unemployment_year_row = True
            
            # 收集当前行所有有数值的单元格（从第2列开始，跳过第一列）
            numeric_cells = []
            for col in range(2, total_cols + 1):
                cell = ws.cell(row=row, column=col)
                # 判断单元格是否包含数值
                if cell.value is not None and isinstance(cell.value, (int, float)) or \
                   (isinstance(cell.value, str) and cell.value.replace('.', '', 1).isdigit()):
                    try:
                        value = float(str(cell.value).strip())
                        numeric_cells.append((col, value, cell))
                    except (ValueError, TypeError):
                        continue
            
            # 如果有至少2个数值单元格，进行相邻比较
            if len(numeric_cells) >= 2:
                for i in range(len(numeric_cells) - 1):
                    current_col, current_value, current_cell = numeric_cells[i]
                    next_col, next_value, next_cell = numeric_cells[i + 1]
                    
                    # 对当前单元格（左侧单元格）着色
                    if current_value > next_value:
                        # 失业率年份行使用相反的填色逻辑
                        if is_unemployment_year_row:
                            current_cell.fill = light_green  # 失业率年份行：左>右，填绿色
                            colored_count += 1
                        else:
                            current_cell.fill = light_red  # 普通行：左>右，填红色
                            colored_count += 1
                    elif current_value < next_value:
                        # 失业率年份行使用相反的填色逻辑
                        if is_unemployment_year_row:
                            current_cell.fill = light_red  # 失业率年份行：左<右，填红色
                            colored_count += 1
                        else:
                            current_cell.fill = light_green  # 普通行：左<右，填绿色
                            colored_count += 1
        
        # 在工作表的最前面插入一行
        ws.insert_rows(1)
        # 在新插入的第一行第一列添加标题
        ws.cell(row=1, column=1).value = "ECB Survey of Professional Forecasters (%)"
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        print(f"条件格式化完成，标题行已添加，文件已保存: {ECB_EXCEL_PATH}")
        
    except Exception as e:
        print(f"应用条件格式化时发生错误: {e}")

def main():
    """主函数：处理所有SPF文件并汇总到Excel"""
    # 确保输出目录存在
    try:
        os.makedirs(ECB_OUTPUT_DIR, exist_ok=True)
    except Exception as e:
        print(f"Error creating output directory: {e}")
        return
    
    # 处理所有文件
    processed_data = process_all_spf_files()
    
    # 保存到ECB Excel文件的step4工作表
    save_to_ecb_excel(processed_data)
    
    # 在Excel生成完成后，单独应用条件格式化
    print("\n=== 开始应用条件格式化 ===")
    apply_conditional_formatting_to_saved_file()

if __name__ == "__main__":
    main()