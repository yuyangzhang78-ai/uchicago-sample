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
CES_DIR = os.path.join(ECB_OUTPUT_DIR, "CES")
ECB_EXCEL_PATH = os.path.join(ECB_OUTPUT_DIR, "ECB.xlsx")

# 初始化OpenAI客户端
client = OpenAI(api_key=OPENAI_API_KEY)

# 大模型提示词
CES_PROMPT = """
Extract Consumer Expectations Survey data from the ECB document and format as tab-separated table:

1. Date (Month-YY format, e.g., Apr-25)
2. Economic growth expectations for next 12 months
3. Inflation data: previous 12 months, next 12 months, 3 years ahead, 5 years ahead
4. Uncertainty about inflation expectations (increased/decreased/unchanged)
5. Nominal income growth expectations next 12 months
6. Perceived/Expected nominal spending growth (previous/next 12 months)
7. Unemployment rate expectations 12 months ahead
8. Job finding/loss probabilities
9. Home price change expectations next 12 months
10. Mortgage interest rate expectations
11. Credit access tightening (previous/next 12 months)
12. Credit application share (past 3 months)

Output format (tab-separated):
Date\tApr-25
Economic growth expectations for the next 12 months\t-1.9
over the previous 12 months\t3.1
over the next 12 months\t3.1
for three years ahead\t2.5
for five years ahead\t2.1
Uncertainty about inflation expectations over the next 12 months\tincreased
\t
Nominal income growth expectations over the next 12 months\t0.9
Perceived nominal spending growth over the previous 12 months\t4.9
Expected nominal spending growth over the next 12 months\t3.7
\t
Economic growth expectations for the next 12 months\t-1.9
Expectations for the unemployment rate 12 months ahead\t10.5
Expected probability of finding a job by unemployed respondents\t21.9
Expected probability of job loss over the next three months by employed respondents\t8.4
\t
Expected home price change over the next 12 months\t3.2
Expectations for mortgage interest rates 12 months ahead\t4.5
Net percentage of households reporting a tightening in access to credit over the previous 12 months\t21.7
Net percentage of households expecting a tightening in access to credit over the next 12 months\t20.8
The share of consumers who reported having applied for credit during the past three months\t15.6

Rules:
- Extract numerical values only (no % symbols)
- Leave blank if unavailable
- Date from titles like \"ECB Consumer Expectations Survey results – April 2025\"
- Include empty lines (\t) for grouping
- Use the exact format shown above with real values, not placeholders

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
                {"role": "system", "content": "You are a helpful assistant designed to extract specific financial survey data from text and format it as a tab-separated table."},
                {"role": "user", "content": CES_PROMPT.format(text_content=text_content)}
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
        # 将"Mar-25"格式转换为datetime对象
        return datetime.strptime(date_str + "-01", "%b-%y-%d")
    except:
        try:
            # 尝试其他可能的格式
            return datetime.strptime(date_str + "-01", "%B-%y-%d")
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
        title = f'CES_{folder_name}'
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
        excel_path = os.path.join(folder_path, f"CES_{folder_name}.xlsx")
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

def is_numeric(value):
    """检查值是否为数字"""
    if value is None or value == '' or value == ' ':
        return False
    try:
        float(str(value).strip())
        return True
    except (ValueError, TypeError):
        return False

def save_to_ecb_excel(data_list):
    """保存汇总数据到ECB.xlsx的step3工作表"""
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
        
        # 转置数据
        df_transposed = df.T
        
        # 检查ECB.xlsx文件是否存在
        if os.path.exists(ECB_EXCEL_PATH):
            # 文件存在，加载现有工作簿
            wb = load_workbook(ECB_EXCEL_PATH)
            # 如果step3工作表已存在，删除它
            if 'step3' in wb.sheetnames:
                wb.remove(wb['step3'])
        else:
            # 文件不存在，创建新工作簿
            wb = Workbook()
            # 删除默认的Sheet
            if 'Sheet' in wb.sheetnames:
                wb.remove(wb['Sheet'])
        
        # 创建step3工作表
        ws = wb.create_sheet('step3')
        
        # 定义需要在下面插入空行的指标
        insert_empty_after = [
            'Uncertainty about inflation expectations over the next 12 months',
            'Expected nominal spending growth over the next 12 months',
            'Expected probability of job loss over the next three months by employed respondents'
        ]
        
        # 写入数据并在指定位置插入空行
        for idx, row in df_transposed.iterrows():
            row_data = [idx] + row.tolist()
            ws.append(row_data)
            
            # 如果当前行是需要插入空行的指标，则插入空行
            if idx in insert_empty_after:
                ws.append([''] * len(row_data))
        
        # 设置列宽
        ws.column_dimensions['A'].width = 60
        for col_num in range(2, df_transposed.shape[1] + 2):
            col_letter = chr(64 + col_num)
            ws.column_dimensions[col_letter].width = 20
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        
    except Exception as e:
        print(f"Error saving to ECB Excel: {e}")

def parse_llm_output(llm_output, source_file):
    """解析大模型输出为结构化数据"""
    if not llm_output:
        return None
        
    try:
        lines = llm_output.strip().split('\n')
        data = {}
        
        for line in lines:
            if '\t' in line:
                parts = line.split('\t')
                if len(parts) >= 2:
                    key = parts[0].strip()
                    value = parts[1].strip() if parts[1].strip() else ''
                    if key:  # 只有当key不为空时才添加
                        data[key] = value
        
        return data
    except Exception as e:
        print(f"Error parsing LLM output: {e}")
        return None

def process_all_ces_files():
    """处理CES目录下所有子文件夹中的txt文件"""
    all_data = []
    
    # 获取月份目录下的所有二级子文件夹
    try:
        subfolder_paths = [p for p in glob.glob(os.path.join(CES_DIR, "*", "*")) if os.path.isdir(p)]
    except Exception as e:
        print(f"Error accessing CES directory: {e}")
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
    """为已保存的ECB.xlsx文件中step3工作表应用条件格式化"""
    try:
        # 检查文件是否存在
        if not os.path.exists(ECB_EXCEL_PATH):
            print(f"错误：文件 {ECB_EXCEL_PATH} 不存在")
            return
        
        # 加载工作簿
        wb = load_workbook(ECB_EXCEL_PATH)
        
        # 检查step3工作表是否存在
        if 'step3' not in wb.sheetnames:
            print("错误：step3工作表不存在")
            return
        
        # 获取step3工作表
        ws = wb['step3']
        
        # 定义颜色
        light_red = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        light_green = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        
        # 获取工作表的总行数和列数
        total_rows = ws.max_row
        total_cols = ws.max_column
        
        print(f"开始应用条件格式化，总行数: {total_rows}, 总列数: {total_cols}")
        
        # 定义需要反转填充逻辑的关键词
        reverse_logic_keywords = [
            "Expected probability of job loss",
            "Net percentage of households reporting a tightening",
            "Net percentage of households expecting a tightening"
        ]
        
        colored_count = 0
        
        # 遍历每一行（从第2行开始，跳过标题行）
        for row in range(2, total_rows + 1):
            # 获取当前行的指标名称（第一列）
            indicator_name = ws.cell(row=row, column=1).value
            
            # 判断是否需要反转填充逻辑
            is_reverse_logic = False
            if indicator_name:
                for keyword in reverse_logic_keywords:
                    if keyword in indicator_name:
                        is_reverse_logic = True
                        print(f"  指标 '{indicator_name}' 包含关键词 '{keyword}'，将使用相反的填色逻辑")
                        break
            
            # 收集当前行所有有数值的单元格（从第2列开始，跳过第一列）
            numeric_cells = []
            for col in range(2, total_cols + 1):
                cell = ws.cell(row=row, column=col)
                if is_numeric(cell.value):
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
                        # 根据指标类型使用不同的填色逻辑
                        if is_reverse_logic:
                            current_cell.fill = light_green  # 反转逻辑：左>右，填绿色
                            colored_count += 1
                        else:
                            current_cell.fill = light_red  # 普通逻辑：左>右，填红色
                            colored_count += 1
                    elif current_value < next_value:
                        # 根据指标类型使用不同的填色逻辑
                        if is_reverse_logic:
                            current_cell.fill = light_red  # 反转逻辑：左<右，填红色
                            colored_count += 1
                        else:
                            current_cell.fill = light_green  # 普通逻辑：左<右，填绿色
                            colored_count += 1
                    else:
                        print(f"结果: 左=右，列{current_col}不着色")
            else:
                print(f"跳过第 {row} 行：数值单元格少于2个")
        
        print(f"\n总共为 {colored_count} 个单元格着色")
        
        # 在工作表的最前面插入一行
        ws.insert_rows(1)
        # 在新插入的第一行第一列添加标题
        ws.cell(row=1, column=1).value = "ECB Survey of Consumer Expectations (%)"
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        print(f"条件格式化完成，标题行已添加，文件已保存: {ECB_EXCEL_PATH}")
        
    except Exception as e:
        print(f"应用条件格式化时发生错误: {e}")

def main():
    """主函数：处理所有CES文件并汇总到Excel"""
    # 确保输出目录存在
    try:
        os.makedirs(ECB_OUTPUT_DIR, exist_ok=True)
    except Exception as e:
        print(f"Error creating output directory: {e}")
        return
    
    # 处理所有文件
    processed_data = process_all_ces_files()
    
    # 保存到ECB Excel文件的step3工作表
    save_to_ecb_excel(processed_data)
    
    # 在Excel生成完成后，单独应用条件格式化
    print("\n=== 开始应用条件格式化 ===")
    apply_conditional_formatting_to_saved_file()

if __name__ == "__main__":
    main()