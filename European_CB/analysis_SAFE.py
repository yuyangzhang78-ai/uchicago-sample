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
SAFE_DIR = os.path.join(ECB_OUTPUT_DIR, "SAFE")
ECB_EXCEL_PATH = os.path.join(ECB_OUTPUT_DIR, "ECB.xlsx")

# 初始化OpenAI客户端
client = OpenAI(api_key=OPENAI_API_KEY)

# 大模型提示词
SAFE_PROMPT = """
Extract Survey on the Access to Finance of Enterprises data from the ECB document and format as tab-separated table.

IMPORTANT RULES:
- Extract the most recent/latest data mentioned in the document (Quarter format, e.g., 1Q2025)
- Extract numerical values only (no % symbols)
- For net increases/decreases, use negative numbers in parentheses for decreases, e.g., (12.0) for a 12% decrease
- For "Net increase / decrease in firms reporting rising cost pressures over the past three months", keep text values (like "increased", "decreased", "unchanged") as is
- Leave blank if unavailable

Output format (tab-separated):
Date\t1Q2025
Net increase / decrease in interest rates on bank loans\t(12.0)
Net increase / decrease in other financing costs\t24.0
Net increase / decrease in the need for bank loans\t(4.0)
Net increase / decrease in the availability of bank loans\t(1.0)
Change in bank loan financing gap\t(1.0)
Net increase / decrease in availability of external financing\t(21.0)
Net increase / decrease in firms indicated an improvement in banks' willingness to lend\t7.0

Net increase / decrease in firms reported an increase in turnover over the last three months\t6.0
Net increase / decrease in firms becoming optimistic about developments in the next quarter\t30.0
Net increase / decrease in firms saw a deterioration in their profits compared with the previous survey round\t(16.0)
Net increase / decrease in firms reporting rising cost pressures over the past three months\tincreased

Firms' expectations of selling prices over the next 12 months\t2.9
Firms' expectations for wage costs over the next 12 months\t3.0
Firm's expectation for other production costs over the next 12 months\t4.0

Median expectations for annual inflation\t
one year ahead\t2.9
three year ahead\t3.0
five year ahead\t3.0
% of Firms seeing risks to the upside\t30.0
% of Firms seeing balanced risks\t55.0
% of Firms seeing risks to the downside\t14.0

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
                {"role": "system", "content": "You are a helpful assistant designed to extract specific financial survey data from text and format it as a tab-separated table. You must identify the actual data points mentioned in the document and extract them accurately."},
                {"role": "user", "content": SAFE_PROMPT.format(text_content=text_content)}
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
        # 将"1Q2025"格式转换为datetime对象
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
        title = f'SAFE_{folder_name}'
        if len(title) > 31:
            title = title[:31]
        ws.title = title
        
        # 定义需要在下面插入空行的指标关键词（使用部分匹配而非完全匹配）
        insert_empty_after_keywords = [
            'willingness to lend',
            'firms reporting rising cost pressures',
            'other production costs over the next 12 months'
        ]
        
        # 写入数据并在指定位置插入空行
        for idx, row in df_transposed.iterrows():
            row_data = [idx] + row.tolist()
            ws.append(row_data)
            
            # 如果当前行包含需要插入空行的关键词，则插入空行
            should_insert_empty = False
            for keyword in insert_empty_after_keywords:
                if idx and keyword in idx:
                    should_insert_empty = True
                    break
                    
            if should_insert_empty:
                ws.append([''] * len(row_data))
        
        # 设置列宽
        ws.column_dimensions['A'].width = 80
        ws.column_dimensions['B'].width = 20
        
        # 保存文件到对应文件夹
        excel_path = os.path.join(folder_path, f"SAFE_{folder_name}.xlsx")
        wb.save(excel_path)
        print(f"成功保存单个Excel文件: {excel_path}")
        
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
        print(f"成功保存额外的Excel文件: {extra_excel_path}")
        
    except Exception as e:
        print(f"Error saving individual Excel for {folder_name}: {e}")

def save_to_ecb_excel(data_list):
    """保存汇总数据到ECB.xlsx的step5工作表"""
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
            # 如果step5工作表已存在，删除它
            if 'step5' in wb.sheetnames:
                wb.remove(wb['step5'])
        else:
            # 文件不存在，创建新工作簿
            wb = Workbook()
            # 删除默认的Sheet
            if 'Sheet' in wb.sheetnames:
                wb.remove(wb['Sheet'])
        
        # 创建step5工作表
        ws = wb.create_sheet('step5')
        
        # 转置数据
        df_transposed = df.T
        
        # 定义需要在下面插入空行的指标关键词（使用部分匹配而非完全匹配）
        insert_empty_after_keywords = [
            'willingness to lend',
            'firms reporting rising cost pressures',
            'other production costs over the next 12 months'
        ]
        
        # 写入数据并在指定位置插入空行
        for idx, row in df_transposed.iterrows():
            row_data = [idx] + row.tolist()
            ws.append(row_data)
            
            # 如果当前行包含需要插入空行的关键词，则插入空行
            should_insert_empty = False
            for keyword in insert_empty_after_keywords:
                if idx and keyword in idx:
                    should_insert_empty = True
                    break
                    
            if should_insert_empty:
                ws.append([''] * len(row_data))
        
        # 设置列宽
        ws.column_dimensions['A'].width = 80
        for col_num in range(2, df_transposed.shape[1] + 2):
            col_letter = chr(64 + col_num) if col_num <= 26 else chr(64 + col_num // 26) + chr(64 + col_num % 26)
            ws.column_dimensions[col_letter].width = 20
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        print(f"成功保存数据到 {ECB_EXCEL_PATH} 的 step5 工作表")
        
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
                    
                    # 只有当key不为空时才添加
                    if key:
                        data[key] = value
                else:
                    print(f"Warning: 分割后少于2部分: {line}")
            else:
                print(f"Warning: 没有制表符: {line}")
        
        return data
    except Exception as e:
        print(f"Error parsing LLM output: {e}")
        return None

def read_txt_content(file_path):
    """读取txt文件内容"""
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        print(f"Error reading file {file_path}: {e}")
        return None

def process_all_safe_files():
    """处理SAFE目录下所有子文件夹中的txt文件"""
    all_data = []
    
    # 获取月份目录下的所有二级子文件夹
    try:
        subfolder_paths = [p for p in glob.glob(os.path.join(SAFE_DIR, "*", "*")) if os.path.isdir(p)]
    except Exception as e:
        print(f"Error accessing SAFE directory: {e}")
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

def apply_conditional_formatting_to_saved_file():
    """为已保存的ECB.xlsx文件中step5工作表应用条件格式化"""
    try:
        # 检查文件是否存在
        if not os.path.exists(ECB_EXCEL_PATH):
            print(f"错误：文件 {ECB_EXCEL_PATH} 不存在")
            return
        
        # 加载工作簿
        wb = load_workbook(ECB_EXCEL_PATH)
        
        # 检查step5工作表是否存在
        if 'step5' not in wb.sheetnames:
            print("错误：step5工作表不存在")
            return
        
        # 获取step5工作表
        ws = wb['step5']
        
        # 定义颜色
        light_red = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        light_green = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        
        # 获取工作表的总行数和列数
        total_rows = ws.max_row
        total_cols = ws.max_column
                
        colored_count = 0
        
        # 定义需要使用相反填色逻辑的指标关键词
        reverse_logic_keywords = [
            "Change in bank loan financing gap",
            "deterioration in their profits",
            "risks to the downside"
        ]
        
        # 定义不需要填充颜色的指标关键词
        no_color_keywords = [
            "Firms seeing balanced risks"
        ]
        
        # 定义需要特殊处理的指标关键词
        special_text_indicators = [
            "firms reporting rising cost pressures over the past three months"
        ]
        
        # 遍历每一行（从第2行开始，跳过标题行）
        for row in range(2, total_rows + 1):
            # 获取当前行第一列的值（指标名称）
            indicator_name = ws.cell(row=row, column=1).value
            
            # 跳过空行
            if not indicator_name:
                continue
                
            # 检查是否是不需要填充颜色的指标
            skip_coloring = False
            for keyword in no_color_keywords:
                if indicator_name and keyword in indicator_name:
                    skip_coloring = True
                    print(f"跳过填色: {indicator_name}")
                    break
                    
            if skip_coloring:
                continue
                
            # 检查是否是需要特殊处理的指标（基于文本内容而非数值比较）
            is_special_text_indicator = False
            for keyword in special_text_indicators:
                if indicator_name and keyword.lower() in indicator_name.lower():
                    is_special_text_indicator = True
                    print(f"特殊文本处理: {indicator_name}")
                    break
                    
            if is_special_text_indicator:
                # 对于特殊文本指标，检查每个单元格的文本内容
                for col in range(2, total_cols + 1):
                    cell = ws.cell(row=row, column=col)
                    if cell.value and isinstance(cell.value, str):
                        if "increas" in cell.value.lower():
                            cell.fill = light_red
                            colored_count += 1
                        elif "decreas" in cell.value.lower():
                            cell.fill = light_green
                            colored_count += 1
                continue
                
            # 判断是否使用相反的填色逻辑
            use_reverse_logic = False
            for keyword in reverse_logic_keywords:
                if indicator_name and keyword in indicator_name:
                    use_reverse_logic = True
                    break
                    
            # 收集当前行所有有数值的单元格（从第2列开始，跳过第一列）
            numeric_cells = []
            for col in range(2, total_cols + 1):
                cell = ws.cell(row=row, column=col)
                # 判断单元格是否包含数值
                if cell.value is not None and isinstance(cell.value, (int, float)) or \
                   (isinstance(cell.value, str) and cell.value.replace('.', '', 1).replace('(', '').replace(')', '').isdigit()):
                    try:
                        # 处理括号表示的负数
                        if isinstance(cell.value, str) and '(' in cell.value and ')' in cell.value:
                            value = -float(cell.value.replace('(', '').replace(')', ''))
                        else:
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
                        if use_reverse_logic:
                            # 对于特定指标，左>右是好的（填绿色）
                            current_cell.fill = light_green
                        else:
                            # 对于一般指标，左>右是不好的（填红色）
                            current_cell.fill = light_red
                        colored_count += 1
                    elif current_value < next_value:
                        if use_reverse_logic:
                            # 对于特定指标，左<右是不好的（填红色）
                            current_cell.fill = light_red
                        else:
                            # 对于一般指标，左<右是好的（填绿色）
                            current_cell.fill = light_green
                        colored_count += 1
        
        # 在工作表的最前面插入一行
        ws.insert_rows(1)
        # 在新插入的第一行第一列添加标题
        ws.cell(row=1, column=1).value = "ECB Survey on the Access to Finance of Enterprises (%)"
        
        # 保存文件
        wb.save(ECB_EXCEL_PATH)
        print(f"条件格式化完成，标题行已添加，文件已保存: {ECB_EXCEL_PATH}")
        
    except Exception as e:
        print(f"应用条件格式化时发生错误: {e}")

def main():
    """主函数：处理所有SAFE文件并汇总到Excel"""
    # 确保输出目录存在
    try:
        os.makedirs(ECB_OUTPUT_DIR, exist_ok=True)
    except Exception as e:
        print(f"Error creating output directory: {e}")
        return
    
    # 处理所有文件
    processed_data = process_all_safe_files()
    
    # 保存到ECB Excel文件的step5工作表
    save_to_ecb_excel(processed_data)
    
    # 在Excel生成完成后，单独应用条件格式化
    print("\n=== 开始应用条件格式化 ===")
    apply_conditional_formatting_to_saved_file()

if __name__ == "__main__":
    main()