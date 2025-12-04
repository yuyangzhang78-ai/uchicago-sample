import os
import glob
from openai import OpenAI
import time
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import re
from openpyxl.styles import Font, Alignment
from openpyxl.styles.numbers import FORMAT_PERCENTAGE
from config import OPENAI_API_KEY, FED_OUTPUT_DIR, USE_LLM

# 设置输出目录
ECONOMIC_PROJECTIONS_DIR = os.path.join(FED_OUTPUT_DIR, "economic_projection")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

# 提取为单独的prompt变量 - 修改为返回Excel友好格式
TABLE_EXTRACTION_PROMPT = """
You are a professional Federal Reserve economic forecast data analyst.

1. Please find the table similar to "Table 1. Economic projections of Federal Reserve Board members and Federal Reserve Bank presidents, under their individual assumptions of projected appropriate monetary policy, December 2024" from the following Federal Reserve economic forecast pdf document.
2. This table contains the current and previous quarter's median economic projections. Please organize median projections according to "Change in real GDP", "Unemployment rate", "PCE inflation", "Core PCE inflation", and "Federal funds rate".
3. You MUST include the first row with "Indicator" and the actual quarter names (e.g., "December 2024" and "September 2024")
4. You MUST return the analysis results in EXACTLY the tab-separated format shown below. Each value should be separated by an actual tab character (not the string "\\t"). Use the following three-column format:
5. IMPORTANT: The years are NOT fixed. Extract the actual years mentioned in the document's tables
6. If any value is missing or not available in the document, leave it blank.

Indicator	December 2024	September 2024
Change in Real GDP Median projection for 2024	2.5%	2.5%
Change in Real GDP Median projection for 2025	2.1%	2.0%
Change in Real GDP Median projection for 2026	2.0%	2.0%
Change in Real GDP Median projection for 2027	2.0%	2.0%
Change in Real GDP Longer-run median	1.8%	1.8%
Unemployment Rate Median projection for 2024	4.4%	4.4%
Unemployment Rate Median projection for 2025	4.4%	4.3%
Unemployment Rate Median projection for 2026	4.3%	4.2%
Unemployment Rate Median projection for 2027	4.3%	4.2%
Unemployment Rate Longer-run median	4.2%	4.2%
PCE Inflation Median projection for 2024	2.4%	2.3%
PCE Inflation Median projection for 2025	2.5%	2.1%
PCE Inflation Median projection for 2026	2.1%	2.0%
PCE Inflation Median projection for 2027	2.1%	2.0%
PCE Inflation Longer-run median	2.0%	2.0%
Core PCE Inflation Median projection for 2024	2.8%	2.8%
Core PCE Inflation Median projection for 2025	2.2%	2.2%
Core PCE Inflation Median projection for 2026	2.2%	2.2%
Core PCE Inflation Median projection for 2027	2.2%	2.2%
Core PCE Inflation Longer-run median	2.2%	2.2%
Federal Funds Rate Median projection for 2024	4.4%	4.4%
Federal Funds Rate Median projection for 2025	3.9%	3.4%
Federal Funds Rate Median projection for 2026	3.4%	2.9%
Federal Funds Rate Median projection for 2027	3.4%	2.9%
Federal Funds Rate Longer-run median	2.9%	2.9%

Return only the raw data in the specified tab-separated format without any additional commentary or formatting. Do not include Any markdown formatting (such as bold text, or headings), Any explanatory notes, and Any formatting symbols like asterisks (**) for emphasis

"""


def analyze_pdf_with_indicator_check(pdf_file, max_retries=12, retry_delay=5):
    if not USE_LLM:
        print(f"USE_LLM is False. Skipping LLM analysis for {pdf_file} and returning placeholder data.")
        return """Indicator	December 2024	September 2024
Change in Real GDP Median projection for 2024	1.0%	1.0%
Change in Real GDP Median projection for 2025	1.0%	1.0%
Change in Real GDP Median projection for 2026	1.0%	1.0%
Unemployment Rate Median projection for 2024	4.0%	4.0%
Unemployment Rate Median projection for 2025	4.0%	4.0%
PCE Inflation Median projection for 2024	2.0%	2.0%
PCE Inflation Median projection for 2025	2.0%	2.0%
"""

    for attempt in range(max_retries):
        try:
            # 上传PDF文件
            file = client.files.create(
                file=open(pdf_file, "rb"),
                purpose="user_data"
            )
            # 使用大模型分析PDF文件
            response = client.responses.create(
                model="gpt-4.1",
                input=[
                    {
                        "role": "user",
                        "content": [
                            {
                                "type": "input_file",
                                "file_id": file.id,
                            },
                            {
                                "type": "input_text",
                                "text": TABLE_EXTRACTION_PROMPT,
                            },
                        ]
                    }
                ],
                temperature=0,
            )
            result = response.output_text
            # 检查首行是否为Indicator
            first_line = result.strip().split('\n')[0].strip().lower()
            if first_line.startswith("indicator"):
                return result
            else:
                print(f"第{attempt+1}次输出表头不是indicator，重试...")
                time.sleep(retry_delay)
        except Exception as e:
            print(f"处理文件时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
            time.sleep(retry_delay)
    print("多次尝试后仍未获得正确表头，建议人工检查。")
    return None

def save_to_excel(content, folder_path, file_name_base):
    """将内容保存为Excel文件"""
    try:
        # 只保留表格数据
        lines = content.strip().split('\n')
        table_lines = []
        
        for line in lines:
            # 检查是否包含制表符或"\t"字符串
            if '\t' in line or "\\t" in line:
                # 如果包含"\t"字符串，替换为实际的制表符
                processed_line = line.replace("\\t", "\t")
                table_lines.append(processed_line)
        
        if table_lines:
            # 解析表格数据
            data = []
            headers = ["Indicator", "Current Quarter", "Last Quarter"]  # 修改为三列表头
            
            for line in table_lines:
                values = line.split('\t')
                # 移除每个值两端的空白字符
                values = [v.strip() for v in values if v.strip()]
                if values:  # 确保有值
                    data.append(values)
            
            # 创建DataFrame
            df = pd.DataFrame(data, columns=headers[:len(data[0])])
            
            # 保存为Excel（原有逻辑）
            excel_path = os.path.join(folder_path, f"{file_name_base}_analysis.xlsx")
            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='projection')
            
            print(f"已保存Excel文件: {excel_path}")
            
            # 新增：额外保存到统一目录 output/federal_reserve/individual analysis/YYYY/MM/
            def find_iso_date_in_str(s):
                if not s:
                    return None
                for i in range(0, max(0, len(s) - 9)):
                    sub = s[i:i+10]
                    if len(sub) == 10 and sub[0:4].isdigit() and sub[4] == '-' and sub[5:7].isdigit() and sub[7] == '-' and sub[8:10].isdigit():
                        return sub
                return None
            
            # 优先从文件名提取日期，其次从文件夹路径提取
            date_str = find_iso_date_in_str(file_name_base) or find_iso_date_in_str(os.path.basename(folder_path)) or find_iso_date_in_str(folder_path)
            if date_str:
                year = date_str[:4]
                month = date_str[5:7]
                target_dir = os.path.join(FED_OUTPUT_DIR, "individual analysis", year, month)
                os.makedirs(target_dir, exist_ok=True)
                
                base_name = f"{date_str}_ecop.xlsx"
                extra_excel_path = os.path.join(target_dir, base_name)
                if os.path.exists(extra_excel_path):
                    idx = 1
                    while True:
                        candidate = os.path.join(target_dir, f"{date_str}_ecop_{idx}.xlsx")
                        if not os.path.exists(candidate):
                            extra_excel_path = candidate
                            break
                        idx += 1
                
                with pd.ExcelWriter(extra_excel_path, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name='projection')
                print(f"额外保存到统一目录: {extra_excel_path}")
            
            return excel_path
        else:
            print("无法解析表格数据")
            return None
    except Exception as e:
        print(f"创建Excel文件时出错: {str(e)}")
        return None

def create_summary_excel(projection_folders):
    print("开始创建数据汇总Excel...")
    
    # 创建一个空的DataFrame用于汇总数据
    summary_df = pd.DataFrame()
    
    # 遍历所有文件夹
    for folder in projection_folders:
        if not os.path.isdir(folder):
            continue
            
        folder_name = os.path.basename(folder)
        print(f"处理文件夹: {folder_name}")
        
        # 查找文件夹中的Excel文件
        excel_files = glob.glob(os.path.join(folder, "*_analysis.xlsx"))
        
        for excel_file in excel_files:
            try:
                # 读取Excel文件
                df = pd.read_excel(excel_file, sheet_name='projection')
                
                if df.empty:
                    print(f"Excel文件为空: {excel_file}")
                    continue
                
                # 只提取前两列数据
                if len(df.columns) >= 2:
                    extracted_df = df.iloc[:, 0:2]  # 只取前两列
                    
                    # 添加文件夹名称作为列名前缀，以区分不同文件夹的数据
                    file_name = os.path.basename(excel_file).replace('_analysis.xlsx', '')
                    prefix = f"{folder_name}_{file_name}_"
                    
                    # 重命名第二列，使其包含文件夹信息
                    new_col_name = f"{prefix}{extracted_df.columns[1]}"
                    extracted_df = extracted_df.rename(columns={extracted_df.columns[1]: new_col_name})
                    
                    # 如果汇总DataFrame为空，直接赋值第一列和重命名后的第二列
                    if summary_df.empty:
                        summary_df = extracted_df
                    else:
                        # 如果已有数据，则只添加重命名后的第二列
                        # 首先确保第一列（指标列）匹配
                        if summary_df.iloc[:, 0].equals(extracted_df.iloc[:, 0]):
                            # 直接添加第二列
                            summary_df[new_col_name] = extracted_df.iloc[:, 1]
                        else:
                            # 基于第一列（指标列）进行合并
                            summary_df = pd.merge(summary_df, extracted_df, on=extracted_df.columns[0], how='outer')
                    
                    print(f"已添加数据: {file_name} 的前两列")
                else:
                    print(f"警告：文件 {excel_file} 列数不足")
                
            except Exception as e:
                print(f"处理Excel文件时出错: {excel_file}, 错误: {str(e)}")
    
    if not summary_df.empty:
        # 保存汇总Excel
        summary_path = os.path.join(ECONOMIC_PROJECTIONS_DIR, "projection compilation.xlsx")
        summary_df.to_excel(summary_path, index=False, sheet_name='projection compilation')
        print(f"数据汇总已保存至: {summary_path}")
        return summary_path
    else:
        print("未找到有效数据，无法创建汇总Excel")
        return None

def process_economic_projections():
    # 获取所有经济预测文件夹
    projection_folders = glob.glob(os.path.join(ECONOMIC_PROJECTIONS_DIR, "*", "*"))
    
    for folder in projection_folders:
        if not os.path.isdir(folder):
            continue
                
        print(f"处理文件夹: {folder}")
        folder_name = os.path.basename(folder)
            
        # 查找文件夹中的pdf文件
        pdf_files = glob.glob(os.path.join(folder, "*.pdf"))
            
        for pdf_file in pdf_files:
            print(f"处理文件: {pdf_file}")
            pdf_name = os.path.basename(pdf_file).replace('.pdf', '')
                
            # 使用带Indicator检查的函数分析PDF文件
            analysis_result = analyze_pdf_with_indicator_check(pdf_file)
                
            if analysis_result:
                    
                # 保存到PDF所在文件夹
                excel_path = save_to_excel(analysis_result, folder, pdf_name)
                    
            else:
                print(f"无法分析 {folder_name}/{pdf_name} 的经济预测数据")
                
            # 避免API限流
            time.sleep(2)
    
    # 创建数据汇总Excel
    create_summary_excel(projection_folders)

def merge_all_excels():
    subfolders = [f for f in glob.glob(os.path.join(ECONOMIC_PROJECTIONS_DIR, "*")) if os.path.isdir(f)]
    subfolders.sort()
    all_excels = []
    folder_names = []
    for folder in subfolders:
        excel_files = glob.glob(os.path.join(folder, "*.xlsx"))
        if excel_files:
            all_excels.append(excel_files[0])  # 只取每个子文件夹的第一个Excel
            folder_names.append(os.path.basename(folder))
    if len(all_excels) < 2:
        print("错误：需要至少两个Excel文件")
        return

    # 以第一个Excel为基础
    base_df = pd.read_excel(all_excels[0])
    if len(base_df.columns) < 2:
        print(f"错误：{all_excels[0]} 列数不足")
        return
    result_df = base_df.iloc[:, 0:2].copy()
    result_df.columns = [base_df.columns[0], folder_names[0]]

    # 依次合并后续Excel
    for excel_path, folder_name in zip(all_excels[1:], folder_names[1:]):
        df = pd.read_excel(excel_path)
        if len(df.columns) < 2:
            print(f"警告：{excel_path} 列数不足，跳过")
            continue
        temp_df = df.iloc[:, 0:2]
        temp_df.columns = [base_df.columns[0], folder_name]
        result_df = pd.merge(result_df, temp_df, on=base_df.columns[0], how='outer')

    output_path = os.path.join(FED_OUTPUT_DIR, "combined_all_projections.xlsx")
    result_df.to_excel(output_path, index=False)
    print(f"所有Excel已合并，结果保存至: {output_path}")

    # ========== 自动查找并设置表头 ==========
    df = pd.read_excel(output_path, header=None)
    # 先删掉原先的第一行
    df = df.drop(index=0).reset_index(drop=True)
    # 查找包含"indicator"或"indicators"的那一行作为表头（不区分大小写）
    header_row_idx = None
    for i in range(len(df)):
        first_cell = str(df.iloc[i, 0]).strip().lower()
        if first_cell == "indicator" or first_cell == "indicators":
            header_row_idx = i
            break
    if header_row_idx is not None:
        df.columns = df.iloc[header_row_idx]
        df = df.drop(index=header_row_idx).reset_index(drop=True)
        print(f"已自动识别第{header_row_idx+2}行为表头，并完成表头设置。")

        # ========== 对月份列进行排序（晚的在左，早的在右） ==========
        columns = list(df.columns)
        first_col = columns[0]
        month_cols = columns[1:]

        def parse_month(col):
            try:
                return pd.to_datetime(col, format="%B %Y")
            except:
                try:
                    return pd.to_datetime(col, format="%b %Y")
                except:
                    return None

        month_parsed = [(col, parse_month(col)) for col in month_cols]
        # 排序后reverse，晚的在左，早的在右
        month_parsed_sorted = sorted(
            [x for x in month_parsed if x[1] is not None],
            key=lambda x: x[1],
            reverse=True
        ) + [x for x in month_parsed if x[1] is None]

        sorted_cols = [first_col] + [x[0] for x in month_parsed_sorted]
        df = df[sorted_cols]
        print("已按时间顺序对月份列排序（晚的在左，早的在右）。")
    else:
        print("未能自动识别表头，结果未做表头调整。")

    df.to_excel(output_path, index=False)
    print("已完成表头自动调整，最终文件已覆盖保存。")

    # ========== 新增：重新格式化Excel ==========
    def split_and_format_excel(input_path, output_path):
        # 读取现有的Excel文件
        df = pd.read_excel(input_path)
        
        # 获取列名
        columns = df.columns.tolist()
        
        # 创建新的数据列表
        new_rows = []
        
        # 当前类别
        current_category = None
        
        # 处理每一行
        for _, row in df.iterrows():
            item = str(row[columns[0]])
            
            # 使用正则表达式匹配类别和描述
            match = re.match(r'(Change in Real GDP|Core PCE Inflation|PCE Inflation|Unemployment Rate|Federal Funds Rate)(.*)', item)
            
            if match:
                category, description = match.groups()
                
                # 如果类别变了，添加一个类别行
                if category != current_category:
                    current_category = category
                    category_row = [category] + [""] * (len(columns) - 1)
                    new_rows.append(category_row)
                
                # 添加描述行，保留原始格式
                description_row = [description.strip()]
                for col in columns[1:]:
                    val = row[col]
                    # 保留原始字符串格式，特别是百分比
                    if isinstance(val, (int, float)):
                        orig_str = str(val)
                        if '%' not in orig_str and val < 100:  # 可能是百分比
                            val = f"{val}%"
                    description_row.append(val)
                new_rows.append(description_row)
            else:
                # 如果没有匹配到，直接添加原行
                new_rows.append(row.tolist())
        
        # 创建新的DataFrame
        new_df = pd.DataFrame(new_rows, columns=columns)
        
        # 保存为新的Excel文件
        new_df.to_excel(output_path, index=False)
        
        # 使用openpyxl添加格式
        wb = load_workbook(output_path)
        ws = wb.active
        
        # 设置类别行的格式
        for row in range(2, ws.max_row + 1):  # 从第2行开始（跳过表头）
            cell_value = ws.cell(row=row, column=1).value
            if cell_value in ["Change in Real GDP", "Core PCE Inflation", "PCE Inflation", "Unemployment Rate", "Federal Funds Rate"]:
                # 设置为粗体
                ws.cell(row=row, column=1).font = Font(bold=True)
            else:
                # 设置子项目的缩进
                if cell_value:  # 确保单元格有值
                    ws.cell(row=row, column=1).alignment = Alignment(indent=2)
        
        # 检查并修复百分比格式
        for row in range(2, ws.max_row + 1):
            for col in range(2, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                if isinstance(cell.value, str) and '%' in cell.value:
                    try:
                        # 将带百分号的字符串转换为数值
                        num_value = float(cell.value.replace('%', ''))
                        cell.value = num_value / 100  # 转换为小数
                        cell.number_format = '0.0%'  # 设置为百分比格式
                    except ValueError:
                        pass  # 如果转换失败，保持原样
        
        return wb

    # 调用格式化函数
    wb = split_and_format_excel(output_path, output_path)
    ws = wb.active

    # ========== 新增：横向比较并填充颜色 ==========
    fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")   # 浅绿
    fill_red = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")    # 浅红

    max_row = ws.max_row
    max_col = ws.max_column

    def parse_number(val):
        if val is None:
            return None
        if isinstance(val, (int, float)):
            return float(val)
        s = str(val).replace('%', '').replace(',', '').strip()
        try:
            num = float(s)
            if '%' in str(val):
                num = num / 100
            return num
        except:
            return None

    # 遍历行时维护当前类别
    current_category = None
    for row in range(2, max_row + 1):
        cell_value = ws.cell(row=row, column=1).value
        if cell_value in ["Change in Real GDP", "Core PCE Inflation", "PCE Inflation", "Unemployment Rate", "Federal Funds Rate"]:
            # 更新当前类别
            current_category = cell_value
            continue  # 跳过大类行，不进行填色
        
        # 根据当前类别判断是否为失业率指标
        is_unemployment = current_category == "Unemployment Rate"
        
        for col in range(2, max_col):
            left_cell = ws.cell(row=row, column=col)
            right_cell = ws.cell(row=row, column=col + 1)
            left_val = parse_number(left_cell.value)
            right_val = parse_number(right_cell.value)
            if left_val is None or right_val is None:
                continue
            if is_unemployment:
                if left_val > right_val:
                    left_cell.fill = fill_green
                elif left_val < right_val:
                    left_cell.fill = fill_red
            else:
                if left_val > right_val:
                    left_cell.fill = fill_red
                elif left_val < right_val:
                    left_cell.fill = fill_green

    wb.save(output_path)
    print("已完成横向数值比较并填充颜色。")

    # ========== 新增：调整列宽和去除所有单元格边框 ==========
    from openpyxl.styles import Border, Side

    # 设置列宽
    ws.column_dimensions[ws.cell(row=1, column=1).column_letter].width = 60
    for col in range(2, ws.max_column + 1):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = 20

    # 去除所有单元格边框
    no_border = Border(left=Side(border_style=None),
                      right=Side(border_style=None),
                      top=Side(border_style=None),
                      bottom=Side(border_style=None))
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = no_border

    wb.save(output_path)
    print("已完成列宽调整和去除所有单元格边框。")

def main():
    os.makedirs(ECONOMIC_PROJECTIONS_DIR, exist_ok=True)
    process_economic_projections()
    merge_all_excels()

if __name__ == "__main__":
    main()