import pandas as pd
import os
import glob
from openai import OpenAI
import time
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from datetime import datetime
from config import OPENAI_API_KEY, JCB_OUTPUT_DIR, USE_LLM

# 设置输出目录
OEAP_DIR = os.path.join(JCB_OUTPUT_DIR, "OEAP")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

# 表格提取提示词
TABLE_EXTRACTION_PROMPT = """
You are a professional Bank of Japan economic forecast data analyst.

1. Please find the table "Forecasts of the Majority of Policy Board Members" or similar in the document.
2. Extract exactly the current and previous quarter's both range and median economic projections (Keep median values in brackets).
3. Please organize median projections according to "Change in real GDP", "CPI (all items less fresh food)", and "CPI (all items less fresh food and energy)".
4. You MUST include the first row with "Indicator" and the actual quarter names. The quarter names MUST be in the format "Month Year" (e.g., "December 2024" and "September 2024"). Do NOT add "Fiscal" or "for" prefix to the quarter names in the header row. ALWAYS include the full month name (January, February, March, April, May, June, July, August, September, October, November, December) followed by the year.
5. You MUST return the analysis results in EXACTLY the tab-separated format shown below. Each value should be separated by an actual tab character. Use the following three-column format:
6. If any value is missing or not available in the document, leave it blank.

Indicator	December 2009	September 2009
Real GDP 2009	-3.3 to -3.2 [-3.2]	-3.7 to -3.0 [-3.4]
Real GDP 2010	+0.8 to +1.3 [+1.2]	+0.6 to +1.1 [+1.0]
Real GDP 2011	+1.6 to +2.4 [+2.1]	+0.6 to +1.1 [+1.0]
CPI (all items less fresh food) 2009	-5.3 to -5.0 [-5.2]	-6.0 to -5.8 [-5.9]
CPI (all items less fresh food) 2010	-1.5 to -1.0 [-1.4]	-2.1 to -1.5 [-2.1]
CPI (all items less fresh food) 2011	-1.0 to -0.3 [-0.7]	-2.1 to -1.5 [-2.1]
CPI (all items less fresh food and energy) 2009	-1.5 to -1.5 [-1.5]	-1.5 to -1.2 [-1.3]
CPI (all items less fresh food and energy) 2010	-0.9 to -0.7 [-0.8]	-1.2 to -0.7 [-1.0]
CPI (all items less fresh food and energy) 2011	-0.7 to -0.4 [-0.4]	-1.2 to -0.7 [-1.0]

Return only the raw data in the specified tab-separated format without any additional commentary or formatting. Do not include:
- Any markdown formatting (such as bold text, italics, or headings)
- Any explanatory notes or comments about your process
- Any formatting symbols like asterisks (**) for emphasis
"""


def analyze_pdf_with_indicator_check(pdf_file, max_retries=12, retry_delay=5):
    """分析PDF文件并检查输出是否以Indicator开头"""
    if not USE_LLM:
        print(f"USE_LLM is False. Skipping LLM analysis for {pdf_file} and returning placeholder data.")
        return {
            "Indicator": "December 2009\tSeptember 2009",
            "Real GDP 2009": "-1.0 to -1.0 [-1.0]\t-1.0 to -1.0 [-1.0]",
            "Real GDP 2010": "+1.0 to +1.0 [+1.0]\t+1.0 to +1.0 [+1.0]",
            "CPI (all items less fresh food) 2009": "-1.0 to -1.0 [-1.0]\t-1.0 to -1.0 [-1.0]",
            "CPI (all items less fresh food) 2010": "-1.0 to -1.0 [-1.0]\t-1.0 to -1.0 [-1.0]",
        }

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
            
            # 添加print语句输出大模型返回的结果
            print("=" * 50)
            print(f"GPT-4.1处理PDF文件 {pdf_file} 返回的原始结果:")
            print(result)
            print("=" * 50)
            
            # 检查首行是否为Indicator
            first_line = result.strip().split('\n')[0].strip().lower()
            if first_line.startswith("indicator"):
                # 将响应解析为字典
                result_dict = {}
                for line in result.strip().split("\n"):
                    if "\t" in line:
                        parts = line.split("\t")
                        if len(parts) >= 2:
                            key = parts[0].strip()
                            # 将所有预测值合并为一个字符串
                            values = "\t".join(parts[1:]).strip()
                            result_dict[key] = values
                
                # 输出解析后的结果
                print("解析后的结果字典:")
                for key, value in result_dict.items():
                    print(f"{key}: {value}")
                print("=" * 50)
                
                return result_dict
            else:
                print(f"第{attempt+1}次输出表头不是indicator，重试...")
                time.sleep(retry_delay)
                
        except Exception as e:
            print(f"处理文件 {pdf_file} 时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
            time.sleep(retry_delay)
    
    print(f"多次尝试后仍未获得正确表头，文件: {pdf_file}")
    return {}

def process_oeap_data():
    """处理OEAP数据，直接分析PDF文件"""
    # 确保OEAP目录存在
    if not os.path.exists(OEAP_DIR):
        print(f"错误：目录 {OEAP_DIR} 不存在")
        return
    
    # 遍历OEAP目录下的所有子文件夹（适配 YYYY-MM/<文件夹> 结构）
    for ym in sorted(os.listdir(OEAP_DIR)):
        ym_path = os.path.join(OEAP_DIR, ym)
        if not os.path.isdir(ym_path):
            continue

        for folder_name in os.listdir(ym_path):
            folder_path = os.path.join(ym_path, folder_name)
            if not os.path.isdir(folder_path):
                continue

            print(f"处理文件夹: {os.path.join(ym, folder_name)}")
            folder_results = {}

            # 查找PDF文件
            pdf_files = [f for f in os.listdir(folder_path) if f.endswith(".pdf")]
            for pdf_file in pdf_files:
                pdf_path = os.path.join(folder_path, pdf_file)
                print(f"处理PDF文件: {pdf_file}")
                result = analyze_pdf_with_indicator_check(pdf_path)
                folder_results.update(result)

            # 如果有结果，创建Excel文件
            if folder_results:
                df_data = []
                for key, value in folder_results.items():
                    values = value.split("\t") if value else []
                    row = [key] + values
                    df_data.append(row)

                max_cols = max(len(row) for row in df_data) if df_data else 1
                columns = ["Indicator"] + [f"Forecast_{i+1}" for i in range(max_cols-1)]
                for row in df_data:
                    while len(row) < max_cols:
                        row.append("")

                folder_df = pd.DataFrame(df_data, columns=columns)
                folder_excel_path = os.path.join(folder_path, f"{folder_name}.xlsx")
                folder_df.to_excel(folder_excel_path, index=False)
                print(f"已创建Excel文件: {folder_excel_path}")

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
                    folder_df.to_excel(writer, index=False)
    
    print("处理完成")
    print("\n开始创建汇总Excel文件...")
    create_summary_excel()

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

def create_summary_excel():
    """创建汇总Excel文件，合并所有子文件夹中的Excel数据"""
    
    # 确保OEAP目录存在
    if not os.path.exists(OEAP_DIR):
        print(f"错误：目录 {OEAP_DIR} 不存在")
        return
    
    summary_excel_path = os.path.join(OEAP_DIR, "OEAP_Summary.xlsx")
    all_data = {}
    column_headers = ["Indicator"]

    # 递归查找所有子文件夹里的Excel（适配 YYYY-MM/<文件夹> 结构）
    for root, dirs, files in os.walk(OEAP_DIR):
        excel_files = [f for f in files if f.endswith(".xlsx")]
        for excel_file in excel_files:
            excel_path = os.path.join(root, excel_file)
            try:
                df = pd.read_excel(excel_path)
                if len(df.columns) < 2 or len(df) < 2:
                    continue
                actual_date_header = str(df.iloc[0, 1]).strip()
                if not actual_date_header or actual_date_header.lower() in ['nan', 'forecast_1']:
                    continue
                if actual_date_header not in column_headers:
                    column_headers.append(actual_date_header)
                for i in range(1, len(df)):
                    indicator = str(df.iloc[i, 0]).strip()
                    value = str(df.iloc[i, 1]).strip() if pd.notna(df.iloc[i, 1]) else ""
                    # 跳过空的指标名或包含日期的行
                    if not indicator or indicator.lower() in ['date', 'indicator']:
                        continue
                    if indicator not in all_data:
                        all_data[indicator] = {}
                    all_data[indicator][actual_date_header] = value
            except Exception as e:
                print(f"读取Excel失败 {excel_path}: {e}")

    # 将all_data写入汇总Excel
    if not all_data:
        print("未找到子Excel数据，跳过汇总")
        return

    summary_df = pd.DataFrame.from_dict(all_data, orient="index")
    summary_df.reset_index(inplace=True)
    summary_df.rename(columns={"index": "Indicator"}, inplace=True)
    # 按收集到的列顺序重排
    summary_df = summary_df[["Indicator"] + [h for h in column_headers if h != "Indicator"]]
    summary_df.to_excel(summary_excel_path, index=False)
    set_column_widths_and_fix_index(summary_excel_path)
    print(f"汇总Excel已创建: {summary_excel_path}")
    
    # 定义汇总Excel文件路径
    summary_excel_path = os.path.join(OEAP_DIR, "OEAP_Summary.xlsx")
    
    # 存储所有数据的字典，key为指标名，value为包含所有时间点数据的字典
    all_data = {}
    column_headers = ["Indicator"]  # 存储所有列标题
    
    # 遍历OEAP目录下的所有子文件夹
    for folder_name in sorted(os.listdir(OEAP_DIR)):
        folder_path = os.path.join(OEAP_DIR, folder_name)
        
        # 确保这是一个目录
        if not os.path.isdir(folder_path):
            continue
        
        # 查找Excel文件
        excel_files = [f for f in os.listdir(folder_path) if f.endswith(".xlsx")]
        
        for excel_file in excel_files:
            excel_path = os.path.join(folder_path, excel_file)
            
            try:
                # 读取Excel文件
                df = pd.read_excel(excel_path)
                
                # 确保至少有两列和两行
                if len(df.columns) < 2 or len(df) < 2:
                    continue
                
                # 获取实际的日期列标题（从第二行读取）
                actual_date_header = str(df.iloc[0, 1]).strip()  # 第二行第二列的值
                
                # 如果日期标题为空或无效，跳过
                if not actual_date_header or actual_date_header.lower() in ['nan', 'forecast_1']:
                    continue
                
                # 将日期标题添加到headers中（如果不存在）
                if actual_date_header not in column_headers:
                    column_headers.append(actual_date_header)
                
                # 从第三行开始处理数据（跳过标题行和日期行）
                for i in range(1, len(df)):
                    indicator = str(df.iloc[i, 0]).strip()
                    value = str(df.iloc[i, 1]).strip() if pd.notna(df.iloc[i, 1]) else ""
                    
                    # 跳过空的指标名或包含日期的行
                    if not indicator or indicator.lower() == 'indicator' or any(month in indicator.lower() for month in ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december']):
                        continue
                    
                    # 初始化指标数据字典
                    if indicator not in all_data:
                        all_data[indicator] = {}
                    
                    # 存储数据
                    all_data[indicator][actual_date_header] = value
                
                print(f"已处理Excel文件: {excel_path}，日期列标题: {actual_date_header}")
                
            except Exception as e:
                print(f"读取Excel文件 {excel_path} 时出错: {str(e)}")
                continue
    
    # 对日期列进行排序（从晚到早）
    def parse_date(date_str):
        try:
            # 尝试解析 "Month Year" 格式
            return datetime.strptime(date_str, "%B %Y")
        except:
            try:
                # 尝试解析其他可能的格式
                return datetime.strptime(date_str, "%b %Y")
            except:
                # 如果无法解析，返回一个很早的日期以便排序
                return datetime(1900, 1, 1)
    
    # 对日期列标题进行排序（除了第一列"Indicator"）
    date_columns = column_headers[1:]
    sorted_date_columns = sorted(date_columns, key=parse_date, reverse=True)  # reverse=True 表示从晚到早
    
    # 重新组织列标题
    sorted_column_headers = ["Indicator"] + sorted_date_columns
    
    # 创建汇总DataFrame
    if all_data:
        # 准备数据行
        summary_data = []
        
        # 按指标名排序
        for indicator in sorted(all_data.keys()):
            row = [indicator]
            
            # 按排序后的列标题顺序添加数据
            for col_header in sorted_column_headers[1:]:  # 跳过"Indicator"列
                value = all_data[indicator].get(col_header, "")
                row.append(value)
            
            summary_data.append(row)
        
        # 创建DataFrame
        summary_df = pd.DataFrame(summary_data, columns=sorted_column_headers)
        
        # 创建ExcelWriter对象以写入多个sheet
        with pd.ExcelWriter(summary_excel_path, engine='openpyxl') as writer:
            # 写入summary_raw sheet
            summary_df.to_excel(writer, index=False, sheet_name="summary_raw")
            
            # 创建summary_adjusted sheet
            adjusted_data = create_adjusted_data(summary_data, sorted_column_headers)
            adjusted_df = pd.DataFrame(adjusted_data, columns=sorted_column_headers)
            adjusted_df.to_excel(writer, index=False, sheet_name="summary_adjusted")
        
        # 应用条件格式 - 这里是关键的修复！
        apply_conditional_formatting(summary_excel_path)
        
        print(f"汇总Excel文件已创建: {summary_excel_path}")
        print(f"共合并了 {len(all_data)} 个指标的数据")
        print(f"列标题（按日期从晚到早排序）: {sorted_column_headers}")
        print("已生成summary_raw和summary_adjusted两个sheet，并添加了条件格式")
        
        return summary_excel_path
    else:
        print("没有找到任何数据进行汇总")
        return None

def clean_value(value):
    """清理数值，提取方括号中的数字或单个数字"""
    import re
    
    if not value or value.strip() == "":
        return ""
    
    value_str = str(value).strip()
    
    # 查找方括号中的数字
    bracket_match = re.search(r'\[([+-]?\d*\.?\d+)\]', value_str)
    if bracket_match:
        return bracket_match.group(1)
    
    # 如果没有方括号，查找单个数字（可能带正负号）
    single_match = re.search(r'([+-]?\d*\.?\d+)', value_str)
    if single_match:
        return single_match.group(1)
    
    return value_str

def create_adjusted_data(summary_data, column_headers):
    """创建调整后的数据，包括数值清理和行排序"""
    adjusted_data = []
    
    # 按类别分组数据
    real_gdp_rows = []
    cpi_fresh_food_rows = []
    cpi_fresh_food_energy_rows = []
    
    # 分类现有数据
    for row in summary_data:
        indicator = row[0]
        
        # 创建调整后的行（清理数值）
        adjusted_row = [indicator]  # 第一列保持不变
        
        # 处理数据列（从第二列开始）
        for i in range(1, len(row)):
            cleaned_value = clean_value(row[i])
            adjusted_row.append(cleaned_value)
        
        # 根据指标类型分类
        if "Real GDP" in indicator:
            real_gdp_rows.append(adjusted_row)
        elif "CPI (all items less fresh food and energy)" in indicator:
            cpi_fresh_food_energy_rows.append(adjusted_row)
        elif "CPI (all items less fresh food)" in indicator:
            cpi_fresh_food_rows.append(adjusted_row)
    
    # 按照要求的顺序重新组织数据
    
    # 1. Forecasts for Real GDP 部分
    if real_gdp_rows:
        # 添加标题行（空行，只有第一列有标题）
        title_row = ["Forecasts for Real GDP"] + [""] * (len(column_headers) - 1)
        adjusted_data.append(title_row)
        
        # 添加Real GDP数据行，修改指标名称格式
        for row in sorted(real_gdp_rows, key=lambda x: x[0]):
            # 将"Real GDP 2022"改为"Fiscal 2022"
            modified_indicator = row[0].replace("Real GDP ", "Fiscal ")
            modified_row = [modified_indicator] + row[1:]
            adjusted_data.append(modified_row)
    
    # 2. CPI (all items less fresh food) 部分
    if cpi_fresh_food_rows:
        # 添加标题行
        title_row = ["Forecasts for CPI (all items less fresh food)"] + [""] * (len(column_headers) - 1)
        adjusted_data.append(title_row)
        
        # 添加CPI fresh food数据行，修改指标名称格式
        for row in sorted(cpi_fresh_food_rows, key=lambda x: x[0]):
            # 将"CPI (all items less fresh food) 2022"改为"Fiscal 2022"
            modified_indicator = row[0].replace("CPI (all items less fresh food) ", "Fiscal ")
            modified_row = [modified_indicator] + row[1:]
            adjusted_data.append(modified_row)
    
    # 3. CPI (all items less fresh food and energy) 部分
    if cpi_fresh_food_energy_rows:
        # 添加标题行
        title_row = ["Forecasts for CPI (all items less fresh food and energy)"] + [""] * (len(column_headers) - 1)
        adjusted_data.append(title_row)
        
        # 添加CPI fresh food and energy数据行，修改指标名称格式
        for row in sorted(cpi_fresh_food_energy_rows, key=lambda x: x[0]):
            # 将"CPI (all items less fresh food and energy) 2022"改为"Fiscal 2022"
            modified_indicator = row[0].replace("CPI (all items less fresh food and energy) ", "Fiscal ")
            modified_row = [modified_indicator] + row[1:]
            adjusted_data.append(modified_row)
    
    return adjusted_data

def apply_conditional_formatting(excel_path):
    """为summary_adjusted sheet添加条件格式"""
    from openpyxl.styles import PatternFill
    from openpyxl.formatting.rule import CellIsRule
    
    # 加载工作簿
    wb = load_workbook(excel_path)
    
    # 确保summary_adjusted sheet存在
    if 'summary_adjusted' not in wb.sheetnames:
        print("警告：未找到summary_adjusted sheet")
        return
    
    ws = wb['summary_adjusted']
    
    # 定义颜色填充
    red_fill = PatternFill(start_color='FFCCCC', end_color='FFCCCC', fill_type='solid')  # 浅红色
    green_fill = PatternFill(start_color='CCFFCC', end_color='CCFFCC', fill_type='solid')  # 浅绿色
    
    # 遍历所有数据行（从第2行开始，跳过标题行）
    for row_idx in range(2, ws.max_row + 1):
        # 从第2列开始比较（跳过第一列的指标名称）
        for col_idx in range(2, ws.max_column):
            left_cell = ws.cell(row=row_idx, column=col_idx)
            right_cell = ws.cell(row=row_idx, column=col_idx + 1)
            
            # 获取单元格值并转换为数字
            try:
                left_value = float(left_cell.value) if left_cell.value and str(left_cell.value).strip() != '' else None
                right_value = float(right_cell.value) if right_cell.value and str(right_cell.value).strip() != '' else None
                
                # 只有当两个值都存在时才进行比较
                if left_value is not None and right_value is not None:
                    if left_value > right_value:
                        left_cell.fill = red_fill
                    elif left_value < right_value:
                        left_cell.fill = green_fill
                    # 相等时不填充颜色（保持默认）
                        
            except (ValueError, TypeError):
                # 如果无法转换为数字，跳过
                continue
    
    # 保存工作簿
    wb.save(excel_path)
    print(f"已为 {excel_path} 的summary_adjusted sheet添加条件格式")

# 如果直接运行此脚本
if __name__ == "__main__":
    # 处理OEAP数据
    process_oeap_data()