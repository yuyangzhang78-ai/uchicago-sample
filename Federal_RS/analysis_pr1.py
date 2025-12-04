import os
import re
import time
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from docx import Document
from docx.shared import Pt
from config import OPENAI_API_KEY, FED_OUTPUT_DIR
import importlib.util

# 使用相对路径动态加载 LLM request.py
ROOT_DIR = os.path.dirname(os.path.dirname(__file__))  # 项目根目录
LLM_REQUEST_PATH = os.path.join(ROOT_DIR, "LLM request.py")

spec = importlib.util.spec_from_file_location("llm_request", LLM_REQUEST_PATH)
llm_request = importlib.util.module_from_spec(spec)
spec.loader.exec_module(llm_request)
NewAPIClient = llm_request.NewAPIClient

# 初始化新 LLM 客户端（保留原始模型与 temperature 设置）
new_llm_client = NewAPIClient(
    base_url="http://proxy.rigai.net/",
    api_key=OPENAI_API_KEY,
    model="gpt-4.1",
)

def _extract_newapi_content(resp):
    try:
        if isinstance(resp, dict) and "choices" in resp and resp["choices"]:
            choice = resp["choices"][0]
            if "message" in choice and "content" in choice["message"]:
                return choice["message"]["content"]
            if "text" in choice:
                return choice["text"]
        return str(resp)
    except Exception:
        return str(resp)

# 设置输出目录
PRESS_RELEASE_ANALYSIS_DIR = os.path.join(FED_OUTPUT_DIR, "press_releases")
excel_path = os.path.join(PRESS_RELEASE_ANALYSIS_DIR, "press_releases_analysis.xlsx")

def analyze_excel_changes(excel_path):
    """
    分析Excel文件内容变化并生成总结
    """
    # 读取Excel文件
    df = pd.read_excel(excel_path)
    
    # 确保Date列是日期类型
    if "Date" in df.columns:
        try:
            df["Date"] = pd.to_datetime(df["Date"])
            print("日期列已转换为日期类型")
        except Exception as e:
            print(f"日期转换出错: {str(e)}")
        
        # 按日期降序排序
        df = df.sort_values(by="Date", ascending=False)
        print("数据已按日期降序排序")
        
        # 打印排序后的日期范围
        if len(df) > 0:
            print(f"排序后的日期范围: 从 {df['Date'].min()} 到 {df['Date'].max()}")
    
    # 提取关键列数据
    columns = ["inflation", "labor", "output", "financial", "interest rate"]
    
    # 创建新的Excel工作簿
    output_excel = os.path.join(PRESS_RELEASE_ANALYSIS_DIR, "press_releases_analysis_summary.xlsx")
    wb = Workbook()
    
    # 删除默认的Sheet
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # 创建一个专门用于存放所有trend的工作表
    trends_sheet = wb.create_sheet(title="All Trends and Outlooks")
    trends_sheet.column_dimensions['A'].width = 20
    trends_sheet.column_dimensions['B'].width = 80
    
    # 设置标题样式
    title_font = Font(bold=True, size=12)
    
    # 写入"Indicator"和"Trend"标题
    trends_sheet.cell(row=1, column=1, value="Indicator")
    trends_sheet.cell(row=1, column=1).font = title_font
    trends_sheet.cell(row=1, column=2, value="Trend")
    trends_sheet.cell(row=1, column=2).font = title_font
    
    trends_row = 2  # 从第二行开始写入trend数据
    
    # 分别分析每个指标
    for column in columns:
        print(f"\n分析 {column} 指标的变化趋势:")
        print("=" * 50)
        
        # 创建新的工作表用于timeline
        ws = wb.create_sheet(title=column.capitalize())
        
        # 准备用于大模型分析的数据 - 只传递Date列和当前指标列，不限制行数
        analysis_data = df[["Date", column]].to_string(index=False)
        
        # 第一步：使用大模型生成timeline
        print(f"第一步：生成 {column} 的timeline...")
        timeline = generate_timeline_with_llm(analysis_data, column)
        
        # 解析timeline结果
        timeline_entries = parse_timeline(timeline)
        
        # 将timeline写入Excel
        # 设置标题样式
        ws.cell(row=1, column=1, value="Timeline")
        ws.cell(row=1, column=1).font = title_font
        
        # 写入时间线数据
        row_num = 2
        for date, event in timeline_entries:
            ws.cell(row=row_num, column=1, value=date)
            ws.cell(row=row_num, column=2, value=event)
            row_num += 1
        
        # 调整列宽
        ws.column_dimensions['A'].width = 20
        ws.column_dimensions['B'].width = 80
        
        print(f"已完成 {column} 的timeline分析并写入Excel")
        
        # 第二步：使用大模型生成trend
        print(f"第二步：生成 {column} 的trend and outlook...")
        trend = generate_trend_and_outlook_with_llm(analysis_data, column)
        
        # 将trend写入总表
        trends_sheet.cell(row=trends_row, column=1, value=column.capitalize())
        trends_sheet.cell(row=trends_row, column=2, value=trend)
        trends_row += 1
        
        print(f"已完成 {column} 的trend and outlook分析并写入Excel")
        print("=" * 50)
        
        # 等待一段时间，避免API限流
        time.sleep(3)
    
    # 创建合并的sheet
    print("\n开始创建合并的timeline sheet...")
    create_merged_timeline_sheet(wb, columns)
    print("合并timeline sheet创建完成")
    
    # 生成Word文件
    print("\n开始生成合并时间线的Word文件...")
    generate_merged_timeline_word(wb, columns, PRESS_RELEASE_ANALYSIS_DIR)
    print("合并时间线Word文件生成完成")
    
    # 保存Excel文件
    wb.save(output_excel)
    print(f"\n分析结果已保存至: {output_excel}")

def create_merged_timeline_sheet(wb, columns):
    """创建合并所有指标的timeline sheet"""
    # 创建新的工作表
    merged_sheet = wb.create_sheet(title="Merged Timeline")
    
    # 设置标题样式
    title_font = Font(bold=True, size=12)
    
    # 写入标题行
    merged_sheet.cell(row=1, column=1, value="Date")
    merged_sheet.cell(row=1, column=1).font = title_font
    
    # 为每个指标创建一列
    for i, column in enumerate(columns):
        merged_sheet.cell(row=1, column=i+2, value=column.capitalize())
        merged_sheet.cell(row=1, column=i+2).font = title_font
    
    # 添加 folder 列
    merged_sheet.cell(row=1, column=len(columns)+2, value="Folder")
    merged_sheet.cell(row=1, column=len(columns)+2).font = title_font
    
    # 读取 press releases analysis Excel 文件以获取 folder 数据
    press_releases_excel_path = os.path.join(PRESS_RELEASE_ANALYSIS_DIR, "press_releases_analysis.xlsx")
    folder_data = {}
    
    try:
        # 读取 press releases analysis Excel 文件
        pr_df = pd.read_excel(press_releases_excel_path)
        
        # 确保 Date 列是日期类型
        if "Date" in pr_df.columns:
            pr_df["Date"] = pd.to_datetime(pr_df["Date"])
        
        # 创建日期到 folder 的映射
        for _, row in pr_df.iterrows():
            if pd.notna(row["Date"]) and "folder" in pr_df.columns and pd.notna(row["folder"]):
                # 将日期转换为字符串格式以便匹配
                date_str = row["Date"].strftime("%Y-%m-%d")
                folder_data[date_str] = row["folder"]
        
        print(f"成功读取 {len(folder_data)} 条 folder 数据")
    except Exception as e:
        print(f"读取 press releases analysis Excel 文件时出错: {e}")
        print("将继续生成 Merged Timeline，但 folder 列将为空")
    
    # 收集所有日期和事件
    all_dates = {}
    
    # 以interest rate为基准
    base_sheet = wb["Interest rate"]
    
    # 先收集interest rate的所有日期和事件
    row = 2
    while base_sheet.cell(row=row, column=1).value:
        date = base_sheet.cell(row=row, column=1).value
        event = base_sheet.cell(row=row, column=2).value
        
        if date not in all_dates:
            all_dates[date] = {columns[-1]: event}  # interest rate是最后一个
        row += 1
    
    # 收集其他sheet的日期和事件
    for i, column in enumerate(columns[:-1]):  # 除了interest rate
        sheet = wb[column.capitalize()]
        row = 2
        while sheet.cell(row=row, column=1).value:
            date = sheet.cell(row=row, column=1).value
            event = sheet.cell(row=row, column=2).value
            
            if date not in all_dates:
                all_dates[date] = {}
            
            all_dates[date][column] = event
            row += 1
    
    # 按日期排序（降序）
    sorted_dates = sorted(all_dates.keys(), reverse=True)
    
    # 写入合并的数据
    for i, date in enumerate(sorted_dates):
        row = i + 2  # 从第二行开始
        merged_sheet.cell(row=row, column=1, value=date)
        
        # 写入各指标数据
        for j, column in enumerate(columns):
            if column in all_dates[date]:
                merged_sheet.cell(row=row, column=j+2, value=all_dates[date][column])
        
        # 写入 folder 数据
        date_str = date if isinstance(date, str) else date.strftime("%Y-%m-%d")
        if date_str in folder_data:
            merged_sheet.cell(row=row, column=len(columns)+2, value=folder_data[date_str])
        else:
            # 如果没有找到对应的 folder，可以留空或填入默认值
            merged_sheet.cell(row=row, column=len(columns)+2, value="")
    
    # 调整列宽
    merged_sheet.column_dimensions['A'].width = 15
    for i in range(len(columns)):
        merged_sheet.column_dimensions[chr(ord('B') + i)].width = 60
    
    # 调整 folder 列的列宽
    folder_col_letter = chr(ord('B') + len(columns))
    merged_sheet.column_dimensions[folder_col_letter].width = 20
    
    return merged_sheet

def generate_timeline_with_llm(data, indicator):
    """使用大模型生成时间线"""
    max_retries = 12
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            prompt = f"""
            You are a Federal Reserve policy analysis expert. Please analyze the following data about "{indicator}" from Federal Reserve press releases.
            
            TASK: Create a TIMELINE of the most significant changes for this indicator.
            
            FORMAT YOUR RESPONSE EXACTLY AS FOLLOWS:
            YYYY-MM-DD\t[description of important change, clearly explaining HOW it changed compared to previous statements, including specific differences between "this time" and "last time"]
            YYYY-MM-DD\t[description of important change, clearly explaining HOW it changed compared to previous statements, including specific differences between "this time" and "last time"]
            ...
            
            IMPORTANT FORMATTING RULES:
            1. Use YYYY-MM-DD date format, followed by a TAB character (not spaces), then the description.
            2. Focus only on the most significant changes.
            3. Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).
            4. For each change, EXPLICITLY describe what changed from previous statements (e.g., "Shifted from X to Y", "Increased emphasis on Z compared to previous view", "New concern about W that wasn't mentioned before").
            5. When possible, use comparative language (e.g., "more concerned", "less optimistic", "stronger emphasis", "new focus on")
            6. Highlight specific numerical changes when available (e.g., "Projection increased from X% to Y%")
            
            Data (sorted by date, newest first):
            {data}
            """
            
            resp = new_llm_client.chat_completion(
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                model="gpt-4.1",
                temperature=0.0,
            )
            result = _extract_newapi_content(resp)
            
            # 打印大模型返回的结果
            print("\n" + "=" * 50)
            print(f"大模型对 {indicator} 指标的timeline分析结果:")
            print("=" * 50)
            print(result)
            print("=" * 50 + "\n")
            return result
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成timeline时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成timeline时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return "无法生成timeline，请检查API连接或重试。"
    return "无法生成timeline，请检查API连接或重试。"

def generate_trend_and_outlook_with_llm(data, indicator):
    """使用大模型生成趋势和展望分析"""
    max_retries = 12
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            prompt = f"""
            You are a Federal Reserve policy analysis expert. Please analyze the following data about "{indicator}" from Federal Reserve press releases.
            
            TASK: Write a summary of the overall TREND AND OUTLOOK for this indicator.
            
            IMPORTANT GUIDELINES:
            1. First, focus on the overall pattern and direction over time (TREND). Identify any cycles, turning points, or significant shifts.
            2. Then, provide an OUTLOOK analysis with 3-6 sentences that provide a detailed outlook on what the "{indicator}" might look like in the future.
            3. Be specific and data-driven.
            4. Keep all text in English only.
            5. Return plain text only. DO NOT use any markdown formatting like bold (**), italic (*), or any other special formatting
            
            Data (sorted by date, newest first):
            {data}
            """
            
            resp = new_llm_client.chat_completion(
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                model="gpt-4.1",
                temperature=0.0,
            )
            result = _extract_newapi_content(resp)
            
            # 打印大模型返回的结果
            print("\n" + "=" * 50)
            print(f"大模型对 {indicator} 指标的trend and outlook分析结果:")
            print("=" * 50)
            print(result)
            print("=" * 50 + "\n")
            return result
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成trend and outlook时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成trend and outlook时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return "无法生成trend and outlook，请检查API连接或重试。"
    return "无法生成trend and outlook，请检查API连接或重试。"

def parse_timeline(response):
    """解析大模型返回的时间线结果"""
    timeline = []
    
    # 分割文本
    lines = response.strip().split("\n")
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # 尝试提取日期和事件
        # 匹配格式: YYYY-MM-DD[TAB]Description
        parts = line.split("\t", 1)  # 使用制表符分割
        if len(parts) == 2:
            date, event = parts
            # 验证日期格式
            if len(date) == 10 and date[4] == '-' and date[7] == '-':
                timeline.append((date, event))
        else:
            # 尝试使用空格分割
            parts = line.split(maxsplit=1)
            if len(parts) == 2:
                date, event = parts
                # 验证日期格式
                if len(date) == 10 and date[4] == '-' and date[7] == '-':
                    timeline.append((date, event))
    
    print(f"解析结果: 时间线条目数={len(timeline)}")
    return timeline

def generate_merged_timeline_word(wb, columns, output_dir):
    """Generate a Word document containing merged timeline content and trend analysis"""
    
    # 读取Merged Timeline sheet以获取folder信息
    merged_sheet = wb["Merged Timeline"]
    folder_data = {}
    
    # 从Merged Timeline sheet读取folder数据
    row = 2
    while merged_sheet.cell(row=row, column=1).value:
        date = merged_sheet.cell(row=row, column=1).value
        # 获取folder列的数据（folder列是最后一列）
        folder_col = len(columns) + 2  # folder列的位置
        folder_value = merged_sheet.cell(row=row, column=folder_col).value
        
        if folder_value:
            # 去掉序列号（_1, _12等）
            folder_clean = re.sub(r'_\d+$', '', str(folder_value))
            folder_data[date] = folder_clean
        
        row += 1
    
    # Collect all timeline data
    all_dates = {}
    
    # Use interest rate as the base
    base_sheet = wb["Interest rate"]
    
    # First collect all dates and events from interest rate
    row = 2
    while base_sheet.cell(row=row, column=1).value:
        date = base_sheet.cell(row=row, column=1).value
        event = base_sheet.cell(row=row, column=2).value
        
        if date not in all_dates:
            all_dates[date] = {columns[-1]: event}  # interest rate is the last one
        row += 1
    
    # Collect dates and events from other sheets
    for i, column in enumerate(columns[:-1]):  # except interest rate
        sheet = wb[column.capitalize()]
        row = 2
        while sheet.cell(row=row, column=1).value:
            date = sheet.cell(row=row, column=1).value
            event = sheet.cell(row=row, column=2).value
            
            if date not in all_dates:
                all_dates[date] = {}
            
            all_dates[date][column] = event
            row += 1
    
    # Sort dates (descending)
    sorted_dates = sorted(all_dates.keys(), reverse=True)
    
    # Create Word document
    doc = Document()
    
    # Set default font to Calibri, size 9
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9)
    
    # Part 1: Write all trend analysis
    doc.add_heading('TREND AND OUTLOOK ANALYSIS', level=1)
    
    # Get trend analysis data
    trends_sheet = wb["All Trends and Outlooks"]
    
    # Write trend analysis in specified order
    ordered_columns = ["interest rate", "inflation", "labor", "output", "financial"]
    
    for col in ordered_columns:
        col_cap = col.capitalize()
        # Find the corresponding row in the trends sheet
        row = 2  # start from the second row
        while trends_sheet.cell(row=row, column=1).value:
            if trends_sheet.cell(row=row, column=1).value == col_cap:
                trend = trends_sheet.cell(row=row, column=2).value
                doc.add_heading(f"{col_cap} Trend and Outlook:", level=2)
                doc.add_paragraph(trend)
                break
            row += 1
    
    # Add page break between sections
    doc.add_page_break()
    
    # Part 2: Write timeline data
    doc.add_heading('DETAILED TIMELINE', level=1)
    
    for date in sorted_dates:
        # Write date with folder information
        date_str = date if isinstance(date, str) else date.strftime("%Y-%m-%d")
        
        if date in folder_data and folder_data[date]:
            heading_text = f"Date: {date_str} ({folder_data[date]})"
        else:
            heading_text = f"Date: {date_str}"
        
        doc.add_heading(heading_text, level=2)
        
        # Write content in specified order: interest rate, inflation, labor, output, financial
        for col in ordered_columns:
            if col in all_dates[date]:
                p = doc.add_paragraph()
                p.add_run(f"{col.capitalize()}: ").bold = True
                p.add_run(all_dates[date][col])
        
        # Add separator
        doc.add_paragraph("----------------------------------------")
    
    # Save the document
    word_path = os.path.join(output_dir, "press_releases_analysis_summary.docx")
    doc.save(word_path)
    
    print(f"Merged timeline and trend analysis saved to Word document: {word_path}")
    return word_path

if __name__ == "__main__":
    # 确保输出目录存在
    os.makedirs(PRESS_RELEASE_ANALYSIS_DIR, exist_ok=True)
    # 分析Excel内容变化并生成总结
    analyze_excel_changes(excel_path)