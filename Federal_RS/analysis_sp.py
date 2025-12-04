from openpyxl import Workbook
import os
import pandas as pd
from openai import OpenAI
import time
from openpyxl.styles import Font, Alignment, PatternFill
from docx import Document
from docx.shared import Pt
from config import OPENAI_API_KEY, FED_OUTPUT_DIR
import importlib.util

# 设置输出目录
SPEECHES_ANALYSIS_DIR = os.path.join(FED_OUTPUT_DIR, "speeches")

# 动态加载 LLM request.py 并初始化 NewAPIClient（相对路径）
_llm_module_path = os.path.join(os.path.dirname(__file__), "..", "LLM request.py")
_spec = importlib.util.spec_from_file_location("llm_request", _llm_module_path)
_llm_module = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_llm_module)
NewAPIClient = getattr(_llm_module, "NewAPIClient", None)
if NewAPIClient is None:
    raise ImportError("NewAPIClient not found in LLM request.py")

new_llm_client = NewAPIClient(base_url="http://proxy.rigai.net/", api_key=OPENAI_API_KEY)

def _extract_newapi_content(resp):
    try:
        if isinstance(resp, dict):
            choices = resp.get("choices")
            if choices and isinstance(choices, list) and choices:
                msg = choices[0].get("message") or choices[0].get("delta")
                if isinstance(msg, dict):
                    return msg.get("content", "") or msg.get("text", "") or ""
            text = resp.get("text")
            if isinstance(text, str) and text:
                return text
        if hasattr(resp, "choices"):
            choices = getattr(resp, "choices", None)
            if choices:
                first = choices[0]
                message = getattr(first, "message", None)
                if hasattr(message, "content"):
                    return message.content
        return str(resp)
    except Exception as e:
        print(f"解析NewAPI响应失败: {e}")
        return ""

def analyze_speeches_excel(excel_path):
    """
    分析演讲Excel文件内容变化并生成总结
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
    
    # 获取speaker的唯一值
    unique_speakers = df["speaker"].unique()
    
    # 创建新的Excel工作簿
    output_excel = os.path.join(SPEECHES_ANALYSIS_DIR, "speeches_analysis_summary.xlsx")
    wb = Workbook()
    
    # 删除默认的Sheet
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # 创建一个专门用于存放所有trend的工作表
    trends_sheet = wb.create_sheet(title="All Trends")
    trends_sheet.column_dimensions['A'].width = 20
    trends_sheet.column_dimensions['B'].width = 20
    trends_sheet.column_dimensions['C'].width = 80
    
    # 设置标题样式
    title_font = Font(bold=True, size=12)
    
    # 写入"Speaker"、"Indicator"和"Trend"标题
    trends_sheet.cell(row=1, column=1, value="Speaker")
    trends_sheet.cell(row=1, column=1).font = title_font
    trends_sheet.cell(row=1, column=2, value="Indicator")
    trends_sheet.cell(row=1, column=2).font = title_font
    trends_sheet.cell(row=1, column=3, value="Trend")
    trends_sheet.cell(row=1, column=3).font = title_font
    
    trends_row = 2  # 从第二行开始写入trend数据
    
    # 为每个演讲者分别分析
    for speaker in unique_speakers:
        if pd.isna(speaker) or speaker == "":
            continue
            
        print(f"\n分析 {speaker} 的演讲:")
        print("=" * 50)
        
        # 筛选该speaker的数据
        speaker_df = df[df["speaker"] == speaker]
        
        # 获取该speaker的style和voting_weight信息
        styles = speaker_df["style"].unique()
        voting_weights = speaker_df["voting_weight"].unique()
        
        # 移除空值
        styles = [s for s in styles if not pd.isna(s) and s != ""]
        voting_weights = [w for w in voting_weights if not pd.isna(w) and w != ""]
        
        # 构建style和voting_weight信息字符串
        style_info = f"风格: {', '.join(styles)}" if styles else ""
        weight_info = f"投票权重: {', '.join(voting_weights)}" if voting_weights else ""
        additional_info = ", ".join(filter(None, [style_info, weight_info]))
        
        # 创建该演讲者的timeline和trend工作表 - 使用简短名称
        timeline_sheet_name = f"TL_{speaker_index(speaker)}"
        trend_sheet_name = f"TR_{speaker_index(speaker)}"
        
        timeline_sheet = wb.create_sheet(title=timeline_sheet_name)
        trend_sheet = wb.create_sheet(title=trend_sheet_name)
        
        # 设置列宽
        timeline_sheet.column_dimensions['A'].width = 20
        timeline_sheet.column_dimensions['B'].width = 20
        timeline_sheet.column_dimensions['C'].width = 20
        timeline_sheet.column_dimensions['D'].width = 80
        
        trend_sheet.column_dimensions['A'].width = 20
        trend_sheet.column_dimensions['B'].width = 20
        trend_sheet.column_dimensions['C'].width = 20
        trend_sheet.column_dimensions['D'].width = 80
        
        # 添加信息行 - 包含演讲者、类型和指标信息
        info_font = Font(bold=True, size=12)
        
        # Timeline 工作表信息行
        timeline_sheet.cell(row=1, column=1, value="Speaker")
        timeline_sheet.cell(row=1, column=1).font = info_font
        timeline_sheet.cell(row=1, column=2, value="Type")
        timeline_sheet.cell(row=1, column=2).font = info_font
        timeline_sheet.cell(row=1, column=3, value="Indicator")
        timeline_sheet.cell(row=1, column=3).font = info_font
        
        timeline_sheet.cell(row=2, column=1, value=speaker)
        timeline_sheet.cell(row=2, column=2, value="Timeline")
        timeline_sheet.cell(row=2, column=3, value="All Indicators")
        
        # Trend 工作表信息行
        trend_sheet.cell(row=1, column=1, value="Speaker")
        trend_sheet.cell(row=1, column=1).font = info_font
        trend_sheet.cell(row=1, column=2, value="Type")
        trend_sheet.cell(row=1, column=2).font = info_font
        trend_sheet.cell(row=1, column=3, value="Indicator")
        trend_sheet.cell(row=1, column=3).font = info_font
        
        trend_sheet.cell(row=2, column=1, value=speaker)
        trend_sheet.cell(row=2, column=2, value="Trend")
        trend_sheet.cell(row=2, column=3, value="All Indicators")
        
        # 设置数据标题 - 从第4行开始
        timeline_sheet.cell(row=4, column=1, value="Indicator")
        timeline_sheet.cell(row=4, column=1).font = title_font
        timeline_sheet.cell(row=4, column=2, value="Date")
        timeline_sheet.cell(row=4, column=2).font = title_font
        timeline_sheet.cell(row=4, column=3, value="Event")
        timeline_sheet.cell(row=4, column=3).font = title_font
        
        trend_sheet.cell(row=4, column=1, value="Indicator")
        trend_sheet.cell(row=4, column=1).font = title_font
        trend_sheet.cell(row=4, column=2, value="Trend")
        trend_sheet.cell(row=4, column=2).font = title_font
        
        # 准备用于大模型分析的数据 - 包含所有指标的数据
        all_indicators_data = {}
        for column in columns:
            all_indicators_data[column] = speaker_df[["Date", column]].to_string(index=False)
        
        # 将所有指标数据合并为一个字符串
        combined_data = ""
        for indicator, data in all_indicators_data.items():
            combined_data += f"\n\n--- {indicator.upper()} ---\n{data}"
        
        # 第一步：使用大模型生成所有指标的timeline
        print(f"第一步：生成 {speaker} 的所有指标timeline...")
        timelines = generate_all_timelines_with_llm(combined_data, columns, speaker)
        
        # 将timeline写入Excel - 从第5行开始
        timeline_row = 5
        for indicator, timeline_entries in timelines.items():
            for date, event in timeline_entries:
                timeline_sheet.cell(row=timeline_row, column=1, value=indicator.capitalize())
                timeline_sheet.cell(row=timeline_row, column=2, value=date)
                timeline_sheet.cell(row=timeline_row, column=3, value=event)
                timeline_row += 1
        
        print(f"已完成 {speaker} 的所有指标timeline分析并写入Excel")
        
        # 第二步：使用大模型生成所有指标的trend
        print(f"第二步：生成 {speaker} 的所有指标trend...")
        trends = generate_all_trends_with_llm(combined_data, columns, speaker)
        
        # 将trend写入Excel - 从第5行开始
        trend_row = 5
        for indicator, trend_text in trends.items():
            # 写入单独的trend sheet
            trend_sheet.cell(row=trend_row, column=1, value=indicator.capitalize())
            trend_sheet.cell(row=trend_row, column=2, value=trend_text)
            trend_row += 1
            
            # 写入总表
            trends_sheet.cell(row=trends_row, column=1, value=speaker)
            trends_sheet.cell(row=trends_row, column=2, value=indicator.capitalize())
            trends_sheet.cell(row=trends_row, column=3, value=trend_text)
            trends_row += 1
        
        print(f"已完成 {speaker} 的所有指标trend分析并写入Excel")
        print("=" * 50)
        
        # 等待一段时间，避免API限流
        time.sleep(3)
    
    # 保存Excel文件
    wb.save(output_excel)
    print(f"\n分析结果已保存至: {output_excel}")

def generate_all_timelines_with_llm(data, indicators, speaker):
    """使用大模型一次性生成所有指标的时间线"""
    max_retries = 12
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            indicators_list = ", ".join([f'"{ind}"' for ind in indicators])
            
            prompt = f"""
            You are a Federal Reserve policy analysis expert. Please analyze the following data from Federal Reserve speeches by {speaker}.
            
            TASK: Create a TIMELINE of important changes for EACH of these indicators: {indicators_list}.
            
            FORMAT YOUR RESPONSE EXACTLY AS FOLLOWS:
            
            ## INFLATION
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ## LABOR
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ... and so on for each indicator.
            
            IMPORTANT FORMATTING RULES:
            1. Use YYYY-MM-DD date format
            2. Separate date and description with a TAB character (not spaces)
            3. Focus only on the most significant changes
            4. Keep all text in English only
            5. DO NOT use any markdown formatting like bold (**), italic (*), or any other special formatting
            6. Return plain text only
            7. Make sure to include a section for EACH indicator, even if there's limited data
            
            Data (sorted by date, newest first):
            {data}
            """
            
            response = new_llm_client.chat_completion(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0
            )
            result = _extract_newapi_content(response)
            
            # 打印大模型返回的结果
            print("\n" + "=" * 50)
            print(f"大模型对 {speaker} 的所有指标timeline分析结果:")
            print("=" * 50)
            print(result)
            print("=" * 50 + "\n")
            
            # 解析结果
            return parse_all_timelines(result, indicators)
            
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成timeline时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成timeline时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return {indicator: [] for indicator in indicators}
    
    return {indicator: [] for indicator in indicators}

def generate_all_trends_with_llm(data, indicators, speaker):
    """使用大模型一次性生成所有指标的趋势分析"""
    max_retries = 12
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            indicators_list = ", ".join([f'"{ind}"' for ind in indicators])
            
            prompt = f"""
            You are a Federal Reserve policy analysis expert. Please analyze the following data from Federal Reserve speeches by {speaker}.
            
            TASK: Create a TREND ANALYSIS for EACH of these indicators: {indicators_list}.
            
            FORMAT YOUR RESPONSE EXACTLY AS FOLLOWS:
            
            ## INFLATION
            [Comprehensive trend analysis for inflation]
            
            ## LABOR
            [Comprehensive trend analysis for labor]
            
            ... and so on for each indicator.
            
            IMPORTANT FORMATTING RULES:
            1. Provide a comprehensive analysis of the overall trend for each indicator
            2. Focus on the speaker's views and how they have evolved over time
            3. Keep all text in English only
            4. DO NOT use any markdown formatting like bold (**), italic (*), or any other special formatting
            5. Return plain text only
            6. Make sure to include a section for EACH indicator, even if there's limited data
            
            Data (sorted by date, newest first):
            {data}
            """
            
            response = new_llm_client.chat_completion(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0
            )
            result = _extract_newapi_content(response)
            
            # 打印大模型返回的结果
            print("\n" + "=" * 50)
            print(f"大模型对 {speaker} 的所有指标trend分析结果:")
            print("=" * 50)
            print(result)
            print("=" * 50 + "\n")
            
            # 解析结果
            return parse_all_trends(result, indicators)
            
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成trend时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成trend时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return {indicator: "无法生成trend分析，请检查API连接或重试。" for indicator in indicators}
    
    return {indicator: "无法生成trend分析，请检查API连接或重试。" for indicator in indicators}

def parse_all_timelines(response, indicators):
    """解析大模型返回的所有时间线结果"""
    result = {indicator: [] for indicator in indicators}
    
    # 分割文本为各个指标部分
    sections = response.split("##")
    
    for section in sections:
        if not section.strip():
            continue
        
        # 提取指标名称和内容
        lines = section.strip().split("\n")
        if not lines:
            continue
        
        indicator_name = lines[0].strip().lower()
        
        # 查找匹配的指标
        matched_indicator = None
        for indicator in indicators:
            if indicator.lower() in indicator_name:
                matched_indicator = indicator
                break
        
        if not matched_indicator:
            continue
        
        # 解析该指标的时间线
        timeline_entries = []
        for line in lines[1:]:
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
                    timeline_entries.append((date, event))
            else:
                # 尝试使用空格分割
                parts = line.split(maxsplit=1)
                if len(parts) == 2:
                    date, event = parts
                    # 验证日期格式
                    if len(date) == 10 and date[4] == '-' and date[7] == '-':
                        timeline_entries.append((date, event))
        
        result[matched_indicator] = timeline_entries
    
    return result

def parse_all_trends(response, indicators):
    """解析大模型返回的所有趋势分析结果"""
    result = {indicator: "" for indicator in indicators}
    
    # 分割文本为各个指标部分
    sections = response.split("##")
    
    for section in sections:
        if not section.strip():
            continue
        
        # 提取指标名称和内容
        lines = section.strip().split("\n")
        if not lines:
            continue
        
        indicator_name = lines[0].strip().lower()
        
        # 查找匹配的指标
        matched_indicator = None
        for indicator in indicators:
            if indicator.lower() in indicator_name:
                matched_indicator = indicator
                break
        
        if not matched_indicator:
            continue
        
        # 提取该指标的趋势分析内容
        trend_content = "\n".join(lines[1:]).strip()
        result[matched_indicator] = trend_content
    
    return result

def generate_word_report(excel_path, output_path):
    # Load Excel file
    from openpyxl import load_workbook
    wb = load_workbook(excel_path)
    
    # Create Word document
    doc = Document()
    
    # 添加文件标题
    doc.add_heading('2. FOMC Members\' Speech', level=1)
    
    # Set default font to Calibri, size 9
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9)
    
    # Indicators list, in the required order
    indicators = ["interest rate", "inflation", "labor", "output", "financial"]
    
    # 指标显示名称映射
    indicator_display_names = {
        "interest rate": "INTEREST RATE AND MONETARY POLICY",
        "inflation": "INFLATION",
        "labor": "LABOR",
        "output": "OUTPUT",
        "financial": "FINANCIAL"
    }
    
    # Read original Excel file to get speaker's style and voting_weight information
    original_excel_path = os.path.join(SPEECHES_ANALYSIS_DIR, "speeches_analysis.xlsx")
    speaker_info = {}
    
    try:
        # Read original Excel file
        original_df = pd.read_excel(original_excel_path)
        
        # Extract style and voting_weight information for each speaker
        for speaker in original_df['speaker'].unique():
            if pd.isna(speaker) or speaker == "":
                continue
                
            speaker_data = original_df[original_df['speaker'] == speaker]
            
            # Get style and voting_weight
            styles = speaker_data["style"].unique()
            voting_weights = speaker_data["voting_weight"].unique()
            
            # Remove empty values
            styles = [s for s in styles if not pd.isna(s) and s != ""]
            voting_weights = [w for w in voting_weights if not pd.isna(w) and w != ""]
            
            # Select the first non-empty value
            style = styles[0] if styles else ""
            weight = voting_weights[0] if voting_weights else ""
            
            # Store information
            speaker_info[speaker] = (style, weight)
    except Exception as e:
        print(f"Error reading original Excel file: {str(e)}")
    
    # Process each indicator
    for indicator in indicators:
        # 使用映射获取显示名称
        display_name = indicator_display_names.get(indicator, indicator.upper())
        
        # Add indicator title
        doc.add_heading(f'{display_name}', level=1)
        
        # 1. Extract trend analysis for this indicator from All Trends sheet
        trends_sheet = wb["All Trends"]
        
        # Find all speakers and their trend analysis for this indicator
        speakers_trends = {}
        speakers_weights = {}
        row = 2  # Start from the second row
        while trends_sheet.cell(row=row, column=1).value:
            speaker = trends_sheet.cell(row=row, column=1).value
            ind = trends_sheet.cell(row=row, column=2).value
            
            if ind and ind.strip().lower() == indicator.lower():
                trend = trends_sheet.cell(row=row, column=3).value
                speakers_trends[speaker] = trend
                
                # 获取投票权重用于排序
                if speaker in speaker_info and speaker_info[speaker][1]:
                    try:
                        # 提取数字部分并转换为浮点数
                        weight_str = speaker_info[speaker][1]
                        # 移除百分号并转换为数字
                        weight_value = float(weight_str.replace('%', ''))
                        speakers_weights[speaker] = weight_value
                    except ValueError:
                        # 如果无法转换为数字，则设置为0
                        speakers_weights[speaker] = 0
                else:
                    speakers_weights[speaker] = 0
            row += 1
        
        # 2. 按投票权重从大到小排序演讲者
        sorted_speakers = sorted(speakers_trends.keys(), key=lambda x: speakers_weights.get(x, 0), reverse=True)
        
        # 3. 按排序后的顺序添加每个演讲者的趋势分析
        for speaker in sorted_speakers:
            trend = speakers_trends[speaker]
            
            # 添加演讲者名称，包含风格和投票权重信息
            speaker_title = speaker
            if speaker in speaker_info:
                style, weight = speaker_info[speaker]
                if style and weight:
                    speaker_title = f"{speaker} (Style - {style}, voting weight - {weight})"
                elif style:
                    speaker_title = f"{speaker} (Style - {style})"
                elif weight:
                    speaker_title = f"{speaker} (voting weight - {weight})"
            
            doc.add_heading(f'{speaker_title}', level=2)
            doc.add_paragraph(trend)
            
            # 查找该演讲者的时间线表
            timeline_sheet_name = f"TL_{speaker_index(speaker)}"
            if timeline_sheet_name in wb.sheetnames:
                timeline_sheet = wb[timeline_sheet_name]
                
                # 收集该指标的所有事件
                events = []
                row = 5  # 数据从第5行开始
                while timeline_sheet.cell(row=row, column=1).value:
                    ind = timeline_sheet.cell(row=row, column=1).value
                    if ind and ind.lower() == indicator.lower():
                        date = timeline_sheet.cell(row=row, column=2).value
                        event = timeline_sheet.cell(row=row, column=3).value
                        if date and event:  # 确保日期和事件都不为空
                            events.append((date, event))
                    row += 1
                
                # 按日期降序排序并获取最新的三个（如果不足三个则获取全部）
                try:
                    events.sort(key=lambda x: x[0], reverse=True)
                except Exception as e:
                    print(f"排序事件时出错: {str(e)}")
                    # 如果排序失败，保持原始顺序
                
                latest_events = events[:3]  # 即使不足三个也没关系
                
                if latest_events:
                    # 添加最新事件
                    for date, event in latest_events:
                        p = doc.add_paragraph()
                        p.add_run(f"{date}: ").bold = True
                        p.add_run(event)
                else:
                    doc.add_paragraph("No timeline data found for this indicator")
            else:
                doc.add_paragraph("Timeline data not found for this speaker")
        
        # 添加分隔符
        if indicator != indicators[-1]:  # 如果不是最后一个指标，添加分页符
            doc.add_page_break()
    
    # 保存文档
    doc.save(output_path)
    print(f"Word report generated: {output_path}")

def speaker_index(speaker_name):
    """Generate a short index name for the speaker"""
    # Extract initials or first few characters of the name
    if not speaker_name:
        return "Unknown"
    
    # Remove special characters and extract initials
    words = ''.join(c for c in speaker_name if c.isalnum() or c.isspace()).split()
    if not words:
        return "S" + str(hash(speaker_name) % 1000)  # Use hash value as fallback
    
    # If name has multiple words, take the first letter of each word
    if len(words) > 1:
        initials = ''.join(word[0] for word in words if word)
        return initials[:5]  # Limit length
    
    # If only one word, take the first few characters
    return words[0][:5]

def main():
    # Analyze speeches Excel file
    excel_path = os.path.join(SPEECHES_ANALYSIS_DIR, "speeches_analysis.xlsx")
    analyze_speeches_excel(excel_path)
    
    # Generate Word report
    summary_excel = os.path.join(SPEECHES_ANALYSIS_DIR, "speeches_analysis_summary.xlsx")
    word_output = os.path.join(SPEECHES_ANALYSIS_DIR, "speeches_analysis_report.docx")
    generate_word_report(summary_excel, word_output)

if __name__ == "__main__":
    main()