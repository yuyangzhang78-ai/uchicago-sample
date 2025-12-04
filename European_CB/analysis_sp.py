import os
import time
from openai import OpenAI
from datetime import datetime
import glob
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json
import re
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from config import OPENAI_API_KEY, SPEAKER_ROLES, ECB_OUTPUT_DIR

# 设置输出目录
SP_DIR = os.path.join(ECB_OUTPUT_DIR, "SPEECHES")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def extract_data_from_json(json_str):

    try:
        # 尝试解析JSON
        data = json.loads(json_str)
        return data
    except Exception as e:
        # 如果解析失败，尝试使用更宽松的方式提取信息
        print(f"JSON解析失败: {str(e)}，尝试使用正则表达式提取...")
        
        # 创建一个包含所有需要字段的字典
        data = {
            "Date": "解析失败",
            "Interest rate and monetary policy": "解析失败",
            "Economic activity": "解析失败",
            "Inflation": "解析失败",
            "Financial and monetary conditions": "解析失败",
            "Risk assessment": "解析失败"
            }
        
        # 尝试使用正则表达式提取各个字段
        patterns = {
            "Date": r'"Date":\s*"([^"]+)"',
            "Interest rate and monetary policy": r'"Interest rate and monetary policy":\s*"([^"]+)"',
            "Economic activity": r'"Economic activity":\s*"([^"]+)"',
            "Inflation": r'"Inflation":\s*"([^"]+)"',
            "Financial and monetary conditions": r'"Financial and monetary conditions":\s*"([^"]+)"',
            "Risk assessment": r'"Risk assessment":\s*"([^"]+)"'
        }
        
        for field, pattern in patterns.items():
            match = re.search(pattern, json_str, re.IGNORECASE)
            if match:
                data[field] = match.group(1)
        
        return data

def process_speech_with_llm(text_content):
    """使用大模型处理演讲内容，提取结构化信息"""
    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are an expert financial analyst, skilled at extracting key economic indicator information and presenting it in a tabular format. Always return raw JSON without any markdown formatting or code block markers."},
                    {"role": "user", "content": f"""
                Please analyze the following Bank of Japan speech content, extract the speech date and key economic indicator information, and organize it into tabular data in the following format:
                
                1. The table should contain 6 columns: Date, Interest rate and monetary policy, Economic activity, Inflation, Financial and monetary conditions, Risk assessment
                2. The Date column should contain the speech date in YYYY-MM-DD format
                3. The Interest rate and monetary policy column should contain views and data on monetary policy from the speech. Including but not limited to the following keywords: interest rate, monetary policy
                4. The Economic activity column should contain views and data on economic developments from the speech. Including but not limited to the following keywords: business conditions, confidence, consumption, demand, economy, expenditures, export, income, investment, output, production, sales, sentiment, spending, GDP, employment, job, labor, unemployment
                5. The Inflation column should contain views and data on inflation from the speech. Including but not limited to the following keywords: inflation, price, cost
                6. The Financial and monetary conditions column should contain views on financial markets conditions
                7. The Risk assessment column should contain views on risks and uncertainty to the economic outlook
                IMPORTANT: Provide your response in raw JSON format only. Do NOT include any additional markdown formatting (such as ```json or ``` code blocks). Return only a valid JSON structure that starts with "{" and ends with "}".
                
                Example return format:
                {{
                  "Date": "2023-04-28",
                  "Interest rate and monetary policy": "Further rate hikes may be needed to control inflation, but the magnitude may be smaller",
                  "Economic activity": "GDP growth is slowing but still positive, with 1.1% growth in the first quarter",
                  "Inflation": "Inflation continues to decline, currently at 4.2%, but still above the long-term target of 2%",
                  "Financial and monetary conditions": "Financial markets remain stable with adequate liquidity",
                  "Risk assessment": "Downside risks include geopolitical tensions and potential supply chain disruptions"
                }}
                
                Speech content:
                {text_content}
                """}
            ],
            temperature=0.0
        )
            return response.choices[0].message.content
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"处理演讲时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"处理演讲时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return None
    return None

def process_all_speeches():
    """
    处理所有演讲文件夹中的txt文件
    """
    # 获取所有演讲的二级子文件夹（月份/子文件夹）
    speech_folders = [p for p in glob.glob(os.path.join(SP_DIR, "*", "*")) if os.path.isdir(p)]
    
    all_data = []
    
    for folder in speech_folders:
        if not os.path.isdir(folder):
            continue
            
        # 递归查找当前子文件夹中的所有txt文件
        txt_files = glob.glob(os.path.join(folder, "**", "*.txt"), recursive=True)
        
        for txt_file in txt_files:
            with open(txt_file, 'r', encoding='utf-8') as f:
                content = f.read()
            
            filename = os.path.basename(txt_file)
            speaker_name = filename.split('_')[0] if '_' in filename else "未知演讲者"
            
            processed_content = process_speech_with_llm(content)
            
            if processed_content:
                data = extract_data_from_json(processed_content)
                data["folder"] = os.path.basename(folder)  # 使用子文件夹名（YYYY-MM-DD_Name）
                data["filename"] = os.path.basename(txt_file)
                data["speaker_name"] = speaker_name
                
                all_data.append(data)
                
                print(f"已处理: {os.path.basename(folder)} - {data.get('Date', '未知日期')} - {speaker_name}")
                time.sleep(1)
    
    # 保存汇总Excel（不变）
    if all_data:
        df = pd.DataFrame(all_data)
        
        # 调整列顺序
        columns_order = ["Date", "Interest rate and monetary policy", "Economic activity", "Inflation", "Financial and monetary conditions", "Risk assessment", "speaker_name", "folder", "filename"]
        df = df.reindex(columns=columns_order, fill_value="")
        
        # 保存为Excel并设置列宽
        excel_path = os.path.join(SP_DIR, "speeches_analysis.xlsx")
        
        # 使用ExcelWriter设置固定列宽
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
            worksheet = writer.sheets['Sheet1']
            
            # 设置所有列宽为30
            for col in worksheet.columns:
                worksheet.column_dimensions[col[0].column_letter].width = 30
        
        print(f"分析结果已保存至: {excel_path}")
        
        # 为每个文件夹创建单独的Excel文件
        for folder in speech_folders:
            if not os.path.isdir(folder):
                continue
            folder_name = os.path.basename(folder)
            folder_data = [item for item in all_data if item["folder"] == folder_name]
            if folder_data:
                folder_df = pd.DataFrame(folder_data)
                # 调整列顺序
                folder_df = folder_df.reindex(columns=columns_order, fill_value="")
                
                folder_excel_path = os.path.join(folder, f"{folder_name}_analysis.xlsx")
                
                # 使用ExcelWriter设置固定列宽（原有保存，保留）
                with pd.ExcelWriter(folder_excel_path, engine='openpyxl') as writer:
                    folder_df.to_excel(writer, index=False)
                    worksheet = writer.sheets['Sheet1']
                    
                    # 设置所有列宽为30
                    for col in worksheet.columns:
                        worksheet.column_dimensions[col[0].column_letter].width = 30
                
                # 新增：再保存一份到 individual analysis/YYYY/MM/YYYY-MM-DD_人名_文章名.xlsx
                month_str = os.path.basename(os.path.dirname(folder))  # e.g., '2024-09'
                try:
                    year, month = month_str.split('-')
                except Exception:
                    year, month = (month_str[:4], month_str[5:7])
                date_part, doc_part = (folder_name.split('_', 1) if '_' in folder_name else (folder_name, folder_name))
                
                # 取该文件夹的演讲者人名（若多条，取首条），并清洗非法字符
                speaker_val = folder_data[0].get("speaker_name", "未知演讲者")
                speaker_val_sanitized = re.sub(r'[\\/*?:"<>|]', "_", speaker_val).strip()
                
                target_dir = os.path.join(ECB_OUTPUT_DIR, "individual analysis", year, month)
                os.makedirs(target_dir, exist_ok=True)
                # 修改：文件名加 _speech，并改为 .xls
                extra_excel_path = os.path.join(target_dir, f"{date_part}_{speaker_val_sanitized}_{doc_part}_speech.xls")
                
                with pd.ExcelWriter(extra_excel_path, engine='openpyxl') as writer:
                    folder_df.to_excel(writer, index=False)
                    worksheet = writer.sheets['Sheet1']
                    for col in worksheet.columns:
                        worksheet.column_dimensions[col[0].column_letter].width = 30
    else:
        print("未找到有效的处理结果")

def generate_speech_timeline_with_llm(data, speaker_name):
    """使用大模型生成演讲的时间线分析"""
    max_retries = 12
    retry_delay = 5
    
    for attempt in range(max_retries):
        try:
            prompt = f"""
            You are a Bank of Japan policy analysis expert. Please analyze the following speech by {speaker_name}.
            
            TASK: Create a TIMELINE of important changes for EACH of these indicators: Interest rate and monetary policy, Economic activity, Inflation, Financial and monetary conditions, Risk assessment.
            
            FORMAT YOUR RESPONSE EXACTLY AS FOLLOWS:
            
            ## Interest rate and monetary policy
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ## Economic activity
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ## Inflation
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ## Financial and monetary conditions
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            ## Risk assessment
            YYYY-MM-DD	[description of important change]
            YYYY-MM-DD	[description of important change]
            
            IMPORTANT FORMATTING RULES:
            1. MUST Use YYYY-MM-DD date format, such as 2023-04-28
            2. CRITICAL: You MUST ONLY use the exact date from the "Date" field in the provided data (e.g., 2024-09-12). DO NOT extract or convert dates mentioned in the content text (like "July 2024").
            3. Separate date and description with a TAB character (not spaces)
            4. Focus only on the most significant changes
            5. Keep all text in English only
            6. Return plain text only. DO NOT use any markdown formatting like bold (**), italic (*), or any other special formatting
            7. Make sure to include a section for EACH indicator, even if there's limited data
            
            Data (sorted by date, newest first):
            {data}
            """
            
            response = client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a professional Bank of Japan policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0
            )
            
            result = response.choices[0].message.content
            
            return result
            
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成timeline时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成timeline时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return None
    
    return None

def generate_speech_trend_analysis_with_llm(data, speaker_name):
    """使用大模型生成演讲的趋势分析"""
    max_retries = 12
    retry_delay = 5
    
    for attempt in range(max_retries):
        try:
            prompt = f"""
            You are a Bank of Japan policy analysis expert. Please analyze the following speech by {speaker_name}.
            
            TASK: Create a TREND ANALYSIS for EACH of these indicators: Interest rate and monetary policy, Economic activity, Inflation, Financial and monetary conditions, Risk assessment.
            
            FORMAT YOUR RESPONSE EXACTLY AS FOLLOWS:
            
            INTEREST RATE AND MONETARY POLICY
            [Comprehensive trend analysis for monetary policy]
            
            ECONOMIC ACTIVITY
            [Comprehensive trend analysis for economic activity]
            
            INFLATION
            [Comprehensive trend analysis for inflation]
            
            FINANCIAL AND MONETARY CONDITIONS
            [Comprehensive trend analysis for financial and monetary conditions]
            
            RISK ASSESSMENT
            [Comprehensive trend analysis for risk assessment]
            
            IMPORTANT FORMATTING RULES:
            1. Provide a comprehensive analysis of the overall trend for each indicator
            2. Focus on the speaker's views and how they have evolved over time
            3. Keep all text in English only
            4. Return plain text only. DO NOT use any markdown formatting like bold (**), italic (*), or any other special formatting
            5. Make sure to include a section for EACH indicator, even if there's limited data
            
            Data (sorted by date, newest first):
            {data}
            """
            
            response = client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a professional Bank of Japan policy analysis expert."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.0
            )
            
            result = response.choices[0].message.content
            
            # 添加调试输出
            print(f"\n大模型返回的trend分析原始内容 ({speaker_name}):")
            print(result)
            print("--------------------------------------------------")
            
            return result
            
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"生成trend分析时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"生成trend分析时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return None
    
    return None

def parse_speech_timeline(response, indicators):
    """解析大模型返回的演讲时间线结果"""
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

def parse_speech_trend_analysis(response, indicators):
    """解析大模型返回的演讲趋势分析结果"""
    result = {indicator: "" for indicator in indicators}
    
    # 按行分割响应
    lines = response.strip().split('\n')
    current_indicator = None
    current_content = []
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # 检查是否是指标标题行
        is_indicator_title = False
        for indicator in indicators:
            if line.upper() == indicator.upper():
                # 如果找到了新的指标标题，先保存之前的内容
                if current_indicator and current_content:
                    result[current_indicator] = '\n'.join(current_content).strip()
                
                # 开始新的指标
                current_indicator = indicator
                current_content = []
                is_indicator_title = True
                break
        
        # 如果不是指标标题，且当前有指标在处理，则添加到内容中
        if not is_indicator_title and current_indicator:
            current_content.append(line)
    
    # 处理最后一个指标的内容
    if current_indicator and current_content:
        result[current_indicator] = '\n'.join(current_content).strip()
    
    return result

def speaker_index(speaker_name):
    """为演讲者生成简短的索引名称"""
    if not speaker_name:
        return "Unknown"
    
    # 移除特殊字符并提取首字母
    words = ''.join(c for c in speaker_name if c.isalnum() or c.isspace()).split()
    if not words:
        return "S" + str(hash(speaker_name) % 1000)
    
    # 如果有多个单词，取每个单词的首字母
    if len(words) > 1:
        initials = ''.join(word[0] for word in words if word)
        return initials[:5]
    
    # 如果只有一个单词，取前几个字符
    return words[0][:5]

def analyze_speeches_excel_enhanced(excel_path):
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
    
    # 定义关键指标列
    # Indicators list, in the required order
    indicators = ["Interest rate and monetary policy", "Economic activity", "Inflation", "Financial and monetary conditions", "Risk assessment"]
    
    # 获取演讲者的唯一值
    unique_speakers = df["speaker_name"].unique()
    
    # 创建新的Excel工作簿
    output_excel = os.path.join(SP_DIR, "speeches_analysis_enhanced.xlsx")
    wb = Workbook()
    
    # 删除默认的Sheet
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # 创建All Trends工作表
    trends_sheet = wb.create_sheet(title="All Trends")
    trends_sheet.column_dimensions['A'].width = 20
    trends_sheet.column_dimensions['B'].width = 20
    trends_sheet.column_dimensions['C'].width = 80
    
    # 设置标题样式
    title_font = Font(bold=True, size=12)
    
    # 写入标题
    trends_sheet.cell(row=1, column=1, value="Speaker")
    trends_sheet.cell(row=1, column=1).font = title_font
    trends_sheet.cell(row=1, column=2, value="Indicator")
    trends_sheet.cell(row=1, column=2).font = title_font
    trends_sheet.cell(row=1, column=3, value="Trend")
    trends_sheet.cell(row=1, column=3).font = title_font
    
    trends_row = 2
    
    # 为每个演讲者分别分析
    for speaker in unique_speakers:
        if pd.isna(speaker) or speaker == "":
            continue
            
        print(f"\n分析 {speaker} 的演讲:")
        print("=" * 50)
        
        # 筛选该speaker的数据
        speaker_df = df[df["speaker_name"] == speaker]
        
        # 创建该演讲者的timeline和trend工作表
        timeline_sheet_name = f"TL_{speaker_index(speaker)}"
        trend_sheet_name = f"TR_{speaker_index(speaker)}"
        
        timeline_sheet = wb.create_sheet(title=timeline_sheet_name)
        trend_sheet = wb.create_sheet(title=trend_sheet_name)
        
        # 设置列宽
        timeline_sheet.column_dimensions['A'].width = 20
        timeline_sheet.column_dimensions['B'].width = 20
        timeline_sheet.column_dimensions['C'].width = 80
        
        trend_sheet.column_dimensions['A'].width = 20
        trend_sheet.column_dimensions['B'].width = 80
        
        # 准备用于大模型分析的数据
        combined_data = ""
        for _, row in speaker_df.iterrows():
            combined_data += f"\n\nDate: {row['Date']}\n"
            for indicator in indicators:
                if indicator in row and pd.notna(row[indicator]):
                    combined_data += f"{indicator}: {row[indicator]}\n"
        
        # 生成timeline分析
        print(f"生成 {speaker} 的timeline...")
        timeline_response = generate_speech_timeline_with_llm(combined_data, speaker)
        
        if timeline_response:
            # 解析timeline结果
            parsed_timeline = parse_speech_timeline(timeline_response, indicators)
            
            # 写入timeline工作表
            timeline_sheet.cell(row=1, column=1, value="Indicator")
            timeline_sheet.cell(row=1, column=1).font = title_font
            timeline_sheet.cell(row=1, column=2, value="Date")
            timeline_sheet.cell(row=1, column=2).font = title_font
            timeline_sheet.cell(row=1, column=3, value="Event")
            timeline_sheet.cell(row=1, column=3).font = title_font
            
            timeline_row = 2
            for indicator, timeline_entries in parsed_timeline.items():
                for date, event in timeline_entries:
                    timeline_sheet.cell(row=timeline_row, column=1, value=indicator)
                    timeline_sheet.cell(row=timeline_row, column=2, value=date)
                    timeline_sheet.cell(row=timeline_row, column=3, value=event)
                    timeline_row += 1
        
        # 生成trend分析
        print(f"生成 {speaker} 的trend分析...")
        trend_response = generate_speech_trend_analysis_with_llm(combined_data, speaker)
        
        if trend_response:
            # 解析trend结果
            parsed_trends = parse_speech_trend_analysis(trend_response, indicators)
            
            # 写入trend工作表
            trend_sheet.cell(row=1, column=1, value="Indicator")
            trend_sheet.cell(row=1, column=1).font = title_font
            trend_sheet.cell(row=1, column=2, value="Trend")
            trend_sheet.cell(row=1, column=2).font = title_font
            
            trend_row = 2
            for indicator, trend_text in parsed_trends.items():
                # 写入单独的trend sheet
                trend_sheet.cell(row=trend_row, column=1, value=indicator)
                trend_sheet.cell(row=trend_row, column=2, value=trend_text)
                trend_row += 1
                
                # 写入总表
                trends_sheet.cell(row=trends_row, column=1, value=speaker)
                trends_sheet.cell(row=trends_row, column=2, value=indicator)
                trends_sheet.cell(row=trends_row, column=3, value=trend_text)
                trends_row += 1
        
        print(f"已完成 {speaker} 的分析")
        time.sleep(3)  # 避免API限流
    
    # 保存Excel文件
    wb.save(output_excel)
    print(f"\n增强分析结果已保存至: {output_excel}")

def generate_word_report(excel_path, output_path):
    wb = load_workbook(excel_path)
    
    # Create Word document
    doc = Document()
    
    # Set default font to Calibri, size 9
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9)
    
    # 使用配置文件中的演讲者职称信息
    speaker_roles = SPEAKER_ROLES
    
    # 定义角色优先级函数
    def get_role_priority(speaker):
        role = speaker_roles.get(speaker, "Unknown Role")
        if role == "President":
            return 0
        elif role == "Vice‑President":
            return 1
        elif role == "Executive Board Member":
            return 2
        else:
            return 3
    
    # Indicators list, in the required order
    indicators = ["Interest rate and monetary policy", "Economic activity", "Inflation", "Financial and monetary conditions", "Risk assessment"]
    
    # 指标显示名称映射
    indicator_display_names = {
        "Interest rate and monetary policy": "Interest rate and monetary policy",
        "Economic activity": "Economic activity",
        "Inflation": "Inflation",
        "Financial and monetary conditions": "Financial and monetary conditions",
        "Risk assessment": "Risk assessment"
    }
    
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
        row = 2  # Start from the second row
        while trends_sheet.cell(row=row, column=1).value:
            speaker = trends_sheet.cell(row=row, column=1).value
            ind = trends_sheet.cell(row=row, column=2).value
            
            if ind and ind.strip().lower() == indicator.lower():
                trend = trends_sheet.cell(row=row, column=3).value
                speakers_trends[speaker] = trend
            row += 1
        
        # 按角色优先级和名称字母顺序排序演讲者
        sorted_speakers = sorted(speakers_trends.keys(), key=lambda x: (get_role_priority(x), x))
        
        # 3. 按排序后的顺序添加每个演讲者的趋势分析
        for speaker in sorted_speakers:
            # 添加演讲者名称和职称
            role = speaker_roles.get(speaker, "Unknown Role")
            speaker_title = f"{speaker} ({role})"
            
            doc.add_heading(f'{speaker_title}', level=2)
            doc.add_paragraph(speakers_trends[speaker])
            
            # 查找该演讲者的时间线表
            timeline_sheet_name = f"TL_{speaker_index(speaker)}"
            if timeline_sheet_name in wb.sheetnames:
                timeline_sheet = wb[timeline_sheet_name]
                
                # 收集该指标的所有事件
                events = []
                row = 2  # 数据从第2行开始，而不是第5行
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

# 在文件末尾添加 main 函数定义
def main():
    """主函数：处理所有演讲文件并生成分析报告"""
    # 先运行原有的分析
    process_all_speeches()
    
    # 然后进行增强分析
    excel_path = os.path.join(SP_DIR, "speeches_analysis.xlsx")
    if os.path.exists(excel_path):
        analyze_speeches_excel_enhanced(excel_path)
    
    enhanced_excel = os.path.join(SP_DIR, "speeches_analysis_enhanced.xlsx")
    word_output = os.path.join(SP_DIR, "speeches_analysis_report.docx")
    generate_word_report(enhanced_excel, word_output)

# 主函数调用
if __name__ == "__main__":
    main()
