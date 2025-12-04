import pandas as pd
import os
import glob
from openai import OpenAI
import time
import sys
from config import OPENAI_API_KEY, FED_OUTPUT_DIR
import importlib.util

# 设置输出目录
OUTPUT_DIR = FED_OUTPUT_DIR
PRESS_RELEASES_DIR = os.path.join(OUTPUT_DIR, "press_releases")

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

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def process_content_with_llm(text_content):
    """使用大模型处理新闻稿内容，提取结构化信息"""
    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            response = new_llm_client.chat_completion(
                model="gpt-4.1",
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve press release analyst, skilled at extracting and summarizing economic indicator information. Please return raw JSON format only, without any markdown formatting (like ```json) or code block markers."},
                    {"role": "user", "content": f"""
                    Please analyze the following Federal Reserve press release content. Extract the publication date and key economic indicator information, then summarize and organize it according to the following requirements. Include both historical/current conditions and future outlooks if mentioned:

                    1. The table should contain 6 columns: Date, inflation, labor, output, financial, interest rate
                    2. The Date column should contain the press release publication date (YYYY-MM-DD format).
                    3. The inflation column should summarize views and data about inflation from the press release, including both current/historical status and future outlook. Relevant keywords include, but are not limited to: inflation, price, cost.
                    4. The labor column should summarize views and data about the labor market from the press release, including both current/historical status and future outlook. Relevant keywords include, but are not limited to: employers, employment, job gains, job losses, labor, hiring, unemployment.
                    5. The output column should summarize views and data about economic output/GDP from the press release, including both current/historical status and future outlook. Relevant keywords include, but are not limited to: business conditions, consumption, demand, economy, expenditures, investment, output, production, GDP.
                    6. The financial column should summarize views and data about financial markets from the press release, including both current/historical status and future outlook. Relevant keywords include, but are not limited to: financial conditions, bank lending, credit, credit availability, credit tightening, financial market, credit market, capital market, funding markets, equity markets, stock prices, bond yields, credit spreads, market volatility, repo markets, loan demand, loan standards, banking sector, financial stability.
                    7. The interest rate column should summarize views and data about interest rate policy from the press release, including both current/historical status and future outlook. Relevant keywords include, but are not limited to: interest rate, monetary policy.

                    IMPORTANT INSTRUCTIONS:
                    - Extract key information from the original text and summarize it. Do not copy sentences verbatim.
                    - Do NOT supplement with reasons not mentioned in the original text based on common sense or inference. 
                    - If the original text uses vague/non-deterministic wording (e.g., may, likely, could, anticipated, possibly), you MUST retain this tone in the summary. Do NOT strengthen it into a definitive causal relationship.
                    - If a category is not mentioned in the original text, please fill in "Not mentioned".
                    - Return raw JSON format only. Do not add any markdown formatting (like ```json) or code block markers. Only return a single valid JSON structure starting with '{{' and ending with '}}'.

                    Example return format:
                    {{
                      "Date": "2023-04-28",
                      "inflation": "Inflation continues to decline, currently at 4.2%, but remains above the 2% long-term target. It is anticipated that inflation may moderate further in the coming months.",
                      "labor": "The labor market remains strong, with the unemployment rate holding at a historic low of 3.5%. Job growth is expected to continue, though possibly at a slower pace.",
                      "output": "GDP growth has slowed but remains positive, with a 1.1% increase in the first quarter. Future growth could be modest.",
                      "financial": "Financial markets are stable, but the banking sector faces some pressure. Credit conditions might tighten.",
                      "interest rate": "Further interest rate hikes may be needed to control inflation, but the magnitude could be smaller. The Committee will assess incoming data."
                    }}

                    Press release content:
                    {text_content}
                    """}
                ],
                temperature=0.0
            )
            return _extract_newapi_content(response)
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"处理新闻稿时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"处理新闻稿时出错，已达到最大重试次数 {max_retries}: {str(e)}")
                return None
    return None

def extract_data_from_json(json_str):
    """从JSON字符串中提取数据并转换为DataFrame行"""
    import json
    try:
        # 尝试解析JSON
        data = json.loads(json_str)
        return data
    except:
        # 如果解析失败，尝试使用更宽松的方式提取信息
        print("JSON解析失败，尝试使用正则表达式提取...")
        import re
        
        # 创建一个包含所有需要字段的字典
        data = {
            "Date": "解析失败",
            "inflation": "解析失败",
            "labor": "解析失败",
            "output": "解析失败",
            "financial": "解析失败",
            "interest rate": "解析失败"
        }
        
        # 尝试使用正则表达式提取各个字段
        patterns = {
            "Date": r'"Date":\s*"([^"]+)"',
            "inflation": r'"inflation":\s*"([^"]+)"',
            "labor": r'"labor":\s*"([^"]+)"',
            "output": r'"output":\s*"([^"]+)"',
            "financial": r'"financial":\s*"([^"]+)"',
            "interest rate": r'"interest rate":\s*"([^"]+)"'
        }
        
        for field, pattern in patterns.items():
            match = re.search(pattern, json_str)
            if match:
                data[field] = match.group(1)
        
        return data

# 函数: process_all_press_releases
def process_all_press_releases():
    """处理所有新闻稿文件夹中的txt和md文件"""
    # 获取所有新闻稿文件夹
    # 兼容新目录结构：遍历两层目录（月份/子文件夹）
    press_release_folders = glob.glob(os.path.join(PRESS_RELEASES_DIR, "*", "*"))
    all_data = []
    for folder in press_release_folders:
        if not os.path.isdir(folder):
            continue
        txt_files = glob.glob(os.path.join(folder, "*.txt"))
        md_files = glob.glob(os.path.join(folder, "*.md"))
        
        # 合并所有文件内容
        combined_content = ""
        
        # 首先处理txt文件（通常包含主要内容）
        for txt_file in txt_files:
            with open(txt_file, 'r', encoding='utf-8') as f:
                combined_content += f.read() + "\n\n"
        
        # 然后处理md文件（可能包含补充信息）
        for md_file in md_files:
            with open(md_file, 'r', encoding='utf-8') as f:
                combined_content += f.read() + "\n\n"
        
        if combined_content:
            
            # 使用大模型处理内容
            processed_content = process_content_with_llm(combined_content)
            
            if processed_content:
                
                # 从处理结果中提取数据
                data = extract_data_from_json(processed_content)
                
                # 添加文件路径信息 - 使用英文键名
                data["folder"] = os.path.basename(folder)
                
                # 记录文件名（可能有多个）
                all_filenames = [os.path.basename(f) for f in txt_files + md_files]
                data["filenames"] = ", ".join(all_filenames)
                
                all_data.append(data)
                
                # 打印处理结果
                print(f"已处理: {os.path.basename(folder)} - {data.get('Date', '未知日期')}")
                
                # 避免API限制
                time.sleep(1)
        else:
            print(f"警告: 文件夹 {folder} 中没有找到有效内容")
    
    # 创建DataFrame
    if all_data:
        df = pd.DataFrame(all_data)
        
        # 保存为Excel并设置列宽
        excel_path = os.path.join(PRESS_RELEASES_DIR, "press_releases_analysis.xlsx")
        
        # 使用ExcelWriter设置固定列宽
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
            worksheet = writer.sheets['Sheet1']
            
            # 设置所有列宽为30
            for col in worksheet.columns:
                worksheet.column_dimensions[col[0].column_letter].width = 30
        
        print(f"分析结果已保存至: {excel_path}")
        
        # 为每个文件夹创建单独的Excel文件
        for folder in press_release_folders:
            if not os.path.isdir(folder):
                continue
                
            folder_name = os.path.basename(folder)
            folder_data = [item for item in all_data if item["folder"] == folder_name]
            
            if folder_data:
                folder_df = pd.DataFrame(folder_data)
                folder_excel_path = os.path.join(folder, f"{folder_name}_analysis.xlsx")
                
                with pd.ExcelWriter(folder_excel_path, engine='openpyxl') as writer:
                    folder_df.to_excel(writer, index=False)
                    worksheet = writer.sheets['Sheet1']
                    for col in worksheet.columns:
                        worksheet.column_dimensions[col[0].column_letter].width = 30
                print(f"文件夹分析结果已保存至: {folder_excel_path}")
                
                # 新增：每份新闻稿一份，额外保存到统一目录 output/federal_reserve/individual analysis/YYYY/MM/
                def looks_like_iso_date(s):
                    return len(s) >= 10 and s[0:4].isdigit() and s[4] == '-' and s[5:7].isdigit() and s[7] == '-' and s[8:10].isdigit()
                
                columns_order = ["Date", "inflation", "labor", "output", "financial", "interest rate", "folder", "filenames"]
                for entry in folder_data:
                    date_str = str(entry.get("Date", "")).strip()
                    # 回退：从文件夹名推断 YYYY-MM-DD（前缀）
                    if not looks_like_iso_date(date_str):
                        if looks_like_iso_date(folder_name[:10]):
                            date_str = folder_name[:10]
                    if not looks_like_iso_date(date_str):
                        continue
                    
                    year = date_str[:4]
                    month = date_str[5:7]
                    
                    target_dir = os.path.join(FED_OUTPUT_DIR, "individual analysis", year, month)
                    os.makedirs(target_dir, exist_ok=True)
                    
                    base_name = f"{date_str}_press_release.xlsx"
                    extra_excel_path = os.path.join(target_dir, base_name)
                    if os.path.exists(extra_excel_path):
                        idx = 1
                        while True:
                            candidate = os.path.join(target_dir, f"{date_str}_press_release_{idx}.xlsx")
                            if not os.path.exists(candidate):
                                extra_excel_path = candidate
                                break
                            idx += 1
                    
                    single_df = pd.DataFrame([entry]).reindex(columns=columns_order, fill_value="")
                    with pd.ExcelWriter(extra_excel_path, engine='openpyxl') as writer:
                        single_df.to_excel(writer, index=False)
                        worksheet = writer.sheets['Sheet1']
                        for col in worksheet.columns:
                            worksheet.column_dimensions[col[0].column_letter].width = 30
    else:
        print("未找到有效的处理结果")

if __name__ == "__main__":
    process_all_press_releases()