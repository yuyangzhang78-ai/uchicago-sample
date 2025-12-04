import pandas as pd
import os
import glob
from openai import OpenAI
import time
import re
import sys
from config import OPENAI_API_KEY, FED_SPEAKERS, FED_OUTPUT_DIR
import importlib.util


# 设置输出目录
SPEECHES_DIR = os.path.join(FED_OUTPUT_DIR, "speeches")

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

def process_speech_with_llm(text_content):
    """使用大模型处理演讲内容，提取结构化信息"""
    max_retries = 12  # 最大重试次数
    retry_delay = 5  # 每次重试等待5秒
    
    for attempt in range(max_retries):
        try:
            response = new_llm_client.chat_completion(
                model="gpt-4.1",
                messages=[
                    {"role": "system", "content": "You are a professional Federal Reserve speech analyst, skilled at extracting key economic indicator information and presenting it in a tabular format. Always return raw JSON without any markdown formatting or code block markers."},
                    {"role": "user", "content": f"""
                Please analyze the following Federal Reserve speech content, extract the speech date and key economic indicator information, and organize it into tabular data in the following format:
                
                1. The table should contain 6 columns: Date, inflation, labor, output, financial, interest rate
                2. The Date column should contain the speech date in YYYY-MM-DD format
                3. The inflation column should contain views and data on inflation from the speech. Including but not limited to the following keywords: inflation, price, cost
                4. The labor column should contain views and data on the labor market from the speech. Including but not limited to the following keywords: employers, employment, job gains, job losses, labor, hiring, underutilization of labor resources, unemployment, utilization of the pool of available workers
                5. The output column should contain views and data on economic output/GDP from the speech. Including but not limited to the following keywords: business conditions, business outlook, confidence, consumption, strengthening in final demand, demand, economy, expenditures, export, income, indicators, investment, investment spending, output, production, sales, sentiment, spending, GDP
                6. The financial column should contain views and data on financial markets from the speech. Including but not limited to the following keywords: bank lending, credit, financial
                7. The interest rate column should contain views and hints on interest rate policy from the speech. Including but not limited to the following keywords: interest rate, monetary policy
                
                IMPORTANT: Provide your response in raw JSON format only. Do NOT include any additional markdown formatting (such as ```json or ``` code blocks). Return only a valid JSON structure that starts with "{" and ends with "}".
                
                Example return format:
                {{
                  "Date": "2023-04-28",
                  "inflation": "Inflation continues to decline, currently at 4.2%, but still above the long-term target of 2%",
                  "labor": "Labor market remains strong, unemployment rate stays at a historic low of 3.5%",
                  "output": "GDP growth is slowing but still positive, with 1.1% growth in the first quarter",
                  "financial": "Financial markets are stable, but the banking sector is facing some pressure",
                  "interest rate": "Further rate hikes may be needed to control inflation, but the magnitude may be smaller"
                }}
                
                Speech content:
                {text_content}
                """}
                ],
                temperature=0.0
            )
            return _extract_newapi_content(response)
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"处理演讲时出错，尝试第 {attempt + 1} 次重试: {str(e)}")
                time.sleep(retry_delay)
            else:
                print(f"处理演讲时出错，已达到最大重试次数 {max_retries}: {str(e)}")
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

def extract_speaker_from_content(content):
    """从演讲内容中提取演讲者信息"""
    speaker_match = re.search(r'演讲者:\s*(.*?)(?:\n|$)', content)
    if speaker_match:
        return speaker_match.group(1).strip()
    return "Unknown"

def get_speaker_style(speaker_name):
    """根据演讲者名字判断其风格"""
    # 遍历所有演讲者姓氏，检查是否在演讲者名字中
    for surname, speaker_info in FED_SPEAKERS.items():
        if surname in speaker_name:
            return speaker_info['style']
    
    return "unknown"  # 如果找不到匹配的演讲者

def get_speaker_voting_weight(speaker_name):
    """根据演讲者名字获取其投票权重"""
    # 遍历所有演讲者姓氏，检查是否在演讲者名字中
    for surname, speaker_info in FED_SPEAKERS.items():
        if surname in speaker_name:
            return speaker_info['voting_weight']
    
    return "0%"  # 如果找不到匹配的演讲者

# 函数: process_all_speeches
def process_all_speeches():
    """处理所有演讲文件夹中的txt文件"""
    # 获取所有演讲文件夹
    # 兼容新目录结构：遍历两层目录（月份/子文件夹）
    speech_folders = glob.glob(os.path.join(SPEECHES_DIR, "*", "*"))
    all_data = []
    for folder in speech_folders:
        if not os.path.isdir(folder):
            continue
        txt_files = glob.glob(os.path.join(folder, "*.txt"))
        
        for txt_file in txt_files:
            
            # 读取txt文件内容
            with open(txt_file, 'r', encoding='utf-8') as f:
                content = f.read()
            
            # 提取演讲者信息
            speaker = extract_speaker_from_content(content)
            
            # 使用大模型处理内容
            processed_content = process_speech_with_llm(content)
            
            if processed_content:
                
                # 从处理结果中提取数据
                data = extract_data_from_json(processed_content)
                
                # 添加文件路径信息和演讲者信息
                data["folder"] = os.path.basename(folder)
                data["filename"] = os.path.basename(txt_file)
                data["speaker"] = speaker  # 添加演讲者信息作为第7列
                data["style"] = get_speaker_style(speaker)  # 添加演讲者风格作为第8列
                data["voting_weight"] = get_speaker_voting_weight(speaker)  # 添加投票权重作为第9列
                
                all_data.append(data)
                                
                # 避免API限制
                time.sleep(1)
    
    # 创建DataFrame
    if all_data:
        df = pd.DataFrame(all_data)
        # 调整列顺序
        columns_order = ["Date", "inflation", "labor", "output", "financial", "interest rate", "speaker", "style", "voting_weight", "folder", "filename"]
        df = df.reindex(columns=columns_order, fill_value="")
        
        excel_path = os.path.join(SPEECHES_DIR, "speeches_analysis.xlsx")
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
            worksheet = writer.sheets['Sheet1']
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
                folder_df = folder_df.reindex(columns=columns_order, fill_value="")
                
                folder_excel_path = os.path.join(folder, f"{folder_name}_analysis.xlsx")
                with pd.ExcelWriter(folder_excel_path, engine='openpyxl') as writer:
                    folder_df.to_excel(writer, index=False)
                    worksheet = writer.sheets['Sheet1']
                    for col in worksheet.columns:
                        worksheet.column_dimensions[col[0].column_letter].width = 30
                print(f"文件夹分析结果已保存至: {folder_excel_path}")
                
                # 新增：每篇演讲一份，额外保存到统一目录 output/federal_reserve/individual analysis/YYYY/MM/
                def looks_like_iso_date(s):
                    return len(s) >= 10 and s[0:4].isdigit() and s[4] == '-' and s[5:7].isdigit() and s[7] == '-' and s[8:10].isdigit()
                
                for entry in folder_data:
                    date_str = str(entry.get("Date", "")).strip()
                    # 回退：从文件名推断 YYYY-MM-DD（前缀）
                    if not looks_like_iso_date(date_str):
                        fn = str(entry.get("filename", "")).strip()
                        if looks_like_iso_date(fn[:10]):
                            date_str = fn[:10]
                    # 无有效日期则跳过
                    if not looks_like_iso_date(date_str):
                        continue
                    
                    year = date_str[:4]
                    month = date_str[5:7]
                    
                    speaker_val = entry.get("speaker", "Unknown")
                    # 简单清理文件名非法字符
                    speaker_val_sanitized = speaker_val.replace('\\', '_').replace('/', '_').replace('*', '_').replace('?', '_').replace(':', '_').replace('"', '_').replace('<', '_').replace('>', '_').replace('|', '_').strip()
                    
                    target_dir = os.path.join(FED_OUTPUT_DIR, "individual analysis", year, month)
                    os.makedirs(target_dir, exist_ok=True)
                    
                    base_name = f"{date_str}_{speaker_val_sanitized}_speech.xlsx"
                    extra_excel_path = os.path.join(target_dir, base_name)
                    if os.path.exists(extra_excel_path):
                        idx = 1
                        while True:
                            candidate = os.path.join(target_dir, f"{date_str}_{speaker_val_sanitized}_speech_{idx}.xlsx")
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
    process_all_speeches()