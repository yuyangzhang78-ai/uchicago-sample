import os
import glob
import re
from datetime import datetime
from openai import OpenAI
from docx import Document
from docx.shared import Pt
from docx.shared import Pt, RGBColor
from config import OPENAI_API_KEY, FED_OUTPUT_DIR
import importlib.util

# 设置输出目录
PRESS_RELEASES_DIR = os.path.join(FED_OUTPUT_DIR, "press_releases")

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

def find_latest_press_releases():
    """查找日期最近的两个press release子文件夹"""
    # 获取所有press release文件夹（按两层：月份/子文件夹）
    press_release_folders = glob.glob(os.path.join(PRESS_RELEASES_DIR, "*", "*"))
    
    # 过滤出有效的文件夹（排除文件）
    valid_folders = [f for f in press_release_folders if os.path.isdir(f)]
    
    # 提取文件夹名称中的日期部分（格式：YYYY-MM-DD_Title...）
    folder_dates = []
    for folder in valid_folders:
        folder_name = os.path.basename(folder)
        date_match = re.match(r'^(\d{4}-\d{2}-\d{2})_', folder_name)
        if date_match:
            date_str = date_match.group(1)
            try:
                date_obj = datetime.strptime(date_str, "%Y-%m-%d")
                folder_dates.append((folder, date_obj))
            except ValueError:
                print(f"无法解析文件夹名称中的日期: {folder_name}")
    
    # 按日期降序排序
    folder_dates.sort(key=lambda x: x[1], reverse=True)
    
    # 返回日期最近的两个文件夹
    if len(folder_dates) >= 2:
        return folder_dates[0][0], folder_dates[1][0]
    elif len(folder_dates) == 1:
        print("警告：只找到一个有效的press release文件夹")
        return folder_dates[0][0], None
    else:
        print("错误：未找到有效的press release文件夹")
        return None, None

def read_folder_content(folder_path):
    """读取文件夹中的md和txt文件内容"""
    if not folder_path or not os.path.exists(folder_path):
        return ""
    
    # 查找文件夹中的txt和md文件
    txt_files = glob.glob(os.path.join(folder_path, "*.txt"))
    md_files = glob.glob(os.path.join(folder_path, "*.md"))
    
    # 合并所有文件内容
    combined_content = ""
    
    # 首先处理txt文件
    for txt_file in txt_files:
        print(f"读取txt文件: {txt_file}")
        with open(txt_file, 'r', encoding='utf-8') as f:
            combined_content += f.read() + "\n\n"
    
    # 然后处理md文件
    for md_file in md_files:
        print(f"读取md文件: {md_file}")
        with open(md_file, 'r', encoding='utf-8') as f:
            combined_content += f.read() + "\n\n"
    
    return combined_content

def compare_mpd_documents(latest_content, previous_content):
    """比较两个Monetary Policy Decision文档并识别关键差异"""
    prompt = """
    Please compare these two Monetary Policy Decision documents and identify the key differences in each of five sections (Inflation, Labor, Output, Financial, Interest Rate).
    
    For each section, please highlight:
    1. Focus only on the most significant changes.
    2. For each change, EXPLICITLY describe what changed from previous statements (e.g., "Shifted from X to Y", "Increased emphasis on Z compared to previous view", "New concern about W that wasn't mentioned before").
    3. When possible, use comparative language (e.g., "more concerned", "less optimistic", "stronger emphasis", "new focus on")
    4. Highlight specific numerical changes when available (e.g., "Target interest rate increased from X% to Y%")
    
    Example return format:
    Inflation:
    (1) The latest document is less optimistic, stating that "underlying CPI inflation is likely to be sluggish" due to economic deceleration, whereas the previous document expected underlying CPI inflation to "increase gradually" and highlighted steady progress toward the 2 percent target.
    (2) ...
    (3) ...
    
    Labor:
    (1) ...
    (2) ...
    (3) ...
    
    Output:
    (1) ...
    (2) ...
    (3) ...

    Financial:
    (1) ...
    (2) ...
    (3) ...

    Interest Rate:
    (1) The latest document maintains the stance of continuing to raise the policy interest rate if the outlook is realized, but places much stronger emphasis on the "extremely high uncertainties" and the need for flexibility ...
    (2) ...
    (3) ...

    IMPORTANT RULES:
    - Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).
    - Limit each section to maximum 4 sentences to ensure only key differences are identified. The number of items (1), (2), (3)... in each section is not limited; please list as many as you find appropriate.
    - Do NOT add summary or other descriptive content beyond the requested comparison format.
    - Do NOT supplement with reasons not mentioned in the original text based on common sense or inference.
    - If the original text uses vague/non-deterministic wording (e.g., may, likely, could, anticipated, possibly), you MUST retain this tone in the summary. Do NOT strengthen it into a definitive causal relationship.
    
    Latest Document:
    {}
    
    Previous Document:
    {}
    """.format(latest_content, previous_content)
    
    try:
        response = new_llm_client.chat_completion(
            model="gpt-4.1",
            messages=[
                {"role": "system", "content": "You are an expert financial analyst specializing in central bank communications and monetary policy analysis. Focus on identifying meaningful changes and shifts in central bank communication."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.0
        )
        return _extract_newapi_content(response)
    except Exception as e:
        print(f"调用GPT时出错: {str(e)}")
        return None

def save_comparison_to_word(comparison_result, latest_folder_name, previous_folder_name):
    """将比较结果保存到Word文档"""
    # 创建Word文档
    doc = Document()
    
    # 设置默认字体为Calibri，大小9
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9)
    
    # 添加标题
    doc.add_heading('PRESS RELEASES COMPARISON', level=1)
    # 从文件夹名称中提取新格式日期（YYYY-MM-DD）
    latest_date = re.search(r'^(\d{4}-\d{2}-\d{2})', latest_folder_name)
    previous_date = re.search(r'^(\d{4}-\d{2}-\d{2})', previous_folder_name)
    latest_date_str = latest_date.group(1) if latest_date else latest_folder_name
    previous_date_str = previous_date.group(1) if previous_date else previous_folder_name
    doc.add_paragraph(f"{latest_date_str} vs {previous_date_str}\n")
    
    # 添加加粗标红的标题
    key_diff_para = doc.add_paragraph()
    key_diff_run = key_diff_para.add_run("Key difference vs. the previous meeting")
    key_diff_run.bold = True
    key_diff_run.font.color.rgb = RGBColor(255, 0, 0)
    
    # 添加比较结果，将小标题变成深蓝色
    comparison_lines = comparison_result.split('\n')
    for line in comparison_lines:
        # 检查是否是需要标蓝的标题行
        if line.strip() in ["Inflation:", "Labor:", "Output:", "Financial:", "Interest Rate:"]:
            # 添加标蓝的标题（使用与Word标题相同的深蓝色）
            para = doc.add_paragraph()
            run = para.add_run(line)
            run.font.color.rgb = RGBColor(54, 95, 145)  # 设置为深蓝色，与标题颜色一致
        else:
            # 普通内容行
            doc.add_paragraph(line)
    
    # 保存文档
    result_filename = f"comparison_2prs.docx"
    result_path = os.path.join(PRESS_RELEASES_DIR, result_filename)
    doc.save(result_path)
    
    print(f"比较结果已保存至Word文档: {result_path}")
    return result_path

def main():
    # 查找最近的两个press release文件夹
    latest_folder, previous_folder = find_latest_press_releases()
    
    if not latest_folder:
        print("未找到有效的press release文件夹，无法进行比较")
        return
    
    print(f"最新的press release文件夹: {os.path.basename(latest_folder)}")
    if previous_folder:
        print(f"上一个press release文件夹: {os.path.basename(previous_folder)}")
    else:
        print("未找到第二个press release文件夹，无法进行比较")
        return
    
    # 读取文件夹内容
    latest_content = read_folder_content(latest_folder)
    previous_content = read_folder_content(previous_folder)
    
    if not latest_content or not previous_content:
        print("无法读取文件夹内容，请检查文件夹中是否有txt或md文件")
        return
    
    # 比较文档
    comparison_result = compare_mpd_documents(latest_content, previous_content)
    
    if comparison_result:
        # 获取文件夹名称
        latest_folder_name = os.path.basename(latest_folder)
        previous_folder_name = os.path.basename(previous_folder)
        
        # 保存比较结果到Word文档
        word_path = save_comparison_to_word(comparison_result, latest_folder_name, previous_folder_name)
        
        print("\n比较结果:\n" + "="*50)
        print(comparison_result)
    else:
        print("比较失败，未能获取有效结果")

if __name__ == "__main__":
    main()