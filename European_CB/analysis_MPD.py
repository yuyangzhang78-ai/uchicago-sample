import os
from openai import OpenAI
from datetime import datetime
import glob
from docx import Document
from docx.shared import RGBColor
from config import OPENAI_API_KEY, ECB_OUTPUT_DIR

# 设置输出目录
MPD_DIR = os.path.join(ECB_OUTPUT_DIR, "MPD")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def find_mpd_folders(output_dir):
    """
    查找MPD文件夹下的所有二级子文件夹（YYYY-MM/YYYY-MM-DD_Name），并按日期降序
    """
    mpd_dir = os.path.join(output_dir, "MPD")
    if not os.path.exists(mpd_dir):
        print(f"MPD目录不存在: {mpd_dir}")
        return []
    
    # 获取所有二级子文件夹
    subfolders = [p for p in glob.glob(os.path.join(mpd_dir, "*", "*")) if os.path.isdir(p)]
    
    # 提取子文件夹名中的日期前缀用于排序
    def _extract_date_from_folder(name):
        try:
            date_str = name.split('_', 1)[0]  # 取 YYYY-MM-DD
            return datetime.strptime(date_str, "%Y-%m-%d")
        except Exception:
            return datetime(1900, 1, 1)
    
    # 按日期降序（最新在前）
    subfolders.sort(key=lambda p: _extract_date_from_folder(os.path.basename(p)), reverse=True)
    return subfolders

def read_txt_content(folder_path):
    """
    读取文件夹中的txt文件内容
    """
    txt_files = glob.glob(os.path.join(folder_path, "*.txt"))
    if not txt_files:
        print(f"在 {folder_path} 中未找到txt文件")
        return None, None
    
    # 读取第一个txt文件
    txt_file_path = txt_files[0]
    with open(txt_file_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 提取第一行作为文件名（去掉开头的#号和空格）
    file_title = os.path.splitext(os.path.basename(txt_file_path))[0]
    
    return content, file_title

def analyze_single_mpd(content):
    prompt = """
    Please analyze the following opinions at the Monetary Policy Decision document and extract information in each of five sections (Interest Rate and Monetary Policy, Economic Activity, Inflation, Financial and Monetary Conditions, Risk Assessment).
    For each section, please provide Trend (Historical trends and developments) and Outlook (Future outlook and expectations).
    
    Example return format:
    2. Interest Rate and Monetary Policy
    Trend:
    Outlook:
    3. Economic Activity
    Trend:
    Outlook:
    4. Inflation
    Trend:
    Outlook:
    5. Financial and Monetary Conditions
    Trend:
    Outlook:
    6. Risk Assessment
    Trend:
    Outlook:
    
    IMPORTANT RULES:
    - Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).
    - For each Trend or Outlook section, limit the response to 4 sentences maximum to ensure concise and focused analysis.
    - Do NOT add summary or other descriptive content beyond the requested format.
    - Do NOT supplement with reasons not mentioned in the original text based on common sense or inference. 
    - If the original text uses vague/non-deterministic wording (e.g., may, likely, could, anticipated, possibly), you MUST retain this tone in the summary. Do NOT strengthen it into a definitive causal relationship.
    - IMPORTANT: You MUST start numbering from 2 (not 1), exactly as shown in the example format above.
    
    Document content:
    {}
    """.format(content)
    
    try:
        response = client.chat.completions.create(
            model="gpt-4.1",
            messages=[
                {"role": "system", "content": "You are an expert financial analyst specializing in central bank communications and monetary policy analysis."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.0
        )
        
        return response.choices[0].message.content
    
    except Exception as e:
        print(f"调用GPT时出错: {str(e)}")
        return None

def compare_mpd_documents(latest_content, previous_content):
    prompt = """
    Please compare these two Monetary Policy Decision documents and identify the key differences in each of five sections (Interest Rate and Monetary Policy, Economic Activity, Inflation, Financial and Monetary Conditions, Risk Assessment).
    
    For each section, please highlight:
    1. Focus only on the most significant changes.
    2. For each change, EXPLICITLY describe what changed from previous statements (e.g., "Shifted from X to Y", "Increased emphasis on Z compared to previous view", "New concern about W that wasn't mentioned before").
    3. When possible, use comparative language (e.g., "more concerned", "less optimistic", "stronger emphasis", "new focus on")
    4. Highlight specific numerical changes when available (e.g., "Target interest rate increased from X% to Y%")
    
    Example return format:
    Interest Rate and Monetary Policy:
    (1) The latest document maintains the stance of continuing to raise the policy interest rate if the outlook is realized, but places much stronger emphasis on the "extremely high uncertainties" and the need for flexibility ...
    (2) ...
    (3) ...
    
    Economic Activity:
    (1) ...
    (2) ...
    (3) ...
    
    Inflation:
    (1) The latest document is less optimistic, stating that "underlying CPI inflation is likely to be sluggish" due to economic deceleration, whereas the previous document expected underlying CPI inflation to "increase gradually" and highlighted steady progress toward the 2 percent target.
    (2) ...
    (3) ...

    Financial and Monetary Conditions:
    (1) ...
    (2) ...
    (3) ...

    Risk Assessment:
    (1) ...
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
        response = client.chat.completions.create(
            model="gpt-4.1",
            messages=[
                {"role": "system", "content": "You are an expert financial analyst specializing in central bank communications and monetary policy analysis. Focus on identifying meaningful changes and shifts in central bank communication."},
                {"role": "user", "content": prompt}
            ],

            temperature=0.0
        )
        
        return response.choices[0].message.content
    
    except Exception as e:
        print(f"调用GPT时出错: {str(e)}")
        return None

def main():
    # 查找MPD文件夹
    mpd_folders = find_mpd_folders(ECB_OUTPUT_DIR)
    
    if not mpd_folders:
        print("未找到MPD文件夹")
        return
    
    print(f"找到 {len(mpd_folders)} 个MPD文件夹")
    
    # 创建Word文档
    doc = Document()
    
    # 变量初始化
    latest_analysis_content = None
    latest_file_title = None
    latest_folder = None
    
    # 分析最新的MPD文档
    if len(mpd_folders) >= 1:
        latest_folder = mpd_folders[0]
        print("\n=== 分析最新MPD文档 ===")
        print(f"分析文件夹: {os.path.basename(latest_folder)}")
        
        latest_content, latest_file_title = read_txt_content(latest_folder)
        if latest_content:
            analysis_result = analyze_single_mpd(latest_content)
            if analysis_result:
                print("\n最新MPD分析结果:")
                print("=" * 50)
                print(analysis_result)
                print("=" * 50)
                
                # 保存分析结果供后面使用
                latest_analysis_content = analysis_result
    
    # 比较两个MPD文档（如果有两个或更多文档）
    comparison_added = False
    if len(mpd_folders) >= 2:
        previous_folder = mpd_folders[1]
        print("\n=== 比较MPD文档差异 ===")
        print(f"最新文档: {os.path.basename(latest_folder)}")
        print(f"上次文档: {os.path.basename(previous_folder)}")
        
        latest_content, latest_file_title = read_txt_content(latest_folder)
        previous_content, previous_file_title = read_txt_content(previous_folder)
        
        if latest_content and previous_content:
            comparison_result = compare_mpd_documents(latest_content, previous_content)
            if comparison_result:
                print("\nMPD文档比较结果:")
                print("=" * 50)
                print(comparison_result)
                print("=" * 50)
                
                # 添加文档比较部分
                doc.add_heading('Latest MPD Analysis', level=1)
                
                # 添加文档标题
                doc_title = f'Document: {latest_file_title if latest_file_title else os.path.basename(latest_folder)}'
                doc.add_paragraph(doc_title)
                
                # 添加加粗标红的标题
                key_diff_para = doc.add_paragraph()
                key_diff_run = key_diff_para.add_run("1. Key difference vs. the previous meeting")
                key_diff_run.bold = True
                key_diff_run.font.color.rgb = RGBColor(255, 0, 0)
                
                # 添加文档信息
                latest_doc_info = f'Latest: {latest_file_title if latest_file_title else os.path.basename(latest_folder)}'
                previous_doc_info = f'Previous: {previous_file_title if previous_file_title else os.path.basename(previous_folder)}'
                doc.add_paragraph(latest_doc_info)
                doc.add_paragraph(previous_doc_info)
                
                comparison_lines = comparison_result.split('\n')
                for line in comparison_lines:
                    # 检查是否是需要标蓝的标题行
                    if line.strip() in ["Interest Rate and Monetary Policy", "Economic Activity", "Inflation", "Financial and Monetary Conditions", "Risk Assessment"]:
                        # 添加标蓝的标题（使用与Word标题相同的深蓝色）
                        para = doc.add_paragraph()
                        run = para.add_run(line)
                        run.font.color.rgb = RGBColor(54, 95, 145)  # 设置为深蓝色，与标题颜色一致
                    else:
                        # 普通内容行
                        doc.add_paragraph(line)
                comparison_added = True
    else:
        print("\n只找到一个MPD文档，无法进行比较")
    
    # 添加MPD分析到Word文档
    if latest_analysis_content:
        # 如果没有添加比较部分，先添加标题
        if not comparison_added:
            doc.add_heading('Latest MPD Analysis', level=1)
            doc_title = f'Document: {latest_file_title if latest_file_title else os.path.basename(latest_folder)}'
            doc.add_paragraph(doc_title)
        
        # 将分析内容按行分割并添加到文档
        content_lines = latest_analysis_content.split('\n')
        for line in content_lines:
            # 检查是否是需要加粗和标红的标题行
            if line.strip() in ["2. Interest Rate and Monetary Policy", 
                                "3. Economic Activity",
                                "4. Inflation",
                                "5. Financial and Monetary Conditions",
                                "6. Risk Assessment"]:
                # 添加加粗标红的标题
                para = doc.add_paragraph()
                run = para.add_run(line)
                run.bold = True
                run.font.color.rgb = RGBColor(255, 0, 0)  # 设置为红色
            # 检查是否是需要标蓝的行
            elif line.strip() in ["Trend:", "Outlook:"]:
                # 添加标蓝的行（使用与Word标题相同的深蓝色）
                para = doc.add_paragraph()
                run = para.add_run(line)
                run.font.color.rgb = RGBColor(54, 95, 145)  # 设置为深蓝色，与标题颜色一致
            else:
                # 普通内容行
                doc.add_paragraph(line)
    
    # 保存Word文档
    word_file_path = os.path.join(MPD_DIR, 'mpd_summary.docx')
    doc.save(word_file_path)
    print(f"\n分析结果已保存到: {word_file_path}")

if __name__ == "__main__":
    main()