import os
from openai import OpenAI
from datetime import datetime
import glob
from docx import Document
from docx.shared import RGBColor
from config import OPENAI_API_KEY, JCB_OUTPUT_DIR

# 设置输出目录
SOMP_DIR = os.path.join(JCB_OUTPUT_DIR, "SOMPM")

# 初始化OpenAI客户端
client = OpenAI(
    api_key=OPENAI_API_KEY
)

def find_sompm_folders(output_dir):
    """
    查找SOMPM文件夹下的所有子文件夹
    """
    sompm_dir = os.path.join(output_dir, "SOMPM")
    if not os.path.exists(sompm_dir):
        print(f"SOMPM目录不存在: {sompm_dir}")
        return []
    
    # 在 YYYY-MM 下查找所有 SOMPM_ 开头的文件夹，并按日期排序
    found = []
    for ym in os.listdir(sompm_dir):
        ym_path = os.path.join(sompm_dir, ym)
        if not os.path.isdir(ym_path):
            continue
        for item in os.listdir(ym_path):
            item_path = os.path.join(ym_path, item)
            if os.path.isdir(item_path) and item.startswith("SOMPM_"):
                date_str = item.replace("SOMPM_", "")
                try:
                    dt = datetime.strptime(date_str, "%Y-%m-%d")
                except Exception:
                    dt = datetime(1900, 1, 1)
                found.append((item_path, dt))
    
    found.sort(key=lambda x: x[1], reverse=True)
    return [p for p, _ in found]

def read_txt_content(folder_path):
    """
    读取文件夹中的txt文件内容
    """
    txt_files = glob.glob(os.path.join(folder_path, "*.txt"))
    if not txt_files:
        print(f"在 {folder_path} 中未找到txt文件")
        return None, None
    
    # 读取第一个txt文件
    with open(txt_files[0], 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 提取第一行作为文件名（去掉开头的#号和空格）
    file_title = None
    if content:
        lines = content.split('\n')
        if lines and lines[0].startswith('#'):
            file_title = lines[0].lstrip('#').strip()
    
    return content, file_title

def analyze_single_sompm(content):
    prompt = """
    Please analyze the following Summary of Opinions at the Monetary Policy Meeting document and extract information in each of three sections (Summary of Opinions on Monetary Policy, Summary of Economic Developments, and Summary of Prices).
    For each section, please provide Trend (Historical trends and developments) and Outlook (Future outlook and expectations).
    
    Example return format:
    2. Summary of Opinions on Monetary Policy
    Trend:
    Outlook:
    3. Summary of Economic Developments
    Trend:
    Outlook:
    4. Summary of Prices
    Trend:
    Outlook:
    
    IMPORTANT RULES:
    - Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).
    - For each Trend and Outlook section, limit the response to 4 sentences maximum to ensure concise and focused analysis.
    - IGNORE any content from "Opinions from Government Representatives" and "Cabinet Office" sections.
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
        print(f"调用GPT-4时出错: {str(e)}")
        return None

def compare_sompm_documents(latest_content, previous_content):
    prompt = """
    Please compare these two Summary of Opinions at the Monetary Policy Meeting documents and identify the key differences in each of three sections (Opinions on Monetary Policy, Economic Developments, and Prices).
    
    For each section, please highlight:
    1. Focus only on the most significant changes.
    2. For each change, EXPLICITLY describe what changed from previous statements (e.g., "Shifted from X to Y", "Increased emphasis on Z compared to previous view", "New concern about W that wasn't mentioned before").
    3. When possible, use comparative language (e.g., "more concerned", "less optimistic", "stronger emphasis", "new focus on")
    4. Highlight specific numerical changes when available (e.g., "Target interest rate increased from X% to Y%")
    
    Example return format:
    Opinions on Monetary Policy:
    (1) The latest document maintains the stance of continuing to raise the policy interest rate if the outlook is realized, but places much stronger emphasis on the "extremely high uncertainties" and the need for flexibility, compared to the previous document's more data-dependent approach.
    (2) ...
    (3) ... 
    
    Economic Developments
    (1) The latest document shifts from a generally optimistic outlook ("likely to keep growing at a pace above its potential growth rate") to a more cautious tone, emphasizing that "Japan's economic growth is likely to moderate" due to U.S. tariff policy and global uncertainties.
    (2) ...
    (3) ...
    
    Prices:
    (1) The latest document is less optimistic, stating that "underlying CPI inflation is likely to be sluggish" due to economic deceleration, whereas the previous document expected underlying CPI inflation to "increase gradually" and highlighted steady progress toward the 2 percent target.
    (2) ...
    (3) ... 

    IMPORTANT RULES:
    - Keep all text in English and return plain text only (NO markdown like bold (**), italic (*), or any other special formatting).
    - Limit each section to maximum 4 sentences to ensure only key differences are identified.
    - IGNORE any content from "Opinions from Government Representatives" and "Cabinet Office" sections.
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
        print(f"调用GPT-4时出错: {str(e)}")
        return None

def main(custom_output_dir=None):
    # 使用自定义输出目录或默认目录
    if custom_output_dir:
        output_dir = custom_output_dir
        somp_dir = os.path.join(output_dir, "SOMPM")
    else:
        output_dir = JCB_OUTPUT_DIR
        somp_dir = SOMP_DIR
    
    # 查找SOMPM文件夹
    sompm_folders = find_sompm_folders(output_dir)
    
    if not sompm_folders:
        print("未找到SOMPM文件夹")
        return
    
    print(f"找到 {len(sompm_folders)} 个SOMPM文件夹")
    
    # 创建Word文档
    doc = Document()
    
    # 变量初始化
    latest_analysis_content = None
    latest_file_title = None
    latest_folder = None
    
    # 分析最新的SOMPM文档
    if len(sompm_folders) >= 1:
        latest_folder = sompm_folders[0]
        print("\n=== 分析最新SOMPM文档 ===")
        print(f"分析文件夹: {os.path.basename(latest_folder)}")
        
        latest_content, latest_file_title = read_txt_content(latest_folder)
        if latest_content:
            analysis_result = analyze_single_sompm(latest_content)
            if analysis_result:
                print("\n最新SOMPM分析结果:")
                print("=" * 50)
                print(analysis_result)
                print("=" * 50)
                
                # 保存分析结果供后面使用
                latest_analysis_content = analysis_result
    
    # 比较两个SOMPM文档（如果有两个或更多文档）
    comparison_added = False
    if len(sompm_folders) >= 2:
        previous_folder = sompm_folders[1]
        print("\n=== 比较SOMPM文档差异 ===")
        print(f"最新文档: {os.path.basename(latest_folder)}")
        print(f"上次文档: {os.path.basename(previous_folder)}")
        
        latest_content, latest_file_title = read_txt_content(latest_folder)
        previous_content, previous_file_title = read_txt_content(previous_folder)
        
        if latest_content and previous_content:
            comparison_result = compare_sompm_documents(latest_content, previous_content)
            if comparison_result:
                print("\nSOMPM文档比较结果:")
                print("=" * 50)
                print(comparison_result)
                print("=" * 50)
                
                # 添加文档比较部分
                doc.add_heading('Latest SOMPM Analysis', level=1)
                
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
                    if line.strip() in ["Opinions on Monetary Policy:", "Economic Developments:", "Prices:"]:
                        # 添加标蓝的标题（使用与Word标题相同的深蓝色）
                        para = doc.add_paragraph()
                        run = para.add_run(line)
                        run.font.color.rgb = RGBColor(54, 95, 145)  # 设置为深蓝色，与标题颜色一致
                    else:
                        # 普通内容行
                        doc.add_paragraph(line)
                comparison_added = True
    else:
        print("\n只找到一个SOMPM文档，无法进行比较")
    
    # 添加最新SOMPM分析到Word文档
    if latest_analysis_content:
        # 如果没有添加比较部分，先添加标题
        if not comparison_added:
            doc.add_heading('Latest SOMPM Analysis', level=1)
            doc_title = f'Document: {latest_file_title if latest_file_title else os.path.basename(latest_folder)}'
            doc.add_paragraph(doc_title)
        
        # 将分析内容按行分割并添加到文档
        content_lines = latest_analysis_content.split('\n')
        for line in content_lines:
            # 检查是否是需要加粗和标红的标题行
            if line.strip() in ["2. Summary of Opinions on Monetary Policy", 
                              "3. Summary of Economic Developments", 
                              "4. Summary of Prices"]:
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
    word_file_path = os.path.join(somp_dir, 'sompm_summary.docx')
    doc.save(word_file_path)
    print(f"\n分析结果已保存到: {word_file_path}")

if __name__ == "__main__":
    main()