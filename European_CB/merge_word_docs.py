import os
from docx import Document
from config import ECB_OUTPUT_DIR

# 设置输出目录 - 修改为项目根目录下的output/european_cb
MPD_DIR = os.path.join(ECB_OUTPUT_DIR, "MPD")
SP_DIR = os.path.join(ECB_OUTPUT_DIR, "SPEECHES")

# 源文件路径
mpd_word_path = os.path.join(MPD_DIR, 'mpd_summary.docx')
sp_word_path = os.path.join(SP_DIR, 'speeches_analysis_report.docx')

# 目标文件路径
ecb_summary_path = os.path.join(ECB_OUTPUT_DIR, 'ECB_summary.docx')

def merge_word_documents():
    # 检查源文件是否存在
    if not os.path.exists(mpd_word_path):
        print(f"错误：MPD摘要文件不存在: {mpd_word_path}")
        return f"错误：MPD摘要文件不存在: {mpd_word_path}"
    
    if not os.path.exists(sp_word_path):
        print(f"错误：演讲分析报告不存在: {sp_word_path}")
        return f"错误：演讲分析报告不存在: {sp_word_path}"
        
    # 打开第一个文档
    mpd_doc = Document(mpd_word_path)
    
    # 创建新文档
    merged_doc = Document()
    
    # 复制第一个文档的内容
    for element in mpd_doc.element.body:
        merged_doc.element.body.append(element)
    
    # 打开第二个文档
    sp_doc = Document(sp_word_path)
    
    # 复制第二个文档的内容
    for element in sp_doc.element.body:
        merged_doc.element.body.append(element)
    
    # 保存合并后的文档
    merged_doc.save(ecb_summary_path)
    print(f"文档已合并并保存到: {ecb_summary_path}")
    return f"文档已合并并保存到: {ecb_summary_path}"

# 执行合并
if __name__ == "__main__":
    merge_word_documents()