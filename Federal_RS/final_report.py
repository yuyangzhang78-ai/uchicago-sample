import os
from docx import Document
from config import FED_OUTPUT_DIR

OUTPUT_DIR = FED_OUTPUT_DIR

def create_combined_report():
    """
    创建综合报告
    """
    # 文件路径
    comparison_path = os.path.join(OUTPUT_DIR, 'press_releases', 'comparison_2prs.docx')
    press_release_path = os.path.join(OUTPUT_DIR, 'press_releases', 'press_releases_analysis_summary.docx')
    speeches_path = os.path.join(OUTPUT_DIR, 'speeches', 'speeches_analysis_report.docx')
    output_path = os.path.join(OUTPUT_DIR, 'Federal_Reserve_Comprehensive_Report.docx')
    
    try:
        # 创建新文档
        doc = Document()
        
        # 添加第一部分标题
        doc.add_heading('1. Fed Press Release', level=1)
        
        # 添加比较报告内容
        comparison_doc = Document(comparison_path)
        for element in comparison_doc.element.body:
            doc.element.body.append(element)
        
        # 添加新闻稿分析报告内容
        press_doc = Document(press_release_path)
        for element in press_doc.element.body:
            doc.element.body.append(element)
        
        # 添加演讲分析报告内容
        speeches_doc = Document(speeches_path)
        for element in speeches_doc.element.body:
            doc.element.body.append(element)
        
        # 保存文档
        doc.save(output_path)
        
        print(f"整合报告已保存到: {output_path}")
        return True
        
    except Exception as e:
        print(f"合并文档时出错: {e}")
        return False

def main():
    print("开始创建Federal Reserve综合报告...")
    
    success = create_combined_report()
    
    if success:
        print("Federal Reserve综合报告创建完成！")
    else:
        print("创建报告时遇到问题，请检查文件路径和权限。")

if __name__ == "__main__":
    main()
    