from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
from config import JCB_OUTPUT_DIR  # 添加这一行导入JCB_OUTPUT_DIR

def merge_word_files(custom_output_dir=None):
    """
    合并 SOMPM 和 SPEECHES 目录下的 Word 文档，更好地保持原有格式
    
    Args:
        custom_output_dir: 自定义输出目录，如果提供则使用此目录
    """
    # 获取输出目录
    if custom_output_dir:
        output_dir = custom_output_dir
    else:
        # 使用配置的输出目录
        output_dir = JCB_OUTPUT_DIR
    
    # 源文件路径
    source_files = {
        'SOMPM': os.path.join(output_dir, 'SOMPM', 'sompm_summary.docx'),
        'SPEECHES': os.path.join(output_dir, 'SPEECHES', 'speeches_analysis_report.docx')
    }
    
    # 目标文件路径
    target_file = os.path.join(output_dir, 'BOJ_Report.docx')
    
    # 创建新的文档
    combined_doc = Document()
    
    # 设置文档标题
    title = combined_doc.add_heading('Bank of Japan Analysis Report', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加空行
    combined_doc.add_paragraph()
    
    for section_name, file_path in source_files.items():
        if os.path.exists(file_path):
            try:
                print(f"正在处理: {file_path}")
                
                # 只为 SPEECHES 部分添加章节标题
                if section_name == 'SPEECHES':
                    section_heading = combined_doc.add_heading('SPEECHES Analysis', level=1)
                    section_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
                # 加载源文档
                source_doc = Document(file_path)
                
                # 复制所有段落，保持原有格式
                for paragraph in source_doc.paragraphs:
                    # 跳过空段落，但保留有格式的空段落
                    if not paragraph.text.strip() and len(paragraph.runs) == 0:
                        combined_doc.add_paragraph()
                        continue
                    
                    # 创建新段落
                    new_paragraph = combined_doc.add_paragraph()
                    
                    # 复制段落样式
                    if paragraph.style:
                        try:
                            new_paragraph.style = paragraph.style
                        except:
                            pass  # 如果样式不存在，跳过
                    
                    # 复制段落格式
                    try:
                        new_paragraph.alignment = paragraph.alignment
                        if paragraph.paragraph_format.space_before:
                            new_paragraph.paragraph_format.space_before = paragraph.paragraph_format.space_before
                        if paragraph.paragraph_format.space_after:
                            new_paragraph.paragraph_format.space_after = paragraph.paragraph_format.space_after
                        if paragraph.paragraph_format.line_spacing:
                            new_paragraph.paragraph_format.line_spacing = paragraph.paragraph_format.line_spacing
                        if paragraph.paragraph_format.first_line_indent:
                            new_paragraph.paragraph_format.first_line_indent = paragraph.paragraph_format.first_line_indent
                        if paragraph.paragraph_format.left_indent:
                            new_paragraph.paragraph_format.left_indent = paragraph.paragraph_format.left_indent
                        if paragraph.paragraph_format.right_indent:
                            new_paragraph.paragraph_format.right_indent = paragraph.paragraph_format.right_indent
                    except Exception as e:
                        print(f"段落格式复制警告: {e}")
                    
                    # 复制段落内容和字符格式
                    for run in paragraph.runs:
                        new_run = new_paragraph.add_run(run.text)
                        
                        # 复制字体格式
                        try:
                            new_run.bold = run.bold
                            new_run.italic = run.italic
                            new_run.underline = run.underline
                            
                            # 复制字体属性
                            if run.font.name:
                                new_run.font.name = run.font.name
                            if run.font.size:
                                new_run.font.size = run.font.size
                            if run.font.color and run.font.color.rgb:
                                new_run.font.color.rgb = run.font.color.rgb
                            
                            # 复制其他字体属性
                            if hasattr(run.font, 'highlight_color') and run.font.highlight_color:
                                new_run.font.highlight_color = run.font.highlight_color
                            if hasattr(run, 'style') and run.style:
                                new_run.style = run.style
                                
                        except Exception as e:
                            print(f"字体格式复制警告: {e}")
                
                # 复制表格，改进表格格式保留
                for table in source_doc.tables:
                    try:
                        # 创建新表格
                        new_table = combined_doc.add_table(rows=len(table.rows), cols=len(table.columns))
                        
                        # 复制表格样式
                        if table.style:
                            try:
                                new_table.style = table.style
                            except:
                                pass
                        
                        # 复制表格内容和格式
                        for i, row in enumerate(table.rows):
                            for j, cell in enumerate(row.cells):
                                new_cell = new_table.cell(i, j)
                                
                                # 清空默认段落
                                new_cell.text = ''
                                
                                # 复制单元格的所有段落
                                for p_idx, paragraph in enumerate(cell.paragraphs):
                                    if p_idx == 0:
                                        # 使用第一个现有段落
                                        new_cell_paragraph = new_cell.paragraphs[0]
                                    else:
                                        # 添加新段落
                                        new_cell_paragraph = new_cell.add_paragraph()
                                    
                                    # 复制段落格式
                                    try:
                                        new_cell_paragraph.alignment = paragraph.alignment
                                        if paragraph.paragraph_format.space_before:
                                            new_cell_paragraph.paragraph_format.space_before = paragraph.paragraph_format.space_before
                                        if paragraph.paragraph_format.space_after:
                                            new_cell_paragraph.paragraph_format.space_after = paragraph.paragraph_format.space_after
                                    except:
                                        pass
                                    
                                    # 复制段落内容和格式
                                    for run in paragraph.runs:
                                        new_run = new_cell_paragraph.add_run(run.text)
                                        try:
                                            new_run.bold = run.bold
                                            new_run.italic = run.italic
                                            new_run.underline = run.underline
                                            if run.font.name:
                                                new_run.font.name = run.font.name
                                            if run.font.size:
                                                new_run.font.size = run.font.size
                                        except:
                                            pass
                    except Exception as e:
                        print(f"表格复制警告: {e}")
                
                # 在每个章节后添加分页符（除了最后一个）
                if section_name != list(source_files.keys())[-1]:
                    combined_doc.add_page_break()
                
                print(f"已成功合并: {section_name}")
                
            except Exception as e:
                print(f"处理文件 {file_path} 时出错: {str(e)}")
        else:
            print(f"文件不存在: {file_path}")
    
    # 保存合并后的文档
    try:
        combined_doc.save(target_file)
        print(f"\n合并完成！文档已保存到: {target_file}")
    except Exception as e:
        print(f"保存文件时出错: {str(e)}")

if __name__ == "__main__":
    merge_word_files()