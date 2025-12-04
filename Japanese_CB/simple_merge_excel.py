from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Border, Alignment, Font
import os  # 添加缺失的导入
from config import JCB_OUTPUT_DIR  # 添加这一行导入JCB_OUTPUT_DIR

def merge_excel_files(custom_output_dir=None):
    # 获取输出目录
    if custom_output_dir:
        output_dir = custom_output_dir
    else:
        # 使用配置的输出目录
        output_dir = JCB_OUTPUT_DIR
    
    # 源文件路径
    source_files = {
        'step1': os.path.join(output_dir, 'HOEAP', 'HOEAP summary.xlsx'),
        'step2': os.path.join(output_dir, 'CGMMO', 'CGMMO summary.xlsx'), 
        'step3': os.path.join(output_dir, 'OEAP', 'OEAP_Summary.xlsx')
    }
    
    # 目标文件路径
    target_file = os.path.join(output_dir, 'BOJ_Summary.xlsx')
    
    # 列宽配置
    column_widths = {
        'step1': {'first_col': 50, 'other_cols': 40},
        'step2': {'first_col': 50, 'other_cols': 40},
        'step3': {'first_col': 60, 'other_cols': 20}
    }
    
    # 标题配置
    titles = {
        'step1': "Outlook for Economic Activity and Prices",
        'step2': "Guideline for money market operation (%)"
    }
    
    # 创建新的工作簿
    target_wb = Workbook()
    target_wb.remove(target_wb.active)  # 删除默认的sheet
    
    # 创建空边框样式
    no_border = Border()
    
    for sheet_name, file_path in source_files.items():
        if os.path.exists(file_path):
            try:
                # 加载源文件
                source_wb = load_workbook(file_path)
                
                # 获取第一个worksheet（或指定的worksheet）
                if sheet_name == 'step3' and 'summary_adjusted' in source_wb.sheetnames:
                    source_ws = source_wb['summary_adjusted']
                else:
                    source_ws = source_wb.active
                
                # 在目标工作簿中创建新的worksheet
                target_ws = target_wb.create_sheet(title=sheet_name)
                
                # 添加标题行（如果需要）
                row_offset = 0
                if sheet_name in titles:
                    title_cell = target_ws.cell(row=1, column=1, value=titles[sheet_name])
                    title_cell.alignment = Alignment(horizontal='left')
                    title_cell.font = Font(bold=True)
                    row_offset = 1
                
                # 复制所有数据和格式（但不包括边框）
                for row in source_ws.iter_rows():
                    for cell in row:
                        target_cell = target_ws.cell(row=cell.row + row_offset, column=cell.column)
                        target_cell.value = cell.value
                        if cell.has_style:
                            target_cell.font = cell.font.copy()
                            target_cell.border = no_border  # 设置为无边框
                            target_cell.fill = cell.fill.copy()
                            target_cell.number_format = cell.number_format
                            target_cell.protection = cell.protection.copy()
                            
                            # 设置对齐方式：step1、step2和step3的第一列左对齐，其他保持原样
                            if (sheet_name in ['step1', 'step2', 'step3']) and cell.column == 1:
                                target_cell.alignment = Alignment(horizontal='left')
                            else:
                                target_cell.alignment = cell.alignment.copy()
                
                # 设置列宽
                config = column_widths[sheet_name]
                target_ws.column_dimensions['A'].width = config['first_col']
                
                max_col = target_ws.max_column
                for col_num in range(2, max_col + 1):
                    col_letter = get_column_letter(col_num)
                    target_ws.column_dimensions[col_letter].width = config['other_cols']
                
                # 复制行高
                for row in source_ws.row_dimensions:
                    target_ws.row_dimensions[row].height = source_ws.row_dimensions[row].height
                
                print(f"已复制 {file_path} 到 {sheet_name} sheet（已去除边框）")
                source_wb.close()
                
            except Exception as e:
                print(f"处理文件 {file_path} 时出错: {str(e)}")
        else:
            print(f"文件不存在: {file_path}")
    
    # 保存目标文件
    target_wb.save(target_file)
    target_wb.close()
    print(f"合并完成，文件保存为: {target_file}（所有边框已移除）")

if __name__ == "__main__":
    merge_excel_files()