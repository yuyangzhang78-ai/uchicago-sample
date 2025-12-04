import os
import sys
from datetime import datetime
import importlib.util
import subprocess
from config import JCB_OUTPUT_DIR

class JCBCrawlerManager:
    """日本央行数据爬取与分析管理器"""

    def __init__(self, output_dir=None):
        """初始化管理器
        
        Args:
            output_dir: 输出目录，默认为None，使用原始配置
        """
        # 如果没有指定输出目录，使用config.py中定义的JCB_OUTPUT_DIR
        if output_dir is None:
            self.output_dir = JCB_OUTPUT_DIR
        else:
            self.output_dir = output_dir
            
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        
        # 导入爬虫模块
        self.crawler_cgmmo_hoeap_module = self._import_module('crawler_cgmmo+hoeap')
        self.crawler_oeap_sompm_module = self._import_module('crawler_oeap+sompm')
        self.crawler_sp_module = self._import_module('crawler_sp')

        # 导入分析模块  
        self.analysis_cgmmo_module = self._import_module('analysis_cgmmo')
        self.analysis_hoeap_module = self._import_module('analysis_hoeap')
        self.analysis_oeap_module = self._import_module('analysis_oeap')
        self.analysis_sompm_module = self._import_module('analysis_sompm')
        self.analysis_sp_module = self._import_module('analysis_sp')
        self.merge_excel_module = self._import_module('simple_merge_excel')
        self.merge_word_module = self._import_module('simple_merge_word')
        
        # 设置输出目录
        if self.output_dir:
            self._update_output_dir()
    
    def _import_module(self, module_name):
        """动态导入模块
        
        Args:
            module_name: 模块名称
            
        Returns:
            导入的模块对象
        """
        module_path = os.path.join(self.base_dir, f"{module_name}.py")
        spec = importlib.util.spec_from_file_location(module_name, module_path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module

    def _update_output_dir(self):
        """更新所有模块的输出目录"""
        # 更新爬虫模块的输出目录
        self.crawler_cgmmo_hoeap_module.OUTPUT_DIR = self.output_dir
        self.crawler_oeap_sompm_module.OUTPUT_DIR = self.output_dir
        self.crawler_sp_module.OUTPUT_DIR = self.output_dir

        # 更新分析模块的输出目录
        self.analysis_cgmmo_module.OUTPUT_DIR = self.output_dir
        self.analysis_cgmmo_module.CGMMO_DIR = os.path.join(self.output_dir, "CGMMO")
        
        self.analysis_hoeap_module.OUTPUT_DIR = self.output_dir
        self.analysis_hoeap_module.HOEAP_DIR = os.path.join(self.output_dir, "HOEAP")
        
        self.analysis_oeap_module.OUTPUT_DIR = self.output_dir
        self.analysis_oeap_module.OEAP_DIR = os.path.join(self.output_dir, "OEAP")
        
        self.analysis_sompm_module.OUTPUT_DIR = self.output_dir
        self.analysis_sompm_module.SOMPM_DIR = os.path.join(self.output_dir, "SOMPM")
        
        self.analysis_sp_module.OUTPUT_DIR = self.output_dir
        self.analysis_sp_module.SP_DIR = os.path.join(self.output_dir, "SPEECHES")

        self.merge_excel_module.OUTPUT_DIR = self.output_dir
        self.merge_word_module.OUTPUT_DIR = self.output_dir

    def set_cgmmo_date_range(self, start_date, end_date):
        """设置CGMMO日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_cgmmo_hoeap_module.START_DATE_CGMMO = start_date
        self.crawler_cgmmo_hoeap_module.END_DATE_CGMMO = end_date
    
    def set_hoeap_date_range(self, start_date, end_date):
        """设置HOEAP日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_cgmmo_hoeap_module.START_DATE_HOEAP = start_date
        self.crawler_cgmmo_hoeap_module.END_DATE_HOEAP = end_date

    def set_oeap_date_range(self, start_date, end_date):
        """设置OEAP日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_oeap_sompm_module.START_DATE_OEAP = start_date
        self.crawler_oeap_sompm_module.END_DATE_OEAP = end_date

    def set_sompm_date_range(self, end_date):
        """设置SOMPM日期（单一日期）
        
        Args:
            end_date: 目标日期，格式为MM/DD/YYYY
        """
        self.crawler_oeap_sompm_module.DATE_SOMPM = end_date

    def set_sp_date_range(self, start_date, end_date):
        """设置SP日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_sp_module.START_DATE_SP = start_date
        self.crawler_sp_module.END_DATE_SP = end_date

    def run_cgmmo_crawler(self):
        """运行CGMMO爬虫"""
        return self.crawler_cgmmo_hoeap_module.crawl_CGMMO(
            getattr(self.crawler_cgmmo_hoeap_module, 'START_DATE_CGMMO', None),
            getattr(self.crawler_cgmmo_hoeap_module, 'END_DATE_CGMMO', None)
        )
    
    def run_hoeap_crawler(self):
        """运行HOEAP爬虫"""
        return self.crawler_cgmmo_hoeap_module.crawl_highlights(
            getattr(self.crawler_cgmmo_hoeap_module, 'START_DATE_HOEAP', None),
            getattr(self.crawler_cgmmo_hoeap_module, 'END_DATE_HOEAP', None)
        )
    
    def run_oeap_crawler(self):
        """运行OEAP爬虫"""
        return self.crawler_oeap_sompm_module.crawl_OEAP(
            getattr(self.crawler_oeap_sompm_module, 'START_DATE_OEAP', None),
            getattr(self.crawler_oeap_sompm_module, 'END_DATE_OEAP', None)
        )
    
    def run_sompm_crawler(self):
        """运行SOMPM爬虫"""
        return self.crawler_oeap_sompm_module.crawl_SOMPM(
            getattr(self.crawler_oeap_sompm_module, 'DATE_SOMPM', None)
        )
    
    def run_sp_crawler(self):
        """运行SP爬虫"""
        return self.crawler_sp_module.crawl_speaker_page(
            getattr(self.crawler_sp_module, 'START_DATE_SP', None),
            getattr(self.crawler_sp_module, 'END_DATE_SP', None)
        )

    def run_all_crawlers(self):
        """运行所有爬虫"""
        results = {}
        results['cgmmo'] = self.run_cgmmo_crawler()
        results['hoeap'] = self.run_hoeap_crawler()
        results['oeap'] = self.run_oeap_crawler()
        results['sompm'] = self.run_sompm_crawler()
        results['speech'] = self.run_sp_crawler()
        return results

    def run_selected_crawlers(self, data_types):
        """按 data_types 选择性运行爬虫；为空则跑全量"""
        if not data_types:
            return self.run_all_crawlers()
        types = [t.lower() for t in data_types]
        results = {}
        if 'cgmmo' in types:
            results['cgmmo'] = self.run_cgmmo_crawler()
        if 'hoeap' in types:
            results['hoeap'] = self.run_hoeap_crawler()
        if 'oeap' in types:
            results['oeap'] = self.run_oeap_crawler()
        if 'sompm' in types:
            results['sompm'] = self.run_sompm_crawler()
        if 'speech' in types or 'speeches' in types:
            results['speeches'] = self.run_sp_crawler()
        return results

    def run_cgmmo_analysis(self):
        """运行CCGMMO分析"""
        # 运行analysis_CCGMMO.py中的process_cgmmo_data函数
        if hasattr(self.analysis_cgmmo_module, 'process_cgmmo_data'):
            return self.analysis_cgmmo_module.process_cgmmo_data()
        else:
            print("MPD分析模块没有process_cgmmo_data函数")
            return None
    
    def run_hoeap_analysis(self):
        """运行HOEAP分析"""
        # 运行analysis_HOEAP.py中的process_hoeap_data函数
        if hasattr(self.analysis_hoeap_module, 'process_hoeap_data'):
            return self.analysis_hoeap_module.process_hoeap_data()
        else:
            print("HOEAP分析模块没有process_hoeap_data函数")
            return None
    
    def run_oeap_analysis(self):
        """运行OEAP分析"""
        # 运行analysis_OEAP.py中的process_oeap_data函数
        if hasattr(self.analysis_oeap_module, 'process_oeap_data'):
            return self.analysis_oeap_module.process_oeap_data()
        else:
            print("OEAP分析模块没有process_oeap_data函数")
            return None
    
    def run_sompm_analysis(self):
        """运行SOMPM分析"""
        # 运行analysis_SOMPM.py中的main函数
        if hasattr(self.analysis_sompm_module, 'main'):
            return self.analysis_sompm_module.main(self.output_dir)
        else:
            print("SOMPM分析模块没有main函数")
            return None
    
    def run_speech_analysis(self):
        """运行SP分析"""
        # 运行analysis_SP.py中的main函数
        if hasattr(self.analysis_sp_module, 'main'):
            return self.analysis_sp_module.main()
        else:
            print("SP分析模块没有main函数")
            return None
    
    def run_all_analysis(self):
        """运行所有分析"""
        results = {}
        results['cgmmo'] = self.run_cgmmo_analysis()
        results['hoeap'] = self.run_hoeap_analysis()
        results['oeap'] = self.run_oeap_analysis()
        results['sompm'] = self.run_sompm_analysis()
        results['speech'] = self.run_speech_analysis()
        return results

    def run_selected_analysis(self, data_types):
        """按 data_types 选择性运行分析；为空则跑全量"""
        if not data_types:
            return self.run_all_analysis()
        types = [t.lower() for t in data_types]
        results = {}
        if 'cgmmo' in types:
            results['cgmmo'] = self.run_cgmmo_analysis()
        if 'hoeap' in types:
            results['hoeap'] = self.run_hoeap_analysis()
        if 'oeap' in types:
            results['oeap'] = self.run_oeap_analysis()
        if 'sompm' in types:
            results['sompm'] = self.run_sompm_analysis()
        if 'speech' in types or 'speeches' in types:
            results['speeches'] = self.run_speech_analysis()
        return results

    def merge_word_documents(self):
        """合并Word文档"""
        try:
            result = self.merge_word_module.merge_word_files(self.output_dir)
            print(f"文档合并结果: {result}")
            return result
        except Exception as e:
            print(f"文档合并时发生错误: {e}")
            import traceback
            print(f"详细错误: {traceback.format_exc()}")
            return None

    def merge_excel_documents(self):
        """合并Excel文档"""
        try:
            result = self.merge_excel_module.merge_excel_files(self.output_dir)
            print(f"文档合并结果: {result}")
            return result
        except Exception as e:
            print(f"文档合并时发生错误: {e}")
            import traceback
            print(f"详细错误: {traceback.format_exc()}")
            return None

    def get_output_files(self):
        """获取输出文件路径"""
        output_files = {}
        excel_path = os.path.join(self.output_dir, "BOJ_Summary.xlsx")
        word_path = os.path.join(self.output_dir, "BOJ_Report.docx")
        
        if os.path.exists(excel_path):
            output_files['excel'] = excel_path
        
        if os.path.exists(word_path):
            output_files['word'] = word_path
        
        return output_files


    def run_complete_workflow(self, run_crawlers=True, run_analysis=True, merge_docs=True, merge_excels=True):
        """运行完整工作流程
        
        Args:
            run_crawlers: 是否运行爬虫，默认为True
            run_analysis: 是否运行分析，默认为True
            merge_docs: 是否合并文档，默认为True
            
        Returns:
            输出文件路径字典
        """
        if run_crawlers:
            print("开始运行爬虫...")
            self.run_all_crawlers()
            print("爬虫运行完成")
        
        if run_analysis:
            print("开始运行分析...")
            self.run_all_analysis()
            print("分析运行完成")
        
        if merge_docs:
            print("开始合并文档...")
            self.merge_word_documents()
            print("文档合并完成")
        
        if merge_excels:
            print("开始合并Excel文档...")
            self.merge_excel_documents()
            print("Excel文档合并完成")
        
        return self.get_output_files()

# 使用示例
if __name__ == "__main__":
    # 创建管理器实例，使用默认输出目录
    manager = JCBCrawlerManager()
    
    # 设置日期范围
    manager.set_cgmmo_date_range("01/01/2025", "06/30/2025")
    manager.set_hoeap_date_range("01/01/2025", "06/30/2025")
    manager.set_oeap_date_range("01/01/2025", "06/30/2025")
    manager.set_sompm_date_range("06/30/2025")  # SOMPM 仅单一日期
    manager.set_sp_date_range("01/01/2025", "06/20/2025")
        
    # 运行完整工作流程
    output_files = manager.run_complete_workflow()
    
    print("输出文件:")
    for file_type, file_path in output_files.items():
        print(f"{file_type}: {file_path}")