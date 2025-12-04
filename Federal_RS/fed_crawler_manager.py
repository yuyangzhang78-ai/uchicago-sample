import os
import sys
from datetime import datetime
import importlib.util
import subprocess
from config import MINEU_TOKEN, FED_OUTPUT_DIR

class FEDCrawlerManager:
    """美联储数据爬取与分析管理器"""
    
    def __init__(self, output_dir=None):
        """初始化管理器
        
        Args:
            output_dir: 输出目录，默认为None，使用原始配置
        """
        # 如果没有指定输出目录，使用默认的output目录
        if output_dir is None:
            self.output_dir = FED_OUTPUT_DIR
        else:
            self.output_dir = output_dir
            
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        
        # 导入爬虫模块
        self.crawler_pr_ecop_module = self._import_module('crawler_pr+ecop')
        self.crawler_sp_module = self._import_module('crawler_sp')
        
        # 导入预处理模块
        self.process_pr_module = self._import_module('process_pr')
        self.process_sp_module = self._import_module('process_sp')
        
        # 导入分析模块
        self.analysis_ecop_module = self._import_module('analysis_ecop')
        self.analysis_pr1_module = self._import_module('analysis_pr1')
        self.analysis_pr2_cpar_module = self._import_module('analysis_pr2_cpar')
        self.analysis_sp_module = self._import_module('analysis_sp')
        self.final_report_module = self._import_module('final_report')
        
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
        self.crawler_pr_ecop_module.OUTPUT_DIR = self.output_dir
        self.crawler_sp_module.OUTPUT_DIR = self.output_dir
        
        # 更新预处理模块的输出目录
        self.process_pr_module.OUTPUT_DIR = self.output_dir
        self.process_pr_module.PRESS_RELEASES_DIR = os.path.join(self.output_dir, "press_releases")
        
        self.process_sp_module.OUTPUT_DIR = self.output_dir
        self.process_sp_module.SPEECHES_DIR = os.path.join(self.output_dir, "speeches")
        
        # 更新分析模块的输出目录
        self.analysis_ecop_module.OUTPUT_DIR = self.output_dir
        self.analysis_ecop_module.ECONOMIC_PROJECTIONS_DIR = os.path.join(self.output_dir, "economic_projection")
        
        self.analysis_pr1_module.OUTPUT_DIR = self.output_dir
        self.analysis_pr1_module.PRESS_RELEASE_ANALYSIS_DIR = os.path.join(self.output_dir, "press_releases")
        
        self.analysis_pr2_cpar_module.OUTPUT_DIR = self.output_dir
        self.analysis_pr2_cpar_module.PRESS_RELEASES_DIR = os.path.join(self.output_dir, "press_releases")  # 新增这一行
        
        self.analysis_sp_module.OUTPUT_DIR = self.output_dir
        self.analysis_sp_module.SPEECHES_ANALYSIS_DIR = os.path.join(self.output_dir, "speeches")
        
        self.final_report_module.OUTPUT_DIR = self.output_dir
    
    def set_releases_date_range(self, start_date, end_date):
        """设置新闻稿日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_pr_ecop_module.START_DATE_RELEASES = start_date
        self.crawler_pr_ecop_module.END_DATE_RELEASES = end_date
    
    def set_ecop_date_range(self, start_date, end_date):
        """设置经济预测日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_pr_ecop_module.START_DATE_ECOP = start_date
        self.crawler_pr_ecop_module.END_DATE_ECOP = end_date
    
    def set_speech_date_range(self, start_date, end_date):
        """设置演讲日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_sp_module.START_DATE_SPEECHES = start_date
        self.crawler_sp_module.END_DATE_SPEECHES = end_date
    
    def set_speech_speakers(self, speakers):
        """设置演讲者名称
        
        Args:
            speakers: 演讲者名称列表
        """
        self.crawler_sp_module.CHECKBOX_SPEECHES = speakers
    
    def run_releases_crawler(self):
        """运行新闻稿爬虫"""
        return self.crawler_pr_ecop_module.crawl_fed_reserve_releases(
            getattr(self.crawler_pr_ecop_module, 'START_DATE_RELEASES', None),
            getattr(self.crawler_pr_ecop_module, 'END_DATE_RELEASES', None)
        )
    
    def run_ecop_crawler(self):
        """运行经济预测爬虫"""
        return self.crawler_pr_ecop_module.crawl_fed_reserve_ecop(
            getattr(self.crawler_pr_ecop_module, 'START_DATE_ECOP', None),
            getattr(self.crawler_pr_ecop_module, 'END_DATE_ECOP', None)
        )
    
    def run_speech_crawler(self):
        """运行演讲爬虫"""
        return self.crawler_sp_module.crawl_fed_reserve_speech(
            getattr(self.crawler_sp_module, 'START_DATE_SPEECHES', None),
            getattr(self.crawler_sp_module, 'END_DATE_SPEECHES', None),
            getattr(self.crawler_sp_module, 'CHECKBOX_SPEECHES', None)
        )
    
    def run_all_crawlers(self):
        """运行所有爬虫"""
        results = {}
        results['releases'] = self.run_releases_crawler()
        results['ecop'] = self.run_ecop_crawler()
        results['speech'] = self.run_speech_crawler()
        return results
    
    def run_selected_crawlers(self, data_types):
        """按 data_types 选择性运行爬虫；为空则跑全量"""
        if not data_types:
            return self.run_all_crawlers()
        types = [t.lower() for t in data_types]
        results = {}
        if 'press_releases' in types or 'releases' in types:
            results['releases'] = self.run_releases_crawler()
        if 'economic_projection' in types or 'ecop' in types:
            results['ecop'] = self.run_ecop_crawler()
        if 'speeches' in types or 'speech' in types:
            results['speech'] = self.run_speech_crawler()
        return results
    
    def run_pr_processing(self):
        """运行新闻稿预处理"""
        if hasattr(self.process_pr_module, 'process_all_press_releases'):
            return self.process_pr_module.process_all_press_releases()
        else:
            print("新闻稿预处理模块没有process_all_press_releases函数")
            return None
    
    def run_sp_processing(self):
        """运行演讲预处理"""
        if hasattr(self.process_sp_module, 'process_all_speeches'):
            return self.process_sp_module.process_all_speeches()
        else:
            print("演讲预处理模块没有process_all_speeches函数")
            return None
    
    def run_ecop_analysis(self):
        """运行经济预测分析"""
        if hasattr(self.analysis_ecop_module, 'main'):
            return self.analysis_ecop_module.main()
        else:
            print("经济预测分析模块没有main函数")
            return None
    
    def run_pr1_analysis(self):
        """运行新闻稿分析1"""
        # analysis_pr1.py没有主函数，需要查看具体如何调用
        if hasattr(self.analysis_pr1_module, 'analyze_excel_changes'):
            # 需要传入Excel路径参数
            excel_path = os.path.join(self.output_dir, "press_releases", "press_releases_analysis.xlsx")
            if os.path.exists(excel_path):
                return self.analysis_pr1_module.analyze_excel_changes(excel_path)
            else:
                print(f"未找到Excel文件: {excel_path}")
                return None
        else:
            print("新闻稿分析1模块没有analyze_excel_changes函数")
            return None
    
    def run_pr2_analysis(self):
        """运行新闻稿分析2"""
        if hasattr(self.analysis_pr2_cpar_module, 'main'):
            return self.analysis_pr2_cpar_module.main()
        else:
            print("新闻稿分析2模块没有main函数")
            return None
    
    def run_speech_analysis(self):
        """运行演讲分析"""
        if hasattr(self.analysis_sp_module, 'main'):
            return self.analysis_sp_module.main()
        else:
            print("演讲分析模块没有main函数")
            return None
    
    def run_all_processing(self):
        """运行所有预处理"""
        results = {}
        results['pr_processing'] = self.run_pr_processing()
        results['sp_processing'] = self.run_sp_processing()
        return results
    
    def run_selected_processing(self, data_types):
        """按 data_types 选择性运行预处理；为空则不处理"""
        if not data_types:
            return {}
        types = [t.lower() for t in data_types]
        results = {}
        if 'press_releases' in types or 'releases' in types:
            results['pr_processing'] = self.run_pr_processing()
        if 'speeches' in types or 'speech' in types:
            results['sp_processing'] = self.run_sp_processing()
        return results
    
    def run_all_analysis(self):
        """运行所有分析"""
        results = {}
        results['ecop'] = self.run_ecop_analysis()
        results['pr1'] = self.run_pr1_analysis()
        results['pr2'] = self.run_pr2_analysis()
        results['speech'] = self.run_speech_analysis()
        return results
    
    def run_selected_analysis(self, data_types):
        """按 data_types 选择性运行分析；为空则跑全量"""
        if not data_types:
            return self.run_all_analysis()
        types = [t.lower() for t in data_types]
        results = {}
        if 'economic_projection' in types or 'ecop' in types:
            results['ecop'] = self.run_ecop_analysis()
        if 'press_releases' in types or 'releases' in types:
            # 两套新闻稿分析一起跑
            pr = {}
            pr['pr1'] = self.run_pr1_analysis()
            pr['pr2'] = self.run_pr2_analysis()
            results['press_releases'] = pr
        if 'speeches' in types or 'speech' in types:
            results['speech'] = self.run_speech_analysis()
        return results
    
    def merge_word_documents(self):
        """合并Word文档"""
        try:
            # 运行final_report.py中的create_combined_report函数
            result = self.final_report_module.create_combined_report()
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
        word_path = os.path.join(self.output_dir, "Federal_Reserve_Comprehensive_Report.docx")
        excel_path = os.path.join(self.output_dir, "combined_all_projections.xlsx")
        
        if os.path.exists(word_path):
            output_files['word'] = word_path
            
        if os.path.exists(excel_path):
            output_files['excel'] = excel_path
        
        return output_files
    
    def run_complete_workflow(self, run_crawlers=True, run_processing=True, run_analysis=True, merge_docs=True):
        """运行完整工作流程
        
        Args:
            run_crawlers: 是否运行爬虫，默认为True
            run_processing: 是否运行预处理，默认为True
            run_analysis: 是否运行分析，默认为True
            merge_docs: 是否合并文档，默认为True
            
        Returns:
            输出文件路径字典
        """
        if run_crawlers:
            print("开始运行爬虫...")
            self.run_all_crawlers()
            print("爬虫运行完成")
        
        if run_processing:
            print("开始运行预处理...")
            self.run_all_processing()
            print("预处理运行完成")
        
        if run_analysis:
            print("开始运行分析...")
            self.run_all_analysis()
            print("分析运行完成")
        
        if merge_docs:
            print("开始合并文档...")
            self.merge_word_documents()
            print("文档合并完成")
        
        return self.get_output_files()


# 使用示例
if __name__ == "__main__":
    # 创建管理器实例，使用默认输出目录
    manager = FEDCrawlerManager()
    
    # 设置日期范围
    manager.set_releases_date_range("01/01/2025", "06/30/2025")
    manager.set_ecop_date_range("01/01/2025", "06/30/2025")
    manager.set_speech_date_range("01/01/2025", "06/20/2025")
    
    # 设置演讲者
    manager.set_speech_speakers(["Powell", "Jefferson", "Barr"])
    
    # 运行完整工作流程
    output_files = manager.run_complete_workflow()
    
    print("输出文件:")
    for file_type, file_path in output_files.items():
        print(f"{file_type}: {file_path}")