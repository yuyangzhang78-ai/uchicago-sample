import os
import sys
from datetime import datetime
import importlib.util
import subprocess
from config import ECB_OUTPUT_DIR

class ECBCrawlerManager:
    """欧洲央行数据爬取与分析管理器"""
    
    def __init__(self, output_dir=None):
        """初始化管理器
        
        Args:
            output_dir: 输出目录，默认为None，使用原始配置
        """
        # 如果没有指定输出目录，使用config.py中定义的ECB_OUTPUT_DIR
        if output_dir is None:
            self.output_dir = ECB_OUTPUT_DIR
        else:
            self.output_dir = output_dir
            
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        
        # 导入爬虫模块
        self.crawler_module = self._import_module('crawler')
        self.crawler_sp_module = self._import_module('crawler_sp')
        
        # 导入分析模块
        self.analysis_mpd_module = self._import_module('analysis_MPD')
        self.analysis_mpd_excel_module = self._import_module('analysis_MPD_excel')
        self.analysis_ces_module = self._import_module('analysis_CES')
        self.analysis_spf_module = self._import_module('analysis_SPF')
        self.analysis_safe_module = self._import_module('analysis_SAFE')
        self.analysis_sp_module = self._import_module('analysis_sp')
        self.merge_word_module = self._import_module('merge_word_docs')
        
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
        self.crawler_module.OUTPUT_DIR = self.output_dir
        self.crawler_sp_module.OUTPUT_DIR = self.output_dir
        
        # 更新分析模块的输出目录
        self.analysis_mpd_module.OUTPUT_DIR = self.output_dir
        self.analysis_mpd_module.MPD_DIR = os.path.join(self.output_dir, "MPD")
        
        self.analysis_mpd_excel_module.OUTPUT_DIR = self.output_dir
        self.analysis_mpd_excel_module.MPD_DIR = os.path.join(self.output_dir, "MPD")
        self.analysis_mpd_excel_module.EXCEL_FILE_PATH = os.path.join(self.output_dir, "ECB.xlsx")
        
        self.analysis_ces_module.OUTPUT_DIR = self.output_dir
        self.analysis_ces_module.CES_DIR = os.path.join(self.output_dir, "CES")
        
        self.analysis_spf_module.OUTPUT_DIR = self.output_dir
        self.analysis_spf_module.SPF_DIR = os.path.join(self.output_dir, "SPF")
        
        self.analysis_safe_module.OUTPUT_DIR = self.output_dir
        self.analysis_safe_module.SAFE_DIR = os.path.join(self.output_dir, "SAFE")
        
        self.analysis_sp_module.OUTPUT_DIR = self.output_dir
        self.analysis_sp_module.SP_DIR = os.path.join(self.output_dir, "SPEECHES")
        
        self.merge_word_module.OUTPUT_DIR = self.output_dir
        self.merge_word_module.MPD_DIR = os.path.join(self.output_dir, "MPD")
        self.merge_word_module.SP_DIR = os.path.join(self.output_dir, "SPEECHES")
        self.merge_word_module.ecb_summary_path = os.path.join(self.output_dir, "ECB_summary.docx")
    
    def set_mpd_date_range(self, start_date, end_date):
        """设置MPD日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_module.START_DATE_MPD = start_date
        self.crawler_module.END_DATE_MPD = end_date
    
    def set_ces_date_range(self, start_date, end_date):
        """设置CES日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_module.START_DATE_CES = start_date
        self.crawler_module.END_DATE_CES = end_date
    
    def set_spf_date_range(self, start_date, end_date):
        """设置SPF日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_module.START_DATE_SPF = start_date
        self.crawler_module.END_DATE_SPF = end_date
    
    def set_safe_date_range(self, start_date, end_date):
        """设置SAFE日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_module.START_DATE_SAFE = start_date
        self.crawler_module.END_DATE_SAFE = end_date
    
    def set_speech_date_range(self, start_date, end_date):
        """设置Speech日期范围
        
        Args:
            start_date: 开始日期，格式为MM/DD/YYYY
            end_date: 结束日期，格式为MM/DD/YYYY
        """
        self.crawler_sp_module.START_DATE_SP = start_date
        self.crawler_sp_module.END_DATE_SP = end_date
    
    def set_speech_speakers(self, speakers):
        """设置演讲者名称
        
        Args:
            speakers: 演讲者名称列表
        """
        self.crawler_sp_module.SPEAKER_NAME = speakers
    
    def run_mpd_crawler(self):
        """运行MPD爬虫"""
        return self.crawler_module.scrape_mpd_files(
            getattr(self.crawler_module, 'START_DATE_MPD', None),
            getattr(self.crawler_module, 'END_DATE_MPD', None)
        )
    
    def run_ces_crawler(self):
        """运行CES爬虫"""
        return self.crawler_module.scrape_ces_files(
            getattr(self.crawler_module, 'START_DATE_CES', None),
            getattr(self.crawler_module, 'END_DATE_CES', None)
        )
    
    def run_spf_crawler(self):
        """运行SPF爬虫"""
        return self.crawler_module.scrape_spf_files(
            getattr(self.crawler_module, 'START_DATE_SPF', None),
            getattr(self.crawler_module, 'END_DATE_SPF', None)
        )
    
    def run_safe_crawler(self):
        """运行SAFE爬虫"""
        return self.crawler_module.scrape_safe_files(
            getattr(self.crawler_module, 'START_DATE_SAFE', None),
            getattr(self.crawler_module, 'END_DATE_SAFE', None)
        )
    
    def run_speech_crawler(self):
        """运行Speech爬虫"""
        return self.crawler_sp_module.scrape_speech(
            getattr(self.crawler_sp_module, 'START_DATE_SP', None),
            getattr(self.crawler_sp_module, 'END_DATE_SP', None),
            getattr(self.crawler_sp_module, 'SPEAKER_NAME', None)
        )
    
    def run_all_crawlers(self):
        """运行所有爬虫"""
        results = {}
        results['mpd'] = self.run_mpd_crawler()
        results['ces'] = self.run_ces_crawler()
        results['spf'] = self.run_spf_crawler()
        results['safe'] = self.run_safe_crawler()
        results['speech'] = self.run_speech_crawler()
        return results
    
    def run_selected_crawlers(self, data_types):
        """按 data_types 选择性运行爬虫；为空则跑全量"""
        if not data_types:
            return self.run_all_crawlers()
        types = [t.lower() for t in data_types]
        results = {}
        if 'mpd' in types:
            results['mpd'] = self.run_mpd_crawler()
        if 'ces' in types:
            results['ces'] = self.run_ces_crawler()
        if 'spf' in types:
            results['spf'] = self.run_spf_crawler()
        if 'safe' in types:
            results['safe'] = self.run_safe_crawler()
        if 'speeches' in types or 'speech' in types:
            results['speech'] = self.run_speech_crawler()
        return results
    
    def run_mpd_analysis(self):
        """运行MPD分析"""
        # 运行analysis_MPD.py中的main函数
        if hasattr(self.analysis_mpd_module, 'main'):
            return self.analysis_mpd_module.main()
        else:
            print("MPD分析模块没有main函数")
            return None
    
    def run_mpd_excel_analysis(self):
        """运行MPD Excel分析"""
        # 运行analysis_MPD_excel.py中的main函数
        if hasattr(self.analysis_mpd_excel_module, 'main'):
            return self.analysis_mpd_excel_module.main()
        else:
            print("MPD Excel分析模块没有main函数")
            return None
    
    def run_ces_analysis(self):
        """运行CES分析"""
        # 运行analysis_CES.py中的main函数
        if hasattr(self.analysis_ces_module, 'main'):
            return self.analysis_ces_module.main()
        else:
            print("CES分析模块没有main函数")
            return None
    
    def run_spf_analysis(self):
        """运行SPF分析"""
        # 运行analysis_SPF.py中的main函数
        if hasattr(self.analysis_spf_module, 'main'):
            return self.analysis_spf_module.main()
        else:
            print("SPF分析模块没有main函数")
            return None
    
    def run_safe_analysis(self):
        """运行SAFE分析"""
        # 运行analysis_SAFE.py中的main函数
        if hasattr(self.analysis_safe_module, 'main'):
            return self.analysis_safe_module.main()
        else:
            print("SAFE分析模块没有main函数")
            return None
    
    def run_speech_analysis(self):
        """运行Speech分析"""
        # 运行analysis_sp.py中的main函数
        if hasattr(self.analysis_sp_module, 'main'):
            return self.analysis_sp_module.main()
        else:
            print("Speech分析模块没有main函数")
            return None
    
    def run_all_analysis(self):
        """运行所有分析"""
        results = {}
        results['mpd'] = self.run_mpd_analysis()
        results['mpd_excel'] = self.run_mpd_excel_analysis()
        results['ces'] = self.run_ces_analysis()
        results['spf'] = self.run_spf_analysis()
        results['safe'] = self.run_safe_analysis()
        results['speech'] = self.run_speech_analysis()
        return results
    
    def run_selected_analysis(self, data_types):
        """按 data_types 选择性运行分析；为空则跑全量"""
        if not data_types:
            return self.run_all_analysis()
        types = [t.lower() for t in data_types]
        results = {}
        if 'mpd' in types:
            results['mpd'] = self.run_mpd_analysis()
            results['mpd_excel'] = self.run_mpd_excel_analysis()
        if 'ces' in types:
            results['ces'] = self.run_ces_analysis()
        if 'spf' in types:
            results['spf'] = self.run_spf_analysis()
        if 'safe' in types:
            results['safe'] = self.run_safe_analysis()
        if 'speeches' in types or 'speech' in types:
            results['speech'] = self.run_speech_analysis()
        return results
    
    def merge_word_documents(self):
        """合并Word文档"""
        try:
            # 运行merge_word_docs.py中的merge_word_documents函数
            result = self.merge_word_module.merge_word_documents()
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
        excel_path = os.path.join(self.output_dir, "ECB.xlsx")
        word_path = os.path.join(self.output_dir, "ECB_summary.docx")
        
        if os.path.exists(excel_path):
            output_files['excel'] = excel_path
        
        if os.path.exists(word_path):
            output_files['word'] = word_path
        
        return output_files
    
    def run_complete_workflow(self, run_crawlers=True, run_analysis=True, merge_docs=True):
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
        
        return self.get_output_files()


# 使用示例
if __name__ == "__main__":
    # 创建管理器实例，使用config.py中定义的ECB_OUTPUT_DIR
    manager = ECBCrawlerManager()
    
    # 设置日期范围
    manager.set_mpd_date_range("01/01/2025", "06/30/2025")
    manager.set_ces_date_range("01/01/2025", "06/30/2025")
    manager.set_spf_date_range("01/01/2025", "06/30/2025")
    manager.set_safe_date_range("01/01/2025", "06/30/2025")
    manager.set_speech_date_range("01/01/2025", "06/20/2025")
    
    # 设置演讲者
    manager.set_speech_speakers(["Luis de Guindos", "Christine Lagarde", "Piero Cipollone"])
    
    # 运行完整工作流程
    output_files = manager.run_complete_workflow()
    
    print("输出文件:")
    for file_type, file_path in output_files.items():
        print(f"{file_type}: {file_path}")