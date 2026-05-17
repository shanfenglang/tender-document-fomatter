"""Word文档格式化处理引擎"""

from docx import Document
import os
from datetime import datetime
from typing import Dict

from src.core.numbering_engine import NumberingEngine
from src.core.format_engine import FormatEngine
from src.core.report_generator import ReportGenerator
from src.core.document_processor import DocumentProcessor


class WordFormatProcessor:
    """Word文档格式化处理引擎"""
    
    def __init__(self):
        """初始化处理引擎"""
        self.numbering_engine = None
        self.format_engine = None
        self.report_generator = ReportGenerator()
        self.document_processor = DocumentProcessor()
        
    def process_document(self, file_path: str) -> Dict:
        """处理单个文档
        
        Args:
            file_path: 文档路径
            
        Returns:
            Dict: 处理结果
        """
        result = {
            'file_path': file_path,
            'success': False,
            'error_message': '',
            'reports': {}
        }
        
        try:
            # 加载文档
            if not self.document_processor.load_document(file_path):
                result['error_message'] = "无法加载文档"
                return result
            
            document = self.document_processor.get_document()
            
            # 初始化引擎
            self.numbering_engine = NumberingEngine(document)
            self.format_engine = FormatEngine(document)
            
            # 1. 检测大纲级别
            outline_report = self.numbering_engine.detect_outline_levels()
            
            # 2. 检测样式
            style_report = self.numbering_engine.detect_styles()
            
            # 3. 对比大纲级别与样式级别
            comparison_report = self.numbering_engine.compare_outline_and_style_levels()
            
            # 4. 自动调整样式与大纲级别匹配
            adjusted_count = self.numbering_engine.auto_adjust_style_to_outline_level(comparison_report)
            
            # 5. 检查编号序列
            sequence_report = self.numbering_engine.check_numbering_sequence()
            
            # 6. 应用多级编号
            self.numbering_engine.apply_multilevel_numbering()
            
            # 7. 按规范设置字体格式
            self.format_engine.format_headings_according_to_spec()
            
            # 8. 生成综合报告
            comprehensive_report = self.report_generator.generate_comprehensive_report(
                outline_report, style_report, comparison_report, sequence_report
            )
            
            # 保存报告到文件
            report_path = self._save_report_file(comprehensive_report, file_path)
            
            # 保存处理后的文档
            output_path = self.document_processor.save_document()
            
            # 更新结果
            result['success'] = True
            result['reports'] = {
                'outline_report': outline_report,
                'style_report': style_report,
                'comparison_report': comparison_report,
                'sequence_report': sequence_report,
                'comprehensive_report': comprehensive_report,
                'report_file_path': report_path,
                'output_file_path': output_path
            }
            
        except Exception as e:
            result['error_message'] = str(e)
            
        return result
    
    def _save_report_file(self, report_content: str, original_file_path: str) -> str:
        """保存报告到文件
        
        Args:
            report_content: 报告内容
            original_file_path: 原始文件路径
            
        Returns:
            str: 报告文件路径
        """
        try:
            # 生成报告文件路径
            dir_path = os.path.dirname(original_file_path)
            file_name = os.path.basename(original_file_path)
            name, ext = os.path.splitext(file_name)
            
            # 使用当前日期和时间戳生成报告文件名
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            report_filename = f"{name}_检测报告_{timestamp}.txt"
            report_path = os.path.join(dir_path, report_filename)
            
            # 保存报告
            self.report_generator.save_report_to_file(report_content, report_path)
            
            return report_path
        except Exception as e:
            print(f"保存报告文件失败: {str(e)}")
            return ""