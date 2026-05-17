"""检测报告生成模块"""

import logging
from typing import Dict, List
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
logger = logging.getLogger(__name__)

class ReportGenerator:
    """检测报告生成器"""
    
    def __init__(self):
        """初始化报告生成器"""
        pass
    
    def generate_comprehensive_report(self, outline_report: Dict, style_report: Dict, 
                                   comparison_report: Dict, sequence_report: Dict) -> str:
        """生成综合检测报告

        Args:
            outline_report: 大纲级别检测报告
            style_report: 样式检测报告
            comparison_report: 大纲与样式对比报告
            sequence_report: 编号序列检查报告

        Returns:
            str: 综合检测报告内容
        """
        logger.info("开始生成综合检测报告")
        
        report_lines = []
        report_lines.append("=" * 60)
        report_lines.append("Word文档格式化综合检测报告")
        report_lines.append(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        report_lines.append("=" * 60)
        report_lines.append("")
        
        # 添加大纲级别检测报告
        report_lines.extend(self._format_outline_report(outline_report))
        report_lines.append("")
        
        # 添加样式检测报告
        report_lines.extend(self._format_style_report(style_report))
        report_lines.append("")
        
        # 添加大纲与样式对比报告
        report_lines.extend(self._format_comparison_report(comparison_report))
        report_lines.append("")
        
        # 添加编号序列检查报告
        report_lines.extend(self._format_sequence_report(sequence_report))
        report_lines.append("")
        
        report_lines.append("=" * 60)
        report_lines.append("报告结束")
        report_lines.append("=" * 60)
        
        report_content = "\n".join(report_lines)
        logger.info("综合检测报告生成完成")
        
        return report_content
    
    def _format_outline_report(self, report: Dict) -> List[str]:
        """格式化大纲级别检测报告

        Args:
            report: 大纲级别检测报告

        Returns:
            List[str]: 格式化后的报告行
        """
        lines = ["【大纲级别检测报告】", "-" * 30]
        lines.append(f"总段落数: {report['total_paragraphs']}")
        lines.append(f"已设置大纲级别的段落数: {len(report['paragraphs_with_outline'])}")
        lines.append(f"未设置大纲级别的段落数: {len(report['paragraphs_without_outline'])}")
        lines.append("")
        
        if report['outline_level_counts']:
            lines.append("各大纲级别段落数量分布:")
            for level, count in sorted(report['outline_level_counts'].items()):
                lines.append(f"  大纲级别 {level}: {count} 段落")
            lines.append("")
        
        if report['paragraphs_without_outline']:
            lines.append("未设置大纲级别的段落示例 (前5个):")
            for i, para_info in enumerate(report['paragraphs_without_outline'][:5]):
                text_preview = para_info['text'][:50] + "..." if len(para_info['text']) > 50 else para_info['text']
                lines.append(f"  段落 {para_info['index']}: {text_preview}")
            if len(report['paragraphs_without_outline']) > 5:
                lines.append(f"  ... 还有 {len(report['paragraphs_without_outline']) - 5} 个段落")
            lines.append("")
        
        return lines
    
    def _format_style_report(self, report: Dict) -> List[str]:
        """格式化样式检测报告

        Args:
            report: 样式检测报告

        Returns:
            List[str]: 格式化后的报告行
        """
        lines = ["【样式检测报告】", "-" * 30]
        lines.append(f"总段落数: {report['total_paragraphs']}")
        lines.append(f"使用的样式种类数: {len(report['style_usage'])}")
        lines.append("")
        
        lines.append("样式使用分布:")
        for style_name, count in sorted(report['style_usage'].items(), key=lambda x: x[1], reverse=True):
            lines.append(f"  {style_name}: {count} 次使用")
        lines.append("")
        
        if report['heading_styles']:
            lines.append("标题样式信息:")
            for style_name, level in report['heading_styles'].items():
                lines.append(f"  {style_name}: 对应标题级别 {level}")
            lines.append("")
        
        return lines
    
    def _format_comparison_report(self, report: Dict) -> List[str]:
        """格式化大纲与样式对比报告

        Args:
            report: 大纲与样式对比报告

        Returns:
            List[str]: 格式化后的报告行
        """
        lines = ["【大纲与样式级别对比报告】", "-" * 30]
        lines.append(f"总段落数: {report['total_paragraphs']}")
        lines.append(f"大纲与样式级别一致的段落数: {len(report['consistent'])}")
        lines.append(f"大纲与样式级别不一致的段落数: {len(report['inconsistent'])}")
        lines.append("")
        
        if report['inconsistent']:
            lines.append("不一致的段落实例:")
            for i, issue in enumerate(report['inconsistent'][:10]):  # 只显示前10个
                text_preview = issue['text'][:50] + "..." if len(issue['text']) > 50 else issue['text']
                lines.append(f"  段落 {issue['index']}: "
                           f"大纲级别({issue['outline_level']}) vs 样式级别({issue['style_level']}) - {text_preview}")
            if len(report['inconsistent']) > 10:
                lines.append(f"  ... 还有 {len(report['inconsistent']) - 10} 个不一致项")
            lines.append("")
        
        if report['fix_suggestions']:
            lines.append("自动修正建议数量: {}".format(len(report['fix_suggestions'])))
            lines.append("")
        
        return lines
    
    def _format_sequence_report(self, report: Dict) -> List[str]:
        """格式化编号序列检查报告

        Args:
            report: 编号序列检查报告

        Returns:
            List[str]: 格式化后的报告行
        """
        lines = ["【编号序列检查报告】", "-" * 30]
        lines.append(f"带编号的标题总数: {report['total_headings']}")
        lines.append(f"发现的问题数量: {len(report['sequence_issues'])}")
        lines.append("")
        
        if report['duplicate_numbers']:
            lines.append("重复编号问题:")
            for issue in report['duplicate_numbers'][:5]:  # 只显示前5个
                lines.append(f"  编号 '{issue['number']}' 重复出现于段落 {issue['position1']} 和 {issue['position2']}")
            if len(report['duplicate_numbers']) > 5:
                lines.append(f"  ... 还有 {len(report['duplicate_numbers']) - 5} 个重复问题")
            lines.append("")
        
        if report['out_of_order_numbers']:
            lines.append("编号顺序错误问题:")
            for issue in report['out_of_order_numbers'][:5]:  # 只显示前5个
                lines.append(f"  段落 {issue['position']}: 期望编号 {issue['expected']}，实际编号 {issue['actual']}")
            if len(report['out_of_order_numbers']) > 5:
                lines.append(f"  ... 还有 {len(report['out_of_order_numbers']) - 5} 个顺序错误")
            lines.append("")
        
        if not report['sequence_issues']:
            lines.append("未发现编号序列问题")
            lines.append("")
        
        return lines
    
    def save_report_to_file(self, report_content: str, output_path: str):
        """将报告保存到文件

        Args:
            report_content: 报告内容
            output_path: 输出文件路径
        """
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(report_content)
            logger.info(f"检测报告已保存到: {output_path}")
        except Exception as e:
            error_msg = f"保存检测报告失败：{str(e)}"
            logger.error(error_msg)
            raise Exception(error_msg)