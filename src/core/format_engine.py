from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.section import WD_ORIENTATION, WD_SECTION_START
from typing import Dict, Any, Optional, List
import json
import os
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
logger = logging.getLogger(__name__)

class FormatEngine:
    """格式化规则引擎"""
    
    def __init__(self, document: Document):
        """初始化引擎
        
        Args:
            document: docx文档对象
        """
        self.document = document
    
    def format_text(self, font_name: str = "微软雅黑", font_size: int = 12, 
                   font_color: Optional[RGBColor] = None):
        """统一文本格式
        
        Args:
            font_name: 字体名称
            font_size: 字体大小
            font_color: 字体颜色
        """
        try:
            # 处理字符串形式的颜色值
            if isinstance(font_color, str):
                color_map = {
                    "自动": None,
                    "黑色": RGBColor(0, 0, 0),
                    "红色": RGBColor(255, 0, 0),
                    "蓝色": RGBColor(0, 0, 255),
                    "绿色": RGBColor(0, 128, 0)
                }
                font_color = color_map.get(font_color, None)
            
            logger.info(f"开始统一文本格式：字体={font_name}, 字号={font_size}")
            
            for paragraph in self.document.paragraphs:
                for run in paragraph.runs:
                    run.font.name = font_name
                    run.font.size = Pt(font_size)
                    if font_color:
                        run.font.color.rgb = font_color
            
            # 同时处理表格中的文本
            for table in self.document.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.font.name = font_name
                                run.font.size = Pt(font_size)
                                if font_color:
                                    run.font.color.rgb = font_color
            
            logger.info("文本格式统一完成")
        except Exception as e:
            error_msg = f"格式化文本失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def format_paragraphs(self, alignment: int = WD_PARAGRAPH_ALIGNMENT.LEFT,
                         line_spacing: float = 1.5,
                         first_line_indent: Optional[float] = None,
                         space_before: Optional[float] = None,
                         space_after: Optional[float] = None):
        """统一段落格式
        
        Args:
            alignment: 对齐方式
            line_spacing: 行间距
            first_line_indent: 首行缩进
            space_before: 段前间距
            space_after: 段后间距
        """
        try:
            # 处理字符串形式的行距值
            if isinstance(line_spacing, str):
                spacing_map = {
                    "单倍行距": 1.0,
                    "1.5倍行距": 1.5,
                    "2倍行距": 2.0
                }
                line_spacing = spacing_map.get(line_spacing, 1.5)
            
            logger.info("开始统一段落格式")
            
            for paragraph in self.document.paragraphs:
                paragraph.alignment = alignment
                paragraph.paragraph_format.line_spacing = line_spacing
                if first_line_indent:
                    paragraph.paragraph_format.first_line_indent = Pt(first_line_indent)
                if space_before:
                    paragraph.paragraph_format.space_before = Pt(space_before)
                if space_after:
                    paragraph.paragraph_format.space_after = Pt(space_after)
            
            # 同时处理表格中的段落
            for table in self.document.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            paragraph.alignment = alignment
                            paragraph.paragraph_format.line_spacing = line_spacing
                            if first_line_indent:
                                paragraph.paragraph_format.first_line_indent = Pt(first_line_indent)
                            if space_before:
                                paragraph.paragraph_format.space_before = Pt(space_before)
                            if space_after:
                                paragraph.paragraph_format.space_after = Pt(space_after)
            
            logger.info("段落格式统一完成")
        except Exception as e:
            error_msg = f"格式化段落失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def format_headings(self, font_name: str = "微软雅黑",
                       heading1_size: int = 16,
                       heading2_size: int = 14,
                       heading3_size: int = 12,
                       heading1_font: Optional[str] = None,
                       heading2_font: Optional[str] = None,
                       heading3_font: Optional[str] = None):
        """统一标题格式
        
        Args:
            font_name: 默认字体名称
            heading1_size: 一级标题大小
            heading2_size: 二级标题大小
            heading3_size: 三级标题大小
            heading1_font: 一级标题字体
            heading2_font: 二级标题字体
            heading3_font: 三级标题字体
        """
        try:
            logger.info("开始统一标题格式")
            
            heading_configs = {
                "Heading 1": {"size": heading1_size, "font": heading1_font or font_name},
                "Heading 2": {"size": heading2_size, "font": heading2_font or font_name},
                "Heading 3": {"size": heading3_size, "font": heading3_font or font_name}
            }
            
            for paragraph in self.document.paragraphs:
                style_name = paragraph.style.name
                if style_name in heading_configs:
                    config = heading_configs[style_name]
                    for run in paragraph.runs:
                        run.font.name = config["font"]
                        run.font.size = Pt(config["size"])
            
            logger.info("标题格式统一完成")
        except Exception as e:
            error_msg = f"格式化标题失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def format_pages(self, margin_top: float = 1.0,
                    margin_bottom: float = 1.0,
                    margin_left: float = 1.25,
                    margin_right: float = 1.25,
                    footer_distance: float = 0.5,
                    paper_size: Optional[Any] = None):
        """统一页面设置
        
        Args:
            margin_top: 上页边距（英寸）
            margin_bottom: 下页边距（英寸）
            margin_left: 左页边距（英寸）
            margin_right: 右页边距（英寸）
            footer_distance: 页脚距（英寸）
            paper_size: 纸张大小
        """
        try:
            logger.info("开始统一页面设置")
            
            # 处理字符串形式的纸张大小
            if isinstance(paper_size, str):
                # 定义常见纸张大小（英寸）
                paper_sizes = {
                    "A4": (8.27, 11.69),
                    "A3": (11.69, 16.54),
                    "B4": (9.84, 13.90),
                    "B5": (6.93, 9.84),
                    "信纸": (8.5, 11)
                }
                if paper_size in paper_sizes:
                    width, height = paper_sizes[paper_size]
                    paper_size = (Inches(width), Inches(height))
                else:
                    # 未知纸张大小，使用A4
                    paper_size = (Inches(8.27), Inches(11.69))
            
            for section in self.document.sections:
                section.top_margin = Inches(margin_top)
                section.bottom_margin = Inches(margin_bottom)
                section.left_margin = Inches(margin_left)
                section.right_margin = Inches(margin_right)
                section.footer_distance = Inches(footer_distance)
                if paper_size:
                    section.page_width = paper_size[0]
                    section.page_height = paper_size[1]
            
            logger.info("页面设置统一完成")
        except Exception as e:
            error_msg = f"设置页面失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def format_tables(self, font_name: str = "微软雅黑",
                     font_size: int = 10,
                     alignment: int = WD_PARAGRAPH_ALIGNMENT.CENTER):
        """统一表格格式
        
        Args:
            font_name: 字体名称
            font_size: 字体大小
            alignment: 对齐方式
        """
        try:
            logger.info("开始统一表格格式")
            
            for table in self.document.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            paragraph.alignment = alignment
                            for run in paragraph.runs:
                                run.font.name = font_name
                                run.font.size = Pt(font_size)
            
            logger.info("表格格式统一完成")
        except Exception as e:
            error_msg = f"格式化表格失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def apply_format_profile(self, profile: Dict[str, Any]):
        """应用格式化配置文件
        
        Args:
            profile: 格式化配置字典
        """
        try:
            logger.info("开始应用格式化配置")
            
            # 应用文本格式
            if "text" in profile:
                text_config = profile["text"]
                self.format_text(**text_config)
            
            # 应用段落格式
            if "paragraph" in profile:
                para_config = profile["paragraph"]
                self.format_paragraphs(**para_config)
            
            # 应用标题格式
            if "heading" in profile:
                heading_config = profile["heading"]
                self.format_headings(**heading_config)
            
            # 应用页面设置
            if "page" in profile:
                page_config = profile["page"]
                self.format_pages(**page_config)
            
            # 应用表格格式
            if "table" in profile:
                table_config = profile["table"]
                self.format_tables(**table_config)
            
            # 应用其他选项
            if "other" in profile:
                other_config = profile["other"]
                # 自动设置大纲级别
                if other_config.get("auto_outline_level", False):
                    from src.core.numbering_engine import NumberingEngine
                    numbering_engine = NumberingEngine(self.document)
                    numbering_engine.extract_headings()
                    numbering_engine.set_outline_levels()
            
            logger.info("格式化配置应用完成")
        except Exception as e:
            error_msg = f"应用格式化配置失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)

class FormatProfile:
    """格式化配置文件"""
    
    @staticmethod
    def get_default_profile() -> Dict[str, Any]:
        """获取默认配置
        
        Returns:
            Dict: 默认配置字典
        """
        return {
            "text": {
                "font_name": "仿宋_GB2312",
                "font_size": 16
            },
            "paragraph": {
                "alignment": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "line_spacing": 1.0,
                "first_line_indent": 0,
                "space_before": 0,
                "space_after": 0
            },
            "heading": {
                "heading1_font": "黑体",
                "heading1_size": 16,
                "heading2_font": "楷体_GB2312",
                "heading2_size": 16,
                "heading3_font": "仿宋_GB2312",
                "heading3_size": 16
            },
            "page": {
                "margin_top": 3.7 / 2.54,  # 转换为英寸
                "margin_bottom": 3.5 / 2.54,
                "margin_left": 2.8 / 2.54,
                "margin_right": 2.6 / 2.54,
                "footer_distance": 2.5 / 2.54
            },
            "table": {
                "font_name": "黑体",
                "font_size": 14,
                "alignment": WD_PARAGRAPH_ALIGNMENT.CENTER
            },
            "other": {
                "enable_attachment_formatting": False,
                "auto_outline_level": True
            }
        }
    
    @staticmethod
    def get_academic_profile() -> Dict[str, Any]:
        """获取学术文档配置
        
        Returns:
            Dict: 学术文档配置字典
        """
        return {
            "text": {
                "font_name": "Times New Roman",
                "font_size": 12
            },
            "paragraph": {
                "alignment": WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
                "line_spacing": 2.0,
                "first_line_indent": 36
            },
            "heading": {
                "font_name": "Times New Roman",
                "heading1_size": 18,
                "heading2_size": 16,
                "heading3_size": 14
            },
            "page": {
                "margin_top": 1.0,
                "margin_bottom": 1.0,
                "margin_left": 1.5,
                "margin_right": 1.5
            },
            "table": {
                "font_name": "Times New Roman",
                "font_size": 10,
                "alignment": WD_PARAGRAPH_ALIGNMENT.CENTER
            }
        }
    
    @staticmethod
    def load_from_json(json_path: str) -> Dict[str, Any]:
        """从JSON文件加载配置
        
        Args:
            json_path: JSON文件路径
        
        Returns:
            Dict: 配置字典
        """
        if not os.path.exists(json_path):
            raise FileNotFoundError(f"配置文件不存在: {json_path}")
        
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
            
            # 转换对齐方式等枚举值
            if "paragraph" in config and "alignment" in config["paragraph"]:
                align_map = {
                    "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
                    "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
                    "right": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                    "justify": WD_PARAGRAPH_ALIGNMENT.JUSTIFY
                }
                config["paragraph"]["alignment"] = align_map.get(
                    config["paragraph"]["alignment"], WD_PARAGRAPH_ALIGNMENT.LEFT
                )
            
            if "table" in config and "alignment" in config["table"]:
                align_map = {
                    "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
                    "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
                    "right": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                    "justify": WD_PARAGRAPH_ALIGNMENT.JUSTIFY
                }
                config["table"]["alignment"] = align_map.get(
                    config["table"]["alignment"], WD_PARAGRAPH_ALIGNMENT.CENTER
                )
            
            logger.info(f"从 {json_path} 加载配置成功")
            return config
        except Exception as e:
            error_msg = f"加载配置文件失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    @staticmethod
    def save_to_json(profile: Dict[str, Any], json_path: str):
        """保存配置到JSON文件
        
        Args:
            profile: 配置字典
            json_path: JSON文件路径
        """
        try:
            # 转换枚举值为可序列化的值
            export_profile = profile.copy()
            
            if "paragraph" in export_profile and "alignment" in export_profile["paragraph"]:
                align_map = {
                    WD_PARAGRAPH_ALIGNMENT.LEFT: "left",
                    WD_PARAGRAPH_ALIGNMENT.CENTER: "center",
                    WD_PARAGRAPH_ALIGNMENT.RIGHT: "right",
                    WD_PARAGRAPH_ALIGNMENT.JUSTIFY: "justify"
                }
                export_profile["paragraph"]["alignment"] = align_map.get(
                    export_profile["paragraph"]["alignment"], "left"
                )
            
            if "table" in export_profile and "alignment" in export_profile["table"]:
                align_map = {
                    WD_PARAGRAPH_ALIGNMENT.LEFT: "left",
                    WD_PARAGRAPH_ALIGNMENT.CENTER: "center",
                    WD_PARAGRAPH_ALIGNMENT.RIGHT: "right",
                    WD_PARAGRAPH_ALIGNMENT.JUSTIFY: "justify"
                }
                export_profile["table"]["alignment"] = align_map.get(
                    export_profile["table"]["alignment"], "center"
                )
            
            # 确保输出目录存在
            output_dir = os.path.dirname(json_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)
            
            with open(json_path, 'w', encoding='utf-8') as f:
                json.dump(export_profile, f, ensure_ascii=False, indent=2)
            
            logger.info(f"配置保存到 {json_path} 成功")
        except Exception as e:
            error_msg = f"保存配置文件失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)