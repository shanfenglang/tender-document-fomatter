from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import re
import logging
from typing import List, Dict, Optional, Tuple

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
logger = logging.getLogger(__name__)

class NumberingEngine:
    """章节编号引擎"""

    def __init__(self, document: Document):
        """初始化编号引擎

        Args:
            document: docx文档对象
        """
        self.document = document
        self.headings = []
        self.numbering_rules = {
            'start_level': 1,
            'number_format': 'decimal',
            'separator': '.'
        }
        # 预编译正则表达式，提高性能
        self._compile_regex_patterns()

    def _compile_regex_patterns(self):
        """预编译正则表达式模式"""
        # 章节标题模式
        self.chapter_pattern = re.compile(r'^\s*(\d+(?:\.\d+)*)\s+[\u4e00-\u9fa5]')

        # 编号格式正则表达式
        numbering_patterns = [
            # 数字编号：1. 2. 1.1 1.1.1 1) 2) (1) (2) 1、 2、
            r'^(\d+[\.\)、]{0,2})+(\s|\t|\xa0)*',
            r'^\s*(\d+[\.\)、]{0,2})+(\s|\t|\xa0)*',
            r'^\d+\s*:?\s*',  # 处理如 "39: 服务内容" 格式
            r'^\s*\d+\s*:?\s*',
            r'^\d+\s*、\s*',  # 处理如 "1、项目实施方案" 格式
            r'^\s*\d+\s*、\s*',

            # 罗马数字编号：I. II. III. i. ii. iii. (I) (II) (III) (i) (ii) (iii)
            r'^([IVXLCDMivxlcdm]+[\.\)])(\s|\t|\xa0)*',
            r'^\s*([IVXLCDMivxlcdm]+[\.\)])(\s|\t|\xa0)*',
            r'^\(([IVXLCDMivxlcdm]+)\)(\s|\t|\xa0)*',
            r'^\s*\(([IVXLCDMivxlcdm]+)\)(\s|\t|\xa0)*',

            # 中文大写编号：一、 二、 三、 （一） （二） （三）
            r'^([一二三四五六七八九十]+[、\.])(\s|\t|\xa0)*',
            r'^\s*([一二三四五六七八九十]+[、\.])(\s|\t|\xa0)*',
            r'^（([一二三四五六七八九十]+)）(\s|\t|\xa0)*',
            r'^\s*（([一二三四五六七八九十]+)）(\s|\t|\xa0)*',

            # 带括号的数字编号：（1） （2） （3）
            r'^（(\d+)）(\s|\t|\xa0)*',
            r'^\s*（(\d+)）(\s|\t|\xa0)*',

            # 英文字母编号：A. B. C. a. b. c. (A) (B) (C) (a) (b) (c)
            r'^([A-Za-z][\.\)])(\s|\t|\xa0)*',
            r'^\s*([A-Za-z][\.\)])(\s|\t|\xa0)*',
            r'^\(([A-Za-z])\)(\s|\t|\xa0)*',
            r'^\s*\(([A-Za-z])\)(\s|\t|\xa0)*',

            # 特殊格式：*号条款、带星号的编号
            r'^\*+\s*',
            r'^\s*\*+\s*'
        ]

        # 编译所有编号模式
        self.numbering_patterns = [re.compile(pattern, re.IGNORECASE) for pattern in numbering_patterns]

        # 纯文本编号模式
        self.pure_numbering_pattern = re.compile(r'^(\d+(?:\.\d+)*)\s*')

    def detect_outline_levels(self) -> Dict:
        """检测文档中所有段落的大纲级别，生成详细检测报告

        Returns:
            Dict: 检测报告，包含大纲级别统计、未设置级别段落等信息
        """
        logger.info("开始检测大纲级别")
        
        outline_report = {
            'total_paragraphs': len(self.document.paragraphs),
            'paragraphs_with_outline': [],
            'paragraphs_without_outline': [],
            'outline_level_counts': {},
            'detailed_info': []
        }
        
        for i, para in enumerate(self.document.paragraphs):
            outline_level = self.get_outline_level(para)
            
            para_info = {
                'index': i,
                'text': para.text[:50] + '...' if len(para.text) > 50 else para.text,
                'outline_level': outline_level,
                'style_name': para.style.name
            }
            
            if outline_level is not None:
                outline_report['paragraphs_with_outline'].append(para_info)
                
                # 统计各大纲级别的数量
                if outline_level in outline_report['outline_level_counts']:
                    outline_report['outline_level_counts'][outline_level] += 1
                else:
                    outline_report['outline_level_counts'][outline_level] = 1
            else:
                outline_report['paragraphs_without_outline'].append(para_info)
            
            outline_report['detailed_info'].append(para_info)
        
        logger.info(f"大纲级别检测完成，总计: {outline_report['total_paragraphs']} 段落，"
                   f"已设置大纲级别: {len(outline_report['paragraphs_with_outline'])} 段落，"
                   f"未设置大纲级别: {len(outline_report['paragraphs_without_outline'])} 段落")
        
        return outline_report

    def detect_styles(self) -> Dict:
        """识别文档中所有段落的样式名称及相关属性，建立段落与样式的对应关系表

        Returns:
            Dict: 样式检测报告
        """
        logger.info("开始检测样式")
        
        style_report = {
            'total_paragraphs': len(self.document.paragraphs),
            'style_usage': {},
            'paragraph_style_details': [],
            'heading_styles': {}
        }
        
        for i, para in enumerate(self.document.paragraphs):
            style_name = para.style.name
            
            # 记录样式使用次数
            if style_name in style_report['style_usage']:
                style_report['style_usage'][style_name] += 1
            else:
                style_report['style_usage'][style_name] = 1
            
            # 记录段落样式详情
            para_detail = {
                'index': i,
                'text': para.text[:50] + '...' if len(para.text) > 50 else para.text,
                'style_name': style_name,
                'outline_level': self.get_outline_level(para),
                'is_heading': self.is_heading(para)
            }
            style_report['paragraph_style_details'].append(para_detail)
            
            # 检查是否为标题样式
            if self.get_heading_style_level(para) is not None:
                style_report['heading_styles'][style_name] = self.get_heading_style_level(para)
        
        logger.info(f"样式检测完成，总计: {style_report['total_paragraphs']} 段落，"
                   f"使用了 {len(style_report['style_usage'])} 种样式")
        
        return style_report

    def compare_outline_and_style_levels(self) -> Dict:
        """对比每个段落的大纲级别与应用样式的预设级别是否一致

        Returns:
            Dict: 对比报告，包含不一致项的修正建议
        """
        logger.info("开始对比大纲级别与样式级别")
        
        comparison_report = {
            'total_paragraphs': len(self.document.paragraphs),
            'consistent': [],
            'inconsistent': [],
            'fix_suggestions': []
        }
        
        for i, para in enumerate(self.document.paragraphs):
            outline_level = self.get_outline_level(para)
            style_level = self.get_heading_style_level(para)
            
            para_comparison = {
                'index': i,
                'text': para.text[:50] + '...' if len(para.text) > 50 else para.text,
                'outline_level': outline_level,
                'style_level': style_level,
                'is_consistent': outline_level == style_level if outline_level is not None and style_level is not None else None
            }
            
            if outline_level is not None and style_level is not None:
                if outline_level == style_level:
                    comparison_report['consistent'].append(para_comparison)
                else:
                    comparison_report['inconsistent'].append(para_comparison)
                    
                    # 生成修复建议
                    suggestion = {
                        'paragraph_index': i,
                        'current_outline_level': outline_level,
                        'current_style_level': style_level,
                        'recommended_action': f"将样式调整为与大纲级别({outline_level})匹配的样式",
                        'recommended_style': f"Heading {outline_level}"
                    }
                    comparison_report['fix_suggestions'].append(suggestion)
            elif outline_level is not None and style_level is None:
                # 有大纲级别但无样式级别，建议设置样式
                comparison_report['inconsistent'].append(para_comparison)
                
                suggestion = {
                    'paragraph_index': i,
                    'current_outline_level': outline_level,
                    'current_style_level': style_level,
                    'recommended_action': f"为段落设置与大纲级别({outline_level})匹配的样式",
                    'recommended_style': f"Heading {outline_level}"
                }
                comparison_report['fix_suggestions'].append(suggestion)
            elif outline_level is None and style_level is not None:
                # 有样式级别但无大纲级别，建议设置大纲级别
                comparison_report['inconsistent'].append(para_comparison)
                
                suggestion = {
                    'paragraph_index': i,
                    'current_outline_level': outline_level,
                    'current_style_level': style_level,
                    'recommended_action': f"为段落设置与样式级别({style_level})匹配的大纲级别",
                    'recommended_outline_level': style_level
                }
                comparison_report['fix_suggestions'].append(suggestion)
            else:
                # 都没有，则不是标题
                pass
        
        logger.info(f"大纲与样式级别对比完成，总计: {comparison_report['total_paragraphs']} 段落，"
                   f"一致: {len(comparison_report['consistent'])} 段落，"
                   f"不一致: {len(comparison_report['inconsistent'])} 段落")
        
        return comparison_report

    def auto_adjust_style_to_outline_level(self, comparison_report: Dict = None) -> int:
        """根据对比报告自动将段落样式强制调整为与大纲级别相匹配的样式

        Args:
            comparison_report: 对比报告，如果未提供则自动执行对比

        Returns:
            int: 修正的段落数量
        """
        if comparison_report is None:
            comparison_report = self.compare_outline_and_style_levels()
        
        logger.info("开始自动调整样式以匹配大纲级别")
        
        adjusted_count = 0
        
        for suggestion in comparison_report['fix_suggestions']:
            para_idx = suggestion['paragraph_index']
            para = self.document.paragraphs[para_idx]
            
            if 'recommended_style' in suggestion:
                # 应用推荐的样式
                recommended_style = suggestion['recommended_style']
                
                # 尝试应用样式
                try:
                    if recommended_style in self.document.styles:
                        para.style = recommended_style
                        adjusted_count += 1
                        logger.debug(f"段落[{para_idx}]样式已调整为: {recommended_style}")
                    else:
                        logger.warning(f"推荐的样式不存在: {recommended_style}")
                except Exception as e:
                    logger.error(f"调整段落[{para_idx}]样式时出错: {str(e)}")
            
            elif 'recommended_outline_level' in suggestion:
                # 设置推荐的大纲级别
                recommended_level = suggestion['recommended_outline_level']
                
                try:
                    self.set_outline_level(para, recommended_level)
                    adjusted_count += 1
                    logger.debug(f"段落[{para_idx}]大纲级别已设置为: {recommended_level}")
                except Exception as e:
                    logger.error(f"设置段落[{para_idx}]大纲级别时出错: {str(e)}")
        
        logger.info(f"样式调整完成，共修正了 {adjusted_count} 个段落")
        return adjusted_count

    def check_numbering_sequence(self) -> Dict:
        """检查文档中所有多级编号的连续性和递增顺序

        Returns:
            Dict: 编号序列检查报告
        """
        logger.info("开始检查多级编号连续性")
        
        sequence_report = {
            'total_headings': 0,
            'numbered_headings': [],
            'sequence_issues': [],
            'missing_numbers': [],
            'duplicate_numbers': [],
            'out_of_order_numbers': []
        }
        
        # 提取所有标题及其编号
        headings_with_numbers = []
        for i, para in enumerate(self.document.paragraphs):
            if self.is_heading(para):
                text = para.text.strip()
                # 检查是否包含编号
                numbering_match = self.pure_numbering_pattern.match(text)
                if numbering_match:
                    number_str = numbering_match.group(1)
                    level = self.get_outline_level(para) or self.get_heading_style_level(para)
                    headings_with_numbers.append({
                        'index': i,
                        'text': text,
                        'number': number_str,
                        'level': level or 0,
                        'raw_text': para.text
                    })
        
        sequence_report['total_headings'] = len(headings_with_numbers)
        sequence_report['numbered_headings'] = headings_with_numbers
        
        # 按照编号层级和数值排序
        def parse_number_for_sorting(num_str):
            """将编号字符串转换为可比较的元组"""
            try:
                # 将编号字符串如"1.2.3"分割成数字列表
                nums = [int(x) for x in num_str.split('.')]
                return nums
            except:
                # 如果转换失败，返回原字符串
                return num_str
        
        # 对标题按编号进行排序
        sorted_headings = sorted(headings_with_numbers, 
                                 key=lambda x: parse_number_for_sorting(x['number']))
        
        # 检查编号序列
        previous_numbers = {}  # 存储各级别的上一个编号
        expected_next = {}  # 存储各级别的期望下一个编号
        
        for heading in sorted_headings:
            number_parts = [int(x) for x in heading['number'].split('.')]
            
            # 检查是否有重复编号
            number_key = heading['number']
            if number_key in previous_numbers:
                duplicate_issue = {
                    'type': 'duplicate',
                    'number': number_key,
                    'position1': previous_numbers[number_key]['index'],
                    'position2': heading['index'],
                    'text1': previous_numbers[number_key]['text'],
                    'text2': heading['text']
                }
                sequence_report['duplicate_numbers'].append(duplicate_issue)
            else:
                previous_numbers[number_key] = heading
            
            # 检查是否按正确顺序排列
            level = len(number_parts)  # 编号的层级，如1.2.3是第3层
            current_num = number_parts[-1]  # 当前层级的数字
            
            # 检查当前层级的前一个编号是否存在
            if level in expected_next:
                expected = expected_next[level]
                if current_num != expected:
                    out_of_order_issue = {
                        'type': 'out_of_order',
                        'expected': expected,
                        'actual': current_num,
                        'number': heading['number'],
                        'position': heading['index'],
                        'text': heading['text']
                    }
                    sequence_report['out_of_order_numbers'].append(out_of_order_issue)
            
            # 更新期望的下一个编号
            expected_next[level] = current_num + 1
            
            # 重置下级编号的期望值
            for deeper_level in list(expected_next.keys()):
                if deeper_level > level:
                    del expected_next[deeper_level]
        
        # 综合所有问题
        sequence_report['sequence_issues'] = (
            sequence_report['missing_numbers'] + 
            sequence_report['duplicate_numbers'] + 
            sequence_report['out_of_order_numbers']
        )
        
        logger.info(f"编号序列检查完成，总计: {sequence_report['total_headings']} 个带编号标题，"
                   f"发现问题: {len(sequence_report['sequence_issues'])} 个")
        
        return sequence_report

    def apply_multilevel_numbering(self):
        """为文档中具有大纲级别的段落自动应用符合文档结构的多级编号格式"""
        logger.info("开始应用多级编号")
        
        # 确保文档具有多级列表定义
        def ensure_numbering_definition(document):
            """确保文档具有多级列表定义"""
            from docx.oxml import parse_xml
            from docx.oxml.ns import nsdecls

            # 检查文档是否已有numbering part
            if not document.part.numbering_part:
                # 创建numbering.xml内容，使用更清晰的编号格式
                numbering_xml = f'''
                <w:numbering {nsdecls('w')}>
                  <w:abstractNum w:abstractNumId="9999">
                    <w:multiLevelType w:val="hybridMultilevel"/>

                    <!-- 级别0：1. 2. 3. -->
                    <w:lvl w:ilvl="0">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1."/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="720" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别1：1.1 1.2 1.3 -->
                    <w:lvl w:ilvl="1">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="1440" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别2：1.1.1 1.1.2 1.1.3 -->
                    <w:lvl w:ilvl="2">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="2160" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别3：1.1.1.1 1.1.1.2 1.1.1.3 -->
                    <w:lvl w:ilvl="3">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="2880" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别4：1.1.1.1.1 1.1.1.1.2 1.1.1.1.3 -->
                    <w:lvl w:ilvl="4">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="3600" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别5：1.1.1.1.1.1 1.1.1.1.1.2 1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="5">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="4320" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别6：1.1.1.1.1.1.1.1 1.1.1.1.1.1.2 1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="6">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="5040" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别7：1.1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="7">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="5760" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>

                    <!-- 级别8：1.1.1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="8">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8.%9"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="6480" w:hanging="360"/>
                      </w:pPr>
                      <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
                      </w:rPr>
                    </w:lvl>
                  </w:abstractNum>

                  <w:num w:numId="9999">
                    <w:abstractNumId w:val="9999"/>
                  </w:num>
                </w:numbering>
                '''

                # 添加numbering part
                from docx.parts.numbering import NumberingPart
                numbering_part = NumberingPart.new(docx_part=document.part, blob=numbering_xml.encode('utf-8'))
                document.part.numbering_part = numbering_part
            else:
                # 如果已有编号定义，添加新的编号定义
                numbering_elm = document.part.numbering_part.element

                # 检查是否已有我们所需的编号定义
                existing_abstract_nums = numbering_elm.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNum[@{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNumId="9999"]')

                if not existing_abstract_nums:
                    # 创建新的抽象编号定义
                    abstractNum = OxmlElement('w:abstractNum')
                    abstractNum.set(qn('w:abstractNumId'), '9999')

                    multiLevelType = OxmlElement('w:multiLevelType')
                    multiLevelType.set(qn('w:val'), 'hybridMultilevel')
                    abstractNum.append(multiLevelType)

                    # 添加9个级别，支持Word大纲级别的全部范围
                    for i in range(9):
                        lvl = OxmlElement('w:lvl')
                        lvl.set(qn('w:ilvl'), str(i))

                        # 起始值
                        start = OxmlElement('w:start')
                        start.set(qn('w:val'), '1')
                        lvl.append(start)

                        # 数字格式
                        numFmt = OxmlElement('w:numFmt')
                        numFmt.set(qn('w:val'), 'decimal')
                        lvl.append(numFmt)

                        # 级别文本格式 - 支持最多9级
                        lvlText = OxmlElement('w:lvlText')
                        parts = [f'%{j+1}' for j in range(i+1)]
                        if i == 0:
                            lvlText.set(qn('w:val'), '%1.')  # 1. 2. 3.
                        else:
                            lvlText.set(qn('w:val'), '.'.join(parts))  # 1.1, 1.1.1, 1.1.1.1等
                        lvl.append(lvlText)

                        # 对齐方式
                        lvlJc = OxmlElement('w:lvlJc')
                        lvlJc.set(qn('w:val'), 'left')
                        lvl.append(lvlJc)

                        # 段落属性
                        pPr = OxmlElement('w:pPr')
                        ind = OxmlElement('w:ind')
                        left_indent = 720 * (i + 1)
                        hanging = 360
                        ind.set(qn('w:left'), str(left_indent))
                        ind.set(qn('w:hanging'), str(hanging))
                        pPr.append(ind)
                        lvl.append(pPr)

                        # 字体设置，使编号与标题字体保持一致
                        rPr = OxmlElement('w:rPr')
                        
                        # 根据不同级别设置相应的字体和大小
                        if i == 0:  # 一级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '黑体')
                            rFonts.set(qn('w:eastAsia'), '黑体')
                            rFonts.set(qn('w:hAnsi'), '黑体')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        elif i == 1:  # 二级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '楷体_GB2312')
                            rFonts.set(qn('w:eastAsia'), '楷体_GB2312')
                            rFonts.set(qn('w:hAnsi'), '楷体_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        else:  # 三级及以上标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '仿宋_GB2312')
                            rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
                            rFonts.set(qn('w:hAnsi'), '仿宋_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                            
                        lvl.append(rPr)

                        abstractNum.append(lvl)

                    # 添加到编号定义
                    numbering_elm.append(abstractNum)

                    # 创建编号实例
                    num = OxmlElement('w:num')
                    num.set(qn('w:numId'), '9999')

                    abstractNumId = OxmlElement('w:abstractNumId')
                    abstractNumId.set(qn('w:val'), '9999')
                    num.append(abstractNumId)

                    numbering_elm.append(num)

            return document.part.numbering_part

        # 确保文档具有多级列表定义
        ensure_numbering_definition(self.document)

        # 为有大纲级别的段落应用编号
        level_counters = {}  # 记录各级别的计数器
        for i in range(9):
            level_counters[i] = 0

        for para in self.document.paragraphs:
            outline_level = self.get_outline_level(para)
            if outline_level is not None and 1 <= outline_level <= 9:
                # 根据大纲级别应用编号
                level_idx = outline_level - 1  # 转换为从0开始的索引
                
                # 更新计数器
                level_counters[level_idx] += 1
                
                # 重置更深层级的计数器
                for j in range(level_idx + 1, 9):
                    level_counters[j] = 0
                
                # 应用编号
                para_xml = para._element
                pPr = para_xml.get_or_add_pPr()
                
                # 创建编号属性
                numPr = OxmlElement('w:numPr')
                ilvl = OxmlElement('w:ilvl')
                ilvl.set(qn('w:val'), str(level_idx))
                numPr.append(ilvl)
                
                numId = OxmlElement('w:numId')
                numId.set(qn('w:val'), '9999')
                numPr.append(numId)
                
                # 添加到段落属性
                pPr.append(numPr)
        
        logger.info("多级编号应用完成")
    
    def is_heading(self, para):
        """判断段落是否为标题
        
        Args:
            para: 段落对象
            
        Returns:
            bool: 是否为标题
        """
        # 检查是否有大纲级别
        if self.get_outline_level(para) is not None:
            return True
        
        # 检查是否使用标题样式
        if self.get_heading_style_level(para) is not None:
            return True
        
        return False

    def get_outline_level(self, para):
        """获取段落的大纲级别

        Args:
            para: 段落对象

        Returns:
            int or None: 大纲级别，如果不存在则返回None
        """
        p_xml = para._element
        p_pr = p_xml.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")

        if p_pr is not None:
            outline_lvl = p_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl")
            if outline_lvl is not None:
                try:
                    return int(outline_lvl.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val")) + 1
                except:
                    return None
        return None

    def set_outline_level(self, para, level):
        """设置段落的大纲级别

        Args:
            para: 段落对象
            level: 大纲级别 (1-9)
        """
        if not (1 <= level <= 9):
            raise ValueError("大纲级别必须在1-9之间")
        
        p_xml = para._element
        p_pr = p_xml.find(qn('w:pPr'))
        
        if p_pr is None:
            # 如果没有pPr元素，创建一个
            p_pr = OxmlElement('w:pPr')
            p_xml.insert(0, p_pr)
        
        # 查找现有的outlineLvl元素
        outline_lvl = p_pr.find(qn('w:outlineLvl'))
        
        if outline_lvl is None:
            # 如果不存在，创建一个新的
            outline_lvl = OxmlElement('w:outlineLvl')
            p_pr.append(outline_lvl)
        
        # 设置大纲级别（XML中从0开始）
        outline_lvl.set(qn('w:val'), str(level - 1))

    def get_heading_style_level(self, para):
        """获取段落的样式级别

        Args:
            para: 段落对象

        Returns:
            int or None: 样式级别，如果不存在则返回None
        """
        style_name = para.style.name
        # 标题样式映射
        style_level_mapping = {
            'Heading 1': 1,
            '一级标题': 1,
            '二级': 2,
            'Heading 2': 2,
            '三级': 3,
            'Heading 3': 3,
            'Heading 4': 4,
            'Heading 5': 5,
            'Heading 6': 6,
            'Heading 7': 7,
            'Heading 8': 8,
            'Heading 9': 9,
            '三级标题': 3,
        }
        return style_level_mapping.get(style_name)

    def set_heading_style_level(self, para, level):
        """设置段落的样式级别

        Args:
            para: 段落对象
            level: 样式级别 (1-9)
        """
        if not (1 <= level <= 9):
            raise ValueError("样式级别必须在1-9之间")
        
        # 根据级别选择样式名称
        style_mapping = {
            1: ['Heading 1', '一级标题'],
            2: ['Heading 2', '二级'],
            3: ['Heading 3', '三级', '三级标题'],
            4: ['Heading 4'],
            5: ['Heading 5'],
            6: ['Heading 6'],
            7: ['Heading 7'],
            8: ['Heading 8'],
            9: ['Heading 9']
        }
        
        # 尝试使用不同的样式名称，直到找到存在的样式
        if level in style_mapping:
            for style_name in style_mapping[level]:
                try:
                    if style_name in self.document.styles:
                        para.style = style_name
                        return
                except:
                    continue
        
        # 如果找不到合适的样式，保持原有样式不变
        logger.warning(f"无法找到级别 {level} 的标题样式，保持原样式")

    def extract_headings(self, custom_level_rules=None) -> List[Dict]:
        """提取文档中的章节标题

        提取规则：
        1. 优先提取已经有大纲级别的段落
        2. 其次提取使用标题样式的段落
        3. 绝不修改大纲级别
        4. 支持自定义标题级别规则

        Args:
            custom_level_rules: 自定义标题级别规则，格式为{'关键字': 级别}

        Returns:
            List[Dict]: 章节标题列表
        """
        try:
            logger.info("开始提取章节标题")
            self.headings = []

            # 标题样式映射
            style_level_mapping = {
                'Heading 1': 1,
                '一级标题': 1,
                '二级': 2,
                'Heading 2': 2,
                '三级': 3,
                'Heading 3': 3,
                'Heading 4': 4,
                'Heading 5': 5,
                'Heading 6': 6,
                'Heading 7': 7,
                'Heading 8': 8,
                'Heading 9': 9,
                '三级标题': 3,
            }

            # 默认自定义规则：某些关键词总是指定级别
            default_custom_rules = custom_level_rules or {}

            for para in self.document.paragraphs:
                text = para.text.strip()
                if not text:
                    continue

                # 检查是否匹配自定义规则
                custom_level = None
                matched_rule = None
                for keyword, level in default_custom_rules.items():
                    if keyword in text:
                        custom_level = level
                        matched_rule = keyword
                        break

                # 如果有自定义级别，直接使用
                if custom_level is not None:
                    level = custom_level
                    source = f'custom_rule({matched_rule})'
                else:
                    # 方法1：检查大纲级别
                    p_xml = para._element
                    p_pr = p_xml.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")

                    level = None
                    source = None

                    # 检查大纲级别
                    if p_pr is not None:
                        outline_lvl = p_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl")
                        if outline_lvl is not None:
                            try:
                                level = int(outline_lvl.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val")) + 1
                                source = 'outline_level'
                            except:
                                pass

                    # 方法2：检查标题样式（如果没有大纲级别）
                    if level is None:
                        style_name = para.style.name
                        if style_name in style_level_mapping:
                            level = style_level_mapping[style_name]
                            source = 'heading_style'

                # 如果确定了级别，则添加到标题列表
                if level is not None and 1 <= level <= 9:
                    self.headings.append({
                        'paragraph': para,
                        'text': para.text,
                        'level': level,
                        'source': source,  # 'outline_level', 'heading_style', 或 'custom_rule'
                        'has_builtin_numbering': False
                    })
                    logger.debug(f"提取到章节标题：级别{level} - {text[:50]}... (来源: {source})")

            logger.info(f"章节提取完成，共提取 {len(self.headings)} 个章节标题")
            return self.headings
        except Exception as e:
            error_msg = f"章节提取失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    def clear_numbering(self):
        """清除所有章节编号，包括Word内置编号和文本编号"""
        try:
            logger.info("开始清除章节编号")
            
            if not self.headings:
                logger.info("章节列表为空，先提取章节")
                self.extract_headings()
            
            # 步骤1：只清除章节标题的Word内置编号元素，不影响正文
            logger.debug("步骤1：清除章节标题的Word内置编号元素")
            
            builtin_cleared = 0
            # 只遍历章节标题，不影响正文
            for heading in self.headings:
                para = heading['paragraph']
                p_xml = para._element
                p_pr = p_xml.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
                if p_pr is not None:
                    num_pr = p_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr")
                    if num_pr is not None:
                        p_pr.remove(num_pr)
                        builtin_cleared += 1
                        logger.debug(f"已删除章节标题的内置编号元素")
            
            logger.info(f"已清除 {builtin_cleared} 个章节标题的Word内置编号元素")
            
            # 步骤2：清除章节标题中的文本形式编号，不影响正文
            logger.debug("步骤2：清除章节标题中的文本形式编号")
            
            text_cleared = 0
            # 只处理章节标题，不影响正文
            for heading in self.headings:
                para = heading['paragraph']
                original_text = para.text
                current_text = original_text.strip()
                clean_text = current_text
                text_changed = False
                
                # 尝试匹配并清除各种编号格式，多次尝试确保完全清除
                max_attempts = 3  # 最多尝试3次
                attempt = 0
                while attempt < max_attempts:
                    match_found = False
                    for pattern in self.numbering_patterns:
                        match = pattern.match(clean_text)
                        if match:
                            new_text = pattern.sub('', clean_text).strip()
                            if clean_text != new_text:
                                clean_text = new_text
                                match_found = True
                                text_changed = True
                                break
                    
                    if not match_found:
                        break
                    attempt += 1
                
                if text_changed:
                    para.text = clean_text
                    text_cleared += 1
                    logger.info(f"已清除章节标题文本编号：'{original_text[:50]}' -> '{clean_text[:50]}'")
                else:
                    # 即使没有匹配，也更新为纯净文本
                    para.text = clean_text
                
                # 更新内部状态
                heading['text'] = clean_text
                heading['clean_text'] = clean_text
            
            logger.info(f"已清除 {text_cleared} 个章节标题的文本编号")
            
            # 步骤3：重新提取章节，确保所有编号已清除
            logger.debug("步骤3：重新提取章节，验证清除效果")
            self.extract_headings()
            
            total_cleared = builtin_cleared + text_cleared
            logger.info(f"编号清除完成，共处理 {len(self.headings)} 个章节标题，清除了 {total_cleared} 处编号，正文编号保持不变")
        except Exception as e:
            error_msg = f"清除编号失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def sync_outline_and_style_levels(self, custom_level_rules=None):
        """同步大纲级别和样式级别，确保两者保持一致
        如果提供了自定义规则，优先应用自定义规则
        """
        logger.info("开始同步大纲级别和样式级别")

        # 第一步：处理自定义规则
        processed_paras = set()  # 记录已处理的段落，防止重复处理
        if custom_level_rules:
            for para in self.document.paragraphs:
                text = para.text.strip()
                if not text:
                    continue

                # 检查是否匹配自定义规则
                for keyword, level in custom_level_rules.items():
                    if keyword in text:
                        logger.info(f"应用自定义规则: 段落'{text[:20]}...' 匹配规则'{keyword}', 设置级别为{level}")

                        # 设置大纲级别
                        self.set_outline_level(para, level)

                        # 设置样式级别
                        self.set_heading_style_level(para, level)
                        
                        # 记录已处理的段落
                        processed_paras.add(id(para))
                        break  # 找到匹配后跳出内层循环

        # 第二步：处理未匹配自定义规则的段落，进行样式和大纲级别同步
        for para in self.document.paragraphs:
            # 如果段落已被自定义规则处理过，跳过
            if id(para) in processed_paras:
                continue

            # 获取大纲级别和样式级别
            outline_level = self.get_outline_level(para)
            style_level = self.get_heading_style_level(para)

            # 如果段落有样式级别但没有大纲级别，设置大纲级别为样式级别
            if style_level is not None and outline_level is None:
                logger.info(f"设置大纲级别: 段落'{para.text[:30]}...' 样式级别:{style_level}, 设置大纲级别为 {style_level}")
                self.set_outline_level(para, style_level)
                outline_level = style_level  # 更新变量以应用编号

            # 如果段落有大纲级别但没有样式级别，设置样式级别为大纲级别
            elif outline_level is not None and style_level is None:
                logger.info(f"设置样式级别: 段落'{para.text[:30]}...' 大纲级别:{outline_level}, 设置样式为 Heading {outline_level}")
                self.set_heading_style_level(para, outline_level)

            # 如果段落既有大纲级别又有样式级别但不一致，将样式级别调整为与大纲级别一致
            elif outline_level is not None and style_level is not None and outline_level != style_level:
                logger.info(f"强制同步: 段落'{para.text[:30]}...' 大纲级别:{outline_level}, 样式级别:{style_level}, 调整样式级别为大纲级别")

                # 根据大纲级别强制设置对应的标题样式
                new_style_name = f"Heading {outline_level}"
                if new_style_name in self.document.styles:
                    para.style = new_style_name
                else:
                    # 如果标准标题样式不存在，尝试使用相近的样式
                    # 例如，对于中文样式名
                    chinese_styles = {
                        1: '标题 1', 2: '标题 2', 3: '标题 3',
                        4: '标题 4', 5: '标题 5', 6: '标题 6',
                        7: '标题 7', 8: '标题 8', 9: '标题 9'
                    }
                    if outline_level in chinese_styles and chinese_styles[outline_level] in self.document.styles:
                        para.style = chinese_styles[outline_level]
                    else:
                        # 如果都没有找到，尝试其他可能的样式名
                        fallback_styles = {
                            1: ['Heading 1', '标题 1', '一级标题'],
                            2: ['Heading 2', '标题 2', '二级标题', '二级'],
                            3: ['Heading 3', '标题 3', '三级标题', '三级'],
                            4: ['Heading 4', '标题 4'],
                            5: ['Heading 5', '标题 5'],
                            6: ['Heading 6', '标题 6'],
                            7: ['Heading 7', '标题 7'],
                            8: ['Heading 8', '标题 8'],
                            9: ['Heading 9', '标题 9']
                        }

                        if outline_level in fallback_styles:
                            for style_name in fallback_styles[outline_level]:
                                if style_name in self.document.styles:
                                    para.style = style_name
                                    break

        logger.info("大纲级别和样式级别同步完成")

        # 应用自动编号
        logger.info("开始应用自动编号")
        self._apply_auto_numbering()

    def _apply_auto_numbering(self):
        """内部方法：为具有大纲级别的段落应用自动编号"""
        logger.debug("开始应用自动编号")

        # 创建或获取多级列表样式
        def ensure_numbering_definition(document):
            """确保文档具有多级列表定义"""
            from docx.oxml import parse_xml
            from docx.oxml.ns import nsdecls

            # 检查文档是否已有numbering part
            if not document.part.numbering_part:
                # 创建numbering.xml内容，使用更清晰的编号格式
                numbering_xml = f'''
                <w:numbering {nsdecls('w')}>
                  <w:abstractNum w:abstractNumId="9999">
                    <w:multiLevelType w:val="hybridMultilevel"/>

                    <!-- 级别0：1. 2. 3. -->
                    <w:lvl w:ilvl="0">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1."/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="720" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别1：1.1 1.2 1.3 -->
                    <w:lvl w:ilvl="1">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="1440" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别2：1.1.1 1.1.2 1.1.3 -->
                    <w:lvl w:ilvl="2">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="2160" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别3：1.1.1.1 1.1.1.2 1.1.1.3 -->
                    <w:lvl w:ilvl="3">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="2880" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别4：1.1.1.1.1 1.1.1.1.2 1.1.1.1.3 -->
                    <w:lvl w:ilvl="4">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="3600" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别5：1.1.1.1.1.1 1.1.1.1.1.2 1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="5">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="4320" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别6：1.1.1.1.1.1.1 1.1.1.1.1.1.2 1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="6">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="5040" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别7：1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="7">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="5760" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>

                    <!-- 级别8：1.1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.1.3 -->
                    <w:lvl w:ilvl="8">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="decimal"/>
                      <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8.%9"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr>
                        <w:ind w:left="6480" w:hanging="360"/>
                      </w:pPr>
                    </w:lvl>
                  </w:abstractNum>

                  <w:num w:numId="9999">
                    <w:abstractNumId w:val="9999"/>
                  </w:num>
                </w:numbering>
                '''

                # 添加numbering part
                from docx.parts.numbering import NumberingPart
                numbering_part = NumberingPart.new(docx_part=document.part, blob=numbering_xml.encode('utf-8'))
                document.part.numbering_part = numbering_part
            else:
                # 如果已有编号定义，添加新的编号定义
                numbering_elm = document.part.numbering_part.element

                # 检查是否已有我们所需的编号定义
                existing_abstract_nums = numbering_elm.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNum[@{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNumId="9999"]')
                
                if not existing_abstract_nums:
                    # 创建新的抽象编号定义
                    abstractNum = OxmlElement('w:abstractNum')
                    abstractNum.set(qn('w:abstractNumId'), '9999')

                    multiLevelType = OxmlElement('w:multiLevelType')
                    multiLevelType.set(qn('w:val'), 'hybridMultilevel')
                    abstractNum.append(multiLevelType)

                    # 添加9个级别，支持Word大纲级别的全部范围
                    for i in range(9):
                        lvl = OxmlElement('w:lvl')
                        lvl.set(qn('w:ilvl'), str(i))

                        # 起始值
                        start = OxmlElement('w:start')
                        start.set(qn('w:val'), '1')
                        lvl.append(start)

                        # 数字格式
                        numFmt = OxmlElement('w:numFmt')
                        numFmt.set(qn('w:val'), 'decimal')
                        lvl.append(numFmt)

                        # 级别文本格式 - 支持最多9级
                        lvlText = OxmlElement('w:lvlText')
                        parts = [f'%{j+1}' for j in range(i+1)]
                        if i == 0:
                            lvlText.set(qn('w:val'), '%1.')  # 1. 2. 3.
                        else:
                            lvlText.set(qn('w:val'), '.'.join(parts))  # 1.1, 1.1.1, 1.1.1.1等
                        lvl.append(lvlText)

                        # 对齐方式
                        lvlJc = OxmlElement('w:lvlJc')
                        lvlJc.set(qn('w:val'), 'left')
                        lvl.append(lvlJc)

                        # 段落属性
                        pPr = OxmlElement('w:pPr')
                        ind = OxmlElement('w:ind')
                        left_indent = 720 * (i + 1)
                        hanging = 360
                        ind.set(qn('w:left'), str(left_indent))
                        ind.set(qn('w:hanging'), str(hanging))
                        pPr.append(ind)
                        lvl.append(pPr)

                        # 字体设置，使编号与标题字体保持一致
                        rPr = OxmlElement('w:rPr')
                        
                        # 根据不同级别设置相应的字体和大小
                        if i == 0:  # 一级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '黑体')
                            rFonts.set(qn('w:eastAsia'), '黑体')
                            rFonts.set(qn('w:hAnsi'), '黑体')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        elif i == 1:  # 二级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '楷体_GB2312')
                            rFonts.set(qn('w:eastAsia'), '楷体_GB2312')
                            rFonts.set(qn('w:hAnsi'), '楷体_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        else:  # 三级及以上标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '仿宋_GB2312')
                            rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
                            rFonts.set(qn('w:hAnsi'), '仿宋_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                            
                        lvl.append(rPr)

                        abstractNum.append(lvl)

                    # 添加到编号定义
                    numbering_elm.append(abstractNum)

                    # 创建编号实例
                    num = OxmlElement('w:num')
                    num.set(qn('w:numId'), '9999')

                    abstractNumId = OxmlElement('w:abstractNumId')
                    abstractNumId.set(qn('w:val'), '9999')
                    num.append(abstractNumId)

                    numbering_elm.append(num)

            return document.part.numbering_part

        # 确保文档具有多级列表定义
        ensure_numbering_definition(self.document)

        # 为有大纲级别的段落应用编号
        level_counters = {}  # 用于跟踪每个级别的计数

        processed_count = 0

        for para in self.document.paragraphs:
            # 获取大纲级别
            outline_level = self.get_outline_level(para)
            
            # 如果段落有大纲级别，则应用编号
            if outline_level is not None:
                # 重置比当前级别更深的所有计数器
                levels_to_reset = []
                for existing_level in level_counters:
                    if existing_level > outline_level:
                        levels_to_reset.append(existing_level)

                for reset_level in levels_to_reset:
                    del level_counters[reset_level]

                # 更新当前级别的计数器
                if outline_level in level_counters:
                    level_counters[outline_level] += 1
                else:
                    # 对于新出现的级别，我们需要确保之前的级别至少存在
                    # 例如，如果第一次遇到第2级标题，而还没有第1级标题，需要初始化第1级
                    for l in range(1, outline_level):
                        if l not in level_counters:
                            level_counters[l] = 1
                    level_counters[outline_level] = 1

                # 获取段落的pPr元素
                p = para._element
                pPr = p.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    p.insert(0, pPr)

                # 删除现有的numPr元素（如果有）
                numPr = pPr.find(qn('w:numPr'))
                if numPr is not None:
                    pPr.remove(numPr)

                # 创建新的numPr元素
                numPr = OxmlElement('w:numPr')

                # 添加numId元素，指向我们创建的多级列表
                numId = OxmlElement('w:numId')
                numId.set(qn('w:val'), '9999')
                numPr.append(numId)

                # 添加ilvl元素，设置级别
                ilvl = OxmlElement('w:ilvl')
                ilvl.set(qn('w:val'), str(outline_level - 1))  # ilvl从0开始
                numPr.append(ilvl)

                # 将numPr添加到pPr
                pPr.append(numPr)

                processed_count += 1
                logger.debug(f"已为大纲级别{outline_level}的段落应用编号：{para.text[:50]}...")

        logger.info(f"成功为 {processed_count} 个段落应用自动编号")

    def regenerate_numbering(self, custom_level_rules=None):
        """重新生成章节标题的数字编号，使用Word内置的多级列表格式，不影响正文

        Args:
            custom_level_rules: 自定义标题级别规则，格式为{'关键字': 级别}
        """
        try:
            logger.info("开始为章节标题重新生成数字编号")

            # 在处理编号之前，先同步大纲级别和样式级别
            self.sync_outline_and_style_levels(custom_level_rules)

            # 同步后必须重新提取标题以确保self.headings包含了正确的级别信息
            logger.info("同步大纲和样式级别后，重新提取章节标题")
            self.headings = []  # 清空现有标题列表
            self.extract_headings(custom_level_rules)

            if not self.headings:
                logger.warning("未找到任何章节标题，跳过编号处理")
                return

            # 步骤1：清除章节标题中原有的纯文本编号
            logger.debug("步骤1：清除章节标题中原有的纯文本编号")

            for heading in self.headings:
                para = heading['paragraph']
                text = para.text

                # 使用预编译的正则表达式匹配并清除现有编号
                match = self.pure_numbering_pattern.match(text)
                if match:
                    # 清除现有编号，只保留纯文本
                    clean_text = text[match.end():].strip()
                else:
                    # 没有编号，直接使用原文本
                    clean_text = text.strip()

                # 更新段落文本为纯净文本
                para.text = clean_text
                # 保存纯文本用于后续处理
                heading['clean_text'] = clean_text

                # 步骤1.1：应用与大纲等级相对应的样式、字体大小、段落间距及层级缩进
                level = heading['level']

                # 设置字体
                for run in para.runs:
                    if level == 1:
                        run.font.name = "黑体"
                        run.font.size = Pt(16)
                    elif level == 2:
                        run.font.name = "楷体_GB2312"
                        run.font.size = Pt(16)
                    else:
                        run.font.name = "仿宋_GB2312"
                        run.font.size = Pt(16)

                # 设置段落格式
                para.alignment = 0  # 左对齐
                para.paragraph_format.line_spacing = 1.0
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(0)

                # 设置层级缩进
                if level == 1:
                    para.paragraph_format.left_indent = Pt(0)
                    para.paragraph_format.first_line_indent = Pt(0)
                elif level == 2:
                    para.paragraph_format.left_indent = Pt(36)
                    para.paragraph_format.first_line_indent = Pt(0)
                elif level == 3:
                    para.paragraph_format.left_indent = Pt(72)
                    para.paragraph_format.first_line_indent = Pt(0)
                else:
                    # 对于更高层级，继续增加缩进
                    indent = 36 * (level - 1)
                    para.paragraph_format.left_indent = Pt(indent)
                    para.paragraph_format.first_line_indent = Pt(0)

            # 步骤2：创建或获取多级列表样式
            logger.debug("步骤2：创建或获取多级列表样式")

            # 为文档添加多级列表定义
            def ensure_numbering_definition(document):
                """确保文档具有多级列表定义"""
                from docx.oxml import parse_xml
                from docx.oxml.ns import nsdecls

                # 检查文档是否已有numbering part
                if not document.part.numbering_part:
                    # 创建numbering.xml内容，使用更清晰的编号格式
                    numbering_xml = f'''
                    <w:numbering {nsdecls('w')}>
                      <w:abstractNum w:abstractNumId="9999">
                        <w:multiLevelType w:val="hybridMultilevel"/>

                        <!-- 级别0：1. 2. 3. -->
                        <w:lvl w:ilvl="0">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1."/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="720" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别1：1.1 1.2 1.3 -->
                        <w:lvl w:ilvl="1">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="1440" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别2：1.1.1 1.1.2 1.1.3 -->
                        <w:lvl w:ilvl="2">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="2160" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别3：1.1.1.1 1.1.1.2 1.1.1.3 -->
                        <w:lvl w:ilvl="3">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="2880" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别4：1.1.1.1.1 1.1.1.1.2 1.1.1.1.3 -->
                        <w:lvl w:ilvl="4">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4.%5"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="3600" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别5：1.1.1.1.1.1 1.1.1.1.1.2 1.1.1.1.1.3 -->
                        <w:lvl w:ilvl="5">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4.%5.%6"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="4320" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别6：1.1.1.1.1.1.1 1.1.1.1.1.1.2 1.1.1.1.1.1.3 -->
                        <w:lvl w:ilvl="6">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="5040" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别7：1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.3 -->
                        <w:lvl w:ilvl="7">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="5760" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>

                        <!-- 级别8：1.1.1.1.1.1.1.1.1 1.1.1.1.1.1.1.1.2 1.1.1.1.1.1.1.1.3 -->
                        <w:lvl w:ilvl="8">
                          <w:start w:val="1"/>
                          <w:numFmt w:val="decimal"/>
                          <w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8.%9"/>
                          <w:lvlJc w:val="left"/>
                          <w:pPr>
                            <w:ind w:left="6480" w:hanging="360"/>
                          </w:pPr>
                        </w:lvl>
                      </w:abstractNum>

                      <w:num w:numId="9999">
                        <w:abstractNumId w:val="9999"/>
                      </w:num>
                    </w:numbering>
                    '''

                    # 添加numbering part
                    from docx.parts.numbering import NumberingPart
                    numbering_part = NumberingPart.new(docx_part=document.part, blob=numbering_xml.encode('utf-8'))
                    document.part.numbering_part = numbering_part
                else:
                    # 如果已有编号定义，添加新的编号定义
                    numbering_elm = document.part.numbering_part.element

                    # 创建新的抽象编号定义
                    abstractNum = OxmlElement('w:abstractNum')
                    abstractNum.set(qn('w:abstractNumId'), '9999')

                    multiLevelType = OxmlElement('w:multiLevelType')
                    multiLevelType.set(qn('w:val'), 'hybridMultilevel')
                    abstractNum.append(multiLevelType)

                    # 添加9个级别，支持Word大纲级别的全部范围
                    for i in range(9):
                        lvl = OxmlElement('w:lvl')
                        lvl.set(qn('w:ilvl'), str(i))

                        # 起始值
                        start = OxmlElement('w:start')
                        start.set(qn('w:val'), '1')
                        lvl.append(start)

                        # 数字格式
                        numFmt = OxmlElement('w:numFmt')
                        numFmt.set(qn('w:val'), 'decimal')
                        lvl.append(numFmt)

                        # 级别文本格式 - 支持最多9级
                        lvlText = OxmlElement('w:lvlText')
                        parts = [f'%{j+1}' for j in range(i+1)]
                        if i == 0:
                            lvlText.set(qn('w:val'), '%1.')  # 1. 2. 3.
                        else:
                            lvlText.set(qn('w:val'), '.'.join(parts))  # 1.1, 1.1.1, 1.1.1.1等
                        lvl.append(lvlText)

                        # 对齐方式
                        lvlJc = OxmlElement('w:lvlJc')
                        lvlJc.set(qn('w:val'), 'left')
                        lvl.append(lvlJc)

                        # 段落属性
                        pPr = OxmlElement('w:pPr')
                        ind = OxmlElement('w:ind')
                        left_indent = 720 * (i + 1)
                        hanging = 360
                        ind.set(qn('w:left'), str(left_indent))
                        ind.set(qn('w:hanging'), str(hanging))
                        pPr.append(ind)
                        lvl.append(pPr)

                        # 字体设置，使编号与标题字体保持一致
                        rPr = OxmlElement('w:rPr')
                        
                        # 根据不同级别设置相应的字体和大小
                        if i == 0:  # 一级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '黑体')
                            rFonts.set(qn('w:eastAsia'), '黑体')
                            rFonts.set(qn('w:hAnsi'), '黑体')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        elif i == 1:  # 二级标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '楷体_GB2312')
                            rFonts.set(qn('w:eastAsia'), '楷体_GB2312')
                            rFonts.set(qn('w:hAnsi'), '楷体_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                        else:  # 三级及以上标题
                            rFonts = OxmlElement('w:rFonts')
                            rFonts.set(qn('w:ascii'), '仿宋_GB2312')
                            rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
                            rFonts.set(qn('w:hAnsi'), '仿宋_GB2312')
                            rPr.append(rFonts)
                            
                            fontSize = OxmlElement('w:sz')
                            fontSize.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSize)
                            
                            fontSizeCs = OxmlElement('w:szCs')
                            fontSizeCs.set(qn('w:val'), '32')  # 16pt
                            rPr.append(fontSizeCs)
                            
                        lvl.append(rPr)

                        abstractNum.append(lvl)

                    # 添加到编号定义
                    numbering_elm.append(abstractNum)

                    # 创建编号实例
                    num = OxmlElement('w:num')
                    num.set(qn('w:numId'), '9999')

                    abstractNumId = OxmlElement('w:abstractNumId')
                    abstractNumId.set(qn('w:val'), '9999')
                    num.append(abstractNumId)

                    numbering_elm.append(num)

                return document.part.numbering_part

            # 确保文档具有多级列表定义
            ensure_numbering_definition(self.document)

            # 步骤3：应用多级列表到章节标题
            logger.debug("步骤3：应用多级列表到章节标题")

            # 重新初始化计数器，确保从头开始编号
            level_counters = {}  # 用于跟踪每个级别的计数

            processed_count = 0
            generated_numbers = []  # 用于验证的编号列表

            for i, heading in enumerate(self.headings):
                para = heading['paragraph']
                level = heading['level']
                text = heading['clean_text']

                if not text.strip():
                    continue  # 跳过空段落

                # 重置比当前级别更深的所有计数器
                levels_to_reset = []
                for existing_level in level_counters:
                    if existing_level > level:
                        levels_to_reset.append(existing_level)

                for reset_level in levels_to_reset:
                    del level_counters[reset_level]

                # 更新当前级别的计数器
                if level in level_counters:
                    level_counters[level] += 1
                else:
                    # 对于新出现的级别，我们需要确保之前的级别至少存在
                    # 例如，如果第一次遇到第2级标题，而还没有第1级标题，需要初始化第1级
                    for l in range(1, level):
                        if l not in level_counters:
                            level_counters[l] = 1
                    level_counters[level] = 1

                # 构建编号字符串
                numbering_parts = []
                for l in range(1, level + 1):
                    if l in level_counters:
                        numbering_parts.append(str(level_counters[l]))
                    else:
                        # 如果中间级别缺失，设置为1（理论上不应该发生）
                        numbering_parts.append("1")

                numbering = '.'.join(numbering_parts)

                # 应用Word内置的多级列表
                # 获取段落的pPr元素
                p = para._element
                pPr = p.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    p.insert(0, pPr)

                # 删除现有的numPr元素（如果有）
                numPr = pPr.find(qn('w:numPr'))
                if numPr is not None:
                    pPr.remove(numPr)

                # 创建新的numPr元素
                numPr = OxmlElement('w:numPr')

                # 添加numId元素，指向我们创建的多级列表
                numId = OxmlElement('w:numId')
                numId.set(qn('w:val'), '9999')
                numPr.append(numId)

                # 添加ilvl元素，设置级别
                ilvl = OxmlElement('w:ilvl')
                ilvl.set(qn('w:val'), str(level - 1))  # ilvl从0开始
                numPr.append(ilvl)

                # 将numPr添加到pPr
                pPr.append(numPr)

                # 保存生成的编号用于验证
                generated_numbers.append({
                    'level': level,
                    'numbering': numbering,
                    'text': text
                })

                processed_count += 1
                logger.debug(f"已应用多级列表编号：级别{level} -> {numbering} {text[:50]}...")

            logger.info(f"成功为 {processed_count} 个段落应用多级列表编号")

            # 步骤4：验证编号序列连贯性和格式正确性
            logger.debug("步骤4：验证编号序列连贯性和格式正确性")
            self.verify_numbering_sequence(generated_numbers)

            # 重新提取段落检查编号
            self.extract_headings()
        except Exception as e:
            error_msg = f"重新生成编号失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def verify_numbering_sequence(self, generated_numbers: List[Dict]):
        """验证编号序列的格式正确性
        
        Args:
            generated_numbers: 生成的编号列表
        """
        logger.info("开始验证编号序列...")
        
        if not generated_numbers:
            logger.warning("没有生成任何编号，跳过验证")
            return
        
        for i, item in enumerate(generated_numbers):
            numbering = item['numbering']
            level = item['level']
            
            # 1. 检查格式是否正确
            number_parts = numbering.split('.')
            
            if level == 1:
                # 1级标题：应为单个数字格式
                if len(number_parts) != 1:
                    error_msg = f"1级标题编号格式错误：{numbering}，应为单个数字格式"
                    logger.error(error_msg)
                    raise Exception(error_msg)
                # 检查是否为数字
                if not number_parts[0].isdigit():
                    error_msg = f"1级标题编号格式错误：{numbering}，应为数字"
                    logger.error(error_msg)
                    raise Exception(error_msg)
            else:
                # 2级及以上标题：应为完整的层级递进格式
                # 计算期望的段数：2级标题应为2段（1.1），3级应为3段（1.1.1），依此类推
                expected_parts = level
                if len(number_parts) != expected_parts:
                    error_msg = f"{level}级标题编号格式错误：{numbering}，应为 {expected_parts} 段数字用点连接"
                    logger.error(error_msg)
                    raise Exception(error_msg)
                # 检查每段是否为数字
                for part in number_parts:
                    if not part.isdigit():
                        error_msg = f"{level}级标题编号格式错误：{numbering}，所有部分应为数字"
                        logger.error(error_msg)
                        raise Exception(error_msg)
        
        logger.info(f"编号序列验证通过，共验证 {len(generated_numbers)} 个编号")
    

    
    def configure_numbering_rules(self, rules: Dict):
        """配置编号规则
        
        Args:
            rules: 编号规则字典
        """
        try:
            self.numbering_rules.update(rules)
            logger.info(f"编号规则配置更新：{rules}")
        except Exception as e:
            error_msg = f"配置编号规则失败：{str(e)}"
            logger.error(error_msg)
    
    def set_outline_levels(self):
        """根据章节标题的级别设置大纲级别"""
        try:
            logger.info("开始设置大纲级别")
            
            if not self.headings:
                logger.info("章节列表为空，先提取章节")
                self.extract_headings()
            
            for heading in self.headings:
                para = heading['paragraph']
                level = heading['level']
                
                # 获取段落的pPr元素
                p = para._element
                pPr = p.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    p.insert(0, pPr)
                
                # 删除现有的outlineLvl元素（如果有）
                outline_lvl = pPr.find(qn('w:outlineLvl'))
                if outline_lvl is not None:
                    pPr.remove(outline_lvl)
                
                # 创建新的outlineLvl元素，设置级别
                outline_lvl = OxmlElement('w:outlineLvl')
                outline_lvl.set(qn('w:val'), str(level - 1))  # outlineLvl从0开始
                pPr.append(outline_lvl)
            
            logger.info(f"成功为 {len(self.headings)} 个章节标题设置大纲级别")
        except Exception as e:
            error_msg = f"设置大纲级别失败：{str(e)}"
            logger.error(error_msg, exc_info=True)
            raise Exception(error_msg)
    
    def get_headings(self) -> List[Dict]:
        """获取提取的章节标题
        
        Returns:
            List[Dict]: 章节标题列表
        """
        return self.headings
    
    def get_numbering_rules(self) -> Dict:
        """获取编号规则
        
        Returns:
            Dict: 编号规则字典
        """
        return self.numbering_rules