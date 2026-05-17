from docx import Document
from docx.shared import Inches
from typing import List, Dict, Any, Optional
import os

class DocumentParser:
    """Word文档解析器"""
    
    def __init__(self, file_path: str):
        """初始化解析器
        
        Args:
            file_path: Word文档路径
        """
        self.file_path = file_path
        self.document = None
        self._load_document()
    
    def _load_document(self):
        """加载文档"""
        try:
            self.document = Document(self.file_path)
        except Exception as e:
            raise Exception(f"加载文档失败: {str(e)}")
    
    def get_document(self) -> Document:
        """获取文档对象
        
        Returns:
            Document: docx文档对象
        """
        return self.document
    
    def get_paragraphs(self) -> List:
        """获取文档所有段落
        
        Returns:
            List: 段落列表
        """
        return self.document.paragraphs
    
    def get_tables(self) -> List:
        """获取文档所有表格
        
        Returns:
            List: 表格列表
        """
        return self.document.tables
    
    def get_sections(self) -> List:
        """获取文档所有节
        
        Returns:
            List: 节列表
        """
        return self.document.sections
    
    def get_styles(self) -> List:
        """获取文档所有样式
        
        Returns:
            List: 样式列表
        """
        return self.document.styles
    
    def save(self, output_path: Optional[str] = None):
        """保存文档
        
        Args:
            output_path: 输出路径，默认覆盖原文件
        """
        save_path = output_path or self.file_path
        try:
            self.document.save(save_path)
        except Exception as e:
            raise Exception(f"保存文档失败: {str(e)}")
    
    def get_document_info(self) -> Dict[str, Any]:
        """获取文档信息
        
        Returns:
            Dict: 文档信息字典
        """
        info = {
            "file_path": self.file_path,
            "file_name": os.path.basename(self.file_path),
            "paragraph_count": len(self.get_paragraphs()),
            "table_count": len(self.get_tables()),
            "section_count": len(self.get_sections())
        }
        return info