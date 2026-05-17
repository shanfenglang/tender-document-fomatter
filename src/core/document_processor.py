from docx import Document
from typing import Optional, List
import os
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
logger = logging.getLogger(__name__)

class DocumentProcessor:
    """文档处理核心模块"""
    
    def __init__(self):
        """初始化文档处理器"""
        self.document = None
        self.file_path = None
    
    def load_document(self, file_path: str) -> bool:
        """加载Word文档
        
        Args:
            file_path: 文档路径
        
        Returns:
            bool: 是否加载成功
        """
        try:
            # 检查文件是否存在
            if not os.path.exists(file_path):
                error_msg = f"文件不存在：{file_path}"
                logger.error(error_msg)
                return False
            
            # 检查文件扩展名
            ext = os.path.splitext(file_path)[1].lower()
            if ext not in ['.docx', '.doc']:
                error_msg = f"不支持的文件格式：{ext}"
                logger.error(error_msg)
                return False
            
            # 检查文件是否可访问
            if not os.access(file_path, os.R_OK):
                error_msg = f"文件无法访问：{file_path}"
                logger.error(error_msg)
                return False
            
            logger.info(f"开始加载文档：{file_path}")
            self.document = Document(file_path)
            self.file_path = file_path
            logger.info(f"文档加载成功，总段落数：{len(self.document.paragraphs)}")
            return True
        except Exception as e:
            error_msg = f"加载文档失败：{str(e)}"
            logger.error(error_msg)
            return False
    
    def save_document(self, output_path: Optional[str] = None) -> str:
        """保存文档
        
        Args:
            output_path: 输出路径，默认为原路径
        
        Returns:
            str: 保存后的文件路径
        """
        try:
            if not self.document:
                error_msg = "文档未加载"
                logger.error(error_msg)
                raise Exception(error_msg)
            
            save_path = output_path or self.file_path
            if not save_path:
                error_msg = "未指定保存路径"
                logger.error(error_msg)
                raise Exception(error_msg)
            
            # 确保输出目录存在
            output_dir = os.path.dirname(save_path)
            if output_dir:
                try:
                    if not os.path.exists(output_dir):
                        os.makedirs(output_dir, exist_ok=True)
                        logger.info(f"创建输出目录：{output_dir}")
                    
                    # 检查目录是否可写
                    if not os.access(output_dir, os.W_OK):
                        error_msg = f"输出目录无法写入：{output_dir}"
                        logger.error(error_msg)
                        raise Exception(error_msg)
                except Exception as e:
                    error_msg = f"创建输出目录失败：{str(e)}"
                    logger.error(error_msg)
                    raise Exception(error_msg)
            
            # 生成带版本号的文件名
            try:
                save_path = self._get_versioned_file_path(save_path)
            except Exception as e:
                error_msg = f"生成带版本号的文件名失败：{str(e)}"
                logger.error(error_msg)
                raise Exception(error_msg)
            
            try:
                self.document.save(save_path)
                logger.info(f"文档保存成功：{save_path}")
                return save_path
            except Exception as e:
                error_msg = f"文档保存失败：{str(e)}"
                logger.error(error_msg)
                raise Exception(error_msg)
        except Exception as e:
            error_msg = f"保存文档失败：{str(e)}"
            logger.error(error_msg)
            raise
    
    def _get_versioned_file_path(self, base_path: str) -> str:
        """获取带版本号的文件路径
        
        Args:
            base_path: 基础文件路径
        
        Returns:
            str: 带版本号的文件路径
        """
        try:
            import re
            
            # 分离文件名和扩展名
            name, ext = os.path.splitext(base_path)
            
            # 检查是否已经有版本号
            match = re.search(r'V(\d+)$', name)
            if match:
                # 提取当前版本号并递增
                try:
                    current_version = int(match.group(1))
                    base_name = name[:match.start()]
                    next_version = current_version + 1
                except ValueError as e:
                    error_msg = f"版本号解析失败：{str(e)}"
                    logger.error(error_msg)
                    # 使用默认版本号
                    base_name = name
                    next_version = 1
            else:
                # 没有版本号，从1开始
                base_name = name
                next_version = 1
            
            # 生成新的文件路径
            new_path = f"{base_name}V{next_version}{ext}"
            
            # 检查新路径是否已存在，如果存在则递归调用
            if os.path.exists(new_path):
                # 防止无限递归
                if next_version > 100:
                    error_msg = "版本号超过100，可能存在无限递归"
                    logger.error(error_msg)
                    raise Exception(error_msg)
                return self._get_versioned_file_path(new_path)
            
            return new_path
        except Exception as e:
            error_msg = f"获取带版本号的文件路径失败：{str(e)}"
            logger.error(error_msg)
            # 返回原始路径作为 fallback
            return base_path
    
    def get_document(self) -> Optional[Document]:
        """获取文档对象
        
        Returns:
            Optional[Document]: 文档对象
        """
        return self.document
    
    def get_file_path(self) -> Optional[str]:
        """获取文件路径
        
        Returns:
            Optional[str]: 文件路径
        """
        return self.file_path
    
    def get_document_info(self) -> dict:
        """获取文档信息
        
        Returns:
            dict: 文档信息
        """
        if not self.document:
            return {}
        
        try:
            info = {
                'file_path': self.file_path,
                'paragraph_count': len(self.document.paragraphs),
                'table_count': len(self.document.tables),
                'section_count': len(self.document.sections)
            }
            return info
        except Exception as e:
            logger.error(f"获取文档信息失败：{str(e)}")
            return {}
    
    def close(self):
        """关闭文档"""
        self.document = None
        self.file_path = None