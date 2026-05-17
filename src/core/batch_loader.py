from typing import TypeVar, Generic, Type, List, Optional
import os
import logging

logger = logging.getLogger(__name__)

T = TypeVar('T')

class BatchDocumentLoader(Generic[T]):
    """通用批量文档加载器
    
    使用泛型支持返回不同类型的文档处理器
    """
    
    def __init__(self, processor_class: Type[T], extensions: Optional[List[str]] = None):
        """初始化批量加载器
        
        Args:
            processor_class: 文档处理器类
            extensions: 支持的文件扩展名列表，默认为 ['.docx', '.doc']
        """
        self.processor_class = processor_class
        self.extensions = extensions or ['.docx', '.doc']
    
    def load_documents(self, file_paths: List[str]) -> List[T]:
        """批量加载文档
        
        Args:
            file_paths: 文件路径列表
        
        Returns:
            List[T]: 文档处理器列表
        """
        processors = []
        for file_path in file_paths:
            if self._is_valid_file(file_path):
                try:
                    processor = self._create_processor(file_path)
                    processors.append(processor)
                except Exception as e:
                    logger.warning(f"无法加载文档 {file_path}: {str(e)}")
            else:
                logger.warning(f"无效的文档路径：{file_path}")
        return processors
    
    def find_documents_in_folder(self, folder_path: str, recursive: bool = True) -> List[str]:
        """查找文件夹中的Word文档
        
        Args:
            folder_path: 文件夹路径
            recursive: 是否递归查找，默认为True
        
        Returns:
            List[str]: 文档路径列表
        """
        doc_paths = []
        if not os.path.exists(folder_path) or not os.path.isdir(folder_path):
            logger.warning(f"无效的文件夹路径：{folder_path}")
            return doc_paths
        
        if recursive:
            for root, _, files in os.walk(folder_path):
                for file in files:
                    if self._is_valid_extension(file):
                        doc_paths.append(os.path.join(root, file))
        else:
            for file in os.listdir(folder_path):
                file_path = os.path.join(folder_path, file)
                if os.path.isfile(file_path) and self._is_valid_extension(file):
                    doc_paths.append(file_path)
        
        return doc_paths
    
    def _is_valid_file(self, file_path: str) -> bool:
        """检查文件是否有效
        
        Args:
            file_path: 文件路径
        
        Returns:
            bool: 文件是否有效
        """
        return os.path.exists(file_path) and self._is_valid_extension(file_path)
    
    def _is_valid_extension(self, file_name: str) -> bool:
        """检查文件扩展名是否有效
        
        Args:
            file_name: 文件名
        
        Returns:
            bool: 扩展名是否有效
        """
        return any(file_name.lower().endswith(ext) for ext in self.extensions)
    
    def _create_processor(self, file_path: str) -> T:
        """创建文档处理器实例
        
        Args:
            file_path: 文件路径
        
        Returns:
            T: 文档处理器实例
        """
        # 检查处理器类的构造函数签名
        import inspect
        sig = inspect.signature(self.processor_class.__init__)
        params = list(sig.parameters.keys())
        
        if len(params) > 1 and params[1] == 'file_path':
            # DocumentParser 风格：构造函数接受 file_path 参数
            return self.processor_class(file_path)
        else:
            # DocumentProcessor 风格：无参构造，需要调用 load_document
            processor = self.processor_class()
            if hasattr(processor, 'load_document'):
                success = processor.load_document(file_path)
                if not success:
                    raise Exception(f"加载文档失败：{file_path}")
            return processor


# 便捷函数：为 DocumentProcessor 创建加载器
def create_processor_loader(extensions: Optional[List[str]] = None) -> BatchDocumentLoader:
    """为 DocumentProcessor 创建批量加载器
    
    Args:
        extensions: 支持的文件扩展名列表
    
    Returns:
        BatchDocumentLoader: 批量加载器实例
    """
    from src.core.document_processor import DocumentProcessor
    return BatchDocumentLoader[DocumentProcessor](DocumentProcessor, extensions)


# 便捷函数：为 DocumentParser 创建加载器
def create_parser_loader(extensions: Optional[List[str]] = None) -> BatchDocumentLoader:
    """为 DocumentParser 创建批量加载器
    
    Args:
        extensions: 支持的文件扩展名列表
    
    Returns:
        BatchDocumentLoader: 批量加载器实例
    """
    from src.core.document_parser import DocumentParser
    return BatchDocumentLoader[DocumentParser](DocumentParser, extensions)