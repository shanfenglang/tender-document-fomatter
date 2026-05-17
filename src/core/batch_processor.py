from typing import List, Dict, Any, Callable, Optional
from src.core.document_processor import DocumentProcessor
from src.core.batch_loader import create_processor_loader
from src.core.format_engine import FormatEngine
from src.core.numbering_engine import NumberingEngine
import os
import threading
import re
import datetime
import concurrent.futures

class BatchProcessor:
    """批量处理器"""
    
    def __init__(self, file_paths: List[str]):
        """初始化处理器
        
        Args:
            file_paths: 文档路径列表
        """
        self.file_paths = file_paths
        self.processed_count = 0
        self.total_count = len(file_paths)
        self.errors = []
        self.lock = threading.Lock()
    
    def _process_single_document(self, file_path: str, format_profile: Dict[str, Any], 
                               enable_numbering: bool = True, 
                               output_path: Optional[str] = None, 
                               version: Optional[str] = None):
        """处理单个文档
        
        Args:
            file_path: 文档路径
            format_profile: 格式化配置
            enable_numbering: 是否启用章节编号
            output_path: 输出路径
            version: 版本号
        
        Returns:
            bool: 是否处理成功
        """
        try:
            # 检查文件是否存在
            if not os.path.exists(file_path):
                return False, f"文件不存在: {file_path}"
            
            # 检查文件扩展名
            ext = os.path.splitext(file_path)[1].lower()
            if ext not in ['.docx', '.doc']:
                return False, f"不支持的文件格式: {ext}"
            
            # 加载文档
            processor = DocumentProcessor()
            if not processor.load_document(file_path):
                return False, "文档加载失败"
            document = processor.get_document()
            
            # 处理章节编号
            if enable_numbering:
                try:
                    numbering_engine = NumberingEngine(document)
                    numbering_engine.extract_headings()
                    numbering_engine.clear_numbering()
                    numbering_engine.regenerate_numbering()
                    numbering_engine.set_outline_levels()
                except Exception as e:
                    return False, f"章节编号处理失败: {str(e)}"
            
            # 应用格式化
            try:
                format_engine = FormatEngine(document)
                format_engine.apply_format_profile(format_profile)
            except Exception as e:
                return False, f"格式化应用失败: {str(e)}"
            
            # 生成输出路径
            if output_path:
                save_path = output_path
            else:
                # 生成带版本号的文件名
                try:
                    dir_path = os.path.dirname(file_path)
                    original_file_name = os.path.basename(file_path)
                    name, ext = os.path.splitext(original_file_name)
                    new_file_name = f"格式化V{version}_{name}{ext}"
                    save_path = os.path.join(dir_path, new_file_name)
                except Exception as e:
                    return False, f"生成输出路径失败: {str(e)}"
            
            # 保存文档
            try:
                processor.save_document(save_path)
            except Exception as e:
                return False, f"文档保存失败: {str(e)}"
            
            return True
        except Exception as e:
            return False, f"未知错误: {str(e)}"
    
    def process_documents(self, format_profile: Dict[str, Any],
                         enable_numbering: bool = True,
                         enable_toc: bool = True,
                         progress_callback: Callable[[int, int], None] = None,
                         error_callback: Callable[[str, str], None] = None):
        """批量处理文档
        
        Args:
            format_profile: 格式化配置
            enable_numbering: 是否启用章节编号
            enable_toc: 是否生成目录
            progress_callback: 进度回调函数
            error_callback: 错误回调函数
        """
        # 生成版本号（使用当前日期作为版本号）
        version = datetime.datetime.now().strftime("%Y%m%d")
        
        for i, file_path in enumerate(self.file_paths):
            result = self._process_single_document(file_path, format_profile, enable_numbering, version=version)
            
            # 更新进度
            with self.lock:
                if result is True:
                    self.processed_count += 1
                    if progress_callback:
                        progress_callback(self.processed_count, self.total_count)
                else:
                    error_msg = f"处理文档 {file_path} 失败: {result[1]}"
                    self.errors.append((file_path, result[1]))
                    if error_callback:
                        error_callback(file_path, result[1])
                    print(error_msg)
    
    def process_with_output_dir(self, format_profile: Dict[str, Any],
                               output_dir: str,
                               enable_numbering: bool = True,
                               enable_toc: bool = True,
                               progress_callback: Callable[[int, int], None] = None,
                               error_callback: Callable[[str, str], None] = None):
        """批量处理文档并保存到指定目录
        
        Args:
            format_profile: 格式化配置
            output_dir: 输出目录
            enable_numbering: 是否启用章节编号
            enable_toc: 是否生成目录
            progress_callback: 进度回调函数
            error_callback: 错误回调函数
        """
        # 确保输出目录存在
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        for i, file_path in enumerate(self.file_paths):
            # 生成输出路径
            file_name = os.path.basename(file_path)
            output_path = os.path.join(output_dir, file_name)
            
            result = self._process_single_document(file_path, format_profile, enable_numbering, output_path=output_path)
            
            # 更新进度
            with self.lock:
                if result is True:
                    self.processed_count += 1
                    if progress_callback:
                        progress_callback(self.processed_count, self.total_count)
                else:
                    error_msg = f"处理文档 {file_path} 失败: {result[1]}"
                    self.errors.append((file_path, result[1]))
                    if error_callback:
                        error_callback(file_path, result[1])
                    print(error_msg)
    
    def get_summary(self) -> Dict[str, Any]:
        """获取处理摘要
        
        Returns:
            Dict: 处理摘要信息
        """
        return {
            "total_documents": self.total_count,
            "processed_documents": self.processed_count,
            "failed_documents": len(self.errors),
            "errors": self.errors
        }
    
    @staticmethod
    def create_from_folder(folder_path: str, recursive: bool = True) -> 'BatchProcessor':
        """从文件夹创建批量处理器
        
        Args:
            folder_path: 文件夹路径
            recursive: 是否递归查找
            
        Returns:
            BatchProcessor: 批量处理器实例
        """
        # 使用新的加载器
        loader = create_processor_loader()
        file_paths = loader.find_documents_in_folder(folder_path, recursive)
        return BatchProcessor(file_paths)
    
    def process_in_threads(self, format_profile: Dict[str, Any],
                          enable_numbering: bool = True,
                          enable_toc: bool = True,
                          thread_count: int = 4,
                          progress_callback: Callable[[int, int], None] = None,
                          error_callback: Callable[[str, str], None] = None):
        """多线程处理文档
        
        Args:
            format_profile: 格式化配置
            enable_numbering: 是否启用章节编号
            enable_toc: 是否生成目录
            thread_count: 线程数量
            progress_callback: 进度回调函数
            error_callback: 错误回调函数
        """
        # 生成版本号（使用当前日期作为版本号）
        version = datetime.datetime.now().strftime("%Y%m%d")
        
        # 使用线程池执行器
        with concurrent.futures.ThreadPoolExecutor(max_workers=thread_count) as executor:
            # 提交所有任务
            future_to_file = {executor.submit(self._process_single_document, file_path, format_profile, 
                                             enable_numbering, version=version): file_path 
                             for file_path in self.file_paths}
            
            # 处理结果
            for future in concurrent.futures.as_completed(future_to_file):
                file_path = future_to_file[future]
                try:
                    result = future.result()
                    with self.lock:
                        if result is True:
                            self.processed_count += 1
                            if progress_callback:
                                progress_callback(self.processed_count, self.total_count)
                        else:
                            error_msg = f"处理文档 {file_path} 失败: {result[1]}"
                            self.errors.append((file_path, result[1]))
                            if error_callback:
                                error_callback(file_path, result[1])
                            print(error_msg)
                except Exception as e:
                    error_msg = f"处理文档 {file_path} 失败: {str(e)}"
                    with self.lock:
                        self.errors.append((file_path, str(e)))
                        if error_callback:
                            error_callback(file_path, str(e))
                    print(error_msg)
    
    def process_with_output_dir_in_threads(self, format_profile: Dict[str, Any],
                                          output_dir: str,
                                          enable_numbering: bool = True,
                                          enable_toc: bool = True,
                                          thread_count: int = 4,
                                          progress_callback: Callable[[int, int], None] = None,
                                          error_callback: Callable[[str, str], None] = None):
        """多线程处理文档并保存到指定目录
        
        Args:
            format_profile: 格式化配置
            output_dir: 输出目录
            enable_numbering: 是否启用章节编号
            enable_toc: 是否生成目录
            thread_count: 线程数量
            progress_callback: 进度回调函数
            error_callback: 错误回调函数
        """
        # 确保输出目录存在
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 使用线程池执行器
        with concurrent.futures.ThreadPoolExecutor(max_workers=thread_count) as executor:
            # 提交所有任务
            future_to_file = {}
            for file_path in self.file_paths:
                # 生成输出路径
                file_name = os.path.basename(file_path)
                output_path = os.path.join(output_dir, file_name)
                future = executor.submit(self._process_single_document, file_path, format_profile, 
                                         enable_numbering, output_path=output_path)
                future_to_file[future] = file_path
            
            # 处理结果
            for future in concurrent.futures.as_completed(future_to_file):
                file_path = future_to_file[future]
                try:
                    result = future.result()
                    with self.lock:
                        if result is True:
                            self.processed_count += 1
                            if progress_callback:
                                progress_callback(self.processed_count, self.total_count)
                        else:
                            error_msg = f"处理文档 {file_path} 失败: {result[1]}"
                            self.errors.append((file_path, result[1]))
                            if error_callback:
                                error_callback(file_path, result[1])
                            print(error_msg)
                except Exception as e:
                    error_msg = f"处理文档 {file_path} 失败: {str(e)}"
                    with self.lock:
                        self.errors.append((file_path, str(e)))
                        if error_callback:
                            error_callback(file_path, str(e))
                    print(error_msg)