import os
import shutil
from typing import List, Dict, Any, Optional
from datetime import datetime

class OutputProcessor:
    """输出处理器"""
    
    def __init__(self):
        """初始化处理器"""
        pass
    
    def ensure_output_dir(self, output_dir: str) -> str:
        """确保输出目录存在
        
        Args:
            output_dir: 输出目录路径
            
        Returns:
            str: 确保存在的输出目录路径
        """
        if not output_dir:
            output_dir = os.path.join(os.getcwd(), "output")
        
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        return output_dir
    
    def generate_output_path(self, input_path: str, output_dir: str, 
                           rename_pattern: Optional[str] = None) -> str:
        """生成输出路径
        
        Args:
            input_path: 输入文件路径
            output_dir: 输出目录
            rename_pattern: 重命名模式
            
        Returns:
            str: 输出文件路径
        """
        output_dir = self.ensure_output_dir(output_dir)
        
        if rename_pattern:
            # 生成重命名后的文件名
            base_name = os.path.basename(input_path)
            name, ext = os.path.splitext(base_name)
            
            # 替换模式中的占位符
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            new_name = rename_pattern.replace("{original}", name)
            new_name = new_name.replace("{timestamp}", timestamp)
            new_name = new_name.replace("{ext}", ext)
            
            output_path = os.path.join(output_dir, new_name + ext)
        else:
            # 使用原始文件名
            base_name = os.path.basename(input_path)
            output_path = os.path.join(output_dir, base_name)
        
        # 处理文件名冲突
        if os.path.exists(output_path):
            name, ext = os.path.splitext(output_path)
            counter = 1
            while os.path.exists(f"{name}_{counter}{ext}"):
                counter += 1
            output_path = f"{name}_{counter}{ext}"
        
        return output_path
    
    def copy_to_output(self, input_path: str, output_path: str) -> bool:
        """复制文件到输出目录
        
        Args:
            input_path: 输入文件路径
            output_path: 输出文件路径
            
        Returns:
            bool: 是否复制成功
        """
        try:
            # 确保输出目录存在
            output_dir = os.path.dirname(output_path)
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
            
            shutil.copy2(input_path, output_path)
            return True
        except Exception as e:
            print(f"复制文件失败: {str(e)}")
            return False
    
    def generate_report(self, summary: Dict[str, Any], output_dir: str) -> str:
        """生成处理报告
        
        Args:
            summary: 处理摘要信息
            output_dir: 输出目录
            
        Returns:
            str: 报告文件路径
        """
        report_path = os.path.join(output_dir, f"处理报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write("# Word文档格式化处理报告\n\n")
            f.write(f"处理时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
            f.write(f"总文档数: {summary.get('total_documents', 0)}\n")
            f.write(f"成功处理: {summary.get('processed_documents', 0)}\n")
            f.write(f"处理失败: {summary.get('failed_documents', 0)}\n\n")
            
            if summary.get('errors'):
                f.write("## 失败详情\n")
                for file_path, error in summary['errors']:
                    f.write(f"- {os.path.basename(file_path)}: {error}\n")
            
            f.write("\n## 处理状态\n")
            if summary.get('failed_documents', 0) == 0:
                f.write("所有文档处理成功！\n")
            else:
                success_rate = (summary.get('processed_documents', 0) / summary.get('total_documents', 1)) * 100
                f.write(f"处理成功率: {success_rate:.2f}%\n")
        
        return report_path
    
    def batch_rename_files(self, file_paths: List[str], rename_pattern: str, 
                          output_dir: Optional[str] = None) -> List[str]:
        """批量重命名文件
        
        Args:
            file_paths: 文件路径列表
            rename_pattern: 重命名模式
            output_dir: 输出目录
            
        Returns:
            List[str]: 重命名后的文件路径列表
        """
        renamed_paths = []
        
        for input_path in file_paths:
            output_path = self.generate_output_path(input_path, output_dir or os.path.dirname(input_path), rename_pattern)
            if self.copy_to_output(input_path, output_path):
                renamed_paths.append(output_path)
        
        return renamed_paths
    
    def organize_by_date(self, file_paths: List[str], base_dir: str) -> Dict[str, List[str]]:
        """按日期组织文件
        
        Args:
            file_paths: 文件路径列表
            base_dir: 基础目录
            
        Returns:
            Dict[str, List[str]]: 按日期组织的文件映射
        """
        organized_files = {}
        
        for file_path in file_paths:
            # 获取文件修改日期
            mtime = os.path.getmtime(file_path)
            date_str = datetime.fromtimestamp(mtime).strftime("%Y-%m-%d")
            
            # 创建日期目录
            date_dir = os.path.join(base_dir, date_str)
            date_dir = self.ensure_output_dir(date_dir)
            
            # 复制文件到日期目录
            output_path = os.path.join(date_dir, os.path.basename(file_path))
            if self.copy_to_output(file_path, output_path):
                if date_str not in organized_files:
                    organized_files[date_str] = []
                organized_files[date_str].append(output_path)
        
        return organized_files
    
    def clean_output_dir(self, output_dir: str, keep_days: int = 7) -> int:
        """清理输出目录
        
        Args:
            output_dir: 输出目录
            keep_days: 保留天数
            
        Returns:
            int: 清理的文件数量
        """
        cleaned_count = 0
        
        if not os.path.exists(output_dir):
            return 0
        
        now = datetime.now()
        
        for root, _, files in os.walk(output_dir):
            for file in files:
                file_path = os.path.join(root, file)
                mtime = os.path.getmtime(file_path)
                file_date = datetime.fromtimestamp(mtime)
                
                # 计算文件年龄
                age_days = (now - file_date).days
                
                if age_days > keep_days:
                    try:
                        os.remove(file_path)
                        cleaned_count += 1
                    except Exception as e:
                        print(f"删除文件失败 {file_path}: {str(e)}")
        
        return cleaned_count