import os
import re
from typing import Optional, List, Tuple, Dict
from datetime import datetime
import logging

logger = logging.getLogger(__name__)

class FileSelector:
    """文件选择器，用于选择最新版本的文件"""
    
    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        
    def select_target_file(self) -> Optional[str]:
        """选择最新的门店分货明细文件（修改时间最新）"""
        # 只匹配包含"门店分货"的文件，排除已增强的文件
        files = []
        for filename in os.listdir(self.base_dir):
            if filename.startswith('.~'):
                continue
            if not (filename.endswith('.xls') or filename.endswith('.xlsx')):
                continue
            if "门店分货" in filename and "_增强" not in filename:
                file_path = os.path.join(self.base_dir, filename)
                mtime = os.path.getmtime(file_path)
                files.append((filename, mtime))
        
        if not files:
            logger.warning("未找到门店分货明细文件")
            return None
            
        # 按修改时间排序，选择最新的
        sorted_files = sorted(files, key=lambda x: x[1], reverse=True)
        selected_file = sorted_files[0][0]
        logger.info(f"选择目标文件: {selected_file} (修改时间: {datetime.fromtimestamp(sorted_files[0][1]).strftime('%Y-%m-%d %H:%M:%S')})")
        return os.path.join(self.base_dir, selected_file)
    
    def select_customer_target_file(self) -> Optional[str]:
        """选择最新的客户分货明细文件（修改时间最新）"""
        # 只匹配包含"客户分货"的文件，排除已增强的文件
        files = []
        for filename in os.listdir(self.base_dir):
            if filename.startswith('.~'):
                continue
            if not (filename.endswith('.xls') or filename.endswith('.xlsx')):
                continue
            if "客户分货" in filename and "_增强" not in filename:
                file_path = os.path.join(self.base_dir, filename)
                mtime = os.path.getmtime(file_path)
                files.append((filename, mtime))
        
        if not files:
            logger.warning("未找到客户分货明细文件")
            return None
            
        # 按修改时间排序，选择最新的
        sorted_files = sorted(files, key=lambda x: x[1], reverse=True)
        selected_file = sorted_files[0][0]
        logger.info(f"选择客户分货文件: {selected_file} (修改时间: {datetime.fromtimestamp(sorted_files[0][1]).strftime('%Y-%m-%d %H:%M:%S')})")
        return os.path.join(self.base_dir, selected_file)
    
    def select_product_mapping_file(self) -> Optional[str]:
        """选择最新的商品映射文件（日期最新）"""
        pattern = r"太力商品映射-(\d{8})"
        files = self._get_matching_files(pattern, r"-(\d{8})")
        
        if not files:
            logger.warning("未找到商品映射文件")
            return None
            
        # 按日期排序，选择最新的
        sorted_files = sorted(files, key=lambda x: x[1], reverse=True)
        selected_file = sorted_files[0][0]
        logger.info(f"选择商品映射文件: {selected_file} (日期: {sorted_files[0][1]})")
        return os.path.join(self.base_dir, selected_file)
    
    def select_store_mapping_file(self) -> Optional[str]:
        """选择门店对应表文件"""
        files = [f for f in os.listdir(self.base_dir) 
                if "太力门店-本地门店对应表" in f and 
                not f.startswith('.~') and  # 排除临时文件
                (f.endswith('.xls') or f.endswith('.xlsx'))]
        
        if not files:
            logger.warning("未找到门店对应表文件")
            return None
            
        # 如果有多个，选择修改时间最新的
        if len(files) > 1:
            files_with_time = [(f, os.path.getmtime(os.path.join(self.base_dir, f))) 
                              for f in files]
            files_with_time.sort(key=lambda x: x[1], reverse=True)
            selected_file = files_with_time[0][0]
        else:
            selected_file = files[0]
            
        logger.info(f"选择门店对应表文件: {selected_file}")
        return os.path.join(self.base_dir, selected_file)
    
    def select_sales_analysis_file(self) -> Optional[str]:
        """选择最新的热销分析文件（日期最新）"""
        pattern = r"热销商品分析\(门店\+商品sku维度\)-(\d{8})"
        files = self._get_matching_files(pattern, r"-(\d{8})")
        
        if not files:
            logger.warning("未找到热销分析文件")
            return None
            
        # 按日期排序，选择最新的
        sorted_files = sorted(files, key=lambda x: x[1], reverse=True)
        selected_file = sorted_files[0][0]
        logger.info(f"选择热销分析文件: {selected_file} (日期: {sorted_files[0][1]})")
        return os.path.join(self.base_dir, selected_file)
    
    def select_channel_stores_file(self) -> Optional[str]:
        """选择渠道门店列表文件"""
        files = [f for f in os.listdir(self.base_dir) 
                if "渠道门店列表" in f and 
                not f.startswith('.~') and
                (f.endswith('.xls') or f.endswith('.xlsx'))]
        
        if files:
            logger.info(f"选择渠道门店列表文件: {files[0]}")
            return os.path.join(self.base_dir, files[0])
        else:
            logger.warning("未找到渠道门店列表文件")
            return None
    
    def _get_matching_files(self, name_pattern: str, extract_pattern: str) -> List[Tuple[str, str]]:
        """获取匹配特定模式的文件列表"""
        matching_files = []
        
        try:
            for filename in os.listdir(self.base_dir):
                # 排除临时文件
                if filename.startswith('.~'):
                    continue
                if not (filename.endswith('.xls') or filename.endswith('.xlsx')):
                    continue
                    
                if re.search(name_pattern, filename):
                    match = re.search(extract_pattern, filename)
                    if match:
                        matching_files.append((filename, match.group(1)))
        except Exception as e:
            logger.error(f"读取文件夹失败: {e}")
            
        return matching_files
    
    def select_all_files(self) -> dict:
        """选择所有需要的文件"""
        files = {
            "target": self.select_target_file(),
            "product_mapping": self.select_product_mapping_file(),
            "store_mapping": self.select_store_mapping_file(),
            "sales_analysis": self.select_sales_analysis_file()
        }
        
        # 检查必要文件（store_mapping可选）
        essential_files = ["target", "product_mapping", "sales_analysis"]
        missing_essential = [k for k in essential_files if files[k] is None]
        
        if missing_essential:
            logger.error(f"缺少必要文件: {missing_essential}")
            raise FileNotFoundError(f"缺少必要文件: {missing_essential}")
        
        # 如果没有门店对应表，警告但继续
        if files["store_mapping"] is None:
            logger.warning("未找到门店对应表，将使用原始门店名称进行匹配")
            
        return files
    
    def select_all_customer_files(self) -> Dict[str, Optional[str]]:
        """选择所有客户处理所需文件"""
        files = {
            "customer_target": self.select_customer_target_file(),
            "product_mapping": self.select_product_mapping_file(),
            "sales_analysis": self.select_sales_analysis_file(),
            "channel_stores": self.select_channel_stores_file()
        }
        
        if not files["customer_target"]:
            raise FileNotFoundError("未找到客户分货明细文件")
        if not files["product_mapping"]:
            raise FileNotFoundError("未找到商品映射文件")
        if not files["sales_analysis"]:
            raise FileNotFoundError("未找到热销分析文件")
        if not files["channel_stores"]:
            raise FileNotFoundError("未找到渠道门店列表文件")
            
        return files