import pandas as pd
import numpy as np
import logging
from typing import Dict, Any, Optional, Tuple

logger = logging.getLogger(__name__)

class DataMatcher:
    """数据匹配器，负责SKU和销售数据的匹配逻辑"""
    
    def __init__(self):
        self.product_mapping_df = None
        self.store_mapping_df = None
        self.sales_analysis_df = None
        self.unmatched_records = {
            "sku": [],
            "sales": []
        }
    
    def load_reference_data(self, product_mapping_path: str, 
                           store_mapping_path: Optional[str], 
                           sales_analysis_path: str):
        """加载所有参考数据表"""
        try:
            # 加载商品映射表
            self.product_mapping_df = pd.read_excel(product_mapping_path)
            logger.info(f"加载商品映射表: {len(self.product_mapping_df)} 行")
            
            # 加载门店对应表（可选）
            if store_mapping_path:
                self.store_mapping_df = pd.read_excel(store_mapping_path)
                logger.info(f"加载门店对应表: {len(self.store_mapping_df)} 行")
            else:
                logger.warning("未提供门店对应表，将使用原始门店名称")
                self.store_mapping_df = None
            
            # 加载热销分析表
            self.sales_analysis_df = pd.read_excel(sales_analysis_path)
            logger.info(f"加载热销分析表: {len(self.sales_analysis_df)} 行")
            
        except Exception as e:
            logger.error(f"加载参考数据失败: {e}")
            raise
    
    def match_sku_id(self, model: str, color: str, row_number: int) -> str:
        """
        根据机型和颜色匹配SKU ID
        
        Args:
            model: 机型（E列）
            color: 颜色（G列）
            row_number: Excel行号（用于记录未匹配）
        
        Returns:
            匹配到的SKU ID，未匹配返回"未匹配"
        """
        if self.product_mapping_df is None:
            return "未匹配"
        
        try:
            # 组合匹配键
            search_key = f"{model}{color}"
            
            # 在商品映射表中查找（B列+C列）
            # 假设列名为默认的列号或实际列名
            product_mapping = self.product_mapping_df.copy()
            
            # 获取实际的列名或使用索引
            if len(product_mapping.columns) > 7:  # 至少有H列
                # B列（索引1）：太力商品名称
                # C列（索引2）：太力规格  
                # H列（索引7）：本地sku_id
                product_mapping['combined_key'] = (
                    product_mapping.iloc[:, 1].astype(str) + 
                    product_mapping.iloc[:, 2].astype(str)
                )
                
                # 严格匹配
                match = product_mapping[product_mapping['combined_key'] == search_key]
                
                if not match.empty:
                    sku_id = str(match.iloc[0, 7])  # H列
                    return sku_id
            
            # 未匹配，记录
            self.unmatched_records["sku"].append({
                "row": row_number,
                "model": model,
                "color": color
            })
            return "未匹配"
            
        except Exception as e:
            logger.error(f"匹配SKU失败 (行{row_number}): {e}")
            return "未匹配"
    
    def match_sales_data(self, store_name: str, sku_id: str, 
                        row_number: int) -> Tuple[str, str, str]:
        """
        匹配销售数据（销量、库销比、现货合计）
        
        Args:
            store_name: 门店名称（A列）
            sku_id: SKU ID（刚匹配到的）
            row_number: Excel行号
        
        Returns:
            (销量, 库销比, 现货合计) 的元组
        """
        # 步骤1：转换门店名称
        local_store = self._get_local_store_name(store_name)
        
        if sku_id == "未匹配":
            return ("未匹配", "未匹配", "未匹配")
        
        try:
            if local_store is None:
                logger.warning(f"未找到门店对应关系: {store_name} (行{row_number})")
                self.unmatched_records["sales"].append({
                    "row": row_number,
                    "store": store_name,
                    "reason": "门店未匹配"
                })
                return ("未匹配", "未匹配", "未匹配")
            
            # 步骤2：在热销分析表中查找
            sales_df = self.sales_analysis_df.copy()
            
            # 查找SKU列（可能有多种列名）
            sku_column = None
            for col in sales_df.columns:
                if 'sku' in col.lower() or 'SKU' in col:
                    sku_column = col
                    break
            
            if sku_column is None:
                # 如果没有明确的SKU列名，尝试使用索引位置
                # 假设SKU在某个固定位置
                logger.warning("未找到SKU列，尝试使用默认位置")
                sku_column = sales_df.columns[5] if len(sales_df.columns) > 5 else None
            
            if sku_column:
                # D列（索引3）：门店名称
                # J列（索引9）：销量
                # V列（索引21）：库销比
                # S列（索引18）：现货合计
                
                # 处理SKU数据类型问题 - 统一转换为字符串
                def to_string_sku(sku_value):
                    """将SKU值转换为字符串，处理各种数据类型"""
                    if pd.isna(sku_value):
                        return ""
                    # 如果是float类型（如470881.0），先转int去掉.0，再转字符串
                    if isinstance(sku_value, float):
                        try:
                            return str(int(sku_value))
                        except:
                            return str(sku_value)
                    # 其他情况直接转字符串
                    return str(sku_value)
                
                # 将销售表的SKU列转换为字符串
                sales_df['sku_str'] = sales_df[sku_column].apply(to_string_sku)
                
                # 确保当前SKU也是字符串
                sku_id_str = str(sku_id) if not pd.isna(sku_id) else ""
                
                # 创建匹配条件
                mask = (sales_df.iloc[:, 3].astype(str) == local_store) & \
                       (sales_df['sku_str'] == sku_id_str)
                
                matches = sales_df[mask]
                
                if not matches.empty:
                    row = matches.iloc[0]
                    sales_volume = str(row.iloc[9]) if len(row) > 9 else "未匹配"
                    inventory_ratio = str(row.iloc[21]) if len(row) > 21 else "未匹配"
                    stock_total = str(row.iloc[18]) if len(row) > 18 else "未匹配"
                    
                    return (sales_volume, inventory_ratio, stock_total)
            
            # 未匹配
            self.unmatched_records["sales"].append({
                "row": row_number,
                "store": store_name,
                "local_store": local_store,
                "sku_id": sku_id,
                "reason": "销售数据未找到"
            })
            return ("未匹配", "未匹配", "未匹配")
            
        except Exception as e:
            logger.error(f"匹配销售数据失败 (行{row_number}): {e}")
            return ("未匹配", "未匹配", "未匹配")
    
    def _get_local_store_name(self, taili_store: str) -> Optional[str]:
        """根据太力门店名称获取本地门店名称"""
        # 如果没有门店对应表，直接返回原始门店名称
        if self.store_mapping_df is None:
            return taili_store
        
        try:
            # A列（索引0）：太力门店名称
            # B列（索引1）：本地门店名称（待确认）
            mask = self.store_mapping_df.iloc[:, 0].astype(str) == taili_store
            matches = self.store_mapping_df[mask]
            
            if not matches.empty:
                # 返回B列的值
                return str(matches.iloc[0, 1]) if len(matches.columns) > 1 else None
                
        except Exception as e:
            logger.error(f"查找本地门店名称失败: {e}")
        
        return None
    
    def get_unmatched_summary(self) -> Dict[str, Any]:
        """获取未匹配记录的汇总"""
        return {
            "sku_unmatched": len(self.unmatched_records["sku"]),
            "sales_unmatched": len(self.unmatched_records["sales"]),
            "details": self.unmatched_records
        }