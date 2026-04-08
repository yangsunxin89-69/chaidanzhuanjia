import pandas as pd
import numpy as np
import logging
import warnings
from typing import Dict, Any, Optional, Tuple

# 忽略openpyxl的样式警告
warnings.filterwarnings('ignore', message='Workbook contains no default style')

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
    
    @staticmethod
    def format_sku_id(sku_value):
        """统一格式化SKU ID，处理各种数据类型"""
        if pd.isna(sku_value):
            return ""
        # 如果是浮点数类型（如470881.0），先转int去掉.0，再转字符串
        if isinstance(sku_value, float):
            try:
                return str(int(sku_value))
            except:
                return str(sku_value)
        # 其他情况直接转字符串
        return str(sku_value)
    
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
                    sku_id = self.format_sku_id(match.iloc[0, 7])  # H列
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
                
                # 将销售表的SKU列转换为字符串，使用统一的格式化方法
                sales_df['sku_str'] = sales_df[sku_column].apply(self.format_sku_id)
                
                # 确保当前SKU也使用统一的格式化
                sku_id_str = self.format_sku_id(sku_id)
                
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


class CustomerDataMatcher(DataMatcher):
    """客户数据匹配器，用于处理客户分货明细的聚合逻辑"""
    
    def __init__(self):
        super().__init__()
        self.channel_stores = []
        self.statistical_days = None
        self.total_stores_in_sales = 0  # 销售数据中的总门店数
        self.excluded_stores = set()  # 被剔除的门店
        self.included_stores = set()  # 参与统计的门店
        self.store_coverage_analyzed = False  # 是否已分析门店覆盖
        
    def load_channel_stores(self, channel_stores_path: str):
        """加载渠道门店列表"""
        try:
            channel_df = pd.read_excel(channel_stores_path, header=None)
            # 读取A列所有门店名称
            self.channel_stores = channel_df.iloc[:, 0].dropna().astype(str).tolist()
            logger.info(f"加载渠道门店列表: {len(self.channel_stores)} 个门店")
            
            # 输出前5个门店作为示例
            if self.channel_stores:
                logger.info("渠道门店示例（前5个）：")
                for store in self.channel_stores[:5]:
                    logger.info(f"  - {store}")
        except Exception as e:
            logger.error(f"加载渠道门店列表失败: {e}")
            self.channel_stores = []
    
    def calculate_statistical_days(self):
        """计算统计天数"""
        if self.sales_analysis_df is None:
            return None
            
        try:
            # 查找非零库销比的数据来反推统计天数
            # 库销比在V列（索引21）, 销量在J列（索引9）, 现货合计在S列（索引18）
            for idx, row in self.sales_analysis_df.iterrows():
                try:
                    inventory_ratio = float(row.iloc[21]) if len(row) > 21 else 0
                    sales_volume = float(row.iloc[9]) if len(row) > 9 else 0
                    stock_total = float(row.iloc[18]) if len(row) > 18 else 0
                    
                    # 找到一个有效的库销比数据
                    if inventory_ratio > 0 and sales_volume > 0 and stock_total > 0:
                        # 统计天数 = 销量 / 现货合计 * 库销比
                        self.statistical_days = (sales_volume / stock_total) * inventory_ratio
                        logger.info(f"计算得出统计天数: {self.statistical_days:.2f} 天")
                        return self.statistical_days
                except (ValueError, ZeroDivisionError):
                    continue
                    
            # 如果找不到有效数据，使用默认值
            self.statistical_days = 30  # 默认30天
            logger.warning(f"未能从数据中计算统计天数，使用默认值: {self.statistical_days} 天")
            
        except Exception as e:
            logger.error(f"计算统计天数失败: {e}")
            self.statistical_days = 30
            
        return self.statistical_days
    
    def analyze_store_coverage(self):
        """分析门店覆盖情况"""
        if self.store_coverage_analyzed or self.sales_analysis_df is None:
            return
            
        try:
            # 获取销售数据中所有唯一门店（D列，索引3）
            all_stores_in_sales = self.sales_analysis_df.iloc[:, 3].dropna().astype(str).unique()
            self.total_stores_in_sales = len(all_stores_in_sales)
            
            # 分析哪些门店被包含和剔除
            for store in all_stores_in_sales:
                if store in self.channel_stores:
                    self.included_stores.add(store)
                else:
                    self.excluded_stores.add(store)
            
            # 计算覆盖率
            coverage_rate = (len(self.included_stores) / self.total_stores_in_sales * 100) if self.total_stores_in_sales > 0 else 0
            
            # 输出统计日志
            logger.info("="*50)
            logger.info("门店覆盖分析:")
            logger.info(f"  - 销售数据总门店数: {self.total_stores_in_sales}")
            logger.info(f"  - 渠道门店数: {len(self.channel_stores)}")
            logger.info(f"  - 实际匹配到的渠道门店: {len(self.included_stores)}")
            logger.info(f"  - 剔除非渠道门店: {len(self.excluded_stores)}")
            logger.info(f"  - 覆盖率: {coverage_rate:.1f}%")
            
            # 输出部分被剔除的门店示例
            if self.excluded_stores:
                logger.info("被剔除的门店示例（前5个）：")
                for store in list(self.excluded_stores)[:5]:
                    logger.info(f"    - {store}")
            
            logger.info("="*50)
            
            self.store_coverage_analyzed = True
            
        except Exception as e:
            logger.error(f"分析门店覆盖失败: {e}")
    
    def match_aggregated_sales_data(self, sku_id: str, row_number: int) -> Tuple[str, str, str]:
        """
        匹配并聚合渠道门店的销售数据
        
        Args:
            sku_id: SKU ID
            row_number: Excel行号
        
        Returns:
            (销量总和, 库销比, 现货总和) 的元组
        """
        # 首次调用时进行门店覆盖分析
        if not self.store_coverage_analyzed:
            self.analyze_store_coverage()
        
        if sku_id == "未匹配":
            return ("未匹配", "未匹配", "未匹配")
            
        if not self.channel_stores:
            logger.warning(f"渠道门店列表为空 (行{row_number})")
            return ("未匹配", "未匹配", "未匹配")
            
        try:
            # 确保统计天数已计算
            if self.statistical_days is None:
                self.calculate_statistical_days()
                
            sales_df = self.sales_analysis_df.copy()
            
            # 查找SKU列
            sku_column = None
            for col in sales_df.columns:
                if 'sku' in col.lower() or 'SKU' in col:
                    sku_column = col
                    break
                    
            if sku_column is None:
                logger.warning("未找到SKU列，尝试使用默认位置")
                sku_column = sales_df.columns[5] if len(sales_df.columns) > 5 else None
                
            if sku_column:
                # SKU数据类型转换，使用父类的统一格式化方法
                sales_df['sku_str'] = sales_df[sku_column].apply(self.format_sku_id)
                sku_id_str = self.format_sku_id(sku_id)
                
                # 筛选渠道门店和SKU
                # D列（索引3）：门店名称
                mask = (sales_df.iloc[:, 3].astype(str).isin(self.channel_stores)) & \
                       (sales_df['sku_str'] == sku_id_str)
                
                matches = sales_df[mask]
                
                if not matches.empty:
                    # 聚合数据
                    total_sales = 0
                    total_stock = 0
                    matched_stores = set()  # 记录匹配到的门店
                    
                    for _, row in matches.iterrows():
                        # 记录匹配到的门店
                        store_name = str(row.iloc[3]) if len(row) > 3 else ""
                        matched_stores.add(store_name)
                        
                        # J列（索引9）：销量
                        # S列（索引18）：现货合计
                        try:
                            sales = float(row.iloc[9]) if len(row) > 9 else 0
                            stock = float(row.iloc[18]) if len(row) > 18 else 0
                            total_sales += sales
                            total_stock += stock
                        except (ValueError, TypeError):
                            continue
                    
                    # 输出统计日志（仅对有效数据）
                    if total_sales > 0 or total_stock > 0:
                        logger.debug(f"处理SKU {sku_id} (行{row_number}): 在{len(matched_stores)}个渠道门店找到数据")
                    
                    # 计算库销比
                    if total_sales > 0:
                        inventory_ratio = (total_stock / total_sales) * self.statistical_days
                        inventory_ratio_str = f"{inventory_ratio:.4f}"
                    else:
                        inventory_ratio_str = "-" if total_stock > 0 else "0.0000"
                    
                    return (str(int(total_sales)), inventory_ratio_str, str(int(total_stock)))
                    
            # 未找到匹配数据
            self.unmatched_records["sales"].append({
                "row": row_number,
                "sku_id": sku_id,
                "reason": "渠道门店销售数据未找到"
            })
            return ("未匹配", "未匹配", "未匹配")
            
        except Exception as e:
            logger.error(f"匹配聚合销售数据失败 (行{row_number}): {e}")
            return ("未匹配", "未匹配", "未匹配")
    
    def get_store_statistics(self) -> Dict[str, Any]:
        """获取门店统计信息"""
        return {
            "total_stores_in_sales": self.total_stores_in_sales,
            "channel_stores_count": len(self.channel_stores),
            "included_stores_count": len(self.included_stores),
            "excluded_stores_count": len(self.excluded_stores),
            "coverage_rate": (len(self.included_stores) / self.total_stores_in_sales * 100) if self.total_stores_in_sales > 0 else 0
        }