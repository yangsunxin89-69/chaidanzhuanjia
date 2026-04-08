import pandas as pd
import numpy as np
from datetime import datetime
import logging
import os
from typing import Dict, Any

from config import NEW_COLUMNS, CUSTOMER_NEW_COLUMNS, OUTPUT_CONFIG, PERFORMANCE_CONFIG
from data_matcher import DataMatcher, CustomerDataMatcher
from excel_handler import create_handler

logger = logging.getLogger(__name__)

class ExcelProcessor:
    """Excel处理器，负责读取、处理和保存Excel文件"""
    
    def __init__(self, target_file: str, reference_files: Dict[str, str]):
        self.target_file = target_file
        self.reference_files = reference_files
        self.matcher = DataMatcher()
        self.handler = None
        self.target_df = None
        self.is_xls = target_file.lower().endswith('.xls')
        self.stats = {
            "total_rows": 0,
            "sku_matched": 0,
            "sales_matched": 0,
            "processing_time": 0
        }
    
    def process(self) -> str:
        """主处理流程"""
        start_time = datetime.now()
        
        try:
            # 1. 加载参考数据
            logger.info("=== 开始处理 ===")
            logger.info(f"目标文件: {self.target_file}")
            logger.info(f"文件格式: {'.xls' if self.is_xls else '.xlsx'}")
            self._load_reference_data()
            
            # 2. 加载目标文件
            self._load_target_file()
            
            # 3. 处理数据
            self._process_data()
            
            # 4. 保存文件
            output_file = self._save_file()
            
            # 记录处理时间
            self.stats["processing_time"] = (datetime.now() - start_time).total_seconds()
            
            # 5. 输出统计信息
            self._print_statistics()
            
            logger.info(f"=== 处理完成，输出文件: {output_file} ===")
            return output_file
            
        except Exception as e:
            logger.error(f"处理失败: {e}")
            raise
    
    def _load_reference_data(self):
        """加载参考数据"""
        logger.info("加载参考数据...")
        self.matcher.load_reference_data(
            self.reference_files["product_mapping"],
            self.reference_files.get("store_mapping"),  # 可选
            self.reference_files["sales_analysis"]
        )
    
    def _load_target_file(self):
        """加载目标Excel文件"""
        logger.info(f"加载目标文件: {self.target_file}")
        
        # 创建合适的处理器
        self.handler = create_handler(self.target_file)
        self.handler.load()
        
        # 获取数据作为DataFrame（第3行是标题，索引为2）
        self.target_df = self.handler.get_sheet_data(header_row=2)
        self.stats["total_rows"] = len(self.target_df)
        
        # 如果行数过多，显示警告
        if self.stats["total_rows"] > PERFORMANCE_CONFIG["max_rows_warning"]:
            logger.warning(f"文件包含 {self.stats['total_rows']} 行，处理可能需要较长时间")
        
        logger.info(f"目标文件包含 {self.stats['total_rows']} 行数据")
    
    def _process_data(self):
        """处理数据并填充新列"""
        logger.info("开始处理数据...")
        
        # 1. 设置标题（第3行，索引为2）
        self._set_headers()
        
        # 2. 逐行处理数据（从第4行开始，索引为3）
        for idx in range(len(self.target_df)):
            excel_row = idx + 3  # Excel行索引（数据从第4行开始，索引3）
            
            if idx % 100 == 0 and idx > 0:
                logger.info(f"已处理 {idx}/{self.stats['total_rows']} 行")
            
            try:
                # 获取当前行数据
                row_data = self.target_df.iloc[idx]
                
                # 获取必要字段（使用列索引，A=0, E=4, G=6）
                store_name = str(row_data.iloc[0]) if pd.notna(row_data.iloc[0]) else ""
                model = str(row_data.iloc[4]) if pd.notna(row_data.iloc[4]) else ""
                color = str(row_data.iloc[6]) if pd.notna(row_data.iloc[6]) else ""
                
                # 匹配SKU ID
                sku_id = self.matcher.match_sku_id(model, color, excel_row + 1)  # 传递Excel行号（1-based）
                if sku_id != "未匹配":
                    self.stats["sku_matched"] += 1
                
                # 匹配销售数据
                sales_volume, inventory_ratio, stock_total = self.matcher.match_sales_data(
                    store_name, sku_id, excel_row + 1  # 传递Excel行号（1-based）
                )
                if sales_volume != "未匹配":
                    self.stats["sales_matched"] += 1
                
                # 填充数据到Excel
                self._fill_row_data(excel_row, sku_id, sales_volume, inventory_ratio, stock_total)
                
            except Exception as e:
                logger.error(f"处理第 {excel_row + 1} 行时出错: {e}")
                # 填充错误标记
                self._fill_row_data(excel_row, "错误", "错误", "错误", "错误")
        
        logger.info("数据处理完成")
    
    def _set_headers(self):
        """设置新列的标题（第3行，索引为2）"""
        logger.info("设置列标题...")
        
        # 创建标题样式（蓝色背景#00D1FF）
        header_style = self.handler.create_header_style()
        
        # 设置M3、N3、O3、P3的标题和格式
        col_indices = {'M': 12, 'N': 13, 'O': 14, 'P': 15}
        for col_letter, header_text in NEW_COLUMNS.items():
            col_idx = col_indices[col_letter]
            self.handler.set_cell_value(2, col_idx, header_text, header_style)
            # 设置列宽为3.5厘米
            self.handler.set_column_width(col_idx, 3.5)
    
    def _fill_row_data(self, row_idx: int, sku_id: str, sales_volume: str, 
                      inventory_ratio: str, stock_total: str):
        """填充一行数据（row_idx是0-based索引）"""
        # 创建黄色填充样式
        yellow_style = self.handler.create_yellow_style()
        # 创建正常样式（宋体13号，居中）
        normal_style = self.handler.create_normal_style()
        
        # 列索引：M=12, N=13, O=14, P=15
        values = [
            (12, sku_id, sku_id == "未匹配"),
            (13, sales_volume, sales_volume == "未匹配"),
            (14, inventory_ratio, inventory_ratio == "未匹配"),
            (15, stock_total, stock_total == "未匹配")
        ]
        
        for col_idx, value, needs_highlight in values:
            if needs_highlight:
                self.handler.set_cell_value(row_idx, col_idx, value, yellow_style)
            else:
                self.handler.set_cell_value(row_idx, col_idx, value, normal_style)
    
    def _save_file(self) -> str:
        """保存处理后的文件"""
        # 生成输出文件名（保持原格式）
        base_name = os.path.basename(self.target_file)
        name_without_ext = os.path.splitext(base_name)[0]
        ext = '.xls' if self.is_xls else '.xlsx'
        timestamp = datetime.now().strftime(OUTPUT_CONFIG["date_format"])
        output_name = f"{name_without_ext}{OUTPUT_CONFIG['suffix']}_{timestamp}{ext}"
        output_path = os.path.join(os.path.dirname(self.target_file), output_name)
        
        # 保存文件
        logger.info(f"保存文件: {output_path}")
        self.handler.save(output_path)
        
        return output_path
    
    def _print_statistics(self):
        """打印处理统计信息"""
        unmatched_summary = self.matcher.get_unmatched_summary()
        
        print("\n" + "="*60)
        print("处理统计")
        print("="*60)
        print(f"文件格式: {'.xls' if self.is_xls else '.xlsx'}")
        print(f"总行数: {self.stats['total_rows']}")
        print(f"SKU匹配成功: {self.stats['sku_matched']} / {self.stats['total_rows']}")
        print(f"销售数据匹配成功: {self.stats['sales_matched']} / {self.stats['total_rows']}")
        print(f"SKU未匹配: {unmatched_summary['sku_unmatched']}")
        print(f"销售数据未匹配: {unmatched_summary['sales_unmatched']}")
        print(f"处理时间: {self.stats['processing_time']:.2f} 秒")
        print("="*60)
        
        # 输出部分未匹配记录示例
        if unmatched_summary['sku_unmatched'] > 0:
            print("\nSKU未匹配示例（前5条）:")
            for record in unmatched_summary['details']['sku'][:5]:
                print(f"  行{record['row']}: 机型={record['model']}, 颜色={record['color']}")
        
        if unmatched_summary['sales_unmatched'] > 0:
            print("\n销售数据未匹配示例（前5条）:")
            for record in unmatched_summary['details']['sales'][:5]:
                print(f"  行{record['row']}: 门店={record['store']}, 原因={record['reason']}")


class CustomerExcelProcessor(ExcelProcessor):
    """客户分货Excel处理器"""
    
    def __init__(self, target_file: str, reference_files: Dict[str, str]):
        """初始化客户处理器"""
        # 注意：这里不调用父类__init__，因为需要使用不同的matcher
        self.target_file = target_file
        self.reference_files = reference_files
        self.matcher = CustomerDataMatcher()  # 使用客户数据匹配器
        self.handler = None
        self.target_df = None
        self.is_xls = target_file.lower().endswith('.xls')
        self.stats = {
            "total_rows": 0,
            "sku_matched": 0,
            "sales_matched": 0,
            "processing_time": 0
        }
    
    def _load_reference_data(self):
        """加载参考数据（包括渠道门店列表）"""
        logger.info("加载参考数据...")
        self.matcher.load_reference_data(
            self.reference_files["product_mapping"],
            None,  # 客户文件不需要门店对应表
            self.reference_files["sales_analysis"]
        )
        
        # 加载渠道门店列表
        if "channel_stores" in self.reference_files:
            self.matcher.load_channel_stores(self.reference_files["channel_stores"])
    
    def _process_data(self):
        """处理数据（客户文件专用）"""
        logger.info("开始处理客户分货数据...")
        
        self._set_headers()
        
        for idx in range(len(self.target_df)):
            excel_row = idx + 3  # 数据从第4行开始
            
            if idx % 100 == 0 and idx > 0:
                logger.info(f"已处理 {idx}/{self.stats['total_rows']} 行")
            
            try:
                row_data = self.target_df.iloc[idx]
                
                # 客户文件：机型在C列（索引2），颜色在E列（索引4）
                model = str(row_data.iloc[2]) if pd.notna(row_data.iloc[2]) else ""
                color = str(row_data.iloc[4]) if pd.notna(row_data.iloc[4]) else ""
                
                # 匹配SKU ID
                sku_id = self.matcher.match_sku_id(model, color, excel_row + 1)
                if sku_id != "未匹配":
                    self.stats["sku_matched"] += 1
                
                # 匹配聚合的销售数据
                sales_volume, inventory_ratio, stock_total = self.matcher.match_aggregated_sales_data(
                    sku_id, excel_row + 1
                )
                if sales_volume != "未匹配":
                    self.stats["sales_matched"] += 1
                
                # 填充数据到Excel
                self._fill_row_data(excel_row, sku_id, sales_volume, inventory_ratio, stock_total)
                
            except Exception as e:
                logger.error(f"处理第 {excel_row + 1} 行时出错: {e}")
                self._fill_row_data(excel_row, "错误", "错误", "错误", "错误")
        
        logger.info("客户数据处理完成")
    
    def _set_headers(self):
        """设置新列的标题（K-N列）"""
        logger.info("设置客户文件列标题...")
        
        # 创建标题样式（蓝色背景#00D1FF）
        header_style = self.handler.create_header_style()
        
        # 客户文件：K-N列对应索引10-13
        col_indices = {'K': 10, 'L': 11, 'M': 12, 'N': 13}
        for col_letter, header_text in CUSTOMER_NEW_COLUMNS.items():
            col_idx = col_indices[col_letter]
            self.handler.set_cell_value(2, col_idx, header_text, header_style)
            # 设置列宽为3.5厘米
            self.handler.set_column_width(col_idx, 3.5)
    
    def _fill_row_data(self, row_idx: int, sku_id: str, sales_volume: str, 
                      inventory_ratio: str, stock_total: str):
        """填充一行数据（客户文件：K-N列）"""
        yellow_style = self.handler.create_yellow_style()
        normal_style = self.handler.create_normal_style()
        
        # 客户文件列索引：K=10, L=11, M=12, N=13
        values = [
            (10, sku_id, sku_id == "未匹配"),
            (11, sales_volume, sales_volume == "未匹配"),
            (12, inventory_ratio, inventory_ratio == "未匹配"),
            (13, stock_total, stock_total == "未匹配")
        ]
        
        for col_idx, value, needs_highlight in values:
            if needs_highlight:
                self.handler.set_cell_value(row_idx, col_idx, value, yellow_style)
            else:
                self.handler.set_cell_value(row_idx, col_idx, value, normal_style)
    
    def _print_statistics(self):
        """打印处理统计信息（客户专用）"""
        unmatched_summary = self.matcher.get_unmatched_summary()
        store_stats = self.matcher.get_store_statistics() if hasattr(self.matcher, 'get_store_statistics') else {}
        
        print("\n" + "="*60)
        print("客户分货处理统计")
        print("="*60)
        print(f"文件格式: {'.xls' if self.is_xls else '.xlsx'}")
        print(f"总行数: {self.stats['total_rows']}")
        print(f"SKU匹配成功: {self.stats['sku_matched']} / {self.stats['total_rows']}")
        print(f"销售数据匹配成功: {self.stats['sales_matched']} / {self.stats['total_rows']}")
        print(f"SKU未匹配: {unmatched_summary['sku_unmatched']}")
        print(f"销售数据未匹配: {unmatched_summary['sales_unmatched']}")
        print(f"处理时间: {self.stats['processing_time']:.2f} 秒")
        
        # 输出统计天数
        if hasattr(self.matcher, 'statistical_days') and self.matcher.statistical_days:
            print(f"统计天数: {self.matcher.statistical_days:.2f} 天")
        
        # 输出门店统计
        if store_stats:
            print("\n门店统计:")
            print(f"  - 销售数据总门店数: {store_stats.get('total_stores_in_sales', 0)}")
            print(f"  - 渠道门店数: {store_stats.get('channel_stores_count', 0)}")
            print(f"  - 实际参与统计门店: {store_stats.get('included_stores_count', 0)}")
            print(f"  - 剔除非渠道门店: {store_stats.get('excluded_stores_count', 0)}")
            print(f"  - 覆盖率: {store_stats.get('coverage_rate', 0):.1f}%")
        
        print("="*60)
        
        if unmatched_summary['sku_unmatched'] > 0:
            print("\nSKU未匹配示例（前5条）:")
            for record in unmatched_summary['details']['sku'][:5]:
                print(f"  行{record['row']}: 机型={record['model']}, 颜色={record['color']}")
        
        if unmatched_summary['sales_unmatched'] > 0:
            print("\n销售数据未匹配示例（前5条）:")
            for record in unmatched_summary['details']['sales'][:5]:
                if 'sku_id' in record:
                    print(f"  行{record['row']}: SKU={record['sku_id']}, 原因={record['reason']}")
                else:
                    print(f"  行{record['row']}: 原因={record['reason']}")