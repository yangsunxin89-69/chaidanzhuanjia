import os
from datetime import datetime

# 基础配置
BASE_DIR = os.path.expanduser("~/Desktop/拆弹专家")

# 文件名模式
FILE_PATTERNS = {
    "target": "分货导出-太力商城门店分货明细",
    "customer_target": "分货导出-太力商城客户分货明细",
    "product_mapping": "太力商品映射",
    "store_mapping": "太力门店-本地门店对应表",
    "sales_analysis": "热销商品分析(门店+商品sku维度)",
    "channel_stores": "渠道门店列表"
}

# 列映射配置
COLUMN_MAPPING = {
    "target": {
        "store_name": "A",
        "model": "E", 
        "color": "G",
        "new_columns_start": "M"
    },
    "customer_target": {
        "model": "C",
        "color": "E",
        "new_columns_start": "K"
    },
    "product_mapping": {
        "taili_product_name": "B",
        "taili_spec": "C",
        "local_sku_id": "H"
    },
    "store_mapping": {
        "taili_store": "A",
        "local_store": "B"  # 待确认
    },
    "sales_analysis": {
        "store_name": "D",
        "sales_volume": "J",
        "inventory_sales_ratio": "V",
        "stock_total": "S"
    }
}

# 新增列配置
NEW_COLUMNS = {
    "M": "sku_id",
    "N": "销量",
    "O": "库销比",
    "P": "现货合计"
}

# 客户文件新增列配置
CUSTOMER_NEW_COLUMNS = {
    "K": "sku_id",
    "L": "销量",
    "M": "库销比",
    "N": "现货合计"
}

# 日志配置
LOG_CONFIG = {
    "level": "INFO",
    "format": "%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    "date_format": "%Y-%m-%d %H:%M:%S",
    "file": "excel_processor.log"
}

# 输出配置
OUTPUT_CONFIG = {
    "suffix": "_增强",
    "date_format": "%Y%m%d_%H%M%S"
}

# 性能配置
PERFORMANCE_CONFIG = {
    "chunk_size": 1000,  # 批处理大小
    "max_rows_warning": 5000  # 超过此行数显示警告
}