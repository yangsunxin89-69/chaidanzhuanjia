#!/usr/bin/env python3
"""
Excel 数据处理 Bot - 太力商城分货数据增强
主程序入口
"""

import sys
import os
import logging
from datetime import datetime

from config import BASE_DIR, LOG_CONFIG
from file_selector import FileSelector
from excel_processor import ExcelProcessor

def setup_logging():
    """设置日志配置"""
    # 创建logs目录
    log_dir = "logs"
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)
    
    # 配置日志
    log_file = os.path.join(log_dir, f"excel_processor_{datetime.now().strftime('%Y%m%d')}.log")
    
    logging.basicConfig(
        level=LOG_CONFIG["level"],
        format=LOG_CONFIG["format"],
        datefmt=LOG_CONFIG["date_format"],
        handlers=[
            logging.FileHandler(log_file, encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )
    
    return logging.getLogger(__name__)

def main():
    """主函数"""
    # 设置日志
    logger = setup_logging()
    
    print("="*60)
    print("Excel 数据处理 Bot - 太力商城分货数据增强")
    print("="*60)
    
    try:
        # 1. 检查工作目录
        if not os.path.exists(BASE_DIR):
            logger.error(f"工作目录不存在: {BASE_DIR}")
            print(f"\n错误：找不到工作目录 '{BASE_DIR}'")
            print("请确保文件放置在 '桌面/拆弹专家' 文件夹中")
            return 1
        
        logger.info(f"工作目录: {BASE_DIR}")
        print(f"\n工作目录: {BASE_DIR}")
        
        # 2. 选择文件
        print("\n正在查找并选择文件...")
        selector = FileSelector(BASE_DIR)
        
        try:
            files = selector.select_all_files()
            print("\n已选择以下文件:")
            for key, path in files.items():
                if path:  # 只显示存在的文件
                    print(f"  {key}: {os.path.basename(path)}")
                else:
                    print(f"  {key}: (未找到，将使用默认处理)")
        except FileNotFoundError as e:
            logger.error(f"文件选择失败: {e}")
            print(f"\n错误: {e}")
            print("请确保所有必要的文件都在 '桌面/拆弹专家' 文件夹中")
            return 1
        
        # 3. 处理Excel文件
        print("\n开始处理Excel文件...")
        processor = ExcelProcessor(
            target_file=files["target"],
            reference_files={
                "product_mapping": files["product_mapping"],
                "store_mapping": files["store_mapping"],
                "sales_analysis": files["sales_analysis"]
            }
        )
        
        output_file = processor.process()
        
        # 4. 完成
        print(f"\n✅ 处理成功!")
        print(f"输出文件: {output_file}")
        print("\n请查看生成的文件，未匹配的数据已用黄色背景标记")
        
        return 0
        
    except KeyboardInterrupt:
        logger.info("用户中断处理")
        print("\n\n处理已被用户中断")
        return 130
        
    except Exception as e:
        logger.error(f"处理过程中发生错误: {e}", exc_info=True)
        print(f"\n❌ 处理失败: {e}")
        print("\n请查看日志文件了解详细错误信息")
        return 1

if __name__ == "__main__":
    sys.exit(main())