#!/usr/bin/env python3
"""
Excel 数据处理 Bot - 太力商城分货数据增强
主程序入口
"""

import sys
import os
import io
import logging
from datetime import datetime

# 设置UTF-8为默认编码
if sys.version_info >= (3, 7):
    os.environ['PYTHONIOENCODING'] = 'utf-8'

# Windows平台特殊处理，修复控制台UTF-8输出
if sys.platform == 'win32':
    if sys.stdout.encoding != 'utf-8':
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    if sys.stderr.encoding != 'utf-8':
        sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

from config import BASE_DIR, LOG_CONFIG
from file_selector import FileSelector
from excel_processor import ExcelProcessor, CustomerExcelProcessor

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
        
        # 2. 选择处理模式
        print("\n请选择处理模式：")
        print("1. 门店分货明细")
        print("2. 客户分货明细")
        print("3. 自动检测（同时处理两种文件）")
        
        mode = input("\n请输入选项(1/2/3，默认3): ").strip() or "3"
        
        selector = FileSelector(BASE_DIR)
        
        # 3. 根据模式处理文件
        if mode == "1":
            # 处理门店分货明细
            process_store_files(selector, logger)
        elif mode == "2":
            # 处理客户分货明细
            process_customer_files(selector, logger)
        elif mode == "3":
            # 自动检测并处理两种文件
            print("\n正在检测文件...")
            
            # 尝试处理门店文件
            try:
                process_store_files(selector, logger)
            except FileNotFoundError as e:
                logger.info(f"门店文件未找到或已处理: {e}")
                print(f"\n门店文件: {e}")
            
            # 尝试处理客户文件
            try:
                process_customer_files(selector, logger)
            except FileNotFoundError as e:
                logger.info(f"客户文件未找到或已处理: {e}")
                print(f"\n客户文件: {e}")
        else:
            print("\n无效选项，退出程序")
            return 1
        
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


def process_store_files(selector, logger):
    """处理门店分货明细文件"""
    print("\n正在查找并选择门店分货文件...")
    
    try:
        files = selector.select_all_files()
        print("\n已选择以下文件:")
        for key, path in files.items():
            if path:
                print(f"  {key}: {os.path.basename(path)}")
            else:
                print(f"  {key}: (未找到，将使用默认处理)")
    except FileNotFoundError as e:
        logger.error(f"文件选择失败: {e}")
        print(f"\n错误: {e}")
        print("请确保所有必要的文件都在 '桌面/拆弹专家' 文件夹中")
        raise
    
    # 处理Excel文件
    print("\n开始处理门店分货Excel文件...")
    processor = ExcelProcessor(
        target_file=files["target"],
        reference_files={
            "product_mapping": files["product_mapping"],
            "store_mapping": files["store_mapping"],
            "sales_analysis": files["sales_analysis"]
        }
    )
    
    output_file = processor.process()
    
    print(f"\n✅ 门店分货处理成功!")
    print(f"输出文件: {output_file}")
    print("\n请查看生成的文件，未匹配的数据已用黄色背景标记")


def process_customer_files(selector, logger):
    """处理客户分货明细文件"""
    print("\n正在查找并选择客户分货文件...")
    
    try:
        files = selector.select_all_customer_files()
        print("\n已选择以下文件:")
        for key, path in files.items():
            if path:
                print(f"  {key}: {os.path.basename(path)}")
    except FileNotFoundError as e:
        logger.error(f"文件选择失败: {e}")
        print(f"\n错误: {e}")
        print("请确保所有必要的文件都在 '桌面/拆弹专家' 文件夹中")
        raise
    
    # 处理Excel文件
    print("\n开始处理客户分货Excel文件...")
    processor = CustomerExcelProcessor(
        target_file=files["customer_target"],
        reference_files={
            "product_mapping": files["product_mapping"],
            "sales_analysis": files["sales_analysis"],
            "channel_stores": files["channel_stores"]
        }
    )
    
    output_file = processor.process()
    
    print(f"\n✅ 客户分货处理成功!")
    print(f"输出文件: {output_file}")
    print("\n请查看生成的文件，未匹配的数据已用黄色背景标记")

if __name__ == "__main__":
    sys.exit(main())