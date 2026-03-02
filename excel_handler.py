"""
Excel文件处理器，支持.xls和.xlsx格式
根据输入格式自动选择合适的处理方式
"""

import xlrd
import xlwt
from xlutils.copy import copy as xl_copy
from xlwt import easyxf, Style
import xlwt.Style
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import pandas as pd
import logging
from typing import Optional, Tuple, Any

logger = logging.getLogger(__name__)


class XLSHandler:
    """处理.xls格式文件"""
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.read_workbook = None
        self.write_workbook = None
        self.sheet = None
        
    def load(self):
        """加载.xls文件"""
        # 使用xlrd打开原始文件（保留格式）
        self.read_workbook = xlrd.open_workbook(
            self.file_path, 
            formatting_info=True,  # 保留格式信息
            on_demand=True
        )
        # 复制工作簿以便写入
        self.write_workbook = xl_copy(self.read_workbook)
        self.sheet = self.write_workbook.get_sheet(0)
        
        # 注册自定义颜色 #00D1FF
        xlwt.add_palette_colour("custom_blue", 0x21)
        self.write_workbook.set_colour_RGB(0x21, 0x00, 0xD1, 0xFF)
        
    def get_cell_value(self, row: int, col: int) -> Any:
        """获取单元格值"""
        read_sheet = self.read_workbook.sheet_by_index(0)
        if row < read_sheet.nrows and col < read_sheet.ncols:
            return read_sheet.cell_value(row, col)
        return None
    
    def set_cell_value(self, row: int, col: int, value: Any, style=None):
        """设置单元格值和样式"""
        if style:
            self.sheet.write(row, col, value, style)
        else:
            self.sheet.write(row, col, value)
    
    def get_header_style(self, row: int, col: int):
        """获取标题单元格的样式"""
        read_sheet = self.read_workbook.sheet_by_index(0)
        
        # 尝试获取单元格格式信息
        try:
            if row < read_sheet.nrows and col < read_sheet.ncols:
                xf_index = read_sheet.cell_xf_index(row, col)
                if xf_index is not None and hasattr(self.read_workbook, 'xf_list'):
                    xf = self.read_workbook.xf_list[xf_index]
                    
                    # 创建xlwt样式
                    style_str_parts = []
                    
                    # 字体样式
                    if hasattr(self.read_workbook, 'font_list') and hasattr(xf, 'font_index'):
                        try:
                            font = self.read_workbook.font_list[xf.font_index]
                            if hasattr(font, 'bold') and font.bold:
                                style_str_parts.append('font: bold on')
                        except:
                            pass
                    
                    # 对齐方式 - 默认居中
                    style_str_parts.append('align: horiz center, vert center')
                    
                    # 背景色 - 灰色
                    style_str_parts.append('pattern: pattern solid, fore_colour grey25')
                    
                    # 边框
                    style_str_parts.append('borders: left thin, right thin, top thin, bottom thin')
                    
                    if style_str_parts:
                        return easyxf('; '.join(style_str_parts))
        except Exception as e:
            logger.debug(f"获取样式失败，使用默认样式: {e}")
        
        # 默认标题样式
        return easyxf(
            'font: bold on; '
            'align: horiz center, vert center; '
            'pattern: pattern solid, fore_colour grey25; '
            'borders: left thin, right thin, top thin, bottom thin'
        )
    
    def create_yellow_style(self):
        """创建黄色背景样式"""
        return easyxf(
            'font: name SimSun, height 260; '  # 260 = 13pt * 20
            'align: horiz center, vert center; '
            'pattern: pattern solid, fore_colour yellow; '
            'borders: left thin, right thin, top thin, bottom thin'
        )
    
    def create_normal_style(self):
        """创建正常样式（宋体13号，上下左右居中，带边框）"""
        return easyxf(
            'font: name SimSun, height 260; '  # 260 = 13pt * 20
            'align: horiz center, vert center; '
            'borders: left thin, right thin, top thin, bottom thin'
        )
    
    def create_header_style(self):
        """创建标题样式（宋体13号，居中，带边框，蓝色背景#00D1FF）"""
        return easyxf(
            'font: name SimSun, height 260, bold on; '  # 260 = 13pt * 20
            'align: horiz center, vert center; '
            'pattern: pattern solid, fore_colour custom_blue; '  # 使用自定义颜色
            'borders: left thin, right thin, top thin, bottom thin'
        )
    
    def set_column_width(self, col_idx: int, width_cm: float):
        """设置列宽（宽度单位：厘米）"""
        # xlwt中列宽单位是1/256个字符宽度
        # 3.5cm 约等于 14个字符宽度
        width_chars = int(width_cm * 4)  # 粗略转换
        self.sheet.col(col_idx).width = 256 * width_chars
    
    def save(self, output_path: str):
        """保存文件"""
        self.write_workbook.save(output_path)
    
    def get_sheet_data(self, header_row: int = 2) -> pd.DataFrame:
        """获取工作表数据作为DataFrame"""
        read_sheet = self.read_workbook.sheet_by_index(0)
        
        # 获取标题行
        if header_row < read_sheet.nrows:
            headers = [read_sheet.cell_value(header_row, col) for col in range(read_sheet.ncols)]
        else:
            headers = None
        
        # 获取数据
        data = []
        for row in range(header_row + 1, read_sheet.nrows):
            row_data = [read_sheet.cell_value(row, col) for col in range(read_sheet.ncols)]
            data.append(row_data)
        
        return pd.DataFrame(data, columns=headers)


class XLSXHandler:
    """处理.xlsx格式文件"""
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.workbook = None
        self.worksheet = None
        
    def load(self):
        """加载.xlsx文件"""
        self.workbook = load_workbook(self.file_path)
        self.worksheet = self.workbook.active
        
    def get_cell_value(self, row: int, col: int) -> Any:
        """获取单元格值（row和col从0开始）"""
        # openpyxl使用1-based索引
        cell = self.worksheet.cell(row=row+1, column=col+1)
        return cell.value
    
    def set_cell_value(self, row: int, col: int, value: Any, style=None):
        """设置单元格值和样式（row和col从0开始）"""
        cell = self.worksheet.cell(row=row+1, column=col+1, value=value)
        if style:
            if 'font' in style:
                cell.font = style['font']
            if 'fill' in style:
                cell.fill = style['fill']
            if 'alignment' in style:
                cell.alignment = style['alignment']
            if 'border' in style:
                cell.border = style['border']
    
    def get_header_style(self, row: int, col: int) -> dict:
        """获取标题单元格的样式"""
        cell = self.worksheet.cell(row=row+1, column=col+1)
        
        return {
            'font': Font(
                name=cell.font.name,
                size=cell.font.size,
                bold=cell.font.bold,
                italic=cell.font.italic,
                color=cell.font.color
            ) if cell.font else Font(bold=True),
            'fill': PatternFill(
                fill_type=cell.fill.fill_type,
                start_color=cell.fill.start_color,
                end_color=cell.fill.end_color
            ) if cell.fill.fill_type else PatternFill(
                start_color="D3D3D3", 
                end_color="D3D3D3", 
                fill_type="solid"
            ),
            'alignment': Alignment(
                horizontal=cell.alignment.horizontal or "center",
                vertical=cell.alignment.vertical or "center",
                wrap_text=cell.alignment.wrap_text
            ) if cell.alignment else Alignment(horizontal="center", vertical="center"),
            'border': Border(
                left=cell.border.left,
                right=cell.border.right,
                top=cell.border.top,
                bottom=cell.border.bottom
            ) if cell.border else Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }
    
    def create_yellow_style(self) -> dict:
        """创建黄色背景样式"""
        return {
            'font': Font(name='宋体', size=13),
            'alignment': Alignment(horizontal="center", vertical="center"),
            'fill': PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid"),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }
    
    def create_normal_style(self) -> dict:
        """创建正常样式（宋体13号，上下左右居中，带边框）"""
        return {
            'font': Font(name='宋体', size=13),
            'alignment': Alignment(horizontal="center", vertical="center"),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }
    
    def create_header_style(self) -> dict:
        """创建标题样式（宋体13号，居中，带边框，蓝色背景#00D1FF）"""
        return {
            'font': Font(name='宋体', size=13, bold=True),
            'alignment': Alignment(horizontal="center", vertical="center"),
            'fill': PatternFill(start_color="00D1FF", end_color="00D1FF", fill_type="solid"),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }
    
    def set_column_width(self, col_idx: int, width_cm: float):
        """设置列宽（宽度单位：厘米）"""
        # openpyxl中列宽单位约为字符宽度
        # 3.5cm 约等于 14个字符宽度
        col_letter = self.worksheet.cell(row=1, column=col_idx+1).column_letter
        self.worksheet.column_dimensions[col_letter].width = width_cm * 4
    
    def save(self, output_path: str):
        """保存文件"""
        self.workbook.save(output_path)
    
    def get_sheet_data(self, header_row: int = 2) -> pd.DataFrame:
        """获取工作表数据作为DataFrame"""
        # 读取数据，header_row是0-based索引
        return pd.read_excel(self.file_path, header=header_row)


def create_handler(file_path: str):
    """根据文件格式创建合适的处理器"""
    if file_path.lower().endswith('.xls'):
        return XLSHandler(file_path)
    elif file_path.lower().endswith('.xlsx'):
        return XLSXHandler(file_path)
    else:
        raise ValueError(f"不支持的文件格式: {file_path}")