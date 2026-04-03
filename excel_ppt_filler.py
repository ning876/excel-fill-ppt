# -*- coding: utf-8 -*-
"""
Excel数据填充到PPT工具
通过GUI选择Excel文件和PPT模板，自动填充占位符并生成新的PPT文件。
"""

import io
import os
import re
import threading
from datetime import datetime

import openpyxl
from openpyxl import load_workbook
from pptx import Presentation

from PIL import Image

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


# ============== 占位符配置区 ==============
# 占位符命名格式: {Excel文件名(不含扩展名)}-{Sheet名}-{内容标识}
# 示例: 销售数据-Sheet1-销售额, 销售数据-Sheet1-图表1, 销售数据-Sheet1-产品图
#
# 内容标识直接对应Excel中的列名（表头）
# 占位符类型由PPT内部的占位符类型决定：
#   - 表格占位符 -> 填充Excel列数据
#   - 图表占位符 -> 提取Excel中的图表图片
#   - 图片占位符 -> 提取Excel中的浮动图片


# ============== 核心填充逻辑 ==============

class ExcelPPTFiller:
    """Excel数据填充到PPT的核心类"""

    # 占位符命名格式: {Excel文件名}-{Sheet名}-{内容标识}
    # 使用非贪婪匹配：(.+?)- 匹配最短的Excel名称（到第一个-为止）
    PLACEHOLDER_PATTERN = re.compile(r'^(.+?)-([^-]+)-(.+)$')

    def __init__(self, excel_path, ppt_path, output_path, log_callback=None, progress_callback=None):
        self.excel_path = excel_path
        self.ppt_path = ppt_path
        self.output_path = output_path
        self.log_callback = log_callback
        self.progress_callback = progress_callback
        self.workbook = None

        # 从Excel文件路径中提取文件名（不含扩展名），用于占位符校验
        self.excel_filename = os.path.splitext(os.path.basename(excel_path))[0]

    def log(self, message):
        if self.log_callback:
            self.log_callback(message)

    def set_progress(self, value):
        if self.progress_callback:
            self.progress_callback(value)

    def load_excel(self):
        """加载Excel工作簿"""
        self.log(f"正在读取Excel文件: {self.excel_path}")
        self.workbook = load_workbook(self.excel_path, data_only=True)
        self.log(f"Excel加载成功，共 {len(self.workbook.sheetnames)} 个工作表")
        return True

    def get_sheet_names(self):
        """获取所有工作表名称"""
        return self.workbook.sheetnames

    def get_column_data(self, sheet_name, column_name):
        """根据列名获取列数据（从第二行开始，第一行是表头）"""
        sheet = self.workbook[sheet_name]

        # 找到列标题对应的列索引
        header_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        if not header_row:
            return []

        column_idx = None
        for idx, header in enumerate(header_row):
            if header and str(header).strip() == column_name.strip():
                column_idx = idx
                break

        if column_idx is None:
            raise ValueError(f"在工作表 '{sheet_name}' 中未找到列 '{column_name}'")

        # 读取该列所有数据（从第二行开始）
        data = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if column_idx < len(row):
                value = row[column_idx]
                data.append(value)

        return data

    def get_all_columns_data(self, sheet_name):
        """获取工作表所有列数据（返回字典，键为列名）"""
        sheet = self.workbook[sheet_name]
        header_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]

        if not header_row:
            return {}

        # 构建列名到索引的映射
        col_map = {}
        for idx, header in enumerate(header_row):
            if header:
                col_map[str(header).strip()] = idx

        # 读取所有数据
        all_data = {}
        for col_name, col_idx in col_map.items():
            col_data = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if col_idx < len(row):
                    col_data.append(row[col_idx])
            all_data[col_name] = col_data

        return all_data

    def get_x_axis_data(self, sheet_name):
        """获取X轴数据（默认取第一列）"""
        sheet = self.workbook[sheet_name]
        header_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        x_col_idx = 0

        # 读取X轴数据（从第二行开始）
        x_data = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if x_col_idx < len(row):
                x_data.append(row[x_col_idx])

        return x_data, header_row[x_col_idx] if header_row else "X轴"

    def _find_header_column(self, sheet_name, header_name):
        """在Excel工作表的第一行查找列名，返回列索引（0-based），找不到返回-1"""
        sheet = self.workbook[sheet_name]
        header_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        if not header_row:
            return -1
        for idx, header in enumerate(header_row):
            if header and str(header).strip() == header_name.strip():
                return idx
        return -1

    def _debug_sheet_headers(self, sheet_name):
        """打印工作表的所有列名（用于调试）"""
        sheet = self.workbook[sheet_name]
        header_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        self.log(f"    [调试] Excel第一行表头: {list(header_row)}")

    def _get_image_by_column(self, sheet_name, target_header):
        """根据表头名称查找对应的图片，返回PIL Image或None
        直接遍历所有图片，检查其锚点位置的列名是否匹配target_header
        """
        sheet = self.workbook[sheet_name]

        # 打印调试信息
        self.log(f"    [调试] 查找图片: target_header='{target_header}'")

        # 先获取所有图片的位置和对应列名
        all_img_info = []
        for img in sheet._images:
            anchor = getattr(img, 'anchor', None)
            if anchor is None:
                continue

            # 获取锚点位置
            if hasattr(anchor, '_from') and anchor._from is not None:
                img_col_0based = anchor._from.col  # openpyxl的col是0-based!
                img_row_0based = anchor._from.row   # openpyxl的row是0-based!

                # 转为1-based用于sheet.cell
                img_col_1based = img_col_0based + 1
                img_row_1based = img_row_0based + 1

                # 获取该位置的列名（表头）
                header_val = None
                if img_col_0based >= 0:
                    header_val = sheet.cell(row=1, column=img_col_1based).value

                all_img_info.append(f"col={img_col_0based}(header='{header_val}'), row={img_row_0based}")
            else:
                all_img_info.append(f"无锚点")

        self.log(f"    [调试] Excel中所有图片: {all_img_info}")

        # 遍历所有图片，找匹配的
        for img in sheet._images:
            anchor = getattr(img, 'anchor', None)
            if anchor is None:
                continue

            if hasattr(anchor, '_from') and anchor._from is not None:
                img_col_0based = anchor._from.col
                img_row_0based = anchor._from.row

                # 获取该位置的列名
                if img_col_0based >= 0:
                    header_val = sheet.cell(row=1, column=img_col_0based + 1).value

                    if str(header_val).strip() == str(target_header).strip():
                        self.log(f"    [调试] 匹配到图片: col={img_col_0based}, header='{header_val}'")

                        # 获取PIL Image
                        pil_img = None
                        if hasattr(img, '_image') and img._image is not None:
                            pil_img = img._image
                        elif hasattr(img, 'image') and img.image is not None:
                            pil_img = img.image
                        elif hasattr(img, '_data'):
                            img_bytes = img._data()
                            if img_bytes:
                                pil_img = Image.open(io.BytesIO(img_bytes))

                        if pil_img is not None:
                            self.log(f"    [调试] 成功获取PIL图片: size={pil_img.size}")
                            return pil_img

        return None

    def _get_chart_by_column(self, sheet_name, target_header):
        """根据表头名称查找对应的图表，返回图表对象或None"""
        sheet = self.workbook[sheet_name]

        self.log(f"    [调试] 查找图表: target_header='{target_header}'")

        # 先获取所有图表的位置和对应列名
        all_chart_info = []
        for chart in sheet._charts:
            anchor = getattr(chart, 'anchor', None)
            if anchor is None:
                continue

            if hasattr(anchor, '_from') and anchor._from is not None:
                chart_col_0based = anchor._from.col  # openpyxl的col是0-based!
                chart_row_0based = anchor._from.row   # openpyxl的row是0-based!

                # 转为1-based用于sheet.cell
                chart_col_1based = chart_col_0based + 1

                header_val = None
                if chart_col_0based >= 0:
                    header_val = sheet.cell(row=1, column=chart_col_1based).value

                all_chart_info.append(f"col={chart_col_0based}(header='{header_val}'), row={chart_row_0based}, type={type(chart).__name__}")
            else:
                all_chart_info.append(f"无锚点")

        self.log(f"    [调试] Excel中所有图表: {all_chart_info}")

        # 遍历所有图表，找匹配的
        for chart in sheet._charts:
            anchor = getattr(chart, 'anchor', None)
            if anchor is None:
                continue

            if hasattr(anchor, '_from') and anchor._from is not None:
                chart_col_0based = anchor._from.col
                chart_row_0based = anchor._from.row

                if chart_col_0based >= 0:
                    header_val = sheet.cell(row=1, column=chart_col_0based + 1).value

                    if str(header_val).strip() == str(target_header).strip():
                        self.log(f"    [调试] 匹配到图表: col={chart_col_0based}, header='{header_val}'")
                        return chart

        return None

    def _get_placeholder_type(self, shape):
        """获取占位符类型，返回: 'table', 'chart', 'picture', 'text', 'unknown'"""
        from pptx.enum.shapes import PP_PLACEHOLDER

        if not shape.is_placeholder:
            return 'unknown'

        ph_type = shape.placeholder_format.type

        # 表格占位符
        if ph_type == PP_PLACEHOLDER.TABLE:
            return 'table'
        # 图表占位符
        elif ph_type == PP_PLACEHOLDER.CHART:
            return 'chart'
        # 图片占位符
        elif ph_type == PP_PLACEHOLDER.PICTURE:
            return 'picture'
        # 其他占位符（标题、正文等）
        else:
            return 'text'

    def process_placeholder(self, slide, shape, sheet_name, content_key):
        """处理单个占位符"""
        shape_name = shape.name

        # 根据PPT占位符类型决定填充方式
        ph_type = self._get_placeholder_type(shape)

        if ph_type == 'table':
            self.log(f"  -> 处理表格占位符: {shape_name}")
            return self._fill_table_placeholder(shape, sheet_name, content_key)
        elif ph_type == 'chart':
            self.log(f"  -> 处理图表占位符: {shape_name}")
            return self._fill_chart_placeholder(slide, shape, sheet_name, content_key)
        elif ph_type == 'picture':
            self.log(f"  -> 处理图片占位符: {shape_name}")
            return self._fill_image_placeholder(slide, shape, sheet_name, content_key)
        else:
            self.log(f"  -> 跳过文本占位符: {shape_name}")
            return True

    def _fill_chart_placeholder(self, slide, shape, sheet_name, content_key):
        """填充图表占位符
        在Excel第一行查找列名为content_key的列，然后获取该列下方单元格中的图表，
        通过Excel COM自动化导出为PNG图片
        """
        # 在Excel第一行查找对应的列名
        self._debug_sheet_headers(sheet_name)
        if self._find_header_column(sheet_name, content_key) == -1:
            self.log(f"    跳过: Excel中未找到列名 '{content_key}'")
            return True  # 留空，不删除占位符

        # 根据表头名称查找对应的图表
        chart = self._get_chart_by_column(sheet_name, content_key)
        if chart is None:
            self.log(f"    跳过: 列 '{content_key}' 下方没有图表")
            return True  # 留空，不删除占位符

        # 尝试通过Excel COM自动化导出图表
        chart_buf = self._export_chart_via_excel(sheet_name, content_key)
        if chart_buf is None:
            self.log(f"    警告: 无法导出图表 '{content_key}'")
            return True  # 留空

        # 获取形状的位置和大小
        left = shape.left
        top = shape.top
        width = shape.width
        height = shape.height

        # 删除原形状
        sp = shape._element
        sp.getparent().remove(sp)

        # 添加图片
        slide.shapes.add_picture(chart_buf, left, top, width, height)

        self.log(f"    图表填充成功: {content_key}")
        return True

    def _export_chart_via_excel(self, sheet_name, content_key):
        """通过Excel COM自动化导出图表，返回BytesIO，失败返回None"""
        try:
            import win32com.client
            import pythoncom
            import os
            import tempfile

            # 初始化COM
            pythoncom.CoInitialize()

            try:
                # 启动Excel
                excel = win32com.client.Dispatch("Excel.Application")
                excel.Visible = False
                excel.DisplayAlerts = False

                try:
                    # 打开工作簿
                    wb = excel.Workbooks.Open(os.path.abspath(self.excel_path))

                    # 获取工作表
                    ws = wb.Sheets(sheet_name)

                    # 在工作表中查找对应列的图表
                    # 先通过openpyxl找到content_key对应的列
                    target_col_letter = None
                    ws_openpyxl = self.workbook[sheet_name]
                    header_row = list(ws_openpyxl.iter_rows(min_row=1, max_row=1, values_only=True))[0]
                    for idx, h in enumerate(header_row):
                        if h and str(h).strip() == content_key:
                            # idx是0-based，转为列字母
                            target_col_letter = self._col_idx_to_letter(idx)
                            break

                    if target_col_letter is None:
                        self.log(f"    [调试] 未在Excel中找到列名 '{content_key}'")
                        return None

                    self.log(f"    [调试] 目标列: {target_col_letter}, 查找图表...")

                    # 查找在该列附近的图表
                    chart_to_export = None
                    target_cell = ws.Range(f"{target_col_letter}2")
                    target_left = target_cell.Left
                    target_top = target_cell.Top

                    for i, chart_obj in enumerate(ws.ChartObjects()):
                        chart_left = chart_obj.Left
                        chart_top = chart_obj.Top

                        # 检查图表是否在该列的第2行附近
                        if abs(chart_left - target_left) < 100 and abs(chart_top - target_top) < 100:
                            chart_to_export = chart_obj.Chart
                            self.log(f"    [调试] 找到匹配的图表: index={i}")
                            break

                    if chart_to_export is None:
                        self.log(f"    [调试] 未在列 {target_col_letter} 附近找到图表")
                        return None

                    # 创建临时文件，使用列名+随机数命名
                    import random
                    rand_num = random.randint(100, 999)
                    temp_file = os.path.join(tempfile.gettempdir(), f"chart_{content_key}_{rand_num}.png")

                    # 导出图表为PNG（使用位置参数，避免win32com关键字参数问题）
                    chart_to_export.Export(temp_file, "PNG")

                    # 读取PNG文件
                    with open(temp_file, 'rb') as f:
                        buf = io.BytesIO(f.read())

                    # 删除临时文件
                    try:
                        os.remove(temp_file)
                    except:
                        pass

                    buf.seek(0)
                    return buf

                finally:
                    wb.Close(SaveChanges=False)
                    excel.Quit()

            finally:
                pythoncom.CoUninitialize()

        except Exception as e:
            self.log(f"    [调试] Excel COM导出失败: {str(e)}")
            return None

    def _col_idx_to_letter(self, col_idx):
        """将列索引(0-based)转为Excel列字母"""
        result = ""
        col_idx += 1  # 转为1-based
        while col_idx > 0:
            col_idx, remainder = divmod(col_idx - 1, 26)
            result = chr(65 + remainder) + result
        return result

    def _fill_image_placeholder(self, slide, shape, sheet_name, content_key):
        """填充图片占位符
        在Excel第一行查找列名为content_key的列，然后获取该列下方单元格中的图片
        """
        # 在Excel第一行查找对应的列名
        self._debug_sheet_headers(sheet_name)
        col_idx = self._find_header_column(sheet_name, content_key)
        if col_idx == -1:
            self.log(f"    跳过: Excel中未找到列名 '{content_key}'")
            return True  # 留空，不删除占位符

        # 根据表头名称查找对应的图片
        pil_img = self._get_image_by_column(sheet_name, content_key)
        if pil_img is None:
            self.log(f"    跳过: 列 '{content_key}' 下方没有图片")
            return True  # 留空，不删除占位符

        # 获取形状的位置和大小
        left = shape.left
        top = shape.top
        width = shape.width
        height = shape.height

        # 删除原形状
        sp = shape._element
        sp.getparent().remove(sp)

        # 将PIL Image转换为BytesIO并添加
        buf = io.BytesIO()
        pil_img.save(buf, format='PNG')
        buf.seek(0)

        slide.shapes.add_picture(buf, left, top, width, height)

        self.log(f"    图片填充成功: {content_key}")
        return True

    def _fill_table_placeholder(self, shape, sheet_name, content_key):
        """填充表格占位符
        PPT表格的列名（表头）对应Excel中的列名，根据表头去Excel中查找对应列的数据
        """
        # 检查形状是否有表格
        if not shape.has_table:
            self.log(f"    警告: 形状 '{shape.name}' 不是表格类型")
            return False

        table = shape.table

        # 获取PPT表格的列数
        ppt_col_count = table.columns.__len__()
        ppt_row_count = table.rows.__len__()

        if ppt_col_count == 0 or ppt_row_count == 0:
            self.log(f"    警告: PPT表格为空")
            return False

        # 读取PPT表格的表头（第一行）
        ppt_headers = []
        for col_idx in range(ppt_col_count):
            cell = table.cell(0, col_idx)
            header = str(cell.text).strip()
            ppt_headers.append(header)

        self.log(f"    PPT表格表头: {ppt_headers}")

        # 获取Excel工作表的所有列数据
        excel_data = self.get_all_columns_data(sheet_name)
        if not excel_data:
            self.log(f"    警告: Excel工作表 '{sheet_name}' 无数据")
            return False

        # 找出Excel中的最大行数
        max_excel_rows = 0
        for col_data in excel_data.values():
            max_excel_rows = max(max_excel_rows, len(col_data))

        # 确保PPT表格有足够的行（表头 + 数据行）
        required_rows = max_excel_rows + 1  # +1 for header
        if required_rows > ppt_row_count:
            self.log(f"    扩展表格行数: {ppt_row_count} -> {required_rows}")
            # Note: python-pptx表格不能直接添加行，需要重建表格，这里只处理已有行

        # 对每个PPT列，根据表头从Excel中获取数据填充
        for col_idx, header in enumerate(ppt_headers):
            if not header:
                continue

            # 在Excel数据中查找对应的列
            if header not in excel_data:
                self.log(f"    警告: Excel中未找到列 '{header}'")
                continue

            excel_values = excel_data[header]

            # 填充数据（从第二行开始，即跳过表头行）
            for row_idx, value in enumerate(excel_values):
                if row_idx + 1 < ppt_row_count:  # 确保不超出PPT表格行数
                    cell = table.cell(row_idx + 1, col_idx)
                    cell.text = str(value) if value is not None else ""

        self.log(f"    表格填充完成")
        return True

    def process(self):
        """执行完整的填充流程"""
        try:
            # 加载Excel
            self.set_progress(10)
            if not self.load_excel():
                return False

            # 打开PPT
            self.set_progress(20)
            self.log(f"正在打开PPT模板: {self.ppt_path}")
            prs = Presentation(self.ppt_path)
            self.log(f"PPT加载成功，共 {len(prs.slides)} 张幻灯片")

            # 遍历所有幻灯片
            total_slides = len(prs.slides)
            progress_per_slide = 60 / total_slides if total_slides > 0 else 0

            for slide_idx, slide in enumerate(prs.slides):
                self.log(f"正在处理第 {slide_idx + 1} 张幻灯片...")
                current_progress = 20 + int(progress_per_slide * slide_idx)
                self.set_progress(current_progress)

                for shape in slide.shapes:
                    # 检查是否是占位符
                    if shape.is_placeholder or (hasattr(shape, 'name') and shape.name):
                        match = self.PLACEHOLDER_PATTERN.match(shape.name)
                        if match:
                            excel_name_in_placeholder = match.group(1)
                            sheet_name = match.group(2)
                            content_key = match.group(3)

                            # 校验1：Excel文件名是否匹配
                            if excel_name_in_placeholder != self.excel_filename:
                                self.log(f"    跳过: 占位符中Excel文件名 '{excel_name_in_placeholder}' 与上传文件 '{self.excel_filename}' 不匹配")
                                continue

                            # 校验2：Sheet页是否存在
                            if sheet_name not in self.workbook.sheetnames:
                                self.log(f"    错误: Excel中没有工作表 '{sheet_name}'，无法提取数据")
                                continue

                            self.process_placeholder(slide, shape, sheet_name, content_key)

            # 保存PPT
            self.set_progress(90)
            self.log(f"正在保存PPT到: {self.output_path}")
            prs.save(self.output_path)
            self.log("保存成功!")

            self.set_progress(100)
            return True

        except Exception as e:
            self.log(f"错误: {str(e)}")
            import traceback
            traceback.print_exc()
            return False


# ============== GUI界面 ==============

class Application(tk.Tk):
    """主应用程序窗口"""

    def __init__(self):
        super().__init__()

        self.title("PPT测试报告自动填充图片&数据AI工具")
        self.geometry("800x650")
        self.minsize(700, 550)
        self.resizable(True, True)

        # 设置窗口图标（如果存在）
        try:
            self.iconbitmap("icon.ico")
        except:
            pass

        # 变量
        self.excel_path = tk.StringVar()
        self.ppt_path = tk.StringVar()
        self.output_path = tk.StringVar()

        # 创建界面
        self._create_widgets()

        # 居中窗口
        self._center_window()

    def _center_window(self):
        """将窗口居中显示"""
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f'{width}x{height}+{x}+{y}')

    def _create_widgets(self):
        """创建所有界面组件"""
        # 主框架
        main_frame = ttk.Frame(self, padding="15")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title_label = ttk.Label(main_frame, text="PPT报告自动填充图片&数据AI工具",
                                font=("Microsoft YaHei", 14, "bold"))
        title_label.pack(pady=(0, 10))

        # 文件选择区域（更紧凑的布局）
        file_frame = ttk.LabelFrame(main_frame, text="文件选择", padding="8")
        file_frame.pack(fill=tk.X, pady=(0, 8))

        # Excel文件行
        excel_row = ttk.Frame(file_frame)
        excel_row.pack(fill=tk.X, pady=2)
        ttk.Label(excel_row, text="Excel文件:").pack(side=tk.LEFT)
        ttk.Entry(excel_row, textvariable=self.excel_path, width=55).pack(side=tk.LEFT, padx=(5, 5))
        ttk.Button(excel_row, text="浏览", command=self._select_excel).pack(side=tk.LEFT)

        # PPT模板行
        ppt_row = ttk.Frame(file_frame)
        ppt_row.pack(fill=tk.X, pady=2)
        ttk.Label(ppt_row, text="PPT模板:").pack(side=tk.LEFT)
        ttk.Entry(ppt_row, textvariable=self.ppt_path, width=55).pack(side=tk.LEFT, padx=(5, 5))
        ttk.Button(ppt_row, text="浏览", command=self._select_ppt).pack(side=tk.LEFT)

        # 输出文件行
        output_row = ttk.Frame(file_frame)
        output_row.pack(fill=tk.X, pady=2)
        ttk.Label(output_row, text="输出文件:").pack(side=tk.LEFT)
        ttk.Entry(output_row, textvariable=self.output_path, width=55).pack(side=tk.LEFT, padx=(5, 5))
        ttk.Button(output_row, text="浏览", command=self._select_output).pack(side=tk.LEFT)

        # 按钮和进度条区域
        ctrl_frame = ttk.Frame(main_frame)
        ctrl_frame.pack(fill=tk.X, pady=8)

        self.start_button = ttk.Button(ctrl_frame, text="开始填充", command=self._start_processing,
                                       style="Accent.TButton", width=15)
        self.start_button.pack(side=tk.LEFT, padx=(0, 10))

        self.progress = ttk.Progressbar(ctrl_frame, mode='determinate', length=500)
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 日志文本框（更大面积）
        log_frame = ttk.LabelFrame(main_frame, text="处理日志", padding="8")
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))

        self.log_text = tk.Text(log_frame, height=18, width=85, wrap=tk.WORD,
                                 state=tk.DISABLED, font=("Consolas", 9))
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)

        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定文件路径变量变化事件（自动设置输出路径）
        self.excel_path.trace_add('write', self._on_excel_path_changed)
        self.ppt_path.trace_add('write', self._on_ppt_path_changed)

    def _select_excel(self):
        """选择Excel文件"""
        path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_path.set(path)

    def _select_ppt(self):
        """选择PPT模板文件"""
        path = filedialog.askopenfilename(
            title="选择PPT模板",
            filetypes=[("PowerPoint文件", "*.pptx"), ("所有文件", "*.*")]
        )
        if path:
            self.ppt_path.set(path)

    def _select_output(self):
        """选择输出文件路径"""
        path = filedialog.asksaveasfilename(
            title="保存PPT文件",
            defaultextension=".pptx",
            filetypes=[("PowerPoint文件", "*.pptx"), ("所有文件", "*.*")]
        )
        if path:
            self.output_path.set(path)

    def _on_excel_path_changed(self, *args):
        """Excel路径改变时自动更新输出路径"""
        if self.output_path.get() == "":
            excel_path = self.excel_path.get()
            if excel_path:
                base = os.path.splitext(os.path.basename(excel_path))[0]
                dir_path = os.path.dirname(excel_path)
                timestamp = datetime.now().strftime("%Y%m%d%H%M")
                self.output_path.set(os.path.join(dir_path, f"{base}_{timestamp}.pptx"))

    def _on_ppt_path_changed(self, *args):
        """PPT路径改变时自动更新输出路径"""
        if self.output_path.get() == "":
            ppt_path = self.ppt_path.get()
            if ppt_path:
                base = os.path.splitext(os.path.basename(ppt_path))[0]
                dir_path = os.path.dirname(ppt_path)
                timestamp = datetime.now().strftime("%Y%m%d%H%M")
                self.output_path.set(os.path.join(dir_path, f"{base}_{timestamp}.pptx"))

    def _append_log(self, message):
        """向日志文本框添加消息"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _set_progress(self, value):
        """设置进度条值"""
        self.progress['value'] = value
        self.update_idletasks()

    def _validate_inputs(self):
        """验证输入"""
        if not self.excel_path.get():
            messagebox.showerror("错误", "请选择Excel文件！")
            return False
        if not os.path.exists(self.excel_path.get()):
            messagebox.showerror("错误", "Excel文件不存在！")
            return False
        if not self.ppt_path.get():
            messagebox.showerror("错误", "请选择PPT模板文件！")
            return False
        if not os.path.exists(self.ppt_path.get()):
            messagebox.showerror("错误", "PPT模板文件不存在！")
            return False
        if not self.output_path.get():
            messagebox.showerror("错误", "请指定输出文件路径！")
            return False

        return True

    def _start_processing(self):
        """开始处理（在新线程中运行）"""
        if not self._validate_inputs():
            return

        # 禁用开始按钮
        self.start_button.config(state=tk.DISABLED)
        self.progress['value'] = 0

        # 在新线程中运行
        thread = threading.Thread(target=self._process_in_thread, daemon=True)
        thread.start()

    def _process_in_thread(self):
        """在新线程中执行填充操作"""
        filler = ExcelPPTFiller(
            self.excel_path.get(),
            self.ppt_path.get(),
            self.output_path.get(),
            log_callback=self._append_log,
            progress_callback=self._set_progress
        )

        success = filler.process()

        # 在主线程中显示结果
        self.after(0, self._on_process_complete, success)

    def _on_process_complete(self, success):
        """处理完成后的回调（在主线程中运行）"""
        self.start_button.config(state=tk.NORMAL)

        if success:
            messagebox.showinfo("成功", f"PPT填充完成！\n\n文件已保存到：\n{self.output_path.get()}")
        else:
            messagebox.showerror("失败", "处理过程中出现错误，请查看日志。")


# ============== 入口点 ==============

def main():
    """应用程序入口点"""
    app = Application()
    app.mainloop()


if __name__ == "__main__":
    main()
