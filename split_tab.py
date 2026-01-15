import wx
import wx.lib.agw.pybusyinfo as PBI
import openpyxl
import os
import sys
from copy import copy
from openpyxl.utils import range_boundaries


def copy_cell(src_cell, tgt_cell):
    tgt_cell.value = src_cell.value
    if src_cell.has_style:
        tgt_cell.font = copy(src_cell.font)
        tgt_cell.border = copy(src_cell.border)
        tgt_cell.fill = copy(src_cell.fill)
        tgt_cell.number_format = src_cell.number_format
        tgt_cell.protection = copy(src_cell.protection)
        tgt_cell.alignment = copy(src_cell.alignment)


def copy_rows(src_ws, tgt_ws, src_start, src_end, tgt_start):
    for r in range(src_start, src_end + 1):
        for c in range(1, src_ws.max_column + 1):
            src_cell = src_ws.cell(row=r, column=c)
            tgt_cell = tgt_ws.cell(row=tgt_start + (r - src_start), column=c)
            copy_cell(src_cell, tgt_cell)


def copy_column_widths(src_ws, tgt_ws):
    for col, dim in src_ws.column_dimensions.items():
        if dim.width:
            tgt_ws.column_dimensions[col].width = dim.width


def copy_row_heights_range(src_ws, tgt_ws, src_start, src_end, tgt_start):
    for r in range(src_start, src_end + 1):
        if r in src_ws.row_dimensions:
            height = src_ws.row_dimensions[r].height
            if height:
                tgt_ws.row_dimensions[tgt_start + (r - src_start)].height = height


def copy_merged_cells_range(src_ws, tgt_ws, src_start, src_end, tgt_start):
    for merged in src_ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged))
        if min_row >= src_start and max_row <= src_end:
            new_min = tgt_start + (min_row - src_start)
            new_max = tgt_start + (max_row - src_start)
            tgt_ws.merge_cells(
                start_row=new_min,
                start_column=min_col,
                end_row=new_max,
                end_column=max_col,
            )


def copy_rows_values_only(src_ws, tgt_ws, src_start, src_end, tgt_start):
    for r in range(src_start, src_end + 1):
        for c in range(1, src_ws.max_column + 1):
            tgt_ws.cell(
                row=tgt_start + (r - src_start),
                column=c,
                value=src_ws.cell(row=r, column=c).value,
            )


def copy_row_style_template(src_ws, tgt_ws, src_row, tgt_row):
    for c in range(1, src_ws.max_column + 1):
        src_cell = src_ws.cell(row=src_row, column=c)
        tgt_cell = tgt_ws.cell(row=tgt_row, column=c)
        if src_cell.has_style:
            tgt_cell.font = copy(src_cell.font)
            tgt_cell.border = copy(src_cell.border)
            tgt_cell.fill = copy(src_cell.fill)
            tgt_cell.number_format = src_cell.number_format
            tgt_cell.alignment = copy(src_cell.alignment)


class ExcelSplitter(wx.Frame):
    def __init__(self, parent, title):
        super(ExcelSplitter, self).__init__(parent, title=title, size=(750, 280))

        self.file_path = ""
        self.processing = False

        self.InitUI()

        self.Centre()
        self.Show()

    def InitUI(self):
        panel = wx.Panel(self)
        vbox = wx.BoxSizer(wx.VERTICAL)

        # --- 1. 文件选择区域 ---
        hbox1 = wx.BoxSizer(wx.HORIZONTAL)
        self.file_text = wx.TextCtrl(panel, style=wx.TE_READONLY)
        btn_browse = wx.Button(panel, label="浏览")
        btn_browse.Bind(wx.EVT_BUTTON, self.OnBrowse)

        hbox1.Add(self.file_text, 1, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        hbox1.Add(btn_browse, 0, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        vbox.Add(hbox1, 0, wx.EXPAND)

        # --- 2. 工作表选择、每个文件数据行数和表头设置放在同一行 ---
        hbox2 = wx.BoxSizer(wx.HORIZONTAL)
        # --- 2.1 工作表选择 ---
        sheet_label = wx.StaticText(panel, label="选择工作表 (Sheet):")
        self.sheet_choice = wx.Choice(panel)
        hbox2.Add(sheet_label, 0, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        hbox2.Add(self.sheet_choice, 1, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        # --- 2.2 表头行数 ---
        header_label = wx.StaticText(panel, label="表头行数 (0表示无表头):")
        self.header_spin = wx.SpinCtrl(panel, value="1", min=0, max=50)

        hbox2.Add(header_label, 0, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        hbox2.Add(self.header_spin, 1, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)

        # --- 2.3 每个文件数据行数 ---
        rows_label = wx.StaticText(panel, label="每个文件数据行数:")
        self.rows_spin = wx.TextCtrl(panel, value="1000")

        hbox2.Add(rows_label, 0, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)
        hbox2.Add(self.rows_spin, 1, wx.ALIGN_CENTRE_VERTICAL | wx.ALL, 5)

        vbox.Add(hbox2, 0, wx.EXPAND, 5)

        # --- 5. 状态显示 ---
        self.status_label = wx.StaticText(panel, label="就绪")
        vbox.Add(self.status_label, 0, wx.LEFT | wx.TOP, 15)

        # --- 6. 进度条 ---
        gauge_panel = wx.Panel(panel)
        gauge_panel.SetMinSize((25, 55))

        gauge_sizer = wx.BoxSizer(wx.VERTICAL)
        self.gauge = wx.Gauge(gauge_panel, range=100, style=wx.GA_HORIZONTAL)
        gauge_sizer.Add(self.gauge, 1, wx.EXPAND, 10)

        gauge_panel.SetSizer(gauge_sizer)

        vbox.Add(gauge_panel, 0, wx.EXPAND, 10)

        # --- 7. 执行按钮 ---
        self.btn_start = wx.Button(panel, label="开始分割")
        self.btn_start.Bind(wx.EVT_BUTTON, self.OnStartSplit)
        vbox.Add(self.btn_start, 0, wx.ALIGN_CENTRE | wx.TOP | wx.BOTTOM, 15)

        panel.SetSizer(vbox)

        # 绑定拖拽事件 (可选，增强体验)
        self.SetDropTarget(FileDropTarget(self))

    def OnBrowse(self, event):
        """打开文件对话框选择Excel文件"""
        wildcard = "Excel files (*.xlsx)|*.xlsx"
        dialog = wx.FileDialog(
            self,
            "选择Excel文件",
            wildcard=wildcard,
            style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST,
        )

        if dialog.ShowModal() == wx.ID_OK:
            self.file_path = dialog.GetPath()
            self.file_text.SetValue(self.file_path)
            # 加载工作表名称
            self.LoadSheetNames(self.file_path)
            self.status_label.SetLabel(
                f"已加载文件: {os.path.basename(self.file_path)}"
            )
        dialog.Destroy()

    def LoadSheetNames(self, file_path):
        """
        读取Excel文件的工作表名称并填充到下拉框
        使用只读模式以提高加载速度
        """
        try:
            # 清空旧选项
            self.sheet_choice.Clear()

            # 临时以只读模式打开，获取工作表名称
            wb = openpyxl.load_workbook(file_path, read_only=True)
            sheet_names = wb.sheetnames
            active_sheet_name = wb.active.title  # 获取活动工作表的名称

            wb.close()

            # 填充下拉框
            self.sheet_choice.AppendItems(sheet_names)

            # 尝试设置默认选中为活动工作表
            if active_sheet_name in sheet_names:
                self.sheet_choice.SetStringSelection(active_sheet_name)
            else:
                self.sheet_choice.SetSelection(
                    0
                )  # 如果找不到活动表（比如被删了），选第一个

        except Exception as e:
            wx.MessageBox(f"读取工作表列表失败: {e}", "错误", wx.OK | wx.ICON_ERROR)
            self.status_label.SetLabel("读取工作表失败")

    def OnStartSplit(self, event):
        """执行分割操作"""
        if not self.file_path or not os.path.exists(self.file_path):
            wx.MessageBox(
                "请先选择一个有效的Excel文件！", "提示", wx.OK | wx.ICON_WARNING
            )
            return

        if self.processing:
            return

        # 获取用户设置
        header_rows = self.header_spin.GetValue()
        rows_per_file = int(self.rows_spin.GetValue())

        # 获取选中的工作表名称
        if self.sheet_choice.GetCount() == 0:
            wx.MessageBox(
                "工作表列表为空，请重新选择文件！", "提示", wx.OK | wx.ICON_WARNING
            )
            return

        selected_sheet_name = self.sheet_choice.GetStringSelection()
        if not selected_sheet_name:
            selected_sheet_name = self.sheet_choice.GetString(0)  # 防止未选择时取第一个

        # 禁用按钮防止重复点击
        self.btn_start.Enable(False)
        self.processing = True
        self.status_label.SetLabel("正在处理中，请稍候...")
        self.gauge.SetValue(0)
        wx.Yield()  # 强制刷新界面

        try:
            wb = openpyxl.load_workbook(self.file_path)

            if selected_sheet_name not in wb.sheetnames:
                raise ValueError(f"工作表 '{selected_sheet_name}' 不存在于文件中。")

            ws = wb[selected_sheet_name]

            if ws.max_row <= header_rows:
                raise ValueError("数据行数不足，无法分割。")

            # ===== 基础数据 =====
            body_row_count = ws.max_row - header_rows
            total_files = (body_row_count + rows_per_file - 1) // rows_per_file

            base_name = os.path.splitext(os.path.basename(self.file_path))[0]
            output_dir = os.path.join(
                os.path.dirname(self.file_path), f"{base_name}_分割结果"
            )
            os.makedirs(output_dir, exist_ok=True)

            # ===== 开始分割 =====
            for i in range(total_files):
                start_idx = i * rows_per_file

                body_src_start = header_rows + 1 + start_idx
                body_src_end = min(header_rows + start_idx + rows_per_file, ws.max_row)

                new_wb = openpyxl.Workbook()
                new_ws = new_wb.active
                new_ws.title = ws.title

                # 1️⃣ 列宽（整表复制，安全）
                copy_column_widths(ws, new_ws)

                target_row = 1

                # 2️⃣ 表头
                if header_rows > 0:
                    copy_rows(ws, new_ws, 1, header_rows, target_row)
                    copy_row_heights_range(ws, new_ws, 1, header_rows, target_row)
                    copy_merged_cells_range(ws, new_ws, 1, header_rows, target_row)
                    target_row += header_rows

                # 3️⃣ 数据块（只复制当前分片）
                copy_rows(ws, new_ws, body_src_start, body_src_end, target_row)
                copy_row_heights_range(
                    ws, new_ws, body_src_start, body_src_end, target_row
                )
                copy_merged_cells_range(
                    ws, new_ws, body_src_start, body_src_end, target_row
                )

                # 4️⃣ 继承冻结窗格（安全）
                new_ws.freeze_panes = ws.freeze_panes

                # 5️⃣ 保存
                output_filename = (
                    f"{base_name}_{selected_sheet_name}_part_{i+1:03d}.xlsx"
                )
                output_path = os.path.join(output_dir, output_filename)
                new_wb.save(output_path)
                new_wb.close()

                # ===== UI 反馈 =====
                progress = int((i + 1) / total_files * 100)
                self.gauge.SetValue(progress)
                self.status_label.SetLabel(f"正在生成文件: {output_filename}")
                wx.Yield()

            self.status_label.SetLabel(
                f"分割完成！共生成 {total_files} 个文件，保存在: {output_dir}"
            )
            wx.MessageBox(
                f"分割成功！共生成 {total_files} 个文件。",
                "完成",
                wx.OK | wx.ICON_INFORMATION,
            )

        except Exception as e:
            error_msg = f"处理出错: {str(e)}"
            self.status_label.SetLabel(error_msg)
            wx.MessageBox(error_msg, "错误", wx.OK | wx.ICON_ERROR)

        finally:
            self.btn_start.Enable(True)
            self.processing = False


class FileDropTarget(wx.FileDropTarget):
    """处理文件拖拽"""

    def __init__(self, window):
        wx.FileDropTarget.__init__(self)
        self.window = window

    def OnDropFiles(self, x, y, filenames):
        if filenames and filenames[0].endswith(".xlsx"):
            self.window.file_path = filenames[0]
            self.window.file_text.SetValue(filenames[0])
            self.window.LoadSheetNames(filenames[0])  # 拖拽后加载工作表
            self.window.status_label.SetLabel(
                f"已拖入文件: {os.path.basename(filenames[0])}"
            )
        return True


if __name__ == "__main__":
    app = wx.App(False)
    frame = ExcelSplitter(None, "Excel 多工作表智能分割工具")
    app.MainLoop()
