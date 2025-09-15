import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

from hnu_timetable_converter import convert

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

DEFAULT_OUTPUT_NAME = 'wakeup_schedule.csv'

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('HNU 课表 -> WakeUp CSV 转换')
        self.geometry('640x420')
        self.resizable(False, False)
        self.file_path_var = tk.StringVar()
        self.status_var = tk.StringVar(value='请选择 .xls 或 .xlsx 个人课表文件')
        self.progress = tk.IntVar(value=0)
        self.header_scan_var = tk.IntVar(value=15)
        self.week_offset_var = tk.IntVar(value=1)
        self.skip_no_loc_var = tk.BooleanVar(value=False)
        self.selected_output_file = None
        self._build_ui()

    def _build_ui(self):
        pad = 12
        frm = ttk.Frame(self)
        frm.pack(fill='both', expand=True, padx=pad, pady=pad)

        # 文件选择
        row1 = ttk.Frame(frm)
        row1.pack(fill='x', pady=4)
        ttk.Label(row1, text='课表文件:').pack(side='left')
        entry = ttk.Entry(row1, textvariable=self.file_path_var, width=60)
        entry.pack(side='left', padx=6)
        ttk.Button(row1, text='浏览...', command=self.browse_file).pack(side='left')

        # header scan
        row2 = ttk.Frame(frm)
        row2.pack(fill='x', pady=4)
        ttk.Label(row2, text='表头扫描行数:').pack(side='left')
        spin = ttk.Spinbox(row2, from_=5, to=100, textvariable=self.header_scan_var, width=6)
        spin.pack(side='left', padx=6)
        ttk.Label(row2, text='(若前面空行/说明较多可调大)').pack(side='left')

        # week offset + skip
        row2b = ttk.Frame(frm)
        row2b.pack(fill='x', pady=4)
        ttk.Label(row2b, text='周次偏移:').pack(side='left')
        spin_offset = ttk.Spinbox(row2b, from_=-5, to=10, textvariable=self.week_offset_var, width=6)
        spin_offset.pack(side='left', padx=6)
        ttk.Label(row2b, text='默认1 (源表含第0周时用)').pack(side='left')
        chk = ttk.Checkbutton(row2b, text='跳过无地点课程', variable=self.skip_no_loc_var)
        chk.pack(side='left', padx=18)

        # 操作按钮
        row3 = ttk.Frame(frm)
        row3.pack(fill='x', pady=10)
        ttk.Button(row3, text='开始转换', command=self.start_convert).pack(side='left')
        ttk.Button(row3, text='打开输出文件夹', command=self.open_output_folder).pack(side='left', padx=10)
        self.copy_btn = ttk.Button(row3, text='复制所选文件路径', command=self.copy_selected_path, state='disabled')
        self.copy_btn.pack(side='left')

        # 进度条
        pbar = ttk.Progressbar(frm, maximum=100, variable=self.progress)
        pbar.pack(fill='x', pady=6)

        # 状态
        self.status_label = ttk.Label(frm, textvariable=self.status_var, foreground='#1e40af', wraplength=600, justify='left')
        self.status_label.pack(anchor='w', pady=4)

        # 结果列表(简单显示最近生成的文件)
        self.tree = ttk.Treeview(frm, columns=('name','mtime'), show='headings', height=8)
        self.tree.heading('name', text='文件名')
        self.tree.heading('mtime', text='修改时间')
        self.tree.column('name', width=340)
        self.tree.column('mtime', width=180)
        self.tree.pack(fill='both', expand=True, pady=4)
        self.tree.bind('<Double-1>', self.on_tree_double_click)
        self.tree.bind('<<TreeviewSelect>>', self.on_selection_change)
        self.refresh_file_list()

    def browse_file(self):
        path = filedialog.askopenfilename(title='选择课表文件', filetypes=[('Excel','*.xls *.xlsx')])
        if path:
            self.file_path_var.set(path)

    def open_output_folder(self):
        if os.name == 'nt':
            os.startfile(OUTPUT_DIR)  # type: ignore[attr-defined]
        elif sys.platform == 'darwin':
            os.system(f'open "{OUTPUT_DIR}"')
        else:
            os.system(f'xdg-open "{OUTPUT_DIR}"')

    def start_convert(self):
        path = self.file_path_var.get().strip()
        if not path:
            messagebox.showwarning('提示','请先选择文件')
            return
        if not os.path.exists(path):
            messagebox.showerror('错误','文件不存在')
            return
        self.progress.set(10)
        self.status_var.set('正在转换中...')
        threading.Thread(target=self._do_convert, args=(path,), daemon=True).start()

    def _do_convert(self, path: str):
        try:
            header_scan = int(self.header_scan_var.get())
        except ValueError:
            header_scan = 15
        base_name = f"wakeup_schedule_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        out_path = os.path.join(OUTPUT_DIR, base_name)
        try:
            convert(path, out_path, header_scan_max=header_scan, week_offset=int(self.week_offset_var.get()), skip_no_location=self.skip_no_loc_var.get())
        except Exception as e:  # noqa: BLE001
            self.status_var.set(f'转换失败: {e}')
            self.progress.set(0)
            return
        self.progress.set(100)
        self.status_var.set(f'转换成功: {out_path}\n已可直接导入 WakeUp -> 课程表 -> 导入课表 -> 从文件导入 -> 从CSV')
        self.refresh_file_list()

    def refresh_file_list(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        if not os.path.isdir(OUTPUT_DIR):
            return
        files = []
        for name in os.listdir(OUTPUT_DIR):
            if name.lower().endswith('.csv'):
                fp = os.path.join(OUTPUT_DIR, name)
                try:
                    mt = os.path.getmtime(fp)
                except OSError:
                    continue
                files.append((name, mt))
        files.sort(key=lambda x: x[1], reverse=True)
        for name, mt in files[:50]:
            ts = datetime.fromtimestamp(mt).strftime('%Y-%m-%d %H:%M:%S')
            self.tree.insert('', 'end', values=(name, ts))
        self.copy_btn.configure(state='disabled')
        self.selected_output_file = None

    def on_tree_double_click(self, event):  # noqa: ARG002
        item = self.tree.selection()
        if not item:
            return
        values = self.tree.item(item[0], 'values')
        if not values:
            return
        file_name = values[0]
        target = os.path.join(OUTPUT_DIR, file_name)
        if not os.path.exists(target):
            self.status_var.set('文件已不存在，可能被删除。')
            self.refresh_file_list()
            return
        try:
            if os.name == 'nt':
                os.startfile(target)  # type: ignore[attr-defined]
            elif sys.platform == 'darwin':
                os.system(f'open "{target}"')
            else:
                os.system(f'xdg-open "{target}"')
        except Exception as e:  # noqa: BLE001
            messagebox.showerror('打开失败', str(e))

    def on_selection_change(self, event):  # noqa: ARG002
        item = self.tree.selection()
        if not item:
            self.copy_btn.configure(state='disabled')
            self.selected_output_file = None
            return
        values = self.tree.item(item[0], 'values')
        if not values:
            self.copy_btn.configure(state='disabled')
            self.selected_output_file = None
            return
        file_name = values[0]
        self.selected_output_file = os.path.join(OUTPUT_DIR, file_name)
        self.copy_btn.configure(state='normal')

    def copy_selected_path(self):
        if not self.selected_output_file or not os.path.exists(self.selected_output_file):
            self.copy_btn.configure(state='disabled')
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(self.selected_output_file)
            self.status_var.set(f'已复制路径: {self.selected_output_file}')
        except Exception as e:  # noqa: BLE001
            messagebox.showerror('复制失败', str(e))


if __name__ == '__main__':
    App().mainloop()
