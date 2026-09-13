import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import load_workbook, Workbook
import os
import sys

# 让 PyInstaller --add-data 把 assets 目录挂到 sys._MEIPASS
def resource_path(rel):
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)

# 体积优化：只在需要时才 import PIL 子模块，启动时删掉用不到的
# （PyInstaller 的 PIL hook 会把全部子模块打进来，ImageTk 只需要 Image 和 ImageTk）
try:
    from PIL import Image as _PIL_Image, ImageTk as _PIL_ImageTk
except ImportError:
    _PIL_Image = _PIL_ImageTk = None


class Excel2VCFConverter:
    def __init__(self, root):
        self.root = root
        self.root.title('Phone Hero · Excel → VCF')
        self.root.geometry('960x720')
        self.root.minsize(960, 600)
        self.root.configure(bg='#ffffff')

        # 全局白底
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('.', background='#ffffff', foreground='#1e293b')
        style.configure('TFrame', background='#ffffff')
        style.configure('Card.TFrame', background='#ffffff', relief='flat', borderwidth=1)
        style.configure('TLabel', background='#ffffff', foreground='#1e293b', font=('Microsoft YaHei UI', 10))
        style.configure('Title.TLabel', font=('Microsoft YaHei UI', 20, 'bold'), foreground='#0f172a')
        style.configure('Subtitle.TLabel', font=('Microsoft YaHei UI', 10), foreground='#64748b')
        style.configure('Section.TLabel', font=('Microsoft YaHei UI', 12, 'bold'), foreground='#0f172a')
        style.configure('Hint.TLabel', font=('Microsoft YaHei UI', 9), foreground='#94a3b8')
        style.configure('Success.TLabel', font=('Microsoft YaHei UI', 10), foreground='#16a34a')
        style.configure('Field.TLabel', font=('Microsoft YaHei UI', 10), foreground='#334155')
        style.configure('Primary.TButton', font=('Microsoft YaHei UI', 10, 'bold'), padding=(20, 8), background='#2563eb', foreground='#ffffff')
        style.map('Primary.TButton',
                  background=[('active', '#1d4ed8'), ('pressed', '#1e40af')],
                  foreground=[('active', '#ffffff')])
        style.configure('Ghost.TButton', font=('Microsoft YaHei UI', 9), padding=(10, 6))
        style.configure('Icon.TButton', font=('Microsoft YaHei UI', 10), padding=(2, 2), background='#f1f5f9')
        style.map('Icon.TButton', background=[('active', '#e2e8f0')])
        style.configure('TEntry', fieldbackground='#f8fafc', borderwidth=1, relief='flat', padding=6)

        # 根 grid：左工具区 + 右图区
        self.root.columnconfigure(0, weight=3)
        self.root.columnconfigure(1, weight=1, minsize=240)
        self.root.rowconfigure(0, weight=1)

        self.left = ttk.Frame(self.root)
        self.left.grid(row=0, column=0, sticky=(tk.N, tk.S, tk.E, tk.W), padx=20, pady=20)
        self.left.columnconfigure(0, weight=1)

        # === 左工具区 ===
        # 标题
        ttk.Label(self.left, text='Phone Hero', style='Title.TLabel').grid(row=0, column=0, sticky=tk.W)
        ttk.Label(self.left, text='Excel → VCF 批量转换 · 支持自定义字段映射', style='Subtitle.TLabel').grid(row=1, column=0, sticky=tk.W, pady=(2, 12))

        # 使用说明（言简意赅，4 行）
        hint_box = ttk.Frame(self.left, style='Card.TFrame')
        hint_box.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 14))
        self.left.rowconfigure(2, weight=0)
        hint_text = (
            "① 下载模板 →  ② 按格式录入 →  ③ 选 Excel →  ④ 转换\n"
            "生日填 2008/3/15（只知月日填 3/15）"
        )
        # 用 Label 多行显示，保持简洁
        hint_lbl = ttk.Label(hint_box, text=hint_text, style='Hint.TLabel', justify=tk.LEFT)
        hint_lbl.grid(row=0, column=0, sticky=tk.W, padx=14, pady=10)

        # Excel 文件选择区
        file_frame = ttk.Frame(self.left)
        file_frame.grid(row=3, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        file_frame.columnconfigure(0, weight=1)

        ttk.Label(file_frame, text='Excel 文件', style='Section.TLabel').grid(row=0, column=0, sticky=tk.W, pady=(0, 6))

        row = ttk.Frame(file_frame)
        row.grid(row=1, column=0, sticky=(tk.W, tk.E))
        row.columnconfigure(0, weight=1)
        self.excel_path = tk.StringVar()
        ttk.Entry(row, textvariable=self.excel_path).grid(row=0, column=0, sticky=(tk.W, tk.E), ipady=4)
        ttk.Button(row, text='浏览…', command=self.select_excel).grid(row=0, column=1, padx=(8, 0))
        ttk.Button(row, text='下载模板', command=self.download_template, style='Primary.TButton').grid(row=0, column=2, padx=(8, 0))

        # 字段映射卡片
        map_card = ttk.Frame(self.left, style='Card.TFrame')
        map_card.grid(row=4, column=0, sticky=(tk.N, tk.S, tk.W, tk.E), pady=(0, 14))
        self.left.rowconfigure(4, weight=1)
        map_card.columnconfigure(0, weight=1)
        map_card.columnconfigure(1, weight=1)

        # 标题行
        head = ttk.Frame(map_card)
        head.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), padx=14, pady=(12, 6))
        head.columnconfigure(1, weight=1)
        ttk.Label(head, text='字段映射', style='Section.TLabel').grid(row=0, column=0, sticky=tk.W)
        ttk.Button(head, text='+ 添加自定义字段', command=self.add_custom_field, style='Ghost.TButton').grid(row=0, column=2, sticky=tk.E)

        # 分隔线
        sep = ttk.Separator(map_card, orient='horizontal')
        sep.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), padx=14)

        # 预设字段
        self.field_card = map_card
        self.mappings = {
            'name':          {'label': '姓名',     'required': True},
            'student_id':    {'label': '学号',     'required': False},
            'class':         {'label': '班级',     'required': False},
            'title':         {'label': '职务',     'required': False},
            'dorm':          {'label': '宿舍',     'required': False},
            'student_phone': {'label': '学生电话', 'required': False, 'type': 'phone', 'phone_type': 'CELL'},
            'parent_phone':  {'label': '家长电话', 'required': False, 'type': 'phone', 'phone_type': 'HOME'},
            'birthday':      {'label': '生日',     'required': False, 'type': 'date'},
        }
        # 维护稳定顺序，删除/添加后整体重排
        self.field_order = list(self.mappings.keys())

        self.mapping_vars = {}
        self.mapping_frames = {}
        self._render_field_rows()

        # 底部状态 + 转换
        bottom = ttk.Frame(self.left)
        bottom.grid(row=5, column=0, sticky=(tk.W, tk.E), pady=(6, 0))
        bottom.columnconfigure(1, weight=1)
        self.convert_btn = ttk.Button(bottom, text='转换', command=self.convert, style='Primary.TButton')
        self.convert_btn.grid(row=0, column=0, sticky=tk.W)
        # 行1：诙谐小提示（测试 1-3 人）
        self.hint_lbl = ttk.Label(bottom, text='⚠ 直接塞通讯录 · 建议先拿 1-3 个熟人（班长）试一下水', style='Hint.TLabel')
        self.hint_lbl.grid(row=0, column=1, sticky=tk.W, padx=12)
        # 行1：右侧状态（转换成功/失败提示）
        self.status_var = tk.StringVar(value='准备就绪')
        self.status_lbl = ttk.Label(bottom, textvariable=self.status_var, style='Success.TLabel')
        self.status_lbl.grid(row=0, column=2, sticky=tk.E)
        # 行2：单独一行的旧数据更新提示（防止行1 被挤掉换行）
        self.update_lbl = ttk.Label(bottom, text='✏️ 更新少量联系人：在手机上直接编辑就好；批量更新比较麻烦，先用本工具全量重新导入后再手动改', style='Hint.TLabel')
        self.update_lbl.grid(row=1, column=0, columnspan=3, sticky=tk.W, pady=(4, 0))

        # === 右侧彩蛋区（默认关闭，点 🎁 才打开） ===
        self.right = ttk.Frame(self.root)
        self.right_visible = False
        self.egg_btn = ttk.Button(self.left, text='🎁 彩蛋', command=self.toggle_egg, style='Ghost.TButton')
        self.egg_btn.grid(row=6, column=0, sticky=tk.E, pady=(8, 0))

        self._hero_pil = None
        self._hero_tk = None
        self._hero_loaded = False

    def _render_field_rows(self):
        """根据 self.field_order 把所有字段渲染到 map_card 上，整齐排版 2 列。"""
        map_card = self.field_card  # 在 __init__ 里赋好
        # 先清掉旧 frames
        for f in list(self.mapping_frames.keys()):
            try:
                self.mapping_frames[f].destroy()
            except tk.TclError:
                pass
            del self.mapping_frames[f]
        # 再画
        col_count = 2
        for i, field in enumerate(self.field_order):
            info = self.mappings[field]
            r = (i // col_count) + 2
            c = i % col_count
            field_frame = ttk.Frame(map_card)
            field_frame.grid(row=r, column=c, sticky=(tk.W, tk.E), padx=14, pady=4)
            map_card.rowconfigure(r, weight=0)
            self.mapping_frames[field] = field_frame
            field_frame.columnconfigure(1, weight=1)

            label_text = f"{info['label']}{'(必填)' if info['required'] else ''}"
            ttk.Label(field_frame, text=label_text, style='Field.TLabel', width=8, anchor='w').grid(row=0, column=0, sticky=tk.W)

            if field not in self.mapping_vars:
                self.mapping_vars[field] = tk.StringVar(value=info['label'])
            ttk.Entry(field_frame, textvariable=self.mapping_vars[field]).grid(row=0, column=1, sticky=(tk.W, tk.E), ipady=3, padx=(8, 0))

            if not info['required']:
                ttk.Button(field_frame, text='×', width=2, command=lambda f=field: self.delete_field(f), style='Icon.TButton').grid(row=0, column=2, padx=(6, 0))

    def _load_hero_image(self):
        """延迟加载：第一次 toggle_egg 时才真正读图。"""
        if self._hero_loaded or _PIL_Image is None:
            return
        path = resource_path('assets/phone-hero.jpg')
        if not os.path.exists(path):
            path = resource_path('phone-hero.jpg')
        if not os.path.exists(path):
            return
        try:
            self._hero_pil = _PIL_Image.open(path).convert('RGB')
            self._hero_loaded = True
        except Exception as e:
            print('hero load error:', e, file=sys.stderr)
            self._hero_pil = None

    def _draw_hero(self):
        if not self._hero_pil or _PIL_Image is None:
            return
        cw = self.hero_canvas.winfo_width()
        ch = self.hero_canvas.winfo_height()
        if cw < 20 or ch < 20:
            return
        img_w, img_h = self._hero_pil.size
        scale = min(cw / img_w, ch / img_h)
        tw = max(1, int(img_w * scale))
        th = max(1, int(img_h * scale))
        resized = self._hero_pil.resize((tw, th), _PIL_Image.LANCZOS)
        self._hero_tk = _PIL_ImageTk.PhotoImage(resized)
        self.hero_canvas.delete('all')
        self.hero_canvas.create_image(cw // 2, ch // 2, image=self._hero_tk, anchor='center')

    def toggle_egg(self):
        """点击 🎁 切换彩蛋显示/隐藏。"""
        if self.right_visible:
            # 关闭：销毁右栏，恢复工具区占满
            self.right.destroy()
            self.root.columnconfigure(1, weight=0, minsize=0)
            self.right_visible = False
            self.egg_btn.configure(text='🎁 彩蛋')
        else:
            # 打开：建右栏，画图
            self._load_hero_image()
            self.root.columnconfigure(1, weight=1, minsize=240)
            self.right = ttk.Frame(self.root)
            self.right.grid(row=0, column=1, sticky=(tk.N, tk.S, tk.E, tk.W), padx=(0, 20), pady=20)
            self.right.columnconfigure(0, weight=1)
            self.right.rowconfigure(1, weight=1)
            ttk.Button(self.right, text='✕  收起', command=self.toggle_egg, style='Icon.TButton').grid(row=0, column=0, sticky=tk.E, pady=(0, 6))
            self.hero_canvas = tk.Canvas(self.right, bg='#f8fafc', highlightthickness=1, highlightbackground='#e2e8f0')
            self.hero_canvas.grid(row=1, column=0, sticky=(tk.N, tk.S, tk.E, tk.W))
            self.hero_canvas.bind('<Configure>', lambda e: self._draw_hero())
            self.root.after(150, self._draw_hero)
            self.right_visible = True
            self.egg_btn.configure(text='🎁 收起')
        self.right.columnconfigure(0, weight=1)
        self.right.rowconfigure(1, weight=1)
        self.close_btn = ttk.Button(self.right, text='✕  收起图', command=self.hide_hero, style='Icon.TButton')
        self.close_btn.grid(row=0, column=0, sticky=tk.E, pady=(0, 6))
        self.hero_canvas = tk.Canvas(self.right, bg='#f8fafc', highlightthickness=1, highlightbackground='#e2e8f0')
        self.hero_canvas.grid(row=1, column=0, sticky=(tk.N, tk.S, tk.E, tk.W))
        self.hero_canvas.bind('<Configure>', lambda e: self._draw_hero())
        self._draw_hero()
        # 复原左栏
        self.root.columnconfigure(1, weight=1, minsize=240)
        self.left.grid_configure(padx=20)

    def select_excel(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if filename:
            self.excel_path.set(filename)

    @staticmethod
    def normalize_birthday(value):
        """2008/3/15 → 2008-03-15；3/15 → --03-15。失败返回 None。"""
        import re
        from datetime import datetime
        if isinstance(value, datetime):
            return value.strftime('%Y-%m-%d')
        s = str(value).strip()
        if not s:
            return None
        m = re.fullmatch(r'(\d{1,4})[/\-](\d{1,2})[/\-](\d{1,2})', s)
        if m:
            y, mo, d = m.groups()
            try:
                return datetime(int(y), int(mo), int(d)).strftime('%Y-%m-%d')
            except ValueError:
                return None
        m = re.fullmatch(r'(\d{1,2})[/\-](\d{1,2})', s)
        if m:
            mo, d = m.groups()
            try:
                datetime(2000, int(mo), int(d))
                return f'--{int(mo):02d}-{int(d):02d}'
            except ValueError:
                return None
        return None

    def convert(self):
        if not self.excel_path.get():
            messagebox.showerror('提示', '请先选择 Excel 文件')
            return
        try:
            wb = load_workbook(self.excel_path.get())
            ws = wb.active
            headers = [cell.value for cell in ws[1]]

            field_indices = {}
            for field, var in self.mapping_vars.items():
                col = var.get()
                if col in headers:
                    field_indices[field] = headers.index(col)
                elif self.mappings[field]['required']:
                    messagebox.showerror('错误', f'找不到必填列 "{col}"')
                    return

            col_label = {idx: self.mappings[f]['label'] for f, idx in field_indices.items()}
            vcf = []
            for row in ws.iter_rows(min_row=2):
                if not any(cell.value for cell in row):
                    continue
                vcf.append('BEGIN:VCARD')
                vcf.append('VERSION:3.0')
                vcf.append('CATEGORIES:Phone Hero导入')
                handled = set()

                i = field_indices.get('name')
                if i is not None:
                    name = row[i].value or ''
                    vcf.append(f'FN:{name}')
                    vcf.append(f'N:{name};;;')
                    handled.add(i)

                for f in ['student_phone', 'parent_phone', 'class', 'title', 'dorm', 'birthday']:
                    i = field_indices.get(f)
                    if i is None:
                        continue
                    val = row[i].value
                    if not val:
                        handled.add(i)
                        continue
                    if f in ('student_phone', 'parent_phone'):
                        pt = self.mappings[f].get('phone_type', 'CELL')
                        vcf.append(f'TEL;TYPE={pt}:{val}')
                        handled.add(i)
                    elif f == 'class':
                        vcf.append(f'ORG:{val}')
                        handled.add(i)
                    elif f == 'title':
                        vcf.append(f'TITLE:{val}')
                        handled.add(i)
                    elif f == 'dorm':
                        # 宿舍作为 ADR 街道段；ADR 其它位置留空
                        vcf.append(f'ADR;TYPE=HOME:;;{val};;;;')
                        handled.add(i)
                    elif f == 'birthday':
                        b = self.normalize_birthday(val)
                        if b:
                            vcf.append(f'BDAY:{b}')
                            handled.add(i)
                        else:
                            col_label[i] = self.mappings[f]['label']

                # 备注：直接收集未映射字段；不再写批次号（实测不可行）
                notes = []
                for i, cell in enumerate(row):
                    if i in handled or i >= len(headers):
                        continue
                    if cell.value:
                        label = col_label.get(i, headers[i])
                        notes.append(f'{label}: {cell.value}')
                if notes:
                    vcf.append(f'NOTE:{"; ".join(notes)}')

                vcf.append('END:VCARD')

            out = os.path.splitext(self.excel_path.get())[0] + '.vcf'
            with open(out, 'w', encoding='utf-8') as f:
                f.write('\n'.join(vcf))
            self.status_var.set(f'✓ 已生成 {out}')
            messagebox.showinfo('完成', f'已生成 {out}')
        except Exception as e:
            messagebox.showerror('错误', f'转换失败：{e}')
            self.status_var.set(f'✗ {e}')

    def delete_field(self, field):
        if field not in self.mappings or self.mappings[field].get('required'):
            return
        del self.mappings[field]
        if field in self.mapping_vars:
            del self.mapping_vars[field]
        if field in self.field_order:
            self.field_order.remove(field)
        self._render_field_rows()

    def add_custom_field(self):
        dialog = tk.Toplevel(self.root)
        dialog.title('添加自定义字段')
        dialog.geometry('340x200')

        ttk.Label(dialog, text='字段名称：').grid(row=0, column=0, padx=10, pady=10, sticky=tk.W)
        fname = tk.StringVar()
        ttk.Entry(dialog, textvariable=fname).grid(row=0, column=1, padx=10, pady=10, sticky=(tk.W, tk.E))

        ttk.Label(dialog, text='Excel 列名：').grid(row=1, column=0, padx=10, pady=10, sticky=tk.W)
        cname = tk.StringVar()
        ttk.Entry(dialog, textvariable=cname).grid(row=1, column=1, padx=10, pady=10, sticky=(tk.W, tk.E))

        ttk.Label(dialog, text='字段类型：').grid(row=2, column=0, padx=10, pady=10, sticky=tk.W)
        ftype = tk.StringVar(value='note')
        ft_frame = ttk.Frame(dialog)
        ft_frame.grid(row=2, column=1, padx=10, pady=10, sticky=tk.W)
        ttk.Radiobutton(ft_frame, text='备注', value='note', variable=ftype).pack(side=tk.LEFT)
        ttk.Radiobutton(ft_frame, text='电话', value='phone', variable=ftype).pack(side=tk.LEFT, padx=(10, 0))
        ttk.Radiobutton(ft_frame, text='邮箱', value='email', variable=ftype).pack(side=tk.LEFT, padx=(10, 0))

        phone_frame = ttk.Frame(dialog)
        phone_frame.grid(row=3, column=0, columnspan=2, padx=10, pady=10, sticky=tk.W)
        ttk.Label(phone_frame, text='电话类型：').pack(side=tk.LEFT)
        phone_type = tk.StringVar(value='CELL')
        for txt, val in [('手机', 'CELL'), ('住宅', 'HOME'), ('单位', 'WORK'), ('其他', 'OTHER')]:
            ttk.Radiobutton(phone_frame, text=txt, value=val, variable=phone_type).pack(side=tk.LEFT, padx=6)

        def save():
            if not fname.get() or not cname.get():
                messagebox.showwarning('提示', '请填写字段名称和 Excel 列名', parent=dialog)
                return
            # 用稳定的递增 key，但同时维护 field_order 来真正决定排版
            key = f'custom_{len([k for k in self.mappings if k.startswith("custom_")]) + 1}'
            self.mappings[key] = {
                'label': fname.get(),
                'required': False,
                'type': ftype.get(),
                'phone_type': phone_type.get() if ftype.get() == 'phone' else None,
            }
            self.mapping_vars[key] = tk.StringVar(value=cname.get())
            self.field_order.append(key)
            self._render_field_rows()
            dialog.destroy()

        ttk.Button(dialog, text='保存', command=save, style='Primary.TButton').grid(row=4, column=0, columnspan=2, pady=14)

    def download_template(self):
        try:
            save_path = filedialog.asksaveasfilename(
                defaultextension='.xlsx',
                filetypes=[('Excel files', '*.xlsx')],
                initialfile='Phone Hero 联系人导入模板.xlsx',
            )
            if not save_path:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = '联系人信息'
            headers = [self.mapping_vars[f].get() for f in self.mappings if f in self.mapping_vars]
            ws.append(headers)
            if 'birthday' in self.mapping_vars:
                from openpyxl.comments import Comment
                bc_idx = headers.index(self.mapping_vars['birthday'].get())
                ws.cell(row=1, column=bc_idx + 1).comment = Comment('格式：2008/3/15；只知月日填 3/15', 'Phone Hero')
            wb.save(save_path)
            messagebox.showinfo('完成', '模板已生成')
        except Exception as e:
            messagebox.showerror('错误', f'下载模板失败：{e}')


if __name__ == '__main__':
    root = tk.Tk()
    app = Excel2VCFConverter(root)
    root.mainloop()