import sqlite3
import tempfile
import os
import subprocess
import threading
import ctypes
from ctypes import wintypes
from datetime import datetime, date
from tkinter import messagebox, ttk, Toplevel, StringVar, IntVar, BooleanVar, Entry, Text, scrolledtext, Menu, filedialog, font as tkfont

import ttkbootstrap as tb
from ttkbootstrap.constants import *
import openpyxl
from openpyxl.styles import Font

# 二维码
try:
    import qrcode
    from PIL import Image, ImageTk
    from io import BytesIO
    import base64
    QR_AVAILABLE = True
except ImportError:
    QR_AVAILABLE = False

# 条码
try:
    import barcode
    from barcode.writer import ImageWriter
    BARCODE_AVAILABLE = True
except ImportError:
    BARCODE_AVAILABLE = False

# 日期选择器
try:
    from tkcalendar import DateEntry
    CALENDAR_AVAILABLE = True
except ImportError:
    CALENDAR_AVAILABLE = False

# 尝试使用 win32print 以获取更可靠的打印机列表
try:
    import win32print
    WIN32PRINT_AVAILABLE = True
except ImportError:
    WIN32PRINT_AVAILABLE = False

# ======================= 打印机枚举（增强版） ========================
def get_printer_list():
    printers = []
    if WIN32PRINT_AVAILABLE:
        try:
            for printer in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS):
                printers.append(printer[2])
        except:
            pass
    if not printers:
        try:
            PRINTER_ENUM_LOCAL = 0x00000002
            PRINTER_ENUM_CONNECTIONS = 0x00000004
            flags = PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS
            level = 2
            needed = wintypes.DWORD()
            returned = wintypes.DWORD()
            winspool = ctypes.windll.winspool
            winspool.EnumPrintersW(flags, None, level, None, 0, ctypes.byref(needed), ctypes.byref(returned))
            if needed.value > 0:
                buffer = ctypes.create_string_buffer(needed.value)
                if winspool.EnumPrintersW(flags, None, level, buffer, needed, ctypes.byref(needed), ctypes.byref(returned)):
                    class PRINTER_INFO_2(ctypes.Structure):
                        _fields_ = [
                            ("pServerName", ctypes.c_wchar_p),
                            ("pPrinterName", ctypes.c_wchar_p),
                            ("pShareName", ctypes.c_wchar_p),
                            ("pPortName", ctypes.c_wchar_p),
                            ("pDriverName", ctypes.c_wchar_p),
                            ("pComment", ctypes.c_wchar_p),
                            ("pLocation", ctypes.c_wchar_p),
                            ("pDeviceMode", ctypes.c_void_p),
                            ("pSepFile", ctypes.c_wchar_p),
                            ("pPrintProcessor", ctypes.c_wchar_p),
                            ("pDatatype", ctypes.c_wchar_p),
                            ("pParameters", ctypes.c_wchar_p),
                            ("pSecurityDescriptor", ctypes.c_void_p),
                            ("Attributes", wintypes.DWORD),
                            ("Priority", wintypes.DWORD),
                            ("DefaultPriority", wintypes.DWORD),
                            ("StartTime", wintypes.DWORD),
                            ("UntilTime", wintypes.DWORD),
                            ("Status", wintypes.DWORD),
                            ("cJobs", wintypes.DWORD),
                            ("AveragePPM", wintypes.DWORD),
                        ]
                    info_array = (PRINTER_INFO_2 * returned.value).from_buffer(buffer)
                    for i in range(returned.value):
                        if info_array[i].pPrinterName:
                            printers.append(info_array[i].pPrinterName)
        except:
            pass
    printers = list(dict.fromkeys(printers))
    printers.sort()
    if not printers:
        printers = ["默认打印机"]
    return printers

# ======================= 数据库 ========================
class Database:
    def __init__(self, db_path="photo.db"):
        self.db_path = db_path
        self.init_db()

    def get_connection(self):
        conn = sqlite3.connect(self.db_path)
        conn.text_factory = str
        return conn

    def _clean(self, s):
        if s is None:
            return ""
        return ''.join(c for c in str(s) if not (0xD800 <= ord(c) <= 0xDFFF))

    def init_db(self):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute('''CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_no TEXT UNIQUE NOT NULL,
                customer TEXT,
                items TEXT,
                amount REAL,
                actual_amount REAL,
                create_time TEXT,
                remark TEXT
            )''')
            c.execute('''CREATE TABLE IF NOT EXISTS expenses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                expense_date TEXT,
                category TEXT,
                amount REAL,
                remark TEXT
            )''')
            c.execute('''CREATE TABLE IF NOT EXISTS data_preset (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                value TEXT,
                type TEXT
            )''')
            if c.execute("SELECT COUNT(*) FROM data_preset WHERE type='item'").fetchone()[0] == 0:
                defaults = [("证件照（含精修）", "49.0", "item"), ("全家福", "199.0", "item"), ("护照照片", "35.0", "item"), ("艺术照套餐", "599.0", "item")]
                for name, value, typ in defaults:
                    c.execute("INSERT INTO data_preset (name, value, type) VALUES (?,?,?)", (name, value, typ))

            c.execute('''CREATE TABLE IF NOT EXISTS config (key TEXT PRIMARY KEY, value TEXT)''')
            default_config = {
                'ticket_title': '仟佰贝摄影服务部',
                'ticket_footer': '谢谢惠顾，欢迎下次光临！',
                'shop_phone': '180-0926-7842',
                'width_chars': '48',
                'show_customer': 'yes',
                'show_items': 'yes',
                'show_remark': 'yes',
                'qr_enabled': 'yes',
                'qr_content': 'https://share.fnnas.net/s/a4beb3594af54b71b6',
                'qr_caption': '扫码联系我们',
                'qr_size': '60',        # 1.5 cm ≈ 60 px
                'printer_name': '',
                'print_copies': '1',
                'qr_image_path': ''
            }
            for k, v in default_config.items():
                c.execute("INSERT OR IGNORE INTO config (key, value) VALUES (?,?)", (k, self._clean(v)))
            conn.commit()

    def add_order(self, order_no, customer, items, amount, actual, remark):
        ct = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("INSERT INTO orders (order_no,customer,items,amount,actual_amount,create_time,remark) VALUES (?,?,?,?,?,?,?)",
                      (order_no, self._clean(customer), self._clean(items), amount, actual, ct, self._clean(remark)))
            return c.lastrowid

    def get_all_orders(self, start=None, end=None):
        with self.get_connection() as conn:
            c = conn.cursor()
            sql = "SELECT id,order_no,customer,items,amount,actual_amount,create_time,remark FROM orders"
            params = []
            if start and end:
                sql += " WHERE date(create_time) BETWEEN ? AND ?"
                params = [start, end]
            sql += " ORDER BY create_time DESC"
            c.execute(sql, params)
            return c.fetchall()

    def update_order(self, oid, customer, items, amount, actual, remark):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("UPDATE orders SET customer=?, items=?, amount=?, actual_amount=?, remark=? WHERE id=?",
                      (self._clean(customer), self._clean(items), amount, actual, self._clean(remark), oid))

    def delete_order(self, oid):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("DELETE FROM orders WHERE id=?", (oid,))

    def get_order_by_id(self, oid):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT * FROM orders WHERE id=?", (oid,))
            return c.fetchone()

    def get_next_order_serial(self, date_str):
        with self.get_connection() as conn:
            c = conn.cursor()
            prefix = date_str + "-"
            c.execute("SELECT order_no FROM orders WHERE order_no LIKE ?", (prefix + '%',))
            rows = c.fetchall()
            maxn = 0
            for (no,) in rows:
                try:
                    n = int(no.split('-')[-1])
                    if n > maxn:
                        maxn = n
                except:
                    pass
            return maxn + 1

    def add_expense(self, date_str, category, amount, remark):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("INSERT INTO expenses (expense_date, category, amount, remark) VALUES (?,?,?,?)",
                      (date_str, self._clean(category), amount, self._clean(remark)))

    def get_all_expenses(self, start=None, end=None, cat=None):
        with self.get_connection() as conn:
            c = conn.cursor()
            sql = "SELECT id,expense_date,category,amount,remark FROM expenses WHERE 1=1"
            params = []
            if start and end:
                sql += " AND expense_date BETWEEN ? AND ?"
                params.extend([start, end])
            if cat and cat != "全部":
                sql += " AND category = ?"
                params.append(cat)
            sql += " ORDER BY expense_date DESC"
            c.execute(sql, params)
            return c.fetchall()

    def update_expense(self, eid, date_str, category, amount, remark):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("UPDATE expenses SET expense_date=?, category=?, amount=?, remark=? WHERE id=?",
                      (date_str, self._clean(category), amount, self._clean(remark), eid))

    def delete_expense(self, eid):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("DELETE FROM expenses WHERE id=?", (eid,))

    def get_total_income(self, start=None, end=None):
        with self.get_connection() as conn:
            c = conn.cursor()
            sql = "SELECT SUM(actual_amount) FROM orders"
            params = []
            if start and end:
                sql += " WHERE date(create_time) BETWEEN ? AND ?"
                params = [start, end]
            c.execute(sql, params)
            res = c.fetchone()[0]
            return res if res else 0.0

    def get_total_expense(self, start=None, end=None, cat=None):
        with self.get_connection() as conn:
            c = conn.cursor()
            sql = "SELECT SUM(amount) FROM expenses WHERE 1=1"
            params = []
            if start and end:
                sql += " AND expense_date BETWEEN ? AND ?"
                params.extend([start, end])
            if cat and cat != "全部":
                sql += " AND category = ?"
                params.append(cat)
            c.execute(sql, params)
            res = c.fetchone()[0]
            return res if res else 0.0

    def get_all_preset_items(self):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT id, name, value, type FROM data_preset WHERE type='item' ORDER BY name")
            return c.fetchall()

    def add_preset_item(self, name, value, typ="item"):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("INSERT INTO data_preset (name, value, type) VALUES (?,?,?)", (self._clean(name), value, typ))

    def update_preset_item(self, pid, name, value, typ="item"):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("UPDATE data_preset SET name=?, value=?, type=? WHERE id=?", (self._clean(name), value, typ, pid))

    def delete_preset_item(self, pid):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("DELETE FROM data_preset WHERE id=?", (pid,))

    def get_all_presets_by_type(self, typ="item"):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT id, name, value FROM data_preset WHERE type=? ORDER BY name", (typ,))
            return c.fetchall()

    def get_config(self, key):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT value FROM config WHERE key=?", (key,))
            row = c.fetchone()
            return row[0] if row else None

    def set_config(self, key, val):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("INSERT OR REPLACE INTO config (key, value) VALUES (?,?)", (key, self._clean(val)))

    def get_all_configs(self):
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT key, value FROM config")
            return dict(c.fetchall())

# ======================= 小票生成 ========================
def generate_barcode_base64(order_no):
    if not BARCODE_AVAILABLE:
        return ""
    try:
        bar = barcode.get('code128', order_no, writer=ImageWriter())
        buffer = BytesIO()
        bar.write(buffer, options={"write_text": False})
        buffer.seek(0)
        img = Image.open(buffer)
        img = img.resize((150, 50), Image.Resampling.LANCZOS)
        buffer2 = BytesIO()
        img.save(buffer2, format="PNG")
        return f"data:image/png;base64,{base64.b64encode(buffer2.getvalue()).decode()}"
    except:
        return ""

def generate_ticket_html(order, cfg):
    title = cfg.get('ticket_title', '照相馆小票')
    footer = cfg.get('ticket_footer', '感谢惠顾')
    phone = cfg.get('shop_phone', '')
    show_cust = cfg.get('show_customer', 'yes') == 'yes'
    show_items = cfg.get('show_items', 'yes') == 'yes'
    show_remark = cfg.get('show_remark', 'yes') == 'yes'
    qr_enabled = cfg.get('qr_enabled', 'yes') == 'yes'
    qr_content = cfg.get('qr_content', '')
    qr_caption = cfg.get('qr_caption', '')
    qr_size = int(cfg.get('qr_size', '60'))   # 1.5 cm 约 60 像素
    qr_image_path = cfg.get('qr_image_path', '')
    qr_img_html = ""
    if qr_enabled:
        if qr_image_path and os.path.exists(qr_image_path):
            try:
                with open(qr_image_path, "rb") as f:
                    img_data = base64.b64encode(f.read()).decode()
                qr_img_html = f'<div class="qr-code"><img src="data:image/png;base64,{img_data}" width="{qr_size}"><br><small>{qr_caption}</small></div>'
            except:
                pass
        elif qr_content.strip() and QR_AVAILABLE:
            try:
                qr = qrcode.QRCode(version=1, error_correction=qrcode.constants.ERROR_CORRECT_L, box_size=4, border=2)
                qr.add_data(qr_content)
                qr.make(fit=True)
                img = qr.make_image(fill_color="black", back_color="white")
                img = img.resize((qr_size, qr_size), Image.Resampling.LANCZOS)
                buffer = BytesIO()
                img.save(buffer, format="PNG")
                qr_img_html = f'<div class="qr-code"><img src="data:image/png;base64,{base64.b64encode(buffer.getvalue()).decode()}" width="{qr_size}"><br><small>{qr_caption}</small></div>'
            except:
                pass
    barcode_html = ""
    barcode_img = generate_barcode_base64(order['order_no'])
    if barcode_img:
        barcode_html = f'<div class="barcode"><img src="{barcode_img}"></div>'

    left_content = f'''
<div class="left-content">
    <div>订单号：{order['order_no']}</div>
    <div>日期：{order['create_time']}</div>
'''
    if show_cust:
        left_content += f'    <div>客户：{order["customer"] or "散客"}</div>\n'
    if show_items:
        items_display = order["items"].replace('\n', '<br>')
        left_content += f'    <div>项目：<br>{items_display}</div>\n'
    left_content += f'''    <div class="info-row"><span>应收：</span><span>￥{order["amount"]:.2f}</span></div>
    <div class="info-row"><span>实收：</span><span>￥{order["actual_amount"]:.2f}</span></div>
'''
    if show_remark and order["remark"]:
        left_content += f'    <div>备注：{order["remark"]}</div>\n'
    left_content += '</div>'

    html = f'''<!DOCTYPE html>
<html><head><meta charset="UTF-8">
<style>
    body {{ font-family: '微软雅黑', 'Courier New', monospace; width: 8cm; margin: 0 auto; padding: 2mm; background: white; }}
    .container {{ display: flex; justify-content: space-between; align-items: flex-start; }}
    .left-content {{ flex: 1; }}
    .qr-code {{ margin-left: 10px; text-align: center; }}
    .barcode {{ text-align: center; margin-bottom: 5px; }}
    .line {{ border-top: 1px dashed #aaa; margin: 4px 0; }}
    .info-row {{ display: flex; justify-content: space-between; }}
    .footer {{ margin-top: 8px; text-align: center; }}
    .header {{ text-align: center; font-size: 16px; font-weight: bold; margin-bottom: 5px; }}
</style></head>
<body>
<div class="header">{title}</div>
<div class="center">{phone}</div>
<div class="line"></div>
<div class="container">
    {left_content}
    {qr_img_html}
</div>
<div class="line"></div>
<div class="footer">{footer}</div>
</body></html>'''
    return html

def generate_ticket_text(order, cfg):
    title = cfg.get('ticket_title', '照相馆小票')
    footer = cfg.get('ticket_footer', '感谢惠顾')
    phone = cfg.get('shop_phone', '')
    width = int(cfg.get('width_chars', 48))
    show_cust = cfg.get('show_customer', 'yes') == 'yes'
    show_items = cfg.get('show_items', 'yes') == 'yes'
    show_remark = cfg.get('show_remark', 'yes') == 'yes'
    line = "=" * width
    lines = [title.center(width), phone.center(width), line,
             f"订单号：{order['order_no']}", f"日期：{order['create_time']}"]
    if show_cust:
        lines.append(f"客户：{order['customer'] or '散客'}")
    if show_items:
        lines.append(f"项目：{order['items'].replace(chr(10), '；')}")
    lines.append(f"应收：￥{order['amount']:.2f}")
    lines.append(f"实收：￥{order['actual_amount']:.2f}")
    if show_remark and order['remark']:
        lines.append(f"备注：{order['remark']}")
    lines.extend([line, footer.center(width)])
    return "\n".join(lines)

def print_ticket(order, cfg, parent):
    from PIL import ImageTk
    text_content = generate_ticket_text(order, cfg)
    preview_win = Toplevel(parent)
    preview_win.title("小票预览")
    preview_win.geometry("500x800")
    preview_win.update_idletasks()
    x = (preview_win.winfo_screenwidth() - 500) // 2
    y = (preview_win.winfo_screenheight() - 800) // 2
    preview_win.geometry(f"+{x}+{y}")

    text_widget = scrolledtext.ScrolledText(preview_win, wrap=WORD)
    text_widget.pack(fill=BOTH, expand=YES, padx=10, pady=10)
    text_widget.insert(INSERT, text_content)
    text_widget.config(state=DISABLED)

    # 显示二维码（如果启用）
    if cfg.get('qr_enabled', 'yes') == 'yes' and QR_AVAILABLE:
        qr_size = int(cfg.get('qr_size', '60'))
        qr_image_path = cfg.get('qr_image_path', '')
        qr_content = cfg.get('qr_content', '')
        qr_caption = cfg.get('qr_caption', '')
        qr_img = None
        if qr_image_path and os.path.exists(qr_image_path):
            try:
                img = Image.open(qr_image_path)
                img = img.resize((qr_size, qr_size), Image.Resampling.LANCZOS)
                qr_img = ImageTk.PhotoImage(img)
            except:
                pass
        elif qr_content.strip():
            try:
                qr = qrcode.QRCode(version=1, error_correction=qrcode.constants.ERROR_CORRECT_L, box_size=4, border=2)
                qr.add_data(qr_content)
                qr.make(fit=True)
                img = qr.make_image(fill_color="black", back_color="white")
                img = img.resize((qr_size, qr_size), Image.Resampling.LANCZOS)
                qr_img = ImageTk.PhotoImage(img)
            except:
                pass
        if qr_img:
            qr_frame = tb.Frame(preview_win)
            qr_frame.pack(side=RIGHT, padx=10, pady=10)
            qr_label = tb.Label(qr_frame, image=qr_img)
            qr_label.image = qr_img
            qr_label.pack()
            if qr_caption:
                tb.Label(qr_frame, text=qr_caption).pack()

    tool_frame = tb.Frame(preview_win)
    tool_frame.pack(fill=X, pady=10)
    tb.Label(tool_frame, text="打印机:").pack(side=LEFT, padx=5)
    printer_var = StringVar()
    printer_combo = ttk.Combobox(tool_frame, textvariable=printer_var, values=get_printer_list(), width=30)
    printer_combo.pack(side=LEFT, padx=5)
    saved_printer = cfg.get('printer_name', '')
    if saved_printer in printer_combo['values']:
        printer_var.set(saved_printer)
    else:
        printer_var.set("默认打印机")
    tb.Label(tool_frame, text="份数:").pack(side=LEFT, padx=5)
    copies_var = IntVar(value=int(cfg.get('print_copies', '1')))
    copies_spin = tb.Spinbox(tool_frame, from_=1, to=9, textvariable=copies_var, width=5)
    copies_spin.pack(side=LEFT, padx=5)

    def do_print():
        copies = copies_var.get()
        printer = printer_var.get()
        with tempfile.NamedTemporaryFile('w', suffix='.txt', delete=False, encoding='utf-8') as f:
            f.write(text_content)
            tmp = f.name
        try:
            if printer and printer != "默认打印机":
                ps_cmd = f'Get-Content "{tmp}" | Out-Printer -Name "{printer}"'
                for _ in range(copies):
                    subprocess.run(["powershell", "-Command", ps_cmd], capture_output=True)
            else:
                for _ in range(copies):
                    subprocess.run(['notepad', '/p', tmp], check=False)
            messagebox.showinfo("打印", f"已发送 {copies} 份到打印机{(' ' + printer) if printer else ''}")
        except Exception as e:
            messagebox.showerror("打印失败", str(e))
        finally:
            threading.Timer(3.0, lambda: os.unlink(tmp)).start()

    def export_html():
        html = generate_ticket_html(order, cfg)
        file_path = filedialog.asksaveasfilename(defaultextension=".html", filetypes=[("HTML files", "*.html")])
        if file_path:
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(html)
            messagebox.showinfo("导出成功", f"已保存到 {file_path}\n可使用浏览器打开并打印。")

    tb.Button(tool_frame, text="打印", bootstyle=PRIMARY, command=do_print).pack(side=LEFT, padx=10)
    tb.Button(tool_frame, text="导出HTML", bootstyle=SECONDARY, command=export_html).pack(side=LEFT, padx=5)
    tb.Button(tool_frame, text="关闭", bootstyle=SECONDARY, command=preview_win.destroy).pack(side=LEFT, padx=5)

# ======================= 数据预设管理 ========================
class DataPresetDialog(Toplevel):
    def __init__(self, parent, db):
        super().__init__(parent)
        self.db = db
        self.title("数据预设管理")
        self.geometry("700x550")
        self.center()
        self.create_widgets()
        self.load_items()
        self.grab_set()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def create_widgets(self):
        frame = tb.Frame(self, padding=10)
        frame.pack(fill=BOTH, expand=YES)

        add_frame = tb.LabelFrame(frame, text="新增预设")
        add_frame.pack(fill=X, pady=5)
        inner_add = tb.Frame(add_frame, padding=5)
        inner_add.pack(fill=X)
        tb.Label(inner_add, text="名称:").grid(row=0, column=0, sticky=W)
        self.new_name = tb.Entry(inner_add, width=20)
        self.new_name.grid(row=0, column=1, padx=5)
        tb.Label(inner_add, text="值:").grid(row=0, column=2, sticky=W)
        self.new_value = tb.Entry(inner_add, width=15)
        self.new_value.grid(row=0, column=3, padx=5)
        tb.Label(inner_add, text="类型:").grid(row=0, column=4, sticky=W)
        self.new_type = ttk.Combobox(inner_add, values=["item", "data"], width=8)
        self.new_type.set("item")
        self.new_type.grid(row=0, column=5, padx=5)
        tb.Button(inner_add, text="添加", bootstyle=SUCCESS, command=self.add_item).grid(row=0, column=6, padx=5)

        list_frame = tb.LabelFrame(frame, text="预设列表")
        list_frame.pack(fill=BOTH, expand=YES, pady=5)
        inner_list = tb.Frame(list_frame, padding=5)
        inner_list.pack(fill=BOTH, expand=YES)
        columns = ["ID", "名称", "值", "类型"]
        self.tree = tb.Treeview(inner_list, columns=columns, show=HEADINGS, bootstyle=PRIMARY)
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=120)
        style = ttk.Style()
        style.configure("PresetTree.Treeview", rowheight=60)
        self.tree.configure(style="PresetTree.Treeview")
        self.tree.pack(fill=BOTH, expand=YES)
        btn_frame = tb.Frame(inner_list)
        btn_frame.pack(fill=X, pady=5)
        tb.Button(btn_frame, text="编辑", bootstyle=INFO, command=self.edit_item).pack(side=LEFT, padx=5)
        tb.Button(btn_frame, text="删除", bootstyle=DANGER, command=self.delete_item).pack(side=LEFT, padx=5)
        tb.Button(btn_frame, text="关闭", bootstyle=SECONDARY, command=self.destroy).pack(side=RIGHT, padx=5)

    def load_items(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        items = self.db.get_all_preset_items()
        for idx, item in enumerate(items):
            tag = 'even' if idx % 2 == 0 else 'odd'
            self.tree.insert('', END, values=(item[0], item[1], item[2], item[3]), tags=(tag,))
        self.tree.tag_configure('even', background='#2C2C2C')
        self.tree.tag_configure('odd', background='#1E1E1E')

    def add_item(self):
        name = self.new_name.get().strip()
        value = self.new_value.get().strip()
        typ = self.new_type.get()
        if not name:
            messagebox.showwarning("提示", "名称不能为空")
            return
        self.db.add_preset_item(name, value, typ)
        self.load_items()
        self.new_name.delete(0, END)
        self.new_value.delete(0, END)

    def edit_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一个项目")
            return
        pid = self.tree.item(sel[0])['values'][0]
        dialog = Toplevel(self)
        dialog.title("编辑预设")
        dialog.geometry("450x250")
        frame = tb.Frame(dialog, padding=10)
        frame.pack(fill=BOTH, expand=YES)
        tb.Label(frame, text="名称:").grid(row=0, column=0, sticky=W)
        name_var = StringVar()
        tb.Entry(frame, textvariable=name_var, width=25).grid(row=0, column=1, pady=5)
        tb.Label(frame, text="值:").grid(row=1, column=0, sticky=W)
        value_var = StringVar()
        tb.Entry(frame, textvariable=value_var, width=15).grid(row=1, column=1, pady=5)
        tb.Label(frame, text="类型:").grid(row=2, column=0, sticky=W)
        type_combo = ttk.Combobox(frame, values=["item", "data"], width=8)
        type_combo.grid(row=2, column=1, pady=5)
        for item in self.db.get_all_preset_items():
            if item[0] == pid:
                name_var.set(item[1])
                value_var.set(item[2])
                type_combo.set(item[3])
                break
        def save():
            name = name_var.get().strip()
            value = value_var.get().strip()
            typ = type_combo.get()
            if not name:
                messagebox.showwarning("提示", "名称不能为空")
                return
            self.db.update_preset_item(pid, name, value, typ)
            self.load_items()
            dialog.destroy()
        tb.Button(frame, text="保存", bootstyle=SUCCESS, command=save).pack(pady=20)
        dialog.grab_set()

    def delete_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一个项目")
            return
        if messagebox.askyesno("确认", "删除后不可恢复，是否继续？"):
            pid = self.tree.item(sel[0])['values'][0]
            self.db.delete_preset_item(pid)
            self.load_items()

# ======================= 小票设置窗口 ========================
class TicketSettingsDialog(Toplevel):
    def __init__(self, parent, db):
        super().__init__(parent)
        self.db = db
        self.title("系统设置")
        self.geometry("1000x800")
        self.center()
        self.resizable(True, True)
        self.cfg = self.db.get_all_configs()
        self.create_widgets()
        self.load_printers()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.grab_set()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def load_printers(self):
        printers = get_printer_list()
        self.printer_combo['values'] = printers
        cur = self.cfg.get('printer_name', '')
        if cur in printers:
            self.printer_combo.set(cur)
        else:
            self.printer_combo.set("默认打印机")
            if cur and cur != "默认打印机":
                self.manual_printer_var.set(cur)

    def test_printer(self):
        selected = self.printer_combo.get().strip()
        if not selected or selected == "默认打印机":
            try:
                if WIN32PRINT_AVAILABLE:
                    selected = win32print.GetDefaultPrinter()
                else:
                    buf = ctypes.create_unicode_buffer(1024)
                    ctypes.windll.winspool.GetDefaultPrinterW(buf, ctypes.byref(ctypes.c_int(1024)))
                    selected = buf.value
                if not selected:
                    messagebox.showwarning("测试失败", "无法获取默认打印机")
                    return
            except:
                messagebox.showwarning("测试失败", "未选择具体打印机且无法获取默认打印机")
                return
        try:
            if WIN32PRINT_AVAILABLE:
                hprinter = win32print.OpenPrinter(selected)
                win32print.ClosePrinter(hprinter)
            else:
                hprinter = ctypes.c_void_p()
                if ctypes.windll.winspool.OpenPrinterW(selected, ctypes.byref(hprinter), None):
                    ctypes.windll.winspool.ClosePrinter(hprinter)
                else:
                    raise Exception("无法打开打印机")
            messagebox.showinfo("测试成功", f"打印机 [{selected}] 可用。")
        except Exception as e:
            messagebox.showerror("测试失败", f"无法连接到打印机 [{selected}]\n错误：{str(e)}")

    def select_qr_image(self):
        file_path = filedialog.askopenfilename(filetypes=[("Image files", "*.png *.jpg *.jpeg *.bmp")])
        if file_path:
            self.qr_image_path_var.set(file_path)

    def create_widgets(self):
        main_frame = tb.Frame(self)
        main_frame.pack(fill=BOTH, expand=YES)

        nb = tb.Notebook(main_frame)
        nb.pack(fill=BOTH, expand=YES, padx=10, pady=10)

        # ========== 标签页1：打印机设置 ==========
        printer_frame = tb.Frame(nb)
        nb.add(printer_frame, text="🖨️ 打印机设置")
        printer_inner = tb.Frame(printer_frame, padding=30)
        printer_inner.pack(fill=BOTH, expand=YES)

        tb.Label(printer_inner, text="从列表选择打印机:", font=("", 14)).pack(anchor=W, pady=(0,10))
        self.printer_combo = ttk.Combobox(printer_inner, width=60, font=("", 12))
        self.printer_combo.pack(fill=X, pady=5)
        btn_frame = tb.Frame(printer_inner)
        btn_frame.pack(fill=X, pady=15)
        tb.Button(btn_frame, text="刷新打印机列表", bootstyle=INFO, command=self.load_printers, width=18).pack(side=LEFT, padx=5)
        tb.Button(btn_frame, text="测试打印机", bootstyle=SECONDARY, command=self.test_printer, width=12).pack(side=LEFT, padx=5)

        tb.Label(printer_inner, text="或手动输入打印机名称（如果列表中没有）:", font=("", 14)).pack(anchor=W, pady=(20,10))
        self.manual_printer_var = StringVar()
        manual_entry = tb.Entry(printer_inner, textvariable=self.manual_printer_var, width=60, font=("", 12))
        manual_entry.pack(fill=X, pady=5)
        tb.Label(printer_inner, text="提示：手动输入的打印机名称将优先于下拉选择。", font=("", 10), bootstyle="info").pack(anchor=W, pady=(5,0))

        tb.Label(printer_inner, text="默认打印份数:", font=("", 14)).pack(anchor=W, pady=(20,10))
        self.copies = tb.Spinbox(printer_inner, from_=1, to=9, width=10, font=("", 12))
        self.copies.delete(0, END)
        self.copies.insert(0, self.cfg.get('print_copies', '1'))
        self.copies.pack(anchor=W, pady=5)

        tb.Label(printer_inner, text="提示：以上打印机和份数将作为全局默认设置，打印小票时自动选用。",
                 font=("", 10), bootstyle="info").pack(anchor=W, pady=(30,0))

        # ========== 标签页2：小票样式 ==========
        style_frame = tb.Frame(nb)
        nb.add(style_frame, text="📄 小票样式")
        canvas_frame = tb.Frame(style_frame)
        canvas_frame.pack(fill=BOTH, expand=YES)
        canvas = tb.Canvas(canvas_frame, borderwidth=0, highlightthickness=0)
        scrollbar = tb.Scrollbar(canvas_frame, orient=VERTICAL, command=canvas.yview)
        scrollable_frame = tb.Frame(canvas)
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=LEFT, fill=BOTH, expand=YES)
        scrollbar.pack(side=RIGHT, fill=Y)

        row = 0
        tb.Label(scrollable_frame, text="商店名称（标题）:").grid(row=row, column=0, sticky=W, pady=12, padx=20)
        self.title_var = StringVar(value=self.cfg.get('ticket_title', '仟佰贝摄影服务部'))
        tb.Entry(scrollable_frame, textvariable=self.title_var, width=40).grid(row=row, column=1, pady=12, padx=20, sticky=W)
        row += 1
        tb.Label(scrollable_frame, text="小票页脚:").grid(row=row, column=0, sticky=W, pady=12, padx=20)
        self.footer_var = StringVar(value=self.cfg.get('ticket_footer', '谢谢惠顾，欢迎下次光临！'))
        tb.Entry(scrollable_frame, textvariable=self.footer_var, width=40).grid(row=row, column=1, pady=12, padx=20, sticky=W)
        row += 1
        tb.Label(scrollable_frame, text="联系电话:").grid(row=row, column=0, sticky=W, pady=12, padx=20)
        self.phone_var = StringVar(value=self.cfg.get('shop_phone', '180-0926-7842'))
        tb.Entry(scrollable_frame, textvariable=self.phone_var, width=40).grid(row=row, column=1, pady=12, padx=20, sticky=W)
        row += 1
        tb.Label(scrollable_frame, text="纸宽(字符数):").grid(row=row, column=0, sticky=W, pady=12, padx=20)
        self.width_var = IntVar(value=int(self.cfg.get('width_chars', '48')))
        tb.Spinbox(scrollable_frame, from_=32, to=80, textvariable=self.width_var, width=10).grid(row=row, column=1, sticky=W, pady=12, padx=20)
        row += 1
        self.show_cust = BooleanVar(value=(self.cfg.get('show_customer', 'yes') == 'yes'))
        tb.Checkbutton(scrollable_frame, text="显示客户名", variable=self.show_cust).grid(row=row, column=0, columnspan=2, sticky=W, pady=8, padx=40)
        row += 1
        self.show_items = BooleanVar(value=(self.cfg.get('show_items', 'yes') == 'yes'))
        tb.Checkbutton(scrollable_frame, text="显示项目", variable=self.show_items).grid(row=row, column=0, columnspan=2, sticky=W, pady=8, padx=40)
        row += 1
        self.show_remark = BooleanVar(value=(self.cfg.get('show_remark', 'yes') == 'yes'))
        tb.Checkbutton(scrollable_frame, text="显示备注", variable=self.show_remark).grid(row=row, column=0, columnspan=2, sticky=W, pady=8, padx=40)
        row += 1

        # 二维码设置 (避免使用LabelFrame的padding)
        qf = tb.Frame(scrollable_frame)
        qf.grid(row=row, column=0, columnspan=2, sticky=EW, pady=12, padx=20)
        border_frame = tb.Frame(qf, style="danger.TFrame", borderwidth=1, relief="solid")
        border_frame.pack(fill=BOTH, expand=YES)
        inner_qf = tb.Frame(border_frame, padding=10)
        inner_qf.pack(fill=BOTH, expand=YES)
        tb.Label(inner_qf, text="二维码设置", font=("", 14, "bold")).pack(anchor=W)

        qr_in = tb.Frame(inner_qf)
        qr_in.pack(fill=X, pady=5)
        self.qr_en = BooleanVar(value=(self.cfg.get('qr_enabled', 'yes') == 'yes'))
        tb.Checkbutton(qr_in, text="启用二维码", variable=self.qr_en).pack(anchor=W)
        tb.Label(qr_in, text="二维码内容:").pack(anchor=W, pady=(10,0))
        self.qr_cont = Text(qr_in, height=3, width=50)
        self.qr_cont.insert(1.0, self.cfg.get('qr_content', ''))
        self.qr_cont.pack(fill=X, pady=5)
        tb.Label(qr_in, text="二维码说明文字:").pack(anchor=W)
        self.qr_cap = tb.Entry(qr_in, width=50)
        self.qr_cap.insert(0, self.cfg.get('qr_caption', ''))
        self.qr_cap.pack(fill=X, pady=5)
        tb.Label(qr_in, text="二维码大小(像素，1.5cm≈60px):").pack(anchor=W)
        self.qr_size = tb.Spinbox(qr_in, from_=40, to=200, increment=5, width=10)
        self.qr_size.delete(0, END)
        self.qr_size.insert(0, self.cfg.get('qr_size', '60'))
        self.qr_size.pack(anchor=W, pady=5)
        tb.Label(qr_in, text="自定义二维码图片:").pack(anchor=W)
        qr_img_frame = tb.Frame(qr_in)
        qr_img_frame.pack(fill=X, pady=5)
        self.qr_image_path_var = StringVar(value=self.cfg.get('qr_image_path', ''))
        tb.Entry(qr_img_frame, textvariable=self.qr_image_path_var, width=40).pack(side=LEFT, padx=5)
        tb.Button(qr_img_frame, text="选择图片", bootstyle=INFO, command=self.select_qr_image).pack(side=LEFT, padx=5)

        scrollable_frame.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))

        # ========== 标签页3：数据预设 ==========
        preset_frame = tb.Frame(nb)
        nb.add(preset_frame, text="📊 数据预设")
        self.create_preset_page(preset_frame)

        # ========== 底部按钮 ==========
        bottom_frame = tb.Frame(main_frame)
        bottom_frame.pack(side=BOTTOM, fill=X, pady=15, padx=20)
        tb.Button(bottom_frame, text="保存所有设置", bootstyle=SUCCESS, command=self.save_and_close).pack(side=LEFT, padx=10)
        tb.Button(bottom_frame, text="取消", bootstyle=SECONDARY, command=self.destroy).pack(side=LEFT, padx=10)

    def create_preset_page(self, parent):
        frame = tb.Frame(parent, padding=10)
        frame.pack(fill=BOTH, expand=YES)
        add_frame = tb.LabelFrame(frame, text="新增预设")
        add_frame.pack(fill=X, pady=5)
        inner_add = tb.Frame(add_frame, padding=5)
        inner_add.pack(fill=X)
        tb.Label(inner_add, text="名称:").grid(row=0, column=0, sticky=W)
        self.preset_new_name = tb.Entry(inner_add, width=20)
        self.preset_new_name.grid(row=0, column=1, padx=5)
        tb.Label(inner_add, text="值:").grid(row=0, column=2, sticky=W)
        self.preset_new_value = tb.Entry(inner_add, width=15)
        self.preset_new_value.grid(row=0, column=3, padx=5)
        tb.Label(inner_add, text="类型:").grid(row=0, column=4, sticky=W)
        self.preset_new_type = ttk.Combobox(inner_add, values=["item", "data"], width=8)
        self.preset_new_type.set("item")
        self.preset_new_type.grid(row=0, column=5, padx=5)
        tb.Button(inner_add, text="添加", bootstyle=SUCCESS, command=self.add_preset).grid(row=0, column=6, padx=5)

        list_frame = tb.LabelFrame(frame, text="预设列表")
        list_frame.pack(fill=BOTH, expand=YES, pady=5)
        inner_list = tb.Frame(list_frame, padding=5)
        inner_list.pack(fill=BOTH, expand=YES)
        columns = ["ID", "名称", "值", "类型"]
        self.preset_tree = tb.Treeview(inner_list, columns=columns, show=HEADINGS, bootstyle=PRIMARY)
        for col in columns:
            self.preset_tree.heading(col, text=col)
            self.preset_tree.column(col, width=120)
        style = ttk.Style()
        style.configure("PresetTree2.Treeview", rowheight=60)
        self.preset_tree.configure(style="PresetTree2.Treeview")
        self.preset_tree.pack(fill=BOTH, expand=YES)
        btn_frame = tb.Frame(inner_list)
        btn_frame.pack(fill=X, pady=5)
        tb.Button(btn_frame, text="编辑", bootstyle=INFO, command=self.edit_preset).pack(side=LEFT, padx=5)
        tb.Button(btn_frame, text="删除", bootstyle=DANGER, command=self.delete_preset).pack(side=LEFT, padx=5)
        self.load_preset_list()

    def load_preset_list(self):
        for row in self.preset_tree.get_children():
            self.preset_tree.delete(row)
        items = self.db.get_all_preset_items()
        for idx, item in enumerate(items):
            tag = 'even' if idx % 2 == 0 else 'odd'
            self.preset_tree.insert('', END, values=(item[0], item[1], item[2], item[3]), tags=(tag,))
        self.preset_tree.tag_configure('even', background='#2C2C2C')
        self.preset_tree.tag_configure('odd', background='#1E1E1E')

    def add_preset(self):
        name = self.preset_new_name.get().strip()
        value = self.preset_new_value.get().strip()
        typ = self.preset_new_type.get()
        if not name:
            messagebox.showwarning("提示", "名称不能为空")
            return
        self.db.add_preset_item(name, value, typ)
        self.load_preset_list()
        self.preset_new_name.delete(0, END)
        self.preset_new_value.delete(0, END)

    def edit_preset(self):
        sel = self.preset_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一个项目")
            return
        pid = self.preset_tree.item(sel[0])['values'][0]
        dialog = Toplevel(self)
        dialog.title("编辑预设")
        dialog.geometry("500x300")
        frame = tb.Frame(dialog, padding=10)
        frame.pack(fill=BOTH, expand=YES)
        tb.Label(frame, text="名称:").grid(row=0, column=0, sticky=W)
        name_var = StringVar()
        tb.Entry(frame, textvariable=name_var, width=25).grid(row=0, column=1, pady=10)
        tb.Label(frame, text="值:").grid(row=1, column=0, sticky=W)
        value_var = StringVar()
        tb.Entry(frame, textvariable=value_var, width=15).grid(row=1, column=1, pady=10)
        tb.Label(frame, text="类型:").grid(row=2, column=0, sticky=W)
        type_combo = ttk.Combobox(frame, values=["item", "data"], width=8)
        type_combo.grid(row=2, column=1, pady=10)
        for item in self.db.get_all_preset_items():
            if item[0] == pid:
                name_var.set(item[1])
                value_var.set(item[2])
                type_combo.set(item[3])
                break
        def save():
            name = name_var.get().strip()
            value = value_var.get().strip()
            typ = type_combo.get()
            if not name:
                messagebox.showwarning("提示", "名称不能为空")
                return
            self.db.update_preset_item(pid, name, value, typ)
            self.load_preset_list()
            dialog.destroy()
        tb.Button(frame, text="保存", bootstyle=SUCCESS, command=save).pack(pady=20)
        dialog.grab_set()

    def delete_preset(self):
        sel = self.preset_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一个项目")
            return
        if messagebox.askyesno("确认", "删除后不可恢复，是否继续？"):
            pid = self.preset_tree.item(sel[0])['values'][0]
            self.db.delete_preset_item(pid)
            self.load_preset_list()

    def save_config(self):
        try:
            printer_name = self.manual_printer_var.get().strip()
            if not printer_name:
                printer_name = self.printer_combo.get().strip()
            self.db.set_config('printer_name', printer_name)
            self.db.set_config('print_copies', self.copies.get().strip())

            self.db.set_config('ticket_title', self.title_var.get().strip())
            self.db.set_config('ticket_footer', self.footer_var.get().strip())
            self.db.set_config('shop_phone', self.phone_var.get().strip())
            self.db.set_config('width_chars', str(self.width_var.get()))
            self.db.set_config('show_customer', 'yes' if self.show_cust.get() else 'no')
            self.db.set_config('show_items', 'yes' if self.show_items.get() else 'no')
            self.db.set_config('show_remark', 'yes' if self.show_remark.get() else 'no')
            self.db.set_config('qr_enabled', 'yes' if self.qr_en.get() else 'no')
            self.db.set_config('qr_content', self.qr_cont.get("1.0", "end-1c").strip())
            self.db.set_config('qr_caption', self.qr_cap.get().strip())
            self.db.set_config('qr_size', self.qr_size.get().strip())
            self.db.set_config('qr_image_path', self.qr_image_path_var.get().strip())
            messagebox.showinfo("保存成功", "所有设置已保存")
        except Exception as e:
            messagebox.showerror("保存出错", f"发生异常：{str(e)}")

    def save_and_close(self):
        self.save_config()
        self.destroy()

    def on_close(self):
        if messagebox.askyesno("提示", "是否保存当前设置？", icon='question'):
            self.save_and_close()
        else:
            self.destroy()

# ======================= 订单编辑窗口 ========================
class OrderEditDialog(Toplevel):
    def __init__(self, parent, db, order_id=None, readonly=False):
        super().__init__(parent)
        self.db = db
        self.order_id = order_id
        self.readonly = readonly
        self.title("订单信息" if not order_id else "编辑订单")
        self.geometry("850x700")
        self.center()
        self.resizable(True, True)
        self.item_rows = []
        self.create_widgets()
        if order_id:
            self.load_data()
        self.grab_set()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def create_widgets(self):
        main_frame = tb.Frame(self, padding=15)
        main_frame.pack(fill=BOTH, expand=YES)

        cust_frame = tb.LabelFrame(main_frame, text="客户信息")
        cust_frame.pack(fill=X, pady=5)
        cust_inner = tb.Frame(cust_frame, padding=10)
        cust_inner.pack(fill=X)
        tb.Label(cust_inner, text="客户名称:").grid(row=0, column=0, sticky=W, padx=10)
        self.customer_entry = tb.Entry(cust_inner, width=35)
        self.customer_entry.grid(row=0, column=1, padx=10, pady=5)

        items_frame = tb.LabelFrame(main_frame, text="订单项目明细")
        items_frame.pack(fill=BOTH, expand=YES, pady=5)
        header_frame = tb.Frame(items_frame)
        header_frame.pack(fill=X, pady=5, padx=10)
        tb.Label(header_frame, text="项目名称", width=25, anchor=W).pack(side=LEFT, padx=2)
        tb.Label(header_frame, text="单价", width=12, anchor=W).pack(side=LEFT, padx=2)
        tb.Label(header_frame, text="数量", width=10, anchor=W).pack(side=LEFT, padx=2)
        tb.Label(header_frame, text="小计", width=12, anchor=W).pack(side=LEFT, padx=2)
        tb.Label(header_frame, text="操作", width=8, anchor=W).pack(side=LEFT, padx=2)

        self.items_container = tb.Frame(items_frame)
        self.items_container.pack(fill=BOTH, expand=YES, padx=10, pady=5)

        btn_row = tb.Frame(items_frame)
        btn_row.pack(fill=X, pady=5)
        tb.Button(btn_row, text="添加项目", bootstyle=SUCCESS, command=self.add_item_row).pack(side=LEFT, padx=5)
        tb.Button(btn_row, text="从预设选择", bootstyle=INFO, command=self.select_preset).pack(side=LEFT, padx=5)

        total_frame = tb.LabelFrame(main_frame, text="费用汇总")
        total_frame.pack(fill=X, pady=5)
        total_inner = tb.Frame(total_frame, padding=10)
        total_inner.pack(fill=X)
        tb.Label(total_inner, text="应收总额:").pack(side=LEFT, padx=10)
        self.total_amount_var = StringVar(value="0.00")
        tb.Label(total_inner, textvariable=self.total_amount_var, bootstyle=SUCCESS).pack(side=LEFT, padx=5)
        tb.Label(total_inner, text="折扣(%):").pack(side=LEFT, padx=20)
        self.discount_entry = tb.Entry(total_inner, width=8)
        self.discount_entry.insert(0, "0")
        self.discount_entry.pack(side=LEFT, padx=5)
        self.discount_entry.bind("<KeyRelease>", self.calc_actual)
        tb.Label(total_inner, text="实收金额:").pack(side=LEFT, padx=20)
        self.actual_entry = tb.Entry(total_inner, width=12)
        self.actual_entry.pack(side=LEFT, padx=5)

        remark_frame = tb.LabelFrame(main_frame, text="备注")
        remark_frame.pack(fill=X, pady=5)
        self.remark_text = scrolledtext.ScrolledText(remark_frame, height=3)
        self.remark_text.pack(fill=X, padx=10, pady=10)

        btn_save_frame = tb.Frame(main_frame)
        btn_save_frame.pack(fill=X, pady=10)
        self.save_btn = tb.Button(btn_save_frame, text="保存订单", bootstyle=SUCCESS, command=self.save)
        self.save_btn.pack(side=LEFT, padx=10)
        tb.Button(btn_save_frame, text="取消", bootstyle=SECONDARY, command=self.destroy).pack(side=LEFT, padx=10)

        if self.readonly and self.order_id:
            self.save_btn.config(state=DISABLED)
            self.customer_entry.config(state=DISABLED)
            self.discount_entry.config(state=DISABLED)
            self.remark_text.config(state=DISABLED)

    def add_item_row(self, name="", price=0.0, qty=1):
        row_frame = tb.Frame(self.items_container)
        row_frame.pack(fill=X, pady=3)
        name_entry = tb.Entry(row_frame, width=25)
        name_entry.insert(0, name)
        name_entry.pack(side=LEFT, padx=2)
        price_entry = tb.Entry(row_frame, width=12)
        price_entry.insert(0, f"{price:.2f}")
        price_entry.pack(side=LEFT, padx=2)
        price_entry.bind("<KeyRelease>", lambda e: self.update_subtotal(row_frame))
        qty_entry = tb.Entry(row_frame, width=10)
        qty_entry.insert(0, str(qty))
        qty_entry.pack(side=LEFT, padx=2)
        qty_entry.bind("<KeyRelease>", lambda e: self.update_subtotal(row_frame))
        subtotal_label = tb.Label(row_frame, text=f"{price*qty:.2f}", width=12, anchor=W)
        subtotal_label.pack(side=LEFT, padx=2)
        del_btn = tb.Button(row_frame, text="删除", bootstyle=DANGER, command=lambda: self.del_item_row(row_frame))
        del_btn.pack(side=LEFT, padx=2)

        self.item_rows.append((row_frame, name_entry, price_entry, qty_entry, subtotal_label, del_btn))
        self.update_total()

    def del_item_row(self, row_frame):
        for i, (rf, _, _, _, _, _) in enumerate(self.item_rows):
            if rf == row_frame:
                rf.destroy()
                self.item_rows.pop(i)
                break
        self.update_total()

    def update_subtotal(self, row_frame):
        for rf, _, price_entry, qty_entry, subtotal_label, _ in self.item_rows:
            if rf == row_frame:
                try:
                    price = float(price_entry.get() or "0")
                    qty = float(qty_entry.get() or "0")
                    subtotal = price * qty
                    subtotal_label.config(text=f"{subtotal:.2f}")
                except:
                    subtotal_label.config(text="0.00")
                break
        self.update_total()

    def update_total(self):
        total = 0.0
        for _, _, price_entry, qty_entry, _, _ in self.item_rows:
            try:
                price = float(price_entry.get() or "0")
                qty = float(qty_entry.get() or "0")
                total += price * qty
            except:
                pass
        self.total_amount_var.set(f"{total:.2f}")
        self.calc_actual()

    def calc_actual(self, event=None):
        try:
            total = float(self.total_amount_var.get())
            disc = float(self.discount_entry.get() or "0")
            disc = max(0, min(100, disc))
            actual = total * (100 - disc) / 100
            actual = round(actual, 1)
            self.actual_entry.delete(0, END)
            self.actual_entry.insert(0, f"{actual:.1f}")
        except:
            pass

    def select_preset(self):
        win = Toplevel(self)
        win.title("选择预设项目")
        win.geometry("600x500")
        frame = tb.Frame(win, padding=10)
        frame.pack(fill=BOTH, expand=YES)
        tb.Label(frame, text="双击项目添加到订单明细").pack(anchor=W, pady=5)
        columns = ["ID", "名称", "值", "类型"]
        tree = tb.Treeview(frame, columns=columns, show=HEADINGS, bootstyle=PRIMARY)
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=120)
        tree.pack(fill=BOTH, expand=YES)
        items = self.db.get_all_preset_items()
        for idx, item in enumerate(items):
            tag = 'even' if idx % 2 == 0 else 'odd'
            tree.insert('', END, values=(item[0], item[1], item[2], item[3]), tags=(tag,))
        tree.tag_configure('even', background='#2C2C2C')
        tree.tag_configure('odd', background='#1E1E1E')
        def on_double_click(event):
            sel = tree.selection()
            if sel:
                values = tree.item(sel[0])['values']
                name = values[1]
                try:
                    price = float(values[2])
                except:
                    price = 0.0
                self.add_item_row(name=name, price=price, qty=1)
                win.destroy()
        tree.bind("<Double-1>", on_double_click)
        tb.Button(frame, text="取消", bootstyle=SECONDARY, command=win.destroy).pack(pady=10)
        win.grab_set()

    def get_items_str(self):
        lines = []
        for _, name_entry, price_entry, qty_entry, _, _ in self.item_rows:
            name = name_entry.get().strip()
            if name:
                price = price_entry.get().strip()
                qty = qty_entry.get().strip()
                lines.append(f"{name}|{price}|{qty}")
        return "\n".join(lines)

    def load_data(self):
        order = self.db.get_order_by_id(self.order_id)
        if order:
            self.customer_entry.insert(0, order[2])
            items_str = order[3]
            for line in items_str.split('\n'):
                if line.strip():
                    parts = line.split('|')
                    if len(parts) == 3:
                        name, price, qty = parts[0], float(parts[1]), float(parts[2])
                        self.add_item_row(name, price, qty)
            if not self.item_rows:
                self.add_item_row()
            self.total_amount_var.set(f"{order[4]:.2f}")
            if order[4] > 0:
                disc = (1 - order[5]/order[4]) * 100
                disc = max(0, min(100, disc))
            else:
                disc = 0
            self.discount_entry.delete(0, END)
            self.discount_entry.insert(0, f"{disc:.1f}")
            self.actual_entry.insert(0, str(order[5]))
            self.remark_text.insert(1.0, order[7])
            self.calc_actual()

    def save(self):
        if self.readonly and self.order_id:
            messagebox.showwarning("权限不足", "您没有编辑订单的权限")
            return
        cust = self.customer_entry.get().strip()
        items_str = self.get_items_str()
        if not items_str:
            messagebox.showwarning("提示", "请至少添加一个项目明细")
            return
        try:
            total = float(self.total_amount_var.get())
            actual = float(self.actual_entry.get())
        except ValueError:
            messagebox.showerror("错误", "金额计算错误")
            return
        remark = self.remark_text.get(1.0, END).strip()
        if self.order_id:
            self.db.update_order(self.order_id, cust, items_str, total, actual, remark)
        else:
            today = datetime.now().strftime("%Y-%m-%d")
            serial = self.db.get_next_order_serial(today)
            order_no = f"{today}-{serial:03d}"
            self.db.add_order(order_no, cust, items_str, total, actual, remark)
        self.destroy()

# ======================= 订单管理界面 ========================
class OrderPanel(tb.Frame):
    def __init__(self, parent, db, is_admin):
        super().__init__(parent, padding=15)
        self.db = db
        self.is_admin = is_admin
        self.selected_orders = set()
        self.create_widgets()
        self.load_orders()

    def create_widgets(self):
        tool = tb.Frame(self)
        tool.pack(fill=X, pady=10)
        tb.Button(tool, text="新订单", bootstyle=PRIMARY, command=self.add_order).pack(side=LEFT, padx=8)
        self.edit_btn = tb.Button(tool, text="编辑", bootstyle=INFO, command=self.edit_order).pack(side=LEFT, padx=8)
        self.del_btn = tb.Button(tool, text="删除", bootstyle=DANGER, command=self.delete_order).pack(side=LEFT, padx=8)
        tb.Button(tool, text="打印小票", bootstyle=SUCCESS, command=self.print_single).pack(side=LEFT, padx=8)
        tb.Button(tool, text="导出Excel", bootstyle=SECONDARY, command=self.export_orders).pack(side=LEFT, padx=8)
        tb.Button(tool, text="刷新", bootstyle=OUTLINE, command=self.load_orders).pack(side=LEFT, padx=8)
        if not self.is_admin:
            self.edit_btn.config(state=DISABLED)
            self.del_btn.config(state=DISABLED)

        columns = ["选择", "ID", "订单号", "客户", "项目明细", "应收", "实收", "时间", "备注"]
        self.tree = tb.Treeview(self, columns=columns, show=HEADINGS, bootstyle=PRIMARY)
        self.tree.heading("选择", text="□")
        self.tree.heading("ID", text="ID")
        self.tree.heading("订单号", text="订单号")
        self.tree.heading("客户", text="客户")
        self.tree.heading("项目明细", text="项目明细")
        self.tree.heading("应收", text="应收")
        self.tree.heading("实收", text="实收")
        self.tree.heading("时间", text="时间")
        self.tree.heading("备注", text="备注")
        style = ttk.Style()
        style.configure("OrderTree.Treeview", rowheight=50)
        self.tree.configure(style="OrderTree.Treeview")
        self.tree.column("选择", width=60, anchor=CENTER)
        self.tree.column("ID", width=60)
        self.tree.column("订单号", width=160)
        self.tree.column("客户", width=130)
        self.tree.column("项目明细", width=300)
        self.tree.column("应收", width=100)
        self.tree.column("实收", width=100)
        self.tree.column("时间", width=180)
        self.tree.column("备注", width=200)
        self.tree.pack(fill=BOTH, expand=YES)
        self.tree.bind("<ButtonRelease-1>", self.on_click)

    def load_orders(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        orders = self.db.get_all_orders()
        for idx, order in enumerate(orders):
            items_short = order[3].split('\n')[0][:30] + "..." if len(order[3]) > 30 else order[3]
            tag = 'even' if idx % 2 == 0 else 'odd'
            self.tree.insert('', END, values=("□", order[0], order[1], order[2], items_short, f"¥{order[4]:.2f}", f"¥{order[5]:.2f}", order[6], order[7]), tags=(tag,))
        self.tree.tag_configure('even', background='#2C2C2C')
        self.tree.tag_configure('odd', background='#1E1E1E')
        self.selected_orders.clear()

    def on_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == "cell" and self.tree.identify_column(event.x) == "#1":
            item = self.tree.identify_row(event.y)
            if item:
                vals = list(self.tree.item(item, "values"))
                if vals[0] == "□":
                    vals[0] = "☑"
                    self.selected_orders.add(int(vals[1]))
                else:
                    vals[0] = "□"
                    self.selected_orders.discard(int(vals[1]))
                self.tree.item(item, values=vals)

    def add_order(self):
        dialog = OrderEditDialog(self, self.db, readonly=False)
        self.wait_window(dialog)
        self.load_orders()

    def edit_order(self):
        if not self.is_admin:
            messagebox.showwarning("权限不足", "您没有编辑订单的权限")
            return
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选择一个订单")
            return
        oid = self.tree.item(sel[0])['values'][1]
        dialog = OrderEditDialog(self, self.db, order_id=oid, readonly=False)
        self.wait_window(dialog)
        self.load_orders()

    def delete_order(self):
        if not self.is_admin:
            messagebox.showwarning("权限不足", "您没有删除订单的权限")
            return
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选择一个订单")
            return
        if messagebox.askyesno("确认", "删除订单将同步影响总收入统计，是否继续？"):
            oid = self.tree.item(sel[0])['values'][1]
            self.db.delete_order(oid)
            self.load_orders()
            messagebox.showinfo("成功", "订单已删除")

    def print_single(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选择一个订单")
            return
        oid = self.tree.item(sel[0])['values'][1]
        order = self.db.get_order_by_id(oid)
        if order:
            data = {'order_no': order[1], 'customer': order[2], 'items': order[3],
                    'amount': order[4], 'actual_amount': order[5], 'remark': order[7],
                    'create_time': order[6]}
            cfg = self.db.get_all_configs()
            print_ticket(data, cfg, self)

    def export_orders(self):
        orders = self.db.get_all_orders()
        if not orders:
            messagebox.showinfo("提示", "暂无订单数据")
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "订单列表"
        ws.append(["订单号", "客户", "项目明细", "应收", "实收", "时间", "备注"])
        for o in orders:
            ws.append([o[1], o[2], o[3], o[4], o[5], o[6], o[7]])
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=5):
            for cell in row:
                cell.number_format = '0.00'
        fn = f"订单报表_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        wb.save(fn)
        messagebox.showinfo("导出成功", f"已导出到 {os.path.abspath(fn)}")

# ======================= 账务管理界面 ========================
class FinancePanel(tb.Frame):
    def __init__(self, parent, db, is_admin):
        super().__init__(parent, padding=15)
        self.db = db
        self.is_admin = is_admin
        self.create_widgets()
        self.refresh_data()

    def create_widgets(self):
        filter_frame = tb.LabelFrame(self, text="筛选条件")
        filter_frame.pack(fill=X, pady=8)
        inner = tb.Frame(filter_frame, padding=10)
        inner.pack(fill=X)
        tb.Label(inner, text="开始日期:").grid(row=0, column=0, padx=8, pady=5)
        if CALENDAR_AVAILABLE:
            self.start = DateEntry(inner, width=14)
        else:
            self.start = tb.Entry(inner, width=14)
        self.start.grid(row=0, column=1, padx=8)
        tb.Label(inner, text="结束日期:").grid(row=0, column=2, padx=8)
        if CALENDAR_AVAILABLE:
            self.end = DateEntry(inner, width=14)
        else:
            self.end = tb.Entry(inner, width=14)
        self.end.grid(row=0, column=3, padx=8)
        tb.Button(inner, text="今日", bootstyle=INFO, command=self.set_today).grid(row=0, column=4, padx=8)
        tb.Label(inner, text="支出类别:").grid(row=0, column=5, padx=8)
        self.cat_filter = ttk.Combobox(inner, values=["全部", "房租", "设备采购", "耗材", "人工", "其他"], width=12)
        self.cat_filter.set("全部")
        self.cat_filter.grid(row=0, column=6, padx=8)
        tb.Button(inner, text="筛选", bootstyle=PRIMARY, command=self.refresh_data, width=10).grid(row=0, column=7, padx=10)

        list_frame = tb.LabelFrame(self, text="每日明细")
        list_frame.pack(fill=BOTH, expand=YES, pady=8)
        columns = ["日期", "类型", "类别", "金额", "详情"]
        self.detail_tree = tb.Treeview(list_frame, columns=columns, show=HEADINGS, bootstyle=PRIMARY)
        self.detail_tree.heading("日期", text="日期")
        self.detail_tree.heading("类型", text="类型")
        self.detail_tree.heading("类别", text="类别")
        self.detail_tree.heading("金额", text="金额(¥)")
        self.detail_tree.heading("详情", text="详情")
        self.detail_tree.column("日期", width=140)
        self.detail_tree.column("类型", width=80)
        self.detail_tree.column("类别", width=120)
        self.detail_tree.column("金额", width=100)
        self.detail_tree.column("详情", width=400)
        style = ttk.Style()
        style.configure("FinanceTree.Treeview", rowheight=50)
        self.detail_tree.configure(style="FinanceTree.Treeview")
        self.detail_tree.pack(fill=BOTH, expand=YES, padx=8, pady=8)
        self.detail_tree.tag_configure('even', background='#2C2C2C')
        self.detail_tree.tag_configure('odd', background='#1E1E1E')
        self.detail_tree.bind("<Double-1>", self.on_double_click)

        manage_frame = tb.Frame(self)
        manage_frame.pack(side=BOTTOM, fill=X, pady=8)
        self.add_btn = tb.Button(manage_frame, text="新增支出", bootstyle=PRIMARY, command=self.add_expense)
        self.add_btn.pack(side=LEFT, padx=8)
        self.edit_btn = tb.Button(manage_frame, text="编辑支出", bootstyle=INFO, command=self.edit_expense)
        self.edit_btn.pack(side=LEFT, padx=8)
        self.del_btn = tb.Button(manage_frame, text="删除支出", bootstyle=DANGER, command=self.delete_expense)
        self.del_btn.pack(side=LEFT, padx=8)
        tb.Button(manage_frame, text="导出筛选结果（收入+支出）", bootstyle=SUCCESS, command=self.export_filtered).pack(side=RIGHT, padx=8)
        tb.Button(manage_frame, text="导出全部数据", bootstyle=INFO, command=self.export_all).pack(side=RIGHT, padx=8)
        if not self.is_admin:
            self.add_btn.config(state=DISABLED)
            self.edit_btn.config(state=DISABLED)
            self.del_btn.config(state=DISABLED)

        sum_frame = tb.Frame(self)
        sum_frame.pack(side=BOTTOM, fill=X, pady=5)
        self.income_lbl = tb.Label(sum_frame, text="总收入: ¥0.00", bootstyle=SUCCESS)
        self.income_lbl.pack(side=RIGHT, padx=20)
        self.expense_lbl = tb.Label(sum_frame, text="总支出: ¥0.00", bootstyle=DANGER)
        self.expense_lbl.pack(side=RIGHT, padx=20)

    def set_today(self):
        today_str = date.today().strftime("%Y-%m-%d")
        if CALENDAR_AVAILABLE:
            self.start.set_date(date.today())
            self.end.set_date(date.today())
        else:
            self.start.delete(0, END)
            self.start.insert(0, today_str)
            self.end.delete(0, END)
            self.end.insert(0, today_str)
        self.refresh_data()

    def get_filter(self):
        if CALENDAR_AVAILABLE:
            start = self.start.get_date().strftime("%Y-%m-%d") if self.start.get_date() else None
            end = self.end.get_date().strftime("%Y-%m-%d") if self.end.get_date() else None
        else:
            start = self.start.get().strip()
            end = self.end.get().strip()
        cat = self.cat_filter.get()
        if not start or not end:
            start = end = None
        else:
            if not CALENDAR_AVAILABLE:
                try:
                    datetime.strptime(start, "%Y-%m-%d")
                    datetime.strptime(end, "%Y-%m-%d")
                except:
                    messagebox.showwarning("日期格式", "请使用 YYYY-MM-DD 格式")
                    return None, None, None
        if cat == "全部":
            cat = None
        return start, end, cat

    def refresh_data(self):
        start, end, cat = self.get_filter()
        if start is None and (self.start.get() if not CALENDAR_AVAILABLE else False):
            return
        total_income = self.db.get_total_income(start, end)
        total_expense = self.db.get_total_expense(start, end, cat)
        self.income_lbl.config(text=f"总收入: ¥{total_income:.2f}")
        self.expense_lbl.config(text=f"总支出: ¥{total_expense:.2f}")

        orders = self.db.get_all_orders(start, end)
        expenses = self.db.get_all_expenses(start, end, cat)

        for row in self.detail_tree.get_children():
            self.detail_tree.delete(row)

        self.expense_id_map = {}
        items = []
        for o in orders:
            items.append({
                'date': o[6][:10],
                'type_str': '收入',
                'category': '订单',
                'amount': o[5],
                'detail': f"{o[2]} - {o[3].split(chr(10))[0][:30]}",
                'id': None
            })
        for e in expenses:
            items.append({
                'date': e[1],
                'type_str': '支出',
                'category': e[2],
                'amount': -e[3],
                'detail': e[4],
                'id': e[0]
            })
        items.sort(key=lambda x: x['date'], reverse=True)

        for idx, it in enumerate(items):
            tag = 'even' if idx % 2 == 0 else 'odd'
            iid = self.detail_tree.insert('', END, values=(it['date'], it['type_str'], it['category'], f"{it['amount']:.2f}", it['detail']), tags=(tag,))
            if it['id'] is not None:
                self.expense_id_map[iid] = it['id']

        self.detail_tree.column("金额", anchor='e')

    def on_double_click(self, event):
        self.edit_expense()

    def add_expense(self):
        if not self.is_admin:
            messagebox.showwarning("权限不足", "您没有新增支出的权限")
            return
        ExpenseEditDialog(self, self.db)
        self.refresh_data()

    def edit_expense(self):
        if not self.is_admin:
            messagebox.showwarning("权限不足", "您没有编辑支出的权限")
            return
        sel = self.detail_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一条支出记录")
            return
        iid = sel[0]
        exp_id = self.expense_id_map.get(iid)
        if not exp_id:
            messagebox.showwarning("提示", "只能编辑支出记录，请选择支出行")
            return
        dialog = ExpenseEditDialog(self, self.db, exp_id=exp_id)
        self.wait_window(dialog)
        self.refresh_data()

    def delete_expense(self):
        if not self.is_admin:
            messagebox.showwarning("权限不足", "您没有删除支出的权限")
            return
        sel = self.detail_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "请先选中一条支出记录")
            return
        iid = sel[0]
        exp_id = self.expense_id_map.get(iid)
        if not exp_id:
            messagebox.showwarning("提示", "只能删除支出记录")
            return
        if messagebox.askyesno("确认", "确定删除该支出记录吗？"):
            self.db.delete_expense(exp_id)
            self.refresh_data()
            messagebox.showinfo("成功", "支出已删除")

    def export_filtered(self):
        start, end, cat = self.get_filter()
        orders = self.db.get_all_orders(start, end)
        expenses = self.db.get_all_expenses(start, end, cat)
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])
        ws_inc = wb.create_sheet("收入明细")
        ws_inc.append(["订单号", "客户", "项目明细", "实收金额", "日期", "备注"])
        for o in orders:
            ws_inc.append([o[1], o[2], o[3], o[5], o[6], o[7]])
        for cell in ws_inc[1]:
            cell.font = Font(bold=True)
        for row in ws_inc.iter_rows(min_row=2, max_row=ws_inc.max_row, min_col=4, max_col=4):
            for cell in row:
                cell.number_format = '0.00'

        ws_exp = wb.create_sheet("支出明细")
        ws_exp.append(["ID", "日期", "类别", "金额", "备注"])
        for e in expenses:
            ws_exp.append([e[0], e[1], e[2], e[3], e[4]])
        for cell in ws_exp[1]:
            cell.font = Font(bold=True)
        for row in ws_exp.iter_rows(min_row=2, max_row=ws_exp.max_row, min_col=4, max_col=4):
            for cell in row:
                cell.number_format = '0.00'

        fn = f"财务筛选_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        wb.save(fn)
        messagebox.showinfo("导出成功", f"已导出到 {os.path.abspath(fn)}")

    def export_all(self):
        orders = self.db.get_all_orders()
        expenses = self.db.get_all_expenses()
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])
        ws_inc = wb.create_sheet("收入明细")
        ws_inc.append(["订单号", "客户", "项目明细", "实收金额", "日期", "备注"])
        for o in orders:
            ws_inc.append([o[1], o[2], o[3], o[5], o[6], o[7]])
        for cell in ws_inc[1]:
            cell.font = Font(bold=True)
        for row in ws_inc.iter_rows(min_row=2, max_row=ws_inc.max_row, min_col=4, max_col=4):
            for cell in row:
                cell.number_format = '0.00'

        ws_exp = wb.create_sheet("支出明细")
        ws_exp.append(["ID", "日期", "类别", "金额", "备注"])
        for e in expenses:
            ws_exp.append([e[0], e[1], e[2], e[3], e[4]])
        for cell in ws_exp[1]:
            cell.font = Font(bold=True)
        for row in ws_exp.iter_rows(min_row=2, max_row=ws_exp.max_row, min_col=4, max_col=4):
            for cell in row:
                cell.number_format = '0.00'

        fn = f"财务全部_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        wb.save(fn)
        messagebox.showinfo("导出成功", f"已导出到 {os.path.abspath(fn)}")

# ======================= 支出编辑窗口 ========================
class ExpenseEditDialog(Toplevel):
    def __init__(self, parent, db, exp_id=None):
        super().__init__(parent)
        self.db = db
        self.exp_id = exp_id
        self.title("编辑支出" if exp_id else "新增支出")
        self.geometry("500x440")
        self.center()
        self.resizable(False, False)
        self.create_widgets()
        if exp_id:
            self.load_data()
        self.grab_set()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def create_widgets(self):
        main_frame = tb.Frame(self, padding=20)
        main_frame.pack(fill=BOTH, expand=YES)

        row1 = tb.Frame(main_frame)
        row1.pack(fill=X, pady=8)
        tb.Label(row1, text="日期：", width=8, anchor=E).pack(side=LEFT, padx=(0,10))
        if CALENDAR_AVAILABLE:
            self.date_entry = DateEntry(row1, width=18, date_pattern='yyyy-mm-dd')
        else:
            self.date_entry = tb.Entry(row1, width=20)
        self.date_entry.pack(side=LEFT, fill=X, expand=YES)
        self.date_entry.delete(0, END)
        self.date_entry.insert(0, datetime.now().strftime("%Y-%m-%d"))

        row2 = tb.Frame(main_frame)
        row2.pack(fill=X, pady=8)
        tb.Label(row2, text="类别：", width=8, anchor=E).pack(side=LEFT, padx=(0,10))
        self.cat_entry = ttk.Combobox(row2, values=["房租", "设备采购", "耗材", "人工", "其他"], width=18)
        self.cat_entry.pack(side=LEFT, fill=X, expand=YES)

        row3 = tb.Frame(main_frame)
        row3.pack(fill=X, pady=8)
        tb.Label(row3, text="金额：", width=8, anchor=E).pack(side=LEFT, padx=(0,10))
        self.amt_entry = tb.Entry(row3, width=20)
        self.amt_entry.pack(side=LEFT, fill=X, expand=YES)

        row4 = tb.Frame(main_frame)
        row4.pack(fill=BOTH, expand=YES, pady=8)
        tb.Label(row4, text="备注：", width=8, anchor=NW).pack(side=LEFT, padx=(0,10))
        self.remark_text = scrolledtext.ScrolledText(row4, height=3, wrap=WORD)
        self.remark_text.pack(side=LEFT, fill=BOTH, expand=YES)

        btn_frame = tb.Frame(main_frame)
        btn_frame.pack(fill=X, pady=(20,0))
        tb.Button(btn_frame, text="保存", bootstyle=SUCCESS, command=self.save, width=12).pack(side=LEFT, padx=10, expand=YES)
        tb.Button(btn_frame, text="取消", bootstyle=SECONDARY, command=self.destroy, width=12).pack(side=RIGHT, padx=10, expand=YES)

    def load_data(self):
        for e in self.db.get_all_expenses():
            if e[0] == self.exp_id:
                self.date_entry.delete(0, END)
                self.date_entry.insert(0, e[1])
                self.cat_entry.set(e[2])
                self.amt_entry.insert(0, str(e[3]))
                self.remark_text.insert(1.0, e[4])
                break

    def save(self):
        date_str = self.date_entry.get().strip()
        cat = self.cat_entry.get().strip()
        try:
            amt = float(self.amt_entry.get())
        except ValueError:
            messagebox.showerror("错误", "金额请输入数字")
            return
        remark = self.remark_text.get(1.0, END).strip()
        if not cat:
            cat = "其他"
        if self.exp_id:
            self.db.update_expense(self.exp_id, date_str, cat, amt, remark)
        else:
            self.db.add_expense(date_str, cat, amt, remark)
        self.destroy()

# ======================= 登录窗口 ========================
class LoginDialog(Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("登录 - 照相馆管理系统")
        self.geometry("480x280")
        self.center()
        self.resizable(False, False)
        self.result = None
        self.create_widgets()
        self.grab_set()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def create_widgets(self):
        frame = tb.Frame(self, padding=25)
        frame.pack(fill=BOTH, expand=YES)
        tb.Label(frame, text="用户名:").grid(row=0, column=0, sticky=W, pady=10)
        self.user = tb.Entry(frame, width=20)
        self.user.grid(row=0, column=1, pady=10)
        tb.Label(frame, text="密码:").grid(row=1, column=0, sticky=W, pady=10)
        self.pwd = tb.Entry(frame, show="*", width=20)
        self.pwd.grid(row=1, column=1, pady=10)
        btn_frame = tb.Frame(frame)
        btn_frame.grid(row=2, column=0, columnspan=2, pady=20)
        tb.Button(btn_frame, text="登录", bootstyle=PRIMARY, command=self.check).pack(side=LEFT, padx=10)
        tb.Button(btn_frame, text="取消", bootstyle=SECONDARY, command=self.cancel).pack(side=LEFT, padx=10)

    def check(self):
        u = self.user.get().strip()
        p = self.pwd.get().strip()
        if u == "admin" and p == "admin":
            self.result = "admin"
            self.destroy()
        elif u == "user" and p == "user":
            self.result = "user"
            self.destroy()
        else:
            messagebox.showerror("登录失败", "用户名或密码错误\n\n超级管理员: admin/admin\n普通用户: user/user")

    def cancel(self):
        self.result = None
        self.destroy()

# ======================= 主窗口 ========================
class PhotoApp(tb.Window):
    def __init__(self):
        super().__init__(themename="darkly")
        self.title("仟佰贝摄影服务部管理系统")
        self.geometry("1400x900")
        self.center()

        default_font = tkfont.Font(size=16)
        self.option_add("*Font", default_font)

        style = ttk.Style()
        style.configure(".", font=default_font)
        style.configure("Treeview", font=default_font)
        style.configure("Treeview.Heading", font=default_font)
        style.configure("TNotebook.Tab", padding=[10, 5], background="#3A3A3A", foreground="#FFFFFF")
        style.map("TNotebook.Tab", background=[("selected", "#5A5A5A")])
        style.configure("TButton", background="#4A4A4A", foreground="#FFFFFF")
        style.map("TButton", background=[("active", "#6A6A6A")])
        style.configure("success.TButton", background="#2E7D32", foreground="#FFFFFF")
        style.map("success.TButton", background=[("active", "#1B5E20")])
        style.configure("danger.TButton", background="#C62828", foreground="#FFFFFF")
        style.map("danger.TButton", background=[("active", "#B71C1C")])
        style.configure("info.TButton", background="#1565C0", foreground="#FFFFFF")
        style.map("info.TButton", background=[("active", "#0D47A1")])

        login = LoginDialog(self)
        self.wait_window(login)
        if login.result is None:
            self.destroy()
            return
        self.is_admin = (login.result == "admin")
        self.db = Database()
        self.create_ui()

    def center(self):
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def create_ui(self):
        config = self.db.get_all_configs()
        shop_name = config.get('ticket_title', '仟佰贝摄影服务部')
        self.title_frame = tb.Frame(self)
        self.title_frame.pack(fill=X, pady=(15,0))
        self.shop_name_label = tb.Label(self.title_frame, text=shop_name, bootstyle=PRIMARY, font=("", 20, "bold"))
        self.shop_name_label.pack(side=LEFT, padx=30)
        edit_btn = tb.Button(self.title_frame, text="✎", bootstyle=SECONDARY, command=self.open_settings, width=4)
        edit_btn.pack(side=LEFT, padx=10)

        nb = tb.Notebook(self, bootstyle=PRIMARY)
        nb.pack(fill=BOTH, expand=YES, padx=10, pady=10)
        self.order_tab = OrderPanel(nb, self.db, self.is_admin)
        self.finance_tab = FinancePanel(nb, self.db, self.is_admin)
        nb.add(self.order_tab, text="📋 订单管理")
        nb.add(self.finance_tab, text="💰 账务管理")

        menu_btn = tb.Menubutton(self, text="⚙️ 系统设置", bootstyle="secondary-outline")
        menu = Menu(menu_btn, tearoff=0)
        menu.add_command(label="系统设置", command=self.open_settings)
        menu.add_command(label="数据预设管理", command=self.open_preset)
        menu.add_separator()
        menu.add_command(label="切换用户", command=self.switch_user)
        menu_btn.config(menu=menu)
        menu_btn.place(relx=1.0, x=-20, y=15, anchor="ne")

    def open_settings(self):
        dialog = TicketSettingsDialog(self, self.db)
        self.wait_window(dialog)
        new_config = self.db.get_all_configs()
        new_name = new_config.get('ticket_title', '仟佰贝摄影服务部')
        self.shop_name_label.config(text=new_name)

    def open_preset(self):
        DataPresetDialog(self, self.db)

    def switch_user(self):
        self.destroy()
        subprocess.Popen(["python", __file__])

if __name__ == "__main__":
    if not QR_AVAILABLE:
        messagebox.showwarning("缺少依赖", "未安装 qrcode 库，二维码功能将不可用。\n如需使用，请运行: pip install qrcode Pillow")
    if not CALENDAR_AVAILABLE:
        messagebox.showwarning("缺少依赖", "未安装 tkcalendar 库，日期选择器将使用普通输入框。\n建议安装: pip install tkcalendar")
    if not BARCODE_AVAILABLE:
        messagebox.showwarning("缺少依赖", "未安装 python-barcode 库，条码功能将不可用。\n如需使用，请运行: pip install python-barcode")
    app = PhotoApp()
    app.mainloop()
