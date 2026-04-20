import qrcode
from tkinter import *
from tkinter import ttk, messagebox
import sqlite3
import os
import re
import unicodedata
import sys
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook

# ======================================================
# PATH
# ======================================================
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ======================================================
# DATABASE
# ======================================================
def init_db():
    conn = sqlite3.connect("nhanvien.db")
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS nhanvien(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        manv TEXT UNIQUE,
        hoten TEXT,
        namsinh TEXT,
        bophan TEXT,
        fileqr TEXT,
        ngaytao TEXT
    )
    """)

    conn.commit()
    conn.close()

# ======================================================
# TEXT
# ======================================================
def safe_filename(text):
    text = unicodedata.normalize('NFD', text)
    text = text.encode('ascii', 'ignore').decode('utf-8')
    text = re.sub(r'[\\/*?:"<>|]', '', text)
    text = text.replace(" ", "_")
    return text

# ======================================================
# VALIDATE
# ======================================================
def limit_manv(*args):
    val = manv_var.get().upper()
    val = re.sub(r'[^A-Z0-9]', '', val)

    if len(val) > 4:
        val = val[:4]

    manv_var.set(val)

def limit_namsinh(*args):
    val = namsinh_var.get()
    val = re.sub(r'[^0-9]', '', val)

    if len(val) > 4:
        val = val[:4]

    namsinh_var.set(val)

def check_namsinh(ns):
    year = datetime.now().year

    if len(ns) != 4:
        return False

    if not ns.isdigit():
        return False

    if int(ns) < 1950 or int(ns) > year:
        return False

    return True

# ======================================================
# QR IMAGE
# ======================================================
def tao_anh_qr(data, text1, text2, filename):
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=10,
        border=4
    )

    qr.add_data(data)
    qr.make(fit=True)

    img = qr.make_image(
        fill_color="black",
        back_color="white"
    ).convert("RGB")

    img = img.resize((400, 400), Image.NEAREST)

    final = Image.new("RGB", (400, 500), "white")
    final.paste(img, (0, 0))

    draw = ImageDraw.Draw(final)

    try:
        f1 = ImageFont.truetype("arialbd.ttf", 24)
        f2 = ImageFont.truetype("arial.ttf", 20)
    except:
        f1 = ImageFont.load_default()
        f2 = ImageFont.load_default()

    w1 = draw.textbbox((0,0), text1, font=f1)[2]
    w2 = draw.textbbox((0,0), text2, font=f2)[2]

    draw.text(((400-w1)//2, 410), text1, fill="black", font=f1)
    draw.text(((400-w2)//2, 440), text2, fill="black", font=f2)

    final.save(filename)

# ======================================================
# SAVE DB
# ======================================================
def save_db(manv, hoten, namsinh, bophan, fileqr):
    conn = sqlite3.connect("nhanvien.db")
    cur = conn.cursor()

    cur.execute("""
    INSERT OR REPLACE INTO nhanvien
    (manv,hoten,namsinh,bophan,fileqr,ngaytao)
    VALUES(?,?,?,?,?,?)
    """, (
        manv, hoten, namsinh, bophan,
        fileqr,
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ))

    conn.commit()
    conn.close()

# ======================================================
# QR NHÂN VIÊN
# ======================================================
def tao_qr():
    try:
        manv = manv_var.get().strip()
        hoten = hoten_var.get().strip().upper()
        namsinh = namsinh_var.get().strip()
        bophan = bophan_var.get().strip().upper()

        if len(manv) != 4:
            messagebox.showerror("Lỗi", "Mã NV phải đủ 4 ký tự")
            return

        if hoten == "":
            messagebox.showerror("Lỗi", "Nhập họ tên")
            return

        if not check_namsinh(namsinh):
            messagebox.showerror("Lỗi", "Năm sinh không hợp lệ")
            return

        if not os.path.exists("output"):
            os.makedirs("output")

        data = f"nhanvien|{manv}|{hoten}|{namsinh}|{bophan}"

        ten_safe = safe_filename(hoten)

        filename = f"output/{manv}_{ten_safe}_{namsinh}.png"

        tao_anh_qr(
            data,
            f"Mã NV: {manv}",
            hoten,
            filename
        )

        save_db(manv, hoten, namsinh, bophan, filename)

        lbl_status.config(
            text="✔ Đã tạo QR + lưu DB",
            fg="#008000"
        )

    except Exception as e:
        messagebox.showerror("Lỗi", str(e))

# ======================================================
# QR STOP
# ======================================================
def tao_stop():
    if not os.path.exists("output"):
        os.makedirs("output")

    filename = "output/STOP.png"

    tao_anh_qr(
        "STOP",
        "STOP",
        "KẾT THÚC CA",
        filename
    )

    lbl_status.config(
        text="🛑 Đã tạo QR STOP",
        fg="red"
    )

# ======================================================
# THAY TOÀN BỘ HÀM xuat_excel() BẰNG BẢN CHUYÊN NGHIỆP
# ======================================================
def xuat_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter

    conn = sqlite3.connect("nhanvien.db")
    cur = conn.cursor()

    cur.execute("""
        SELECT manv,hoten,namsinh,bophan,ngaytao
        FROM nhanvien
        ORDER BY id DESC
    """)

    rows = cur.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "DanhSachNhanVien"

    # ==================================================
    # TIÊU ĐỀ
    # ==================================================
    ws.merge_cells("A1:E1")
    ws["A1"] = "DANH SÁCH NHÂN VIÊN"

    ws["A1"].font = Font(
        name="Times New Roman",
        size=18,
        bold=True
    )

    ws["A1"].alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    ws.row_dimensions[1].height = 30

    # ==================================================
    # HEADER
    # ==================================================
    headers = [
        "MÃ NV",
        "HỌ TÊN",
        "NĂM SINH",
        "BỘ PHẬN",
        "NGÀY TẠO"
    ]

    fill_header = PatternFill(
        start_color="0033CC",
        end_color="0033CC",
        fill_type="solid"
    )

    font_header = Font(
        name="Times New Roman",
        size=14,
        bold=True,
        color="FFFFFF"
    )

    thin = Side(style="thin", color="000000")

    border_all = Border(
        left=thin,
        right=thin,
        top=thin,
        bottom=thin
    )

    for col, text in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=text)

        cell.font = font_header
        cell.fill = fill_header
        cell.border = border_all
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    ws.row_dimensions[3].height = 28

    # ==================================================
    # DATA
    # ==================================================
    font_data = Font(
        name="Times New Roman",
        size=14
    )

    fill_odd = PatternFill(
        start_color="FFFFFF",
        end_color="FFFFFF",
        fill_type="solid"
    )

    fill_even = PatternFill(
        start_color="EAF3FF",
        end_color="EAF3FF",
        fill_type="solid"
    )

    row_start = 4

    for i, row_data in enumerate(rows, row_start):
        fill = fill_even if i % 2 == 0 else fill_odd

        for col, value in enumerate(row_data, 1):
            cell = ws.cell(row=i, column=col, value=value)

            cell.font = font_data
            cell.border = border_all
            cell.fill = fill
            cell.alignment = Alignment(
                horizontal="center" if col != 2 else "left",
                vertical="center"
            )

        ws.row_dimensions[i].height = 24

    # ==================================================
    # ĐỘ RỘNG CỘT
    # ==================================================
    widths = {
        "A": 14,
        "B": 30,
        "C": 14,
        "D": 22,
        "E": 24
    }

    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # ==================================================
    # CỐ ĐỊNH HEADER
    # ==================================================
    ws.freeze_panes = "A4"

    # ==================================================
    # SAVE
    # ==================================================
    file_name = "DanhSachNhanVien.xlsx"
    wb.save(file_name)

    messagebox.showinfo(
        "Thành công",
        f"Đã xuất file:\n{file_name}"
    )

# ======================================================
# THAY TOÀN BỘ HÀM xem_ds() BẰNG BẢN NÂNG CẤP NÀY
# ======================================================
def xem_ds():
    win = Toplevel(root)
    win.title("Danh Sách Nhân Viên")
    win.geometry("980x520")
    win.configure(bg="white")

    # ICON
    try:
        win.iconbitmap(resource_path("icon.ico"))
    except:
        pass

    # ==========================
    # TITLE
    # ==========================
    Label(
        win,
        text="DANH SÁCH NHÂN VIÊN ĐÃ TẠO QR",
        font=("Segoe UI", 14, "bold"),
        fg="#0033cc",
        bg="white"
    ).pack(pady=10)

    # ==========================
    # STYLE TREEVIEW
    # ==========================
    style = ttk.Style()
    style.theme_use("default")

    style.configure(
        "Treeview",
        font=("Segoe UI", 10),
        rowheight=30,
        background="white",
        fieldbackground="white",
        foreground="black"
    )

    style.configure(
        "Treeview.Heading",
        font=("Segoe UI", 10, "bold"),
        background="#0033cc",
        foreground="white"
    )

    style.map(
        "Treeview",
        background=[("selected", "#cce5ff")]
    )

    # ==========================
    # FRAME TABLE
    # ==========================
    frame = Frame(win, bg="white")
    frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

    tree = ttk.Treeview(frame)

    tree["columns"] = (
        "manv",
        "hoten",
        "namsinh",
        "bophan",
        "ngaytao"
    )

    # Ẩn cột #0 cũ
    tree.column("#0", width=0, stretch=NO)
    tree.heading("#0", text="")

    # ==========================
    # HEADER VIỆT HÓA
    # ==========================
    tree.heading("manv", text="MÃ NV")
    tree.heading("hoten", text="HỌ TÊN")
    tree.heading("namsinh", text="NĂM SINH")
    tree.heading("bophan", text="BỘ PHẬN")
    tree.heading("ngaytao", text="NGÀY TẠO")

    # ==========================
    # CĂN CHỈNH CỘT
    # ==========================
    tree.column("manv", width=100, anchor=CENTER)
    tree.column("hoten", width=260, anchor=W)
    tree.column("namsinh", width=120, anchor=CENTER)
    tree.column("bophan", width=180, anchor=CENTER)
    tree.column("ngaytao", width=220, anchor=CENTER)

    # SCROLLBAR
    scroll = Scrollbar(frame, orient=VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)

    tree.pack(side=LEFT, fill=BOTH, expand=True)
    scroll.pack(side=RIGHT, fill=Y)

    # ==========================
    # LOAD DB
    # ==========================
    conn = sqlite3.connect("nhanvien.db")
    cur = conn.cursor()

    cur.execute("""
        SELECT manv,hoten,namsinh,bophan,ngaytao
        FROM nhanvien
        ORDER BY id DESC
    """)

    rows = cur.fetchall()
    conn.close()

    # ==========================
    # MÀU DÒNG SO LE
    # ==========================
    tree.tag_configure("odd", background="#f8f9fa")
    tree.tag_configure("even", background="#eaf3ff")

    for i, row in enumerate(rows):
        tag = "even" if i % 2 == 0 else "odd"

        tree.insert(
            "",
            END,
            values=row,
            tags=(tag,)
        )

    # ==========================
    # STATUS
    # ==========================
    Label(
        win,
        text=f"Tổng nhân viên: {len(rows)}",
        font=("Segoe UI", 10, "bold"),
        fg="#008000",
        bg="white"
    ).pack(pady=5)

# ======================================================
# UI
# ======================================================
init_db()

root = Tk()
root.title("TẠO QR V3")
root.geometry("520x520")
root.resizable(False, False)
root.configure(bg="#eef2f7")

try:
    root.iconbitmap(resource_path("icon.ico"))
except:
    pass

FONT_TITLE = ("Segoe UI", 16, "bold")
FONT_LABEL = ("Segoe UI", 10, "bold")
FONT_ENTRY = ("Segoe UI", 12, "bold")

# ======================================================
# CARD
# ======================================================
main = Frame(root, bg="white", bd=1, relief="solid")
main.place(x=25, y=20, width=470, height=650)

Label(main,
      text="TẠO QR NHÂN VIÊN LÀM VIỆC",
      font=FONT_TITLE,
      fg="#0033cc",
      bg="white").pack(pady=15)

# ======================================================
# FORM
# ======================================================
def row_input(title, var=None):
    Label(main,
          text=title,
          font=FONT_LABEL,
          bg="white").pack()

    e = Entry(main,
              textvariable=var,
              justify="center",
              font=FONT_ENTRY,
              width=28,
              relief="solid",
              bd=1)

    e.pack(pady=5)
    return e

manv_var = StringVar()
manv_var.trace_add("write", limit_manv)

namsinh_var = StringVar()
namsinh_var.trace_add("write", limit_namsinh)

hoten_var = StringVar()
bophan_var = StringVar()

entry1 = row_input("Mã nhân viên (phải nhập đủ 4 ký tự: ví dụ NV01)", manv_var)
entry2 = row_input("Họ tên(ví dụ: Trần Xuân Tùng)", hoten_var)
entry3 = row_input("Năm sinh(ví dụ: 1991)", namsinh_var)
entry4 = row_input("Bộ phận(ví dụ: QL kho)", bophan_var)

# ======================================================
# BUTTON STYLE
# ======================================================
def btn(parent, txt, color, cmd):
    return Button(
        parent,
        text=txt,
        bg=color,
        fg="white",
        activebackground=color,
        activeforeground="white",
        font=("Segoe UI", 10, "bold"),
        width=18,
        height=2,
        relief="flat",
        cursor="hand2",
        command=cmd
    )

# ======================================================
# BUTTONS
# ======================================================
frm1 = Frame(main, bg="white")
frm1.pack(pady=15)

btn(frm1, "Tạo QR", "#0048ff", tao_qr).grid(row=0,column=0,padx=5)
btn(frm1, "QR STOP", "#ff0000", tao_stop).grid(row=0,column=1,padx=5)

frm2 = Frame(main, bg="white")
frm2.pack()

btn(frm2, "Xem Danh Sách", "#444", xem_ds).grid(row=0,column=0,padx=5)
btn(frm2, "Xuất Excel", "#009900", xuat_excel).grid(row=0,column=1,padx=5)

# ======================================================
# STATUS
# ======================================================
lbl_status = Label(
    main,
    text="Sẵn sàng hoạt động",
    bg="white",
    fg="#666",
    font=("Segoe UI", 10, "bold")
)

lbl_status.pack(pady=25)

root.mainloop()