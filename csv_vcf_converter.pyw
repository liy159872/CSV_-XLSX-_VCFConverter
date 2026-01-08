import csv
import tkinter as tk
from tkinter import filedialog, messagebox
import logging
import os
import threading
from tkinter import ttk
from PIL import Image, ImageTk
import sys
import openpyxl


# ============================
# 资源路径（兼容 PyInstaller）
# ============================
def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return relative_path


# ============================
# 文件选择
# ============================
def browse_input_file():
    file_path = filedialog.askopenfilename(
        filetypes=[
            ("Excel Files", "*.xlsx"),
            ("CSV Files", "*.csv"),
            ("VCF Files", "*.vcf")
        ]
    )
    input_file_entry.delete(0, tk.END)
    input_file_entry.insert(tk.END, file_path)


def browse_output_destination():
    folder_path = filedialog.askdirectory()
    output_destination_entry.delete(0, tk.END)
    output_destination_entry.insert(tk.END, folder_path)


# ============================
# 主转换入口
# ============================
def convert_file():
    if log_checkbox_var.get():
        logging.basicConfig(filename='logs.txt', level=logging.INFO, filemode='w',
                            format='%(asctime)s - %(levelname)s - %(message)s')

    input_file = input_file_entry.get()
    output_destination = output_destination_entry.get()

    if not input_file:
        messagebox.showerror("Error", "请选择输入文件")
        return

    if not output_destination:
        messagebox.showerror("Error", "请选择输出目录")
        return

    if not os.path.isdir(output_destination):
        messagebox.showerror("Error", "输出目录无效")
        return

    ext = input_file.split(".")[-1].lower()

    if ext == "vcf":
        output_format = "csv"
    elif ext in ("csv", "xlsx"):
        output_format = "vcf"
    else:
        messagebox.showerror("Error", "不支持的文件格式")
        return

    progress_bar = ttk.Progressbar(root, orient="horizontal", length=200, mode="indeterminate")
    progress_bar.grid(row=3, column=0, columnspan=4, padx=6, pady=10)
    progress_bar.start()

    threading.Thread(
        target=perform_conversion,
        args=(input_file, output_destination, output_format, progress_bar)
    ).start()


# ============================
# 执行转换
# ============================
def perform_conversion(input_file, output_destination, output_format, progress_bar):
    try:
        encoding = detect_encoding(input_file)

        if output_format == "csv":
            output_file = get_output_file_path(output_destination, input_file, "csv")
            convert_vcf_to_csv(input_file, output_file, encoding)
        else:
            output_file = get_output_file_path(output_destination, input_file, "vcf")
            convert_to_vcf(input_file, output_file, encoding)

        messagebox.showinfo("完成", "转换成功")

    except Exception as e:
        logging.error(f"Error: {str(e)}")
        messagebox.showerror("Error", str(e))

    progress_bar.stop()
    progress_bar.grid_forget()


# ============================
# 输出文件路径
# ============================
def get_output_file_path(output_destination, input_file, output_format):
    base_name = os.path.basename(input_file)
    file_name = os.path.splitext(base_name)[0]
    output_file = f"{output_destination}/{file_name}.{output_format}"
    counter = 1

    while os.path.exists(output_file):
        output_file = f"{output_destination}/{file_name}_{counter}.{output_format}"
        counter += 1

    return output_file


# ============================
# VCF → CSV
# ============================
def convert_vcf_to_csv(vcf_file, csv_file, encoding):
    with open(vcf_file, 'r', encoding=encoding) as file:
        vcard_list = []
        vcard = {}
        fieldnames = set()

        for line in file:
            if line.startswith("BEGIN:VCARD"):
                vcard = {}
            elif line.startswith("END:VCARD"):
                vcard_list.append(vcard)
                fieldnames.update(vcard.keys())
            elif ":" in line:
                key, value = line.strip().split(":", 1)
                vcard[key] = value

    if vcard_list:
        with open(csv_file, 'w', newline='', encoding="utf-8") as file:
            writer = csv.DictWriter(file, fieldnames=sorted(fieldnames))
            writer.writeheader()
            writer.writerows(vcard_list)


# ============================
# 读取 XLSX
# ============================
def read_xlsx_as_dicts(xlsx_file):
    wb = openpyxl.load_workbook(xlsx_file)
    sheet = wb.active

    rows = list(sheet.rows)
    headers = [cell.value for cell in rows[0]]

    data = []
    for row in rows[1:]:
        item = {}
        for header, cell in zip(headers, row):
            item[header] = cell.value if cell.value is not None else ""
        data.append(item)

    return data


# ============================
# CSV/XLSX → VCF
# ============================
def convert_to_vcf(input_file, vcf_file, encoding):
    ext = input_file.split(".")[-1].lower()

    if ext == "csv":
        with open(input_file, 'r', encoding=encoding) as file:
            reader = csv.DictReader(file)
            vcard_list = list(reader)
    else:
        vcard_list = read_xlsx_as_dicts(input_file)

    with open(vcf_file, 'w', encoding="utf-8") as file:
        for v in vcard_list:
            name = v.get("name") or v.get("Name") or v.get("姓名") or v.get("客户姓名") or ""
            phone = v.get("phone") or v.get("Phone") or v.get("电话") or v.get("持手机") or ""

            file.write("BEGIN:VCARD\r\n")
            file.write("VERSION:3.0\r\n")
            file.write(f"FN:{name}\r\n")
            file.write(f"N:{name};;;;\r\n")

            if phone:
                file.write(f"TEL;TYPE=CELL:{phone}\r\n")

            file.write("END:VCARD\r\n")


# ============================
# 自动检测编码
# ============================
ENCODINGS = [
    'utf-8', 'latin-1', 'utf-16', 'utf-32', 'utf-8-sig',
    'utf-16-le', 'utf-16-be', 'utf-32-le', 'utf-32-be',
    'ISO-8859-1', 'GBK', 'Windows-1251', 'ANSI', 'Big5',
    'EUC-JP', 'Windows-1254', 'ASCII'
]


def detect_encoding(file_path):
    for encoding in ENCODINGS:
        try:
            with open(file_path, 'r', encoding=encoding) as file:
                file.read()
            return encoding
        except:
            continue
    return "utf-8"


# ============================
# GUI
# ============================
root = tk.Tk()
root.title("XLSX / CSV / VCF 转换工具")
root.iconbitmap(resource_path("favicon.ico"))

# 背景图
original_bg = Image.open(resource_path("001.png"))
bg_label = tk.Label(root)
bg_label.place(x=0, y=0, relwidth=1, relheight=1)


def resize_bg(event):
    new_w = event.width
    new_h = event.height
    resized = original_bg.resize((new_w, new_h), Image.LANCZOS)
    new_bg = ImageTk.PhotoImage(resized)
    bg_label.config(image=new_bg)
    bg_label.image = new_bg


root.bind("<Configure>", resize_bg)

# 控件
input_file_label = tk.Label(root, text="转换文件：")
input_file_entry = tk.Entry(root, width=40)
input_file_browse_btn = tk.Button(root, text="浏览", command=browse_input_file)

output_destination_label = tk.Label(root, text="输出地址：")
output_destination_entry = tk.Entry(root, width=40)
output_destination_browse_btn = tk.Button(root, text="浏览", command=browse_output_destination)

log_checkbox_var = tk.IntVar()
log_checkbox = tk.Checkbutton(root, text="Enable Logs", variable=log_checkbox_var)

convert_btn = tk.Button(root, text="转换", command=convert_file)

# 布局
input_file_label.grid(row=0, column=0, sticky="e", padx=5, pady=5)
input_file_entry.grid(row=0, column=1, columnspan=2, padx=5, pady=5)
input_file_browse_btn.grid(row=0, column=3, padx=5, pady=5)

output_destination_label.grid(row=1, column=0, sticky="e", padx=5, pady=5)
output_destination_entry.grid(row=1, column=1, columnspan=2, padx=5, pady=5)
output_destination_browse_btn.grid(row=1, column=3, padx=5, pady=5)

log_checkbox.grid(row=2, column=0, columnspan=2, padx=6, pady=10)

convert_btn.grid(row=2, column=0, columnspan=4, padx=6, pady=10)

root.mainloop()
