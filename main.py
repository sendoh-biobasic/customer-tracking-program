import os
import sys
import pythoncom
import win32com.client
from jinja2 import Environment, FileSystemLoader
import base64
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook


##############################
# PyInstaller 路径兼容
##############################

if getattr(sys, 'frozen', False):
    bundle_dir = sys._MEIPASS
else:
    bundle_dir = os.path.abspath(os.path.dirname(__file__))

vol_folder = os.path.join(bundle_dir, "vol")
image_folder = os.path.join(vol_folder, "images")
templates_folder = os.path.join(vol_folder, "templates")


##############################
# 工具函数
##############################

def image_to_base64(image_path):
    with open(image_path, 'rb') as f:
        return base64.b64encode(f.read()).decode("utf-8")


def get_attachment_root(shipping_log_file_path):
    base_dir = os.path.dirname(shipping_log_file_path)
    return os.path.join(base_dir, "Attachment")


##############################
# Prepare Attachment Folder
##############################

def prepare_attachment_folders(shipping_log_file_path):
    wb = load_workbook(shipping_log_file_path, data_only=True)
    sheet = wb["Sheet1"]

    emails = set()
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0]:
            emails.add(str(row[0]).strip())

    attachment_root = get_attachment_root(shipping_log_file_path)
    os.makedirs(attachment_root, exist_ok=True)

    created = []

    for email in emails:
        folder = os.path.join(attachment_root, email)
        if not os.path.exists(folder):
            os.makedirs(folder)
            created.append(folder)

    return attachment_root, created


##############################
# Excel 数据读取
##############################

def getShipmentData(sheet, columns):
    headers = [cell.value for cell in sheet[1]]
    idx = [headers.index(col) for col in columns]

    result = []

    for row in sheet.iter_rows(min_row=2, values_only=True):
        result.append({
            "email": row[idx[0]],
            "po_number": row[idx[1]] or "",
            "po_line_number": row[idx[2]] or "",
            "product_code": row[idx[3]] or "",
            "mat_desp": row[idx[4]] or "",
            "qty": row[idx[5]] or "",
            "packing_slip_number": row[idx[6]] or "",
            "tracking": row[idx[7]] or ""
        })

    return result


##############################
# 附件读取（子文件夹 = email）
##############################

def get_attachments_by_email(attachment_root, email):
    attachments = []
    folder = os.path.join(attachment_root, email)

    if not os.path.isdir(folder):
        return attachments

    for file in os.listdir(folder):
        attachments.append(os.path.join(folder, file))

    return attachments


##############################
# 发邮件（含附件）
##############################

def sendEmail(shipment_data, attachment_root):
    env = Environment(loader=FileSystemLoader(templates_folder))
    template = env.get_template("email-template.html.ejs")

    bbi_logo = image_to_base64(os.path.join(image_folder, "bbi.png"))
    stage_pic = image_to_base64(os.path.join(image_folder, "gene_stage.png"))
    fb_logo = image_to_base64(os.path.join(image_folder, "fb_logo_1.png"))
    linkedin_logo = image_to_base64(os.path.join(image_folder, "linkedin_logo_1.png"))

    pythoncom.CoInitialize()
    outlook = win32com.client.Dispatch("Outlook.Application")

    email_group = {}

    for row in shipment_data:
        if row["email"]:
            email_group.setdefault(row["email"], []).append(row)

    for email, orders in email_group.items():
        html_body = template.render(
            recipient_name=email,
            order_data=orders,
            bbi_logo=bbi_logo,
            stage_pic=stage_pic,
            fb_logo=fb_logo,
            linkedin_logo=linkedin_logo
        )

        mail = outlook.CreateItem(0)
        mail.To = email
        mail.Subject = "BioBasic Shipment Tracking Information"
        mail.HTMLBody = html_body

        attachments = get_attachments_by_email(attachment_root, email)
        for file_path in attachments:
            mail.Attachments.Add(file_path)

        mail.Send()
        del mail

    del outlook


##############################
# 主流程（Run）
##############################

def run_main(shipping_log_file_path):
    wb = load_workbook(shipping_log_file_path, data_only=True)
    sheet = wb["Sheet1"]

    shipment_data = getShipmentData(
        sheet,
        ['Email', 'Cust. PO No.', 'PO Line No.', 'Product code',
         'Material Desp.', 'QTY', 'Packing Slip No.', 'Status/Tracking']
    )

    attachment_root = get_attachment_root(shipping_log_file_path)
    sendEmail(shipment_data, attachment_root)

    return "Emails sent successfully."


##############################
# Tkinter GUI
##############################

def browse_file():
    path = filedialog.askopenfilename(title="Select Shipping Log File")
    entry.delete(0, tk.END)
    entry.insert(0, path)


def prepare():
    try:
        path = entry.get()
        if not path:
            messagebox.showwarning("Warning", "Please select Shipping Log file first.")
            return

        attachment_root, created = prepare_attachment_folders(path)

        msg = f"Attachment folder ready:\n{attachment_root}\n\n"
        msg += "Each subfolder name equals the customer email.\n"
        msg += "Put files into the folders, then click Run."

        messagebox.showinfo("Prepared", msg)
        os.startfile(attachment_root)

    except Exception as e:
        messagebox.showerror("Error", str(e))


def run():
    try:
        path = entry.get()
        if not path:
            messagebox.showwarning("Warning", "Please select Shipping Log file first.")
            return

        result = run_main(path)
        messagebox.showinfo("Result", result)

    except Exception as e:
        messagebox.showerror("Error", str(e))


root = tk.Tk()
root.title("Customer Tracking Email Tool")

tk.Label(root, text="Select Shipping Log File:").pack(pady=10)

entry = tk.Entry(root, width=65)
entry.pack(pady=5)

tk.Button(root, text="Browse", command=browse_file).pack(pady=5)
tk.Button(root, text="Prepare Attachment Folder", command=prepare).pack(pady=5)
tk.Button(root, text="Run", command=run).pack(pady=20)

root.mainloop()
