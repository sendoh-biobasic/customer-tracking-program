import os
import sys
import pythoncom
import win32com.client
from jinja2 import Environment, FileSystemLoader
from email.mime.image import MIMEImage
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import base64
import moment
import tkinter as tk
from tkinter import filedialog, messagebox
# from dotenv import load_dotenv

from openpyxl import load_workbook

# load_dotenv()
# SHIPPING_LOG_FILE_PATH = os.getenv("SHIPPING_LOG_FILE_PATH")
# QC_FOLDER_DATE = os.getenv('QC_FOLDER_DATE')


#### For exe only ############

# Determine the correct path based on whether the script is running from the .exe or directly
if getattr(sys, 'frozen', False):
    # Running as a bundled .exe (PyInstaller bundles files to a temporary folder)
    bundle_dir = sys._MEIPASS
else:
    # Running as a script
    bundle_dir = os.path.abspath(os.path.dirname(__file__))

# Path to the 'vol' folder inside the executable or script
vol_folder = os.path.join(bundle_dir, "vol")

# Example: Access an image inside the 'vol/images' folder
image_folder = os.path.join(vol_folder, "images")

# Example: Access an HTML template inside the 'vol/templates' folder
templates_folder = os.path.join(bundle_dir, "vol", "templates")

# Print paths to confirm (for debugging purposes)
print(f"image_folder path: {image_folder}")
print(f"templates_folder path: {templates_folder}")

# Check if the file exists (for debugging purposes)
if os.path.exists(image_folder):
    print(f"Image found at: {image_folder}")
else:
    print(f"Image NOT found at: {image_folder}")

if os.path.exists(templates_folder):
    print(f"Template found at: {templates_folder}")
else:
    print(f"Template NOT found at: {templates_folder}")


##############################

def image_to_base64(image_path):
    with open(image_path, 'rb') as image_file:
        encoded_string = base64.b64encode(image_file.read()).decode('utf-8')
    return encoded_string


def getShipmentData(shipping_log_sheet, columns_to_return):
    shipment_date = []
    headers = [cell.value for cell in shipping_log_sheet[1]]

    columns_to_return_index = [headers.index(col) for col in columns_to_return]

    for row in shipping_log_sheet.iter_rows(min_row=2, max_row=shipping_log_sheet.max_row):
        shipment_date.append({  'email':                row[columns_to_return_index[0]].value,
                                'po_number':            row[columns_to_return_index[1]].value or "",
                                'po_line_number':       row[columns_to_return_index[2]].value or "",
                                'product_code':         row[columns_to_return_index[3]].value or "",
                                'mat_desp':             row[columns_to_return_index[4]].value or "",
                                'qty':                  row[columns_to_return_index[5]].value or "",
                                'packing_slip_number':  row[columns_to_return_index[6]].value or "",
                                'tracking':             row[columns_to_return_index[7]].value or ""
                            })

    return shipment_date

def sendEmail(shipment_data):
    BBI_LOGO_PATH = os.path.join(image_folder, "bbi.png")
    STAGE_PIC_PATH = os.path.join(image_folder, "gene_stage.png")
    FB_LOGO_PATH = os.path.join(image_folder, "fb_logo_1.png")
    LINKEDIN_LOGO_PATH = os.path.join(image_folder, "linkedin_logo_1.png")

    bbi_logo = image_to_base64(BBI_LOGO_PATH)
    stage_pic = image_to_base64(STAGE_PIC_PATH)
    fb_logo = image_to_base64(FB_LOGO_PATH)
    linkedin_logo = image_to_base64(LINKEDIN_LOGO_PATH)
    # use Customer Email as Key
    env = Environment(loader=FileSystemLoader(templates_folder))
    template = env.get_template("email-template.html.ejs")
    pythoncom.CoInitialize()
    OutlookApp = win32com.client.Dispatch("Outlook.Application")

    email_dict = {}


    for data in shipment_data:
        if data['email'] not in email_dict:
            email_dict[data['email']] = []

        email_dict[data['email']].append(data)

    for email, data in email_dict.items():
        # Render the email body using Jinja2
        print('email', email)
        if email:
            email_body = template.render(recipient_name=email, order_data=data, bbi_logo=bbi_logo, stage_pic=stage_pic, fb_logo=fb_logo, linkedin_logo=linkedin_logo)
            OutlookMail = OutlookApp.CreateItem(0)
            OutlookMail.To = email
            OutlookMail.Subject = f"BioBasic Shipment Tracking Information"
            OutlookMail.HTMLBody = email_body
            OutlookMail.Send()

            del OutlookMail

    del OutlookApp

    return




def main(shipping_log_file_path):

    wb = load_workbook(shipping_log_file_path, data_only=True)
    shipping_log_sheet = wb['Sheet1']

    shipment_data = getShipmentData(shipping_log_sheet, ['Email', 'Cust. PO No.', 'PO Line No.', 'Product code', 'Material Desp.', 'QTY', 'Packing Slip No.','Status/Tracking' ])
    sendEmail(shipment_data)

    return 'Successful'


def on_run_button_click():
    try:
        shipping_log_file_path = entry_file.get()
        result = main(shipping_log_file_path)
        messagebox.showinfo("Result", result)

    except Exception as error:
        messagebox.showinfo("Result", error)

def browse_file():
    file_path = filedialog.askopenfilename(title="Select a file")
    entry_file.delete(0, tk.END)
    entry_file.insert(0, file_path)

root = tk.Tk()
root.title("Customer Tracking Email (Mostafa Version)")

label1 = tk.Label(root, text="Select Shipping Log File:")
label1.pack(pady=10)

entry_file = tk.Entry(root, width=50)
entry_file.pack(pady=5)

browse_button = tk.Button(root, text="Browse", command=browse_file)
browse_button.pack(pady=5)

run_button = tk.Button(root, text="Run", command=on_run_button_click)
run_button.pack(pady=20)

root.mainloop()

