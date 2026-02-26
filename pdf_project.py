from PyPDF2 import PdfReader
import pandas as pd
import imaplib
import os
import re
import email
import platform
from tkinter import *
from tkinter import ttk,messagebox,filedialog
import logging
import sqlite3



emailUser='dilfakottayil@gmail.com'
email_pass='ktsr qvke vpth csag'
imap_server='imap.gmail.com'
download_dir='invoices'
current_invoice_data = []

   

def collect_invoice_from_mail():
    try:
       
        mail = imaplib.IMAP4_SSL(imap_server)
        mail.login(emailUser, email_pass)
        mail.select("inbox")
        status, messages = mail.search(None, 'SUBJECT "invoice"')
        os.makedirs(download_dir, exist_ok=True)

        for num in messages[0].split():
            status, msg_data = mail.fetch(num, "(RFC822)")
            msg = email.message_from_bytes(msg_data[0][1])
            for part in msg.walk():
                if part.get_content_maintype() == "multipart":
                    continue
                if part.get('Content-Disposition') is None:
                    continue
                filename = part.get_filename()
                if filename and filename.endswith('.pdf'):
                    filepath = os.path.join(download_dir, filename)
                    with open(filepath, 'wb') as f:
                        f.write(part.get_payload(decode=True))
        mail.logout()
        messagebox.showinfo("Success", "Invoices downloaded successfully.")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to download: {str(e)}")

def get_invoice_data(path):
    invoice_list = []

    invoice_no_re = r'Invoice\s*Number[:\s]*([A-Z0-9-]+)'
    date_re = r'Date[:\s]*((?:\d{1,2}[/-]){2}\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2}|(?:\d{1,2}\s)?[A-Za-z]+\s\d{4})'
    amount_re = r'Total(?:\s*Amount)?[:=]?\s*(?:Rs\.?|₹|\$)?\s*([\d,]+\.\d{2}|\d+)'
    billed_to_re = r'Billed\s*To[:\s]*(.+)'
    address_re = r'Address[:\s]*(.+)'

    # If single file
    if os.path.isfile(path):
        files = [path]
    else:
        files = [os.path.join(path, f) for f in os.listdir(path) if f.endswith('.pdf')]

    for file_path in files:
        try:
            with open(file_path, 'rb') as f:
                pdf = PdfReader(f)
                full_text = ""

                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        full_text += page_text + "\n"

            invoice_no = re.search(invoice_no_re, full_text)
            date = re.search(date_re, full_text)
            amount = re.search(amount_re, full_text)
            billed_to = re.search(billed_to_re, full_text)
            address = re.search(address_re, full_text)

            invoice_list.append({
                    'File': os.path.basename(file_path),
                    'Invoice Number': invoice_no.group(1) if invoice_no else 'Not Found',
                    'Date': date.group(1) if date else 'Not Found',
                    'Total Amount': amount.group(1) if amount else 'Not Found',
                    'Billed To': billed_to.group(1).strip() if billed_to else 'Not Found',
                    'Address': address.group(1).strip() if address else 'Not Found'
                    })

        except Exception as e:
            print(f"Error reading {file_path}: {e}")

    return invoice_list
def upload_invoice():
    global current_invoice_data

    file_path = filedialog.askopenfilename(
        filetypes=[("PDF Files", "*.pdf")]
    )

    if file_path:
        results = get_invoice_data(file_path)

        if results:
            current_invoice_data = results
            populate_treeview(results)

            messagebox.showinfo(
                "Success",
                f"Extracted invoice '{results[0]['Invoice Number']}'."
            )

def save_to_excel():
    global current_invoice_data

    try:
        if not current_invoice_data:
            messagebox.showwarning("No Data", "No invoice data found.")
            return

        df = pd.DataFrame(current_invoice_data)

        file_path = "invoice_collection.xlsx"
        df.to_excel(file_path, index=False)

        messagebox.showinfo("Success", f"Data saved to {file_path}")

        if platform.system() == "Windows":
            os.startfile(file_path)

    except Exception as e:
        messagebox.showerror("Error", f"Failed to save Excel: {str(e)}")
def handle_download_from_mail():
    global current_invoice_data

    collect_invoice_from_mail()
    extracted = get_invoice_data(download_dir)

    current_invoice_data = extracted
    populate_treeview(extracted)


def create_main_window():
    global root
    root = Tk()
    root.title("Invoice Uploader")
    root.geometry("750x500")
    return root

def setup_labels_buttons(root):
    Label(root, text="Upload an Invoice PDF", font=("Arial", 12)).pack(pady=10)
    Button(root, text="Select PDF", command=upload_invoice).pack(pady=5)
    # Button(root, text="Save to Excel", command=save_to_excel).pack(pady=5)

def setup_table(root):
    global tree
    table_frame = Frame(root)
    table_frame.pack(pady=20, fill="both", expand=True)

    tree = ttk.Treeview(table_frame, columns = ("File", "Invoice Number", "Date", "Total Amount", "Billed To", "Address"), show='headings')
    for col in ("File", "Invoice Number", "Date", "Total Amount", "Billed To", "Address"):
            tree.heading(col, text=col)
            tree.column(col, width=140)
    tree.pack(fill="both", expand=True)

# def upload_invoice():
#     file_path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
#     if file_path:
#         result = get_invoice_data(file_path)
#         if result:
#             get_invoice_data.append(result)
#             insert_row_to_table(result)
#             messagebox.showinfo("Success", f"Extracted invoice '{result['Invoice Number']}'.")

def insert_row_to_table(row):
    tree.insert('', END, values=(row['File'], row['Invoice Number'], row['Date'], row['Total Amount'],row['Billed To'],row['Address']))

def generate_summary_report():
    data = get_invoice_data(download_dir)
    if not data:
        messagebox.showwarning("No Data", "No invoice data to summarize.")
        return

    df = pd.DataFrame(data)

    # Clean amount column
    df['Total Amount'] = df['Total Amount'].replace('[^0-9.]', '', regex=True)
    df['Total Amount'] = pd.to_numeric(df['Total Amount'], errors='coerce')

    # Convert dates
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    if df['Date'].isnull().all():
        messagebox.showerror("Error", "Could not parse any invoice dates.")
        return

    # Group by month
    df['Month'] = df['Date'].dt.to_period('M')
    monthly_summary = df.groupby('Month')['Total Amount'].sum()

    # Convert to DataFrame for Excel
    summary_df = monthly_summary.reset_index()
    summary_df.columns = ['Month', 'Total Amount']

    summary_path = "generate_summery.xlsx"
    summary_df.to_excel(summary_path, index=False)
    
    messagebox.showinfo("Report Generated", f"Summary saved to {summary_path}")
    os.startfile(summary_path)


# ---------------------------- Main ---------------------------- #
def populate_treeview(data):
    for row in tree.get_children():
        tree.delete(row)

    for row in data:
        tree.insert('', 'end', values=(
            row.get('File', ''),
            row.get('Invoice Number', ''),
            row.get('Date', ''),
            row.get('Total Amount', ''),
            row.get('Billed To', ''),
            row.get('Address', '')
        ))
def setup_ui():
    global root, tree

    root = Tk()
    root.title("Invoice Uploader")

    Label(root, text="Invoice Manager", font=("Arial", 14)).pack(pady=10)

    Button(root, text="Download From Gmail", command=handle_download_from_mail).pack(pady=5)
    Button(root, text="Select Single PDF", command=upload_invoice).pack(pady=5)
    Button(root, text="Save to Excel", command=save_to_excel).pack(pady=5)
    Button(root, text="Generate Summary Report", command=generate_summary_report).pack(pady=5)

    setup_table(root)

    root.mainloop()
    
if __name__ == "__main__":
    logging.info("Starting Invoice Uploader Application")
    setup_ui()

    





                    



