import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
import re
import os
import pandas as pd

def clean_pdf_text(text: str) -> str:
    """
    清洗 pdfplumber 提取的文本：
    1. 去掉单词/数字之间的多余空格
    2. 保留正常的换行和标点
    """
    if not text:
        return ""

    # 去掉字母或数字之间的空格 (例: "F H 2508" -> "FH2508")
    text = re.sub(r"(?<=\w)\s+(?=\w)", "", text)

    # 多个空格合并成一个
    text = re.sub(r"\s{2,}", " ", text)

    # 去掉首尾空格
    text = text.strip()

    return text


def extract_from_pdfs(folder_path):
    output_data = []

    # 定义正则表达式
    shipping_order_pattern = r"(Shippingordernumber|发货单号|Deliveryordernumber|Shipmentnumber)\s*[:：]?\s*([A-Za-z]{2}\d+)"
    merchant_id_pattern = r"(MerchantID|商家ID|BusinessID)\s*[:：]?\s*(\d+)"
    total_parcels_pattern = r"(Totalparcels|总包裹数|Totalnumberofparcels|Totalpackages)\s*[:：]?\s*(\d+)"

    for filename in os.listdir(folder_path):
        if filename.endswith(".pdf"):
            file_path = os.path.join(folder_path, filename)
            try:
                with pdfplumber.open(file_path) as pdf:
                    full_text = ""
                    for page in pdf.pages:
                        raw_text = page.extract_text()
                        clean_text = clean_pdf_text(raw_text)
                        full_text += clean_text + "\n"

                    # 正则匹配
                    shipping_match = re.search(shipping_order_pattern, full_text, re.IGNORECASE | re.MULTILINE)
                    merchant_match = re.search(merchant_id_pattern, full_text, re.IGNORECASE | re.MULTILINE)
                    parcels_match = re.search(total_parcels_pattern, full_text, re.IGNORECASE | re.MULTILINE)

                    shipping_order = shipping_match.group(2).strip() if shipping_match else "Not found"
                    merchant_id = merchant_match.group(2).strip() if merchant_match else "Not found"
                    total_parcels = parcels_match.group(2).strip() if parcels_match else "Not found"

                    output_data.append({
                        "File Name": filename,
                        "Shipping Order Number": shipping_order,
                        "Merchant ID": merchant_id,
                        "Total Parcels": total_parcels
                    })

            except Exception as e:
                print(f"处理 {filename} 出错: {e}")

    # 输出 Excel 文件
    if output_data:
        df = pd.DataFrame(output_data)
        save_path = os.path.join(folder_path, "pdf_output.xlsx")
        df.to_excel(save_path, index=False, engine="openpyxl")
        messagebox.showinfo("完成 ✅", f"结果已保存到：\n{save_path}")
    else:
        messagebox.showwarning("结果为空", "没有匹配到任何数据。")


def choose_folder():
    folder_selected = filedialog.askdirectory()
    if folder_selected:
        extract_from_pdfs(folder_selected)


# ------------------ GUI 界面 ------------------
root = tk.Tk()
root.title("📄 PDF 数据抓取工具")
root.geometry("400x200")

label = tk.Label(root, text="请选择 PDF 文件夹进行数据抓取", font=("Arial", 12))
label.pack(pady=20)

btn = tk.Button(root, text="选择文件夹并抓取", command=choose_folder, width=25, height=2, bg="#4CAF50", fg="white")
btn.pack()

root.mainloop()
