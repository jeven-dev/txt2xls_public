import csv
import os
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import xlrd
import xlwt
from xlutils.copy import copy as xl_copy

# ----------------------------------------------------------------
# ファイル設定
# ----------------------------------------------------------------
TEMPLATE_FILE = "テンプレート.xls"
OUTPUT_DIR    = "output"
ORDER_ENCODING = "cp932"

# テンプレートのデータ書き込み開始行（0始まり、0行目=表頭）
TEMPLATE_DATA_START_ROW = 1

# ----------------------------------------------------------------
# 固定値（メンテしやすいよう定数としてまとめる）
# ----------------------------------------------------------------
FIXED_HINMEI     = "日用品"                          # AB列 (idx 27): 品名１
FIXED_TEL        = "ご依頼主電話番号"                     # T列  (idx 19): ご依頼主電話番号
FIXED_YUBIN      = "ご依頼主郵便番号"                         # V列  (idx 21): ご依頼主郵便番号
FIXED_住所       = "東京都新宿区西新宿１－１－１"  # W列  (idx 22): ご依頼主住所
FIXED_SEIKYU     = "請求先顧客コード"                    # AN列 (idx 39): 請求先顧客コード
FIXED_UNCHIN     = "01"                              # AP列 (idx 41): 運賃管理番号

# ----------------------------------------------------------------
# order.txt 列名（ヘッダー行の文字列と一致させる）
# ----------------------------------------------------------------
COL_ORDER_ID       = "order-id"
COL_PAYMENTS_DATE  = "payments-date"
COL_BUYER_NAME     = "buyer-name"
COL_BUYER_PHONE    = "buyer-phone-number"
COL_RECIPIENT_NAME = "recipient-name"
COL_SHIP_ADDR1     = "ship-address-1"
COL_SHIP_ADDR2     = "ship-address-2"
COL_SHIP_ADDR3     = "ship-address-3"
COL_SHIP_CITY      = "ship-city"
COL_SHIP_STATE     = "ship-state"
COL_SHIP_POSTAL    = "ship-postal-code"

# ----------------------------------------------------------------
# テンプレート列インデックス（A=0, B=1, ... K=10, L=11, ...）
# ----------------------------------------------------------------
XLS_I  = 8   # お届け先電話番号
XLS_K  = 10  # お届け先郵便番号
XLS_L  = 11  # お届け先住所（ship-state + ship-address-1）
XLS_M  = 12  # ship-address-2
XLS_N  = 13  # ship-address-3
XLS_O  = 14  # ship-city
XLS_P  = 15  # お届け先名
XLS_T  = 19  # ご依頼主電話番号
XLS_V  = 21  # ご依頼主郵便番号
XLS_W  = 22  # ご依頼主住所
XLS_Y  = 24  # ご依頼主名
XLS_AB = 27  # 品名１
XLS_AN = 39  # 請求先顧客コード
XLS_AP = 41  # 運賃管理番号

# ----------------------------------------------------------------
# 値のクリーニング
# ----------------------------------------------------------------
def clean(value: str) -> str:
    return value.replace(" ", "")

def clean_phone(value: str) -> str:
    return value.replace("+", "").replace(" ", "")

def join_address(row: dict) -> str:
    parts = [row[COL_SHIP_STATE], row[COL_SHIP_ADDR1]]
    return clean("".join(p for p in parts if p))

# ----------------------------------------------------------------
# 変換ロジック
# ----------------------------------------------------------------
def read_orders(filepath: str, encoding: str) -> list[dict]:
    orders = []
    seen_order_ids = set()
    with open(filepath, encoding=encoding, errors="replace") as f:
        reader = csv.DictReader(f, delimiter="\t")
        for row in reader:
            if not any(row.values()):
                continue
            order_id = row[COL_ORDER_ID]
            if order_id in seen_order_ids:
                continue
            seen_order_ids.add(order_id)
            orders.append(dict(row))
    return orders


def run_conversion(order_file: str, y_prefix: str = "") -> str:
    """変換を実行して出力ファイルのパスを返す"""
    # テンプレートのパスはスクリプトと同じフォルダ基準
    base_dir = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(base_dir, TEMPLATE_FILE)
    output_dir    = os.path.join(base_dir, OUTPUT_DIR)

    orders = read_orders(order_file, ORDER_ENCODING)
    orders.sort(key=lambda r: r[COL_PAYMENTS_DATE])

    rb = xlrd.open_workbook(template_path, formatting_info=True)
    wb = xl_copy(rb)
    ws = wb.get_sheet(0)

    for i, row in enumerate(orders):
        xls_row = TEMPLATE_DATA_START_ROW + i
        buyer_name = y_prefix + clean(row[COL_BUYER_NAME])
        ws.write(xls_row, XLS_I,  clean_phone(row[COL_BUYER_PHONE]))
        ws.write(xls_row, XLS_K,  clean(row[COL_SHIP_POSTAL]))
        ws.write(xls_row, XLS_L,  join_address(row))
        ws.write(xls_row, XLS_M,  clean(row[COL_SHIP_ADDR2]))
        ws.write(xls_row, XLS_N,  clean(row[COL_SHIP_ADDR3]))
        ws.write(xls_row, XLS_O,  clean(row[COL_SHIP_CITY]))
        ws.write(xls_row, XLS_P,  clean(row[COL_RECIPIENT_NAME]))
        ws.write(xls_row, XLS_Y,  buyer_name)
        ws.write(xls_row, XLS_AB, FIXED_HINMEI)
        ws.write(xls_row, XLS_T,  FIXED_TEL)
        ws.write(xls_row, XLS_V,  FIXED_YUBIN)
        ws.write(xls_row, XLS_W,  FIXED_住所)
        ws.write(xls_row, XLS_AN, FIXED_SEIKYU)
        ws.write(xls_row, XLS_AP, FIXED_UNCHIN)

    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d%H%M")
    output_path = os.path.join(output_dir, f"output_{timestamp}.xls")
    wb.save(output_path)
    return output_path, len(orders)

# ----------------------------------------------------------------
# GUI
# ----------------------------------------------------------------
def build_gui():
    root = tk.Tk()
    root.title("注文データ変換ツール")
    root.resizable(False, False)

    # --- ファイル選択エリア ---
    frame_file = tk.LabelFrame(root, text="① 注文ファイル（order.txt）を選択", padx=10, pady=8)
    frame_file.pack(fill="x", padx=16, pady=(16, 4))

    file_var = tk.StringVar(value="ファイルが選択されていません")
    lbl_file = tk.Label(frame_file, textvariable=file_var, anchor="w",
                        width=55, relief="sunken", bg="white", padx=4)
    lbl_file.pack(side="left", fill="x", expand=True)

    def select_file():
        path = filedialog.askopenfilename(
            title="注文ファイルを選択",
            filetypes=[("テキストファイル", "*.txt"), ("すべてのファイル", "*.*")]
        )
        if path:
            file_var.set(path)
            status_var.set("")

    btn_select = tk.Button(frame_file, text="選択...", width=8, command=select_file)
    btn_select.pack(side="left", padx=(8, 0))

    # --- ご依頼主前に追加 ---
    frame_prefix = tk.LabelFrame(root, text="② ご依頼主前に追加（Y列の先頭に付けるテキスト）", padx=10, pady=8)
    frame_prefix.pack(fill="x", padx=16, pady=(4, 6))

    prefix_var = tk.StringVar()
    entry_prefix = tk.Entry(frame_prefix, textvariable=prefix_var, width=40)
    entry_prefix.pack(side="left")
    tk.Label(frame_prefix, text="例: Amazon.", fg="gray").pack(side="left", padx=(8, 0))

    # --- 変換ボタン ---
    frame_action = tk.Frame(root)
    frame_action.pack(pady=4)

    status_var = tk.StringVar()
    lbl_status = tk.Label(root, textvariable=status_var, anchor="w",
                          padx=16, pady=4, fg="gray")
    lbl_status.pack(fill="x")

    last_output = {"path": None}

    def on_convert():
        path = file_var.get()
        if not path or path == "ファイルが選択されていません":
            messagebox.showwarning("未選択", "注文ファイルを選択してください。")
            return
        if not os.path.exists(path):
            messagebox.showerror("エラー", f"ファイルが見つかりません:\n{path}")
            return
        try:
            btn_convert.config(state="disabled")
            status_var.set("変換中...")
            root.update()
            output_path, count = run_conversion(path, y_prefix=prefix_var.get())
            last_output["path"] = output_path
            status_var.set(f"✓ 完了：{count} 件  →  {os.path.basename(output_path)}")
            lbl_status.config(fg="green")
            btn_open.config(state="normal")
        except Exception as e:
            status_var.set(f"エラー: {e}")
            lbl_status.config(fg="red")
        finally:
            btn_convert.config(state="normal")

    def on_open():
        if last_output["path"]:
            folder = os.path.dirname(last_output["path"])
            subprocess.Popen(f'explorer "{folder}"')

    btn_convert = tk.Button(frame_action, text="変換する", width=16, height=2,
                            bg="#4A90D9", fg="white", font=("", 11, "bold"),
                            command=on_convert)
    btn_convert.pack(side="left", padx=6)

    btn_open = tk.Button(frame_action, text="出力フォルダを開く", width=16, height=2,
                         state="disabled", command=on_open)
    btn_open.pack(side="left", padx=6)

    root.mainloop()


if __name__ == "__main__":
    build_gui()
