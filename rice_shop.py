import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import csv
import webbrowser
from datetime import datetime, timedelta

DATA_FILE = "rice_shop_data.json"


class RiceShopApp:
    def __init__(self, root):
        self.root = root
        self.root.title("🌾 米店進銷存與需求預估系統")
        self.root.geometry("1080x740")
        self.root.configure(bg="#eef2f5")

        self.data = self.load_data()

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview.Heading", font=("Microsoft JhengHei", 10, "bold"), background="#2c3e50", foreground="white")
        style.configure("Treeview", font=("Microsoft JhengHei", 10), rowheight=28)

        self.build_ui()
        self.refresh_ui()

    def load_data(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {
            "products": [
                {"id": 1, "name": "台東池上米 5kg", "stock": 22, "min": 15, "max": 60},
                {"id": 2, "name": "西螺濁水米 10kg", "stock": 6, "min": 10, "max": 40},
                {"id": 3, "name": "花蓮富里糙米 3kg", "stock": 55, "min": 10, "max": 50},
            ],
            "records": []
        }

    def save_data(self):
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def build_ui(self):
        title_lbl = tk.Label(
            self.root, text="🌾 米店進銷存與需求預估系統",
            font=("Microsoft JhengHei", 18, "bold"), bg="#2c3e50", fg="white", pady=12
        )
        title_lbl.pack(fill="x")

        self.alert_frame = tk.Frame(self.root, bg="#eef2f5")
        self.alert_frame.pack(fill="x", padx=15, pady=(10, 0))

        self.low_alert_lbl = tk.Label(
            self.alert_frame, text="", font=("Microsoft JhengHei", 10, "bold"),
            bg="#fdecea", fg="#c0392b", justify="left", anchor="w", padx=12, pady=8, relief="solid", bd=1
        )
        self.high_alert_lbl = tk.Label(
            self.alert_frame, text="", font=("Microsoft JhengHei", 10, "bold"),
            bg="#fef9e7", fg="#b7950b", justify="left", anchor="w", padx=12, pady=8, relief="solid", bd=1
        )

        mid_frame = tk.Frame(self.root, bg="#eef2f5")
        mid_frame.pack(fill="x", padx=15, pady=10)

        left_box = tk.LabelFrame(mid_frame, text=" 1. 新增米種品項 ", font=("Microsoft JhengHei", 11, "bold"), bg="white", padx=15, pady=10)
        left_box.pack(side="left", fill="both", expand=True, padx=(0, 8))

        tk.Label(left_box, text="品項名稱：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=0, column=0, sticky="w", pady=4)
        self.entry_name = tk.Entry(left_box, font=("Microsoft JhengHei", 10), width=25)
        self.entry_name.grid(row=0, column=1, pady=4, sticky="ew")

        tk.Label(left_box, text="初始庫存：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=1, column=0, sticky="w", pady=4)
        self.entry_stock = tk.Entry(left_box, font=("Microsoft JhengHei", 10), width=25)
        self.entry_stock.grid(row=1, column=1, pady=4, sticky="ew")

        tk.Label(left_box, text="安全下限：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=2, column=0, sticky="w", pady=4)
        self.entry_min = tk.Entry(left_box, font=("Microsoft JhengHei", 10), width=25)
        self.entry_min.grid(row=2, column=1, pady=4, sticky="ew")

        tk.Label(left_box, text="庫存上限：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=3, column=0, sticky="w", pady=4)
        self.entry_max = tk.Entry(left_box, font=("Microsoft JhengHei", 10), width=25)
        self.entry_max.grid(row=3, column=1, pady=4, sticky="ew")

        btn_add = tk.Button(
            left_box, text="➕ 新增品項至系統", font=("Microsoft JhengHei", 10, "bold"),
            bg="#2980b9", fg="white", cursor="hand2", command=self.add_product
        )
        btn_add.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        left_box.columnconfigure(1, weight=1)

        right_box = tk.LabelFrame(mid_frame, text=" 2. 進出貨登記 & 列印單據 ", font=("Microsoft JhengHei", 11, "bold"), bg="white", padx=15, pady=10)
        right_box.pack(side="right", fill="both", expand=True, padx=(8, 0))

        tk.Label(right_box, text="選擇米種：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=0, column=0, sticky="w", pady=4)
        self.combo_prod = ttk.Combobox(right_box, state="readonly", font=("Microsoft JhengHei", 10))
        self.combo_prod.grid(row=0, column=1, pady=4, sticky="ew")

        tk.Label(right_box, text="操作類型：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=1, column=0, sticky="w", pady=4)
        self.combo_type = ttk.Combobox(right_box, state="readonly", font=("Microsoft JhengHei", 10), values=["📤 出貨 (銷售扣庫存)", "📥 進貨 (叫貨加庫存)"])
        self.combo_type.current(0)
        self.combo_type.grid(row=1, column=1, pady=4, sticky="ew")

        tk.Label(right_box, text="輸入數量：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=2, column=0, sticky="w", pady=4)
        self.entry_qty = tk.Entry(right_box, font=("Microsoft JhengHei", 10))
        self.entry_qty.grid(row=2, column=1, pady=4, sticky="ew")

        tk.Label(right_box, text="客戶/廠商：", bg="white", font=("Microsoft JhengHei", 10)).grid(row=3, column=0, sticky="w", pady=4)
        self.entry_partner = tk.Entry(right_box, font=("Microsoft JhengHei", 10))
        self.entry_partner.grid(row=3, column=1, pady=4, sticky="ew")

        btn_frame = tk.Frame(right_box, bg="white")
        btn_frame.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))

        tk.Button(
            btn_frame, text="💾 確認更新庫存", font=("Microsoft JhengHei", 10, "bold"),
            bg="#27ae60", fg="white", cursor="hand2", command=self.record_tx
        ).pack(side="left", fill="x", expand=True, padx=(0, 5))

        tk.Button(
            btn_frame, text="🖨️ 列印叫貨/出貨單", font=("Microsoft JhengHei", 10, "bold"),
            bg="#8e44ad", fg="white", cursor="hand2", command=self.print_receipt
        ).pack(side="right", fill="x", expand=True, padx=(5, 0))
        right_box.columnconfigure(1, weight=1)

        table_box = tk.LabelFrame(self.root, text=" 3. 即時庫存與需求預估總表 (依近7日銷量自動預估下週需求) ", font=("Microsoft JhengHei", 11, "bold"), bg="white", padx=10, pady=10)
        table_box.pack(fill="both", expand=True, padx=15, pady=(0, 10))

        cols = ("id", "name", "stock", "minmax", "sold7d", "forecast", "status")
        self.tree = ttk.Treeview(table_box, columns=cols, show="headings")
        self.tree.heading("id", text="編號")
        self.tree.heading("name", text="米種品項")
        self.tree.heading("stock", text="目前庫存")
        self.tree.heading("minmax", text="安全下限 / 上限")
        self.tree.heading("sold7d", text="近7日銷量")
        self.tree.heading("forecast", text="預估下週需求")
        self.tree.heading("status", text="庫存狀態診斷")

        self.tree.column("id", width=60, anchor="center")
        self.tree.column("name", width=220, anchor="center")
        self.tree.column("stock", width=100, anchor="center")
        self.tree.column("minmax", width=130, anchor="center")
        self.tree.column("sold7d", width=100, anchor="center")
        self.tree.column("forecast", width=110, anchor="center")
        self.tree.column("status", width=180, anchor="center")

        self.tree.tag_configure("low", background="#fadbd8", foreground="#922b21")
        self.tree.tag_configure("high", background="#fcf3cf", foreground="#9a7d0a")
        self.tree.tag_configure("ok", background="#ffffff", foreground="#1e8449")

        self.tree.pack(fill="both", expand=True)

        bottom_frame = tk.Frame(self.root, bg="#eef2f5")
        bottom_frame.pack(fill="x", padx=15, pady=(0, 15))

        tk.Button(
            bottom_frame, text="🗑️ 刪除選取的米種", font=("Microsoft JhengHei", 10, "bold"),
            bg="#e74c3c", fg="white", cursor="hand2", command=self.delete_product
        ).pack(side="left")

        tk.Button(
            bottom_frame, text="📊 匯出【年度】Excel報表", font=("Microsoft JhengHei", 10, "bold"),
            bg="#16a085", fg="white", cursor="hand2", command=lambda: self.export_excel("year")
        ).pack(side="right", padx=(5, 0))

        tk.Button(
            bottom_frame, text="📊 匯出【本月】Excel報表", font=("Microsoft JhengHei", 10, "bold"),
            bg="#16a085", fg="white", cursor="hand2", command=lambda: self.export_excel("month")
        ).pack(side="right", padx=5)

        tk.Button(
            bottom_frame, text="📊 匯出【本週】Excel報表", font=("Microsoft JhengHei", 10, "bold"),
            bg="#16a085", fg="white", cursor="hand2", command=lambda: self.export_excel("week")
        ).pack(side="right", padx=5)

    def add_product(self):
        name = self.entry_name.get().strip()
        try:
            stock = int(self.entry_stock.get())
            p_min = int(self.entry_min.get())
            p_max = int(self.entry_max.get())
        except ValueError:
            messagebox.showerror("輸入錯誤", "初始庫存、安全下限與庫存上限必須為整數！")
            return

        if not name:
            messagebox.showerror("輸入錯誤", "請輸入品項名稱！")
            return
        if p_min >= p_max:
            messagebox.showerror("邏輯錯誤", "安全下限必須小於庫存上限！")
            return

        new_id = max([p["id"] for p in self.data["products"]], default=0) + 1
        self.data["products"].append({
            "id": new_id, "name": name, "stock": stock, "min": p_min, "max": p_max
        })
        self.save_data()
        self.entry_name.delete(0, tk.END)
        self.entry_stock.delete(0, tk.END)
        self.entry_min.delete(0, tk.END)
        self.entry_max.delete(0, tk.END)
        self.refresh_ui()
        messagebox.showinfo("成功", f"已新增品項：【{name}】")

    def delete_product(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "請先在表格中點選要刪除的米種！")
            return
        item_values = self.tree.item(selected[0], "values")
        pid = int(item_values[0])
        pname = item_values[1]

        if messagebox.askyesno("確認刪除", f"確定要刪除【{pname}】嗎？"):
            self.data["products"] = [p for p in self.data["products"] if p["id"] != pid]
            self.save_data()
            self.refresh_ui()

    def record_tx(self):
        if not self.data["products"]:
            return
        idx = self.combo_prod.current()
        if idx < 0:
            messagebox.showwarning("提示", "請選擇米種品項！")
            return

        try:
            qty = int(self.entry_qty.get())
            if qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("輸入錯誤", "請輸入大於 0 的數量！")
            return

        prod = self.data["products"][idx]
        is_out = "出貨" in self.combo_type.get()
        partner = self.entry_partner.get().strip() or "現場散客/廠商"

        if is_out and prod["stock"] < qty:
            messagebox.showerror("庫存不足", f"【{prod['name']}】目前僅剩 {prod['stock']}，不足以出貨 {qty}！")
            return

        prod["stock"] = prod["stock"] - qty if is_out else prod["stock"] + qty
        self.data["records"].append({
            "time": datetime.now().isoformat(),
            "pid": prod["id"],
            "pname": prod["name"],
            "type": "OUT" if is_out else "IN",
            "qty": qty,
            "partner": partner
        })

        self.save_data()
        self.entry_qty.delete(0, tk.END)
        self.refresh_ui()
        messagebox.showinfo("完成", "庫存與進出貨紀錄已更新！")

    def print_receipt(self):
        idx = self.combo_prod.current()
        if idx < 0:
            messagebox.showwarning("提示", "請先選擇米種品項！")
            return
        try:
            qty = int(self.entry_qty.get())
            if qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("輸入錯誤", "請輸入正確數量再列印單據！")
            return

        prod = self.data["products"][idx]
        is_out = "出貨" in self.combo_type.get()
        title = "【米店 出貨單】" if is_out else "【米店 叫貨單】"
        partner = self.entry_partner.get().strip() or "____________________"
        today_str = datetime.now().strftime("%Y-%m-%d %H:%M")

        html_content = f"""<!DOCTYPE html>
<html lang="zh-TW"><head><meta charset="UTF-8"><title>{title}</title>
<style>
    body {{ font-family: "Microsoft JhengHei", sans-serif; padding: 40px; }}
    h1 {{ text-align: center; letter-spacing: 4px; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
    th, td {{ border: 1px solid #000; padding: 12px; text-align: center; font-size: 16px; }}
    .sign {{ margin-top: 60px; display: flex; justify-content: space-between; font-size: 16px; }}
</style></head>
<body onload="window.print()">
    <h1>{title}</h1>
    <p><strong>單據日期：</strong>{today_str}</p>
    <p><strong>對象名稱：</strong>{partner}</p>
    <table>
        <tr><th>品項名稱</th><th>數量</th><th>備註 / 驗收確認</th></tr>
        <tr><td>{prod['name']}</td><td>{qty} 包 / 件</td><td></td></tr>
    </table>
    <div class="sign">
        <span>米店經手人：__________________</span>
        <span>客戶 / 廠商簽收：__________________</span>
    </div>
</body></html>"""

        receipt_path = os.path.abspath("print_receipt.html")
        with open(receipt_path, "w", encoding="utf-8") as f:
            f.write(html_content)
        webbrowser.open(f"file://{receipt_path}")

    def export_excel(self, period):
        now = datetime.now()
        if period == "week":
            start = now - timedelta(days=7)
            label = "本週報表"
        elif period == "month":
            start = now - timedelta(days=30)
            label = "本月報表"
        else:
            start = now - timedelta(days=365)
            label = "年度報表"

        filtered = [r for r in self.data["records"] if datetime.fromisoformat(r["time"]) >= start]
        if not filtered:
            messagebox.showinfo("無資料", f"目前尚無【{label}】的進出貨紀錄可匯出！")
            return

        filename = f"米店_{label}_{now.strftime('%Y%m%d_%H%M%S')}.csv"
        with open(filename, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["日期時間", "單據類型", "米種品項", "數量", "對象(客戶/廠商)"])
            for r in filtered:
                t_str = datetime.fromisoformat(r["time"]).strftime("%Y-%m-%d %H:%M:%S")
                type_str = "進貨" if r["type"] == "IN" else "出貨"
                writer.writerow([t_str, type_str, r["pname"], r["qty"], r["partner"]])

        messagebox.showinfo("匯出成功", f"報表已儲存為：
{os.path.abspath(filename)}

可直接用 Excel 開啟！")

    def refresh_ui(self):
        for row in self.tree.get_children():
            self.tree.delete(row)

        combo_list = []
        low_alerts = []
        high_alerts = []
        seven_days_ago = datetime.now() - timedelta(days=7)

        for p in self.data["products"]:
            combo_list.append(f"{p['name']} (目前庫存: {p['stock']})")

            sold_7d = sum(
                r["qty"] for r in self.data["records"]
                if r["pid"] == p["id"] and r["type"] == "OUT" and datetime.fromisoformat(r["time"]) >= seven_days_ago
            )
            forecast = sold_7d if sold_7d > 0 else max(1, p["min"] // 2)

            if p["stock"] <= p["min"] or p["stock"] < forecast:
                status = "🚨 需立即進貨"
                tag = "low"
                low_alerts.append(f"• {p['name']}（現有 {p['stock']}，下限 {p['min']}，預估下週需 {forecast}）")
            elif p["stock"] > p["max"]:
                status = "⚠️ 進貨過多"
                tag = "high"
                high_alerts.append(f"• {p['name']}（現有 {p['stock']}，已超過上限 {p['max']}）")
            else:
                status = "✅ 庫存正常"
                tag = "ok"

            self.tree.insert("", tk.END, values=(
                p["id"], p["name"], p["stock"], f"{p['min']} / {p['max']}", sold_7d, forecast, status
            ), tags=(tag,))

        self.combo_prod["values"] = combo_list
        if combo_list:
            self.combo_prod.current(0)

        if low_alerts:
            self.low_alert_lbl.config(text="🚨 【補貨通知】以下米種庫存不足或低於下週預估需求：
" + "
".join(low_alerts))
            self.low_alert_lbl.pack(fill="x", pady=(0, 5))
        else:
            self.low_alert_lbl.pack_forget()

        if high_alerts:
            self.high_alert_lbl.config(text="⚠️ 【庫存過多警告】以下米種進貨過多（請注意防潮防蟲）：
" + "
".join(high_alerts))
            self.high_alert_lbl.pack(fill="x", pady=(0, 5))
        else:
            self.high_alert_lbl.pack_forget()


if __name__ == "__main__":
    root = tk.Tk()
    app = RiceShopApp(root)
    root.mainloop()
