import os
import re
import json
import math
import html
import base64
import shutil
import smtplib
import calendar
import platform
import traceback
import webbrowser
import urllib.request
import urllib.parse
from email.message import EmailMessage
from datetime import datetime, date, timedelta
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, messagebox, filedialog
import numpy as np
import pandas as pd

try:
    import matplotlib
    matplotlib.use("TkAgg")
    matplotlib.rcParams["font.sans-serif"] = [
        "Microsoft JhengHei",
        "PingFang TC",
        "Heiti TC",
        "Arial Unicode MS",
        "Noto Sans CJK TC",
        "SimHei",
        "DejaVu Sans",
    ]
    matplotlib.rcParams["axes.unicode_minus"] = False
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SOURCE_EXCEL = os.path.join(BASE_DIR, "米店品項與客人.xlsx")
DB_EXCEL = os.path.join(BASE_DIR, "rice_shop_db.xlsx")
RECEIPT_DIR = os.path.join(BASE_DIR, "送貨單")
NOTIFY_CONFIG_FILE = os.path.join(BASE_DIR, "notify_config.json")

INVENTORY_COLS = ["品項名稱", "規格", "目前庫存", "安全庫存", "安全庫存模式", "單位"]
SHIPMENT_COLS = [
    "紀錄編號", "訂單編號", "出貨日期", "客戶名稱", "品項名稱", "數量",
    "出貨單價", "上次單價", "價差", "異動狀態", "總金額", "備註",
]
RESTOCK_COLS = [
    "紀錄編號", "進貨日期", "品項名稱", "數量",
    "進貨單價", "上次單價", "價差", "異動狀態", "總金額", "備註",
]

def _platform_font_candidates():
    system = platform.system()
    if system == "Darwin":
        return ["PingFang TC", "Heiti TC", "Microsoft JhengHei", "Noto Sans CJK TC", "Arial Unicode MS"]
    if system == "Windows":
        return ["Microsoft JhengHei", "PingFang TC", "Noto Sans CJK TC", "Arial Unicode MS"]
    return ["Noto Sans CJK TC", "Microsoft JhengHei", "PingFang TC", "Arial Unicode MS"]


FONT_CANDIDATES = _platform_font_candidates()
FONT_FAMILY = FONT_CANDIDATES[0]
FONT_NORMAL = (FONT_FAMILY, 13)
FONT_BOLD = (FONT_FAMILY, 13, "bold")
FONT_LARGE = (FONT_FAMILY, 15, "bold")
FONT_HEADER = (FONT_FAMILY, 20, "bold")


def _set_font_family(family: str):
    """更新全域字型常數，讓所有後續建立的 Tk 元件使用同一套字型。"""
    global FONT_FAMILY, FONT_NORMAL, FONT_BOLD, FONT_LARGE, FONT_HEADER
    FONT_FAMILY = family
    FONT_NORMAL = (family, 13)
    FONT_BOLD = (family, 13, "bold")
    FONT_LARGE = (family, 15, "bold")
    FONT_HEADER = (family, 20, "bold")


def _select_installed_ui_font(root) -> str:
    """依平台優先順序挑選實際已安裝的繁中字型，避免 macOS 找不到微軟正黑體。"""
    try:
        installed = set(tkfont.families(root))
    except Exception:
        installed = set()
    for family in FONT_CANDIDATES:
        if family in installed:
            _set_font_family(family)
            return family
    try:
        fallback = tkfont.nametofont("TkDefaultFont", root=root).actual("family")
        _set_font_family(fallback)
        return fallback
    except Exception:
        return FONT_FAMILY


class NotificationService:
    """Gmail 與手機簡訊 (Twilio SMS) 提醒服務"""

    DEFAULT_CONFIG = {
        "auto_send_on_low_stock": False,
        "gmail_enabled": False,
        "gmail_sender": "",
        "gmail_app_password": "",
        "gmail_receiver": "",
        "sms_enabled": False,
        "twilio_sid": "",
        "twilio_token": "",
        "twilio_from": "",
        "sms_to": "",
    }

    def __init__(self, config_path=NOTIFY_CONFIG_FILE):
        self.config_path = config_path
        self.config = self.load_config()

    def load_config(self):
        cfg = dict(self.DEFAULT_CONFIG)
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    cfg.update(json.load(f))
            except Exception:
                pass
        return cfg

    def save_config(self, new_cfg: dict):
        self.config.update(new_cfg)
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump(self.config, f, ensure_ascii=False, indent=2)

    def _has_all(self, keys):
        return all(str(self.config.get(key, "")).strip() for key in keys)

    def gmail_ready(self):
        return self._has_all(("gmail_sender", "gmail_app_password", "gmail_receiver"))

    def sms_ready(self):
        return self._has_all(("twilio_sid", "twilio_token", "twilio_from", "sms_to"))

    def send_gmail(self, subject: str, body: str):
        sender = self.config.get("gmail_sender", "").strip()
        pwd = self.config.get("gmail_app_password", "").strip()
        receiver = self.config.get("gmail_receiver", "").strip()
        if not (sender and pwd and receiver):
            raise ValueError("Gmail 設定不完整，請填入寄件帳號、應用程式密碼與收件信箱。")

        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = sender
        msg["To"] = receiver
        msg.set_content(body)

        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
            server.login(sender, pwd)
            server.send_message(msg)

    def send_sms(self, body: str):
        sid = self.config.get("twilio_sid", "").strip()
        token = self.config.get("twilio_token", "").strip()
        from_num = self.config.get("twilio_from", "").strip()
        to_num = self.config.get("sms_to", "").strip()
        if not (sid and token and from_num and to_num):
            raise ValueError("手機簡訊 (Twilio) 設定不完整，請填入 SID、Token、發送號碼與接收手機號碼。")

        url = f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json"
        data = urllib.parse.urlencode({"From": from_num, "To": to_num, "Body": body}).encode("utf-8")
        req = urllib.request.Request(url, data=data, method="POST")
        auth = base64.b64encode(f"{sid}:{token}".encode("utf-8")).decode("ascii")
        req.add_header("Authorization", f"Basic {auth}")
        with urllib.request.urlopen(req, timeout=12) as resp:
            if resp.status not in (200, 201):
                raise RuntimeError(f"簡訊發送失敗，HTTP 狀態碼：{resp.status}")

    def send_all_enabled(self, subject: str, body: str):
        results = []
        gmail_enabled = bool(self.config.get("gmail_enabled"))
        sms_enabled = bool(self.config.get("sms_enabled"))
        skipped = []

        if gmail_enabled:
            if not self.gmail_ready():
                skipped.append("Gmail")
            else:
                try:
                    self.send_gmail(subject, body)
                    results.append("✅ Gmail 已發送成功")
                except Exception as e:
                    results.append(f"❌ Gmail 發送失敗：{e}")

        if sms_enabled:
            if not self.sms_ready():
                skipped.append("手機簡訊")
            else:
                try:
                    self.send_sms(f"{subject}\n{body}")
                    results.append("✅ 手機簡訊已發送成功")
                except Exception as e:
                    results.append(f"❌ 手機簡訊發送失敗：{e}")

        if skipped:
            results.append(f"ℹ️ {'、'.join(skipped)} 設定不完整，已略過發送。")
        if not gmail_enabled and not sms_enabled:
            results.append("ℹ️ 尚未啟用 Gmail 或手機簡訊通知（可點選上方「🔔 通知設定」開啟）。")
        return results


class DatePickerEntry(ttk.Frame):
    """純內建 Tkinter 大字體月曆點選輸入框"""

    def __init__(self, parent, width=12, initial_date=None, on_change=None):
        super().__init__(parent)
        self.on_change = on_change
        self.var = tk.StringVar(value=initial_date or datetime.today().strftime("%Y-%m-%d"))
        if self.on_change:
            self.var.trace_add("write", lambda *_: self.on_change())
        self.entry = ttk.Entry(self, textvariable=self.var, width=width, font=FONT_NORMAL)
        self.entry.pack(side=tk.LEFT)
        self.btn = ttk.Button(self, text="📅", width=3, command=self._open_calendar)
        self.btn.pack(side=tk.LEFT, padx=(4, 0))

    def get(self):
        return self.var.get().strip()

    def set(self, val: str):
        self.var.set(val)

    def _open_calendar(self):
        try:
            cur = datetime.strptime(self.get(), "%Y-%m-%d").date()
        except ValueError:
            cur = date.today()

        popup = tk.Toplevel(self)
        popup.title("選擇日期")
        popup.resizable(False, False)
        popup.transient(self.winfo_toplevel())
        popup.grab_set()

        state = {"year": cur.year, "month": cur.month}
        header = ttk.Frame(popup, padding=8)
        header.pack(fill=tk.X)

        lbl_ym = ttk.Label(header, text="", font=FONT_LARGE)
        body = ttk.Frame(popup, padding=(10, 4, 10, 10))
        body.pack()

        def pick_day(d_num):
            self.set(date(state["year"], state["month"], d_num).strftime("%Y-%m-%d"))
            popup.destroy()

        def render():
            for w in body.winfo_children():
                w.destroy()
            lbl_ym.config(text=f"{state['year']} 年 {state['month']:02d} 月")

            for col, wd in enumerate(["一", "二", "三", "四", "五", "六", "日"]):
                ttk.Label(body, text=wd, font=FONT_BOLD, width=4, anchor=tk.CENTER).grid(row=0, column=col, pady=4)

            cal = calendar.monthcalendar(state["year"], state["month"])
            today = date.today()
            for r_idx, week in enumerate(cal, start=1):
                for c_idx, day_num in enumerate(week):
                    if day_num == 0:
                        ttk.Label(body, text="", width=4).grid(row=r_idx, column=c_idx)
                    else:
                        is_today = (
                            state["year"] == today.year
                            and state["month"] == today.month
                            and day_num == today.day
                        )
                        tk.Button(
                            body,
                            text=str(day_num),
                            width=4,
                            height=1,
                            font=FONT_NORMAL,
                            bg="#D6EAF8" if is_today else "#FFFFFF",
                            relief=tk.GROOVE,
                            command=lambda d=day_num: pick_day(d),
                        ).grid(row=r_idx, column=c_idx, padx=2, pady=2)

        def prev_month():
            if state["month"] == 1:
                state["year"] -= 1
                state["month"] = 12
            else:
                state["month"] -= 1
            render()

        def next_month():
            if state["month"] == 12:
                state["year"] += 1
                state["month"] = 1
            else:
                state["month"] += 1
            render()

        ttk.Button(header, text="◀", width=3, command=prev_month).pack(side=tk.LEFT)
        lbl_ym.pack(side=tk.LEFT, expand=True)
        ttk.Button(header, text="▶", width=3, command=next_month).pack(side=tk.RIGHT)

        footer = ttk.Frame(popup, padding=(10, 0, 10, 10))
        footer.pack(fill=tk.X)
        ttk.Button(
            footer, text="📌 選擇今天", command=lambda: (self.set(date.today().strftime("%Y-%m-%d")), popup.destroy())
        ).pack(fill=tk.X)

        render()


class RiceShopBackend:
    """米店智慧庫存與進貨管理系統 - 資料與核心邏輯層"""

    def __init__(self, source_excel=SOURCE_EXCEL, db_excel=DB_EXCEL, receipt_dir=RECEIPT_DIR):
        self.source_excel = source_excel
        self.db_excel = db_excel
        self.db_backup_excel = os.path.splitext(db_excel)[0] + "_backup.xlsx"
        self.receipt_dir = receipt_dir
        self.notifier = NotificationService()
        self.inventory_df = pd.DataFrame(columns=INVENTORY_COLS)
        self.customers_df = pd.DataFrame(columns=["客戶名稱"])
        self.shipments_df = pd.DataFrame(columns=SHIPMENT_COLS)
        self.restocks_df = pd.DataFrame(columns=RESTOCK_COLS)
        self.load_or_initialize()

    @staticmethod
    def _parse_item_spec(raw_name: str):
        raw_name = str(raw_name).strip()
        match = re.match(r"^(.*?)[（(](.*?)[）)]$", raw_name)
        if match:
            return raw_name, match.group(2).strip()
        return raw_name, "標準包裝"

    @staticmethod
    def _ensure_columns(df: pd.DataFrame, required_cols: list, defaults=None):
        defaults = defaults or {}
        for col in required_cols:
            if col not in df.columns:
                if col in defaults:
                    df[col] = defaults[col]
                elif col in ("異動狀態", "備註", "訂單編號"):
                    df[col] = ""
                else:
                    df[col] = np.nan
        return df[required_cols]

    @staticmethod
    def _safe_filename(text: str):
        return re.sub(r'[\\/:*?"<>|\s]+', "_", str(text).strip())

    def load_or_initialize(self):
        if os.path.exists(self.db_excel):
            # 每次啟動先保留上一份資料庫，避免誤改或寫入失敗時無法回復。
            try:
                shutil.copy2(self.db_excel, self.db_backup_excel)
            except OSError:
                pass
            self.inventory_df = pd.read_excel(self.db_excel, sheet_name="商品庫存")
            self.customers_df = pd.read_excel(self.db_excel, sheet_name="客戶名單")
            self.shipments_df = pd.read_excel(self.db_excel, sheet_name="出貨紀錄")
            self.restocks_df = pd.read_excel(self.db_excel, sheet_name="進貨紀錄")

        self.inventory_df = self._ensure_columns(
            self.inventory_df, INVENTORY_COLS, defaults={"安全庫存模式": "自動計算", "單位": "包", "規格": "標準包裝"}
        )
        self.shipments_df = self._ensure_columns(self.shipments_df, SHIPMENT_COLS)
        self.restocks_df = self._ensure_columns(self.restocks_df, RESTOCK_COLS)

        if not self.shipments_df.empty:
            empty_ord = self.shipments_df["訂單編號"].fillna("").astype(str).str.strip() == ""
            if empty_ord.any():
                self.shipments_df.loc[empty_ord, "訂單編號"] = self.shipments_df.loc[empty_ord, "紀錄編號"].apply(
                    lambda x: f"ORD-{int(x):04d}" if pd.notna(x) else "ORD-0000"
                )

        if not os.path.exists(self.source_excel) and (self.inventory_df.empty or self.customers_df.empty):
            tmp = tk.Tk()
            tmp.withdraw()
            picked = filedialog.askopenfilename(
                title="找不到預設檔案，請選擇「米店品項與客人.xlsx」",
                filetypes=[("Excel 檔案", "*.xlsx *.xls")],
            )
            tmp.destroy()
            if picked:
                self.source_excel = picked

        if os.path.exists(self.source_excel):
            self.sync_from_source_excel(save=False)

        self._normalize_dtypes()
        self.recalculate_auto_safe_stock(save=False)
        if not self.inventory_df.empty or not self.customers_df.empty:
            self.save_all()

    def _normalize_dtypes(self):
        for col in ["目前庫存", "安全庫存"]:
            self.inventory_df[col] = pd.to_numeric(self.inventory_df[col], errors="coerce").fillna(0.0)
        self.inventory_df["安全庫存模式"] = (
            self.inventory_df["安全庫存模式"].fillna("自動計算").astype(str).replace("", "自動計算")
        )

        for df, price_col in [(self.shipments_df, "出貨單價"), (self.restocks_df, "進貨單價")]:
            if not df.empty:
                for ncol in ["紀錄編號", "數量", price_col, "上次單價", "價差", "總金額"]:
                    df[ncol] = pd.to_numeric(df[ncol], errors="coerce")
                df["備註"] = df["備註"].fillna("").astype(str)
                df["異動狀態"] = df["異動狀態"].fillna("").astype(str)
                if "訂單編號" in df.columns:
                    df["訂單編號"] = df["訂單編號"].fillna("").astype(str)

    def sync_from_source_excel(self, excel_path: str = None, save: bool = True):
        path = excel_path or self.source_excel
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到來源 Excel 檔案：\n{path}")

        raw_items = (
            pd.read_excel(path, sheet_name="品項", header=None)[0]
            .dropna().astype(str).str.strip().tolist()
        )
        raw_items = list(dict.fromkeys([x for x in raw_items if x]))

        raw_customers = (
            pd.read_excel(path, sheet_name="客人", header=None)[0]
            .dropna().astype(str).str.strip().tolist()
        )
        raw_customers = list(dict.fromkeys([x for x in raw_customers if x]))

        old_items = set(self.inventory_df["品項名稱"].astype(str).str.strip().tolist()) if not self.inventory_df.empty else set()
        old_customers = set(self.customers_df["客戶名稱"].astype(str).str.strip().tolist()) if not self.customers_df.empty else set()

        existing_map = {}
        if not self.inventory_df.empty:
            for _, row in self.inventory_df.iterrows():
                existing_map[str(row["品項名稱"]).strip()] = row.to_dict()

        synced_inv_rows = []
        for it in raw_items:
            full_name, spec = self._parse_item_spec(it)
            if full_name in existing_map:
                kept = existing_map[full_name]
                kept["規格"] = spec
                kept.setdefault("安全庫存模式", "自動計算")
                synced_inv_rows.append(kept)
            else:
                synced_inv_rows.append(
                    {
                        "品項名稱": full_name,
                        "規格": spec,
                        "目前庫存": 20.0,
                        "安全庫存": 0.0,
                        "安全庫存模式": "自動計算",
                        "單位": "包",
                    }
                )

        self.inventory_df = pd.DataFrame(synced_inv_rows, columns=INVENTORY_COLS)
        self.customers_df = pd.DataFrame([{"客戶名稱": c} for c in raw_customers], columns=["客戶名稱"])
        self._normalize_dtypes()
        self.recalculate_auto_safe_stock(save=False)
        if save:
            self.save_all()

        return {
            "added_items": [x for x in raw_items if x not in old_items],
            "removed_items": [x for x in old_items if x not in set(raw_items)],
            "added_customers": [x for x in raw_customers if x not in old_customers],
            "removed_customers": [x for x in old_customers if x not in set(raw_customers)],
        }

    def recalculate_auto_safe_stock(self, horizon_days: int = 7, save: bool = True):
        if self.inventory_df.empty:
            return

        near_future_map = {}
        pred_df = self.predict_next_week_orders(horizon_days=horizon_days)
        if not pred_df.empty:
            for item, qty_sum in pred_df.groupby("常訂品項")["預估數量"].sum().items():
                near_future_map[item] = float(qty_sum)

        hist_weekly_map = {}
        if not self.shipments_df.empty:
            df = self.shipments_df.copy()
            df["出貨日期_dt"] = pd.to_datetime(df["出貨日期"], errors="coerce")
            df = df.dropna(subset=["出貨日期_dt"])
            today_ts = pd.Timestamp(datetime.today().date())
            for item, grp in df.groupby("品項名稱"):
                total_qty = float(grp["數量"].sum())
                min_d = grp["出貨日期_dt"].min()
                span_days = max(7, (today_ts - min_d).days + 1)
                weeks = max(1.0, span_days / 7.0)
                hist_weekly_map[item] = total_qty / weeks

        for idx, row in self.inventory_df.iterrows():
            if str(row["安全庫存模式"]) != "自動計算":
                continue
            item = row["品項名稱"]
            nf = near_future_map.get(item, 0.0)
            hw = hist_weekly_map.get(item, 0.0)
            # 同時考量「未來 7 天預估需求」與「歷史週均銷量」，取較大者作為安全庫存。
            computed = float(math.ceil(max(nf, hw)))
            if computed <= 0:
                # 沒有預測或歷史資料時，保留目前門檻（例如手動設定值），不要直接歸零。
                continue
            self.inventory_df.at[idx, "安全庫存"] = computed

        if save:
            self.save_all()

    def save_all(self):
        tmp_path = self.db_excel + ".tmp.xlsx"
        try:
            with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
                self.inventory_df.to_excel(writer, sheet_name="商品庫存", index=False)
                self.customers_df.to_excel(writer, sheet_name="客戶名單", index=False)
                self.shipments_df.to_excel(writer, sheet_name="出貨紀錄", index=False)
                self.restocks_df.to_excel(writer, sheet_name="進貨紀錄", index=False)
            # 先寫入暫存檔，成功後再原子替換，避免寫到一半損毀原始資料庫。
            os.replace(tmp_path, self.db_excel)
        finally:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    def get_item_list(self):
        return self.inventory_df["品項名稱"].tolist()

    def get_customer_list(self):
        return self.customers_df["客戶名稱"].tolist()

    def get_stock_info(self, item_name: str):
        row = self.inventory_df[self.inventory_df["品項名稱"] == item_name]
        return None if row.empty else row.iloc[0].to_dict()

    def get_last_price(self, mode: str, item_name: str):
        if mode == "restock":
            df, price_col, date_col = self.restocks_df, "進貨單價", "進貨日期"
        else:
            df, price_col, date_col = self.shipments_df, "出貨單價", "出貨日期"

        if df.empty or not item_name:
            return None
        sub = df[df["品項名稱"] == item_name].copy()
        sub[price_col] = pd.to_numeric(sub[price_col], errors="coerce")
        sub = sub.dropna(subset=[price_col])
        if sub.empty:
            return None
        sub = sub.sort_values([date_col, "紀錄編號"])
        return float(sub.iloc[-1][price_col])

    def get_item_price_series(self, item_name: str):
        def extract(df, date_col, price_col):
            if df.empty or not item_name:
                return pd.DataFrame(columns=["日期", "單價"])
            sub = df[df["品項名稱"] == item_name].copy()
            sub["日期_dt"] = pd.to_datetime(sub[date_col], errors="coerce")
            sub["單價"] = pd.to_numeric(sub[price_col], errors="coerce")
            sub = sub.dropna(subset=["日期_dt", "單價"]).sort_values(["日期_dt", "紀錄編號"])
            if sub.empty:
                return pd.DataFrame(columns=["日期", "單價"])
            daily = sub.groupby("日期_dt", as_index=False)["單價"].mean().sort_values("日期_dt")
            daily["日期"] = daily["日期_dt"].dt.strftime("%Y-%m-%d")
            return daily[["日期", "單價"]]

        return extract(self.shipments_df, "出貨日期", "出貨單價"), extract(self.restocks_df, "進貨日期", "進貨單價")

    def get_revenue_cost_summary(self, freq: str = "M"):
        def agg_one(df, date_col, prefix):
            if df.empty:
                return pd.DataFrame(columns=["期間", f"{prefix}筆數", f"{prefix}金額"])
            tmp = df.copy()
            tmp["dt"] = pd.to_datetime(tmp[date_col], errors="coerce")
            tmp["amt"] = pd.to_numeric(tmp["總金額"], errors="coerce").fillna(0.0)
            tmp = tmp.dropna(subset=["dt"])
            if tmp.empty:
                return pd.DataFrame(columns=["期間", f"{prefix}筆數", f"{prefix}金額"])

            if freq == "D":
                tmp["期間"] = tmp["dt"].dt.strftime("%Y-%m-%d")
            elif freq == "W":
                monday = tmp["dt"] - pd.to_timedelta(tmp["dt"].dt.weekday, unit="D")
                tmp["期間"] = monday.dt.strftime("%Y-%m-%d") + " 週"
            elif freq == "M":
                tmp["期間"] = tmp["dt"].dt.strftime("%Y-%m")
            elif freq == "Y":
                tmp["期間"] = tmp["dt"].dt.strftime("%Y")

            out = tmp.groupby("期間", as_index=False).agg(cnt=("amt", "count"), total=("amt", "sum"))
            out.columns = ["期間", f"{prefix}筆數", f"{prefix}金額"]
            return out

        rev = agg_one(self.shipments_df, "出貨日期", "營收")
        cost = agg_one(self.restocks_df, "進貨日期", "進貨")
        merged = pd.merge(rev, cost, on="期間", how="outer").fillna(0)
        if merged.empty:
            return pd.DataFrame(columns=["期間", "出貨筆數", "總營收", "進貨筆數", "總進貨成本", "收支淨額"])

        merged["出貨筆數"] = merged["營收筆數"].astype(int)
        merged["總營收"] = merged["營收金額"].astype(float)
        merged["進貨筆數"] = merged["進貨筆數"].astype(int)
        merged["總進貨成本"] = merged["進貨金額"].astype(float)
        merged["收支淨額"] = merged["總營收"] - merged["總進貨成本"]
        return merged[["期間", "出貨筆數", "總營收", "進貨筆數", "總進貨成本", "收支淨額"]].sort_values(
            "期間", ascending=False
        ).reset_index(drop=True)

    # ---------------- 封存舊資料至 Excel 並清除 ----------------
    def preview_archive_selection(
        self,
        mode: str = "date_range",
        start_date: str = None,
        end_date: str = None,
        include_shipments: bool = True,
        include_restocks: bool = True,
        selected_shipment_ids: list = None,
    ):
        arch_s = pd.DataFrame(columns=SHIPMENT_COLS)
        arch_r = pd.DataFrame(columns=RESTOCK_COLS)

        if mode == "selected_ids":
            ids = set(int(x) for x in (selected_shipment_ids or []))
            if ids and not self.shipments_df.empty:
                arch_s = self.shipments_df[self.shipments_df["紀錄編號"].isin(ids)].copy()
            return arch_s, arch_r

        try:
            start_dt = pd.Timestamp(datetime.strptime(start_date, "%Y-%m-%d").date())
            end_dt = pd.Timestamp(datetime.strptime(end_date, "%Y-%m-%d").date())
        except Exception:
            raise ValueError("日期格式錯誤，請使用 YYYY-MM-DD。")
        if start_dt > end_dt:
            raise ValueError("起始日期不可晚於結束日期。")

        if include_shipments and not self.shipments_df.empty:
            s_dt = pd.to_datetime(self.shipments_df["出貨日期"], errors="coerce")
            arch_s = self.shipments_df[(s_dt >= start_dt) & (s_dt <= end_dt)].copy()

        if include_restocks and not self.restocks_df.empty:
            r_dt = pd.to_datetime(self.restocks_df["進貨日期"], errors="coerce")
            arch_r = self.restocks_df[(r_dt >= start_dt) & (r_dt <= end_dt)].copy()

        return arch_s, arch_r

    def archive_and_clear_data(
        self,
        output_path: str,
        mode: str = "date_range",
        start_date: str = None,
        end_date: str = None,
        include_shipments: bool = True,
        include_restocks: bool = True,
        selected_shipment_ids: list = None,
    ):
        arch_s, arch_r = self.preview_archive_selection(
            mode=mode,
            start_date=start_date,
            end_date=end_date,
            include_shipments=include_shipments,
            include_restocks=include_restocks,
            selected_shipment_ids=selected_shipment_ids,
        )
        if arch_s.empty and arch_r.empty:
            raise ValueError("目前沒有符合條件的資料可封存！")

        protected_paths = {
            os.path.normcase(os.path.abspath(p))
            for p in (self.db_excel, self.db_backup_excel, self.source_excel)
        }
        if os.path.normcase(os.path.abspath(output_path)) in protected_paths:
            raise ValueError("封存檔不可覆蓋系統資料庫或來源名單，請另選檔名。")

        summary_df = pd.DataFrame(
            [
                {"項目": "封存時間", "內容": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
                {"項目": "封存模式", "內容": "依日期區間" if mode == "date_range" else "依手動選取明細"},
                {"項目": "日期區間", "內容": f"{start_date} ~ {end_date}" if mode == "date_range" else "（手動勾選）"},
                {"項目": "封存出貨筆數", "內容": len(arch_s)},
                {"項目": "封存出貨總營收", "內容": float(arch_s["總金額"].sum()) if not arch_s.empty else 0.0},
                {"項目": "封存進貨筆數", "內容": len(arch_r)},
                {"項目": "封存進貨總成本", "內容": float(arch_r["總金額"].sum()) if not arch_r.empty else 0.0},
            ]
        )

        # 第一步：先寫出封存 Excel 檔（先寫暫存檔，成功後才替換，避免中斷造成半個檔案）
        tmp_path = output_path + ".tmp.xlsx"
        try:
            with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
                summary_df.to_excel(writer, sheet_name="封存摘要", index=False)
                if not arch_s.empty:
                    arch_s.to_excel(writer, sheet_name="出貨紀錄封存", index=False)
                if not arch_r.empty:
                    arch_r.to_excel(writer, sheet_name="進貨紀錄封存", index=False)
            if not os.path.exists(tmp_path):
                raise IOError("封存檔寫入失敗，系統資料保持原狀未清除。")
            os.replace(tmp_path, output_path)
        finally:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

        # 第二步：確認檔案已寫出後，再從系統清除（不動現有庫存）
        if not arch_s.empty:
            s_ids = set(arch_s["紀錄編號"].tolist())
            self.shipments_df = self.shipments_df[~self.shipments_df["紀錄編號"].isin(s_ids)].reset_index(drop=True)
        if not arch_r.empty:
            r_ids = set(arch_r["紀錄編號"].tolist())
            self.restocks_df = self.restocks_df[~self.restocks_df["紀錄編號"].isin(r_ids)].reset_index(drop=True)

        self.recalculate_auto_safe_stock(save=True)
        return {"shipments_count": len(arch_s), "restocks_count": len(arch_r), "output_path": output_path}

    @staticmethod
    def evaluate_price_change(new_price: float, last_price):
        if last_price is None:
            return np.nan, 0.0, "🆕 首次紀錄"
        diff = round(new_price - last_price, 2)
        if diff > 0:
            pct = (diff / last_price * 100) if last_price > 0 else 0.0
            return last_price, diff, f"📈 漲價 (+{diff:g}, +{pct:.1f}%)"
        elif diff < 0:
            pct = (abs(diff) / last_price * 100) if last_price > 0 else 0.0
            return last_price, diff, f"📉 降價 ({diff:g}, -{pct:.1f}%)"
        return last_price, 0.0, "➖ 持平"

    def update_inventory_item(self, item_name: str, new_stock: float, new_safety: float, manual_safety: bool = True):
        if new_stock < 0 or new_safety < 0:
            raise ValueError("庫存與安全庫存不可為負數。")
        mask = self.inventory_df["品項名稱"] == item_name
        if not mask.any():
            raise ValueError(f"找不到品項：{item_name}")
        self.inventory_df.loc[mask, "目前庫存"] = float(new_stock)
        if manual_safety:
            self.inventory_df.loc[mask, "安全庫存"] = float(new_safety)
            self.inventory_df.loc[mask, "安全庫存模式"] = "手動固定"
        self.save_all()

    def reset_item_safety_to_auto(self, item_name: str):
        mask = self.inventory_df["品項名稱"] == item_name
        if not mask.any():
            raise ValueError(f"找不到品項：{item_name}")
        self.inventory_df.loc[mask, "安全庫存模式"] = "自動計算"
        self.recalculate_auto_safe_stock(save=True)

    def add_new_item(self, item_name: str, spec: str, stock: float, safety_str: str, unit: str = "包"):
        item_name = item_name.strip()
        if not item_name:
            raise ValueError("品項名稱不可為空。")
        if item_name in self.inventory_df["品項名稱"].values:
            raise ValueError("該品項已存在！")
        if stock < 0:
            raise ValueError("庫存不可為負數。")

        safety_str = str(safety_str).strip()
        if safety_str == "":
            safety_val, mode = 0.0, "自動計算"
        else:
            safety_val = float(safety_str)
            if safety_val < 0:
                raise ValueError("安全庫存不可為負數。")
            mode = "手動固定"

        new_row = pd.DataFrame(
            [{
                "品項名稱": item_name,
                "規格": spec.strip() or "標準包裝",
                "目前庫存": float(stock),
                "安全庫存": safety_val,
                "安全庫存模式": mode,
                "單位": unit.strip() or "包",
            }]
        )
        self.inventory_df = pd.concat([self.inventory_df, new_row], ignore_index=True)
        self.recalculate_auto_safe_stock(save=True)

    def _next_order_id(self, date_str: str):
        prefix = f"ORD-{date_str.replace('-', '')}-"
        if self.shipments_df.empty:
            return f"{prefix}001"
        existing = self.shipments_df["訂單編號"].astype(str)
        same_day = existing[existing.str.startswith(prefix)]
        if same_day.empty:
            return f"{prefix}001"
        nums = []
        for s in same_day:
            try:
                nums.append(int(s.split("-")[-1]))
            except ValueError:
                pass
        return f"{prefix}{(max(nums) + 1) if nums else 1:03d}"

    def generate_delivery_receipt(self, order_id: str, date_str: str, customer: str, records: list, note: str = ""):
        os.makedirs(self.receipt_dir, exist_ok=True)
        created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        rows_html = []
        grand_total = 0.0
        for idx, rec in enumerate(records, start=1):
            item_name = str(rec["品項名稱"])
            qty = float(rec["數量"])
            unit_price = float(rec["出貨單價"]) if pd.notna(rec["出貨單價"]) else 0.0
            subtotal = float(rec["總金額"]) if pd.notna(rec["總金額"]) else round(qty * unit_price, 2)
            grand_total += subtotal

            info = self.get_stock_info(item_name)
            spec = info["規格"] if info else self._parse_item_spec(item_name)[1]
            unit = info["單位"] if info else "包"

            rows_html.append(
                f"""<tr>
                  <td>{idx}</td>
                  <td class="left">{html.escape(item_name)}</td>
                  <td>{html.escape(spec)}</td>
                  <td>{qty:g}</td>
                  <td>{html.escape(unit)}</td>
                  <td class="right">{unit_price:,.0f}</td>
                  <td class="right">{subtotal:,.0f}</td>
                </tr>"""
            )

        filename = f"送貨單_{self._safe_filename(order_id)}_{self._safe_filename(customer)}.html"
        filepath = os.path.join(self.receipt_dir, filename)

        html_content = f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<title>米店送貨單 {html.escape(order_id)}</title>
<style>
  @page {{ size: A4 portrait; margin: 10mm; }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "Microsoft JhengHei", "PingFang TC", "Noto Sans TC", sans-serif;
    background: #f4f6f8; margin: 0; padding: 24px; color: #222;
  }}
  .sheet {{
    max-width: 780px; margin: 0 auto; background: #fff;
    border: 2px solid #222; border-radius: 6px; padding: 32px 36px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
  }}
  .title {{ text-align: center; font-size: 30px; font-weight: bold; letter-spacing: 8px; text-indent: 8px; margin-bottom: 4px; }}
  .subtitle {{ text-align: center; font-size: 14px; color: #666; margin-bottom: 22px; }}
  .meta {{ display: flex; justify-content: space-between; gap: 16px; font-size: 18px; margin-bottom: 16px; line-height: 1.9; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 17px; }}
  th, td {{ border: 1.2px solid #444; padding: 12px 10px; text-align: center; }}
  th {{ background: #eef2f6; }}
  td.left {{ text-align: left; overflow-wrap: anywhere; }}
  td.right {{ text-align: right; }}
  .total-row {{ font-weight: bold; font-size: 19px; background: #fafafa; }}
  .note-box {{ margin-top: 16px; padding: 12px 14px; border: 1.2px dashed #777; font-size: 16px; overflow-wrap: anywhere; }}
  .signs {{ display: flex; justify-content: space-between; margin-top: 48px; font-size: 17px; }}
  .sign-col {{ width: 44%; border-top: 1.5px solid #333; padding-top: 10px; text-align: center; }}
  .actions {{ text-align: center; margin-top: 24px; }}
  .btn {{ background: #2c3e50; color: #fff; border: none; padding: 12px 28px; font-size: 18px; border-radius: 6px; cursor: pointer; }}
  @media print {{
    html, body {{ background: #fff; }}
    body {{ padding: 0; }}
    .sheet {{
      max-width: none; margin: 0; padding: 8mm 7mm;
      border: 1.5px solid #000; border-radius: 0; box-shadow: none;
    }}
    thead {{ display: table-header-group; }}
    tr, .total-row, .note-box, .signs {{ page-break-inside: avoid; break-inside: avoid; }}
    th {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
    table {{ font-size: 14px; }}
    th, td {{ padding: 8px 7px; }}
    .title {{ font-size: 24px; letter-spacing: 6px; text-indent: 6px; }}
    .subtitle {{ margin-bottom: 12px; }}
    .meta {{ font-size: 14px; line-height: 1.7; margin-bottom: 10px; }}
    .note-box {{ font-size: 14px; margin-top: 10px; padding: 8px 10px; }}
    .signs {{ margin-top: 28px; font-size: 14px; }}
    .actions {{ display: none; }}
  }}
</style>
</head>
<body>
  <div class="sheet">
    <div class="title">米 店 送 貨 單</div>
    <div class="subtitle">ITEM SEND-OUT RECEIPT</div>
    <div class="meta">
      <div><strong>客戶名稱：</strong>{html.escape(customer)}<br><strong>出貨日期：</strong>{html.escape(date_str)}</div>
      <div style="text-align: right;"><strong>訂單編號：</strong>{html.escape(order_id)}<br><strong>開立時間：</strong>{created_at}</div>
    </div>
    <table>
      <thead>
        <tr>
          <th style="width: 8%;">項次</th><th style="width: 32%;">品項名稱</th><th style="width: 15%;">規格</th>
          <th style="width: 10%;">數量</th><th style="width: 9%;">單位</th><th style="width: 13%;">單價 (NT$)</th><th style="width: 13%;">小計 (NT$)</th>
        </tr>
      </thead>
      <tbody>
        {"".join(rows_html)}
        <tr class="total-row"><td colspan="6" class="right">總計金額 (NT$)</td><td class="right">${grand_total:,.0f}</td></tr>
      </tbody>
    </table>
    <div class="note-box"><strong>備註：</strong>{html.escape(note or "無")}</div>
    <div class="signs">
      <div class="sign-col">出貨經手人簽章</div>
      <div class="sign-col">客戶簽收確認（請點收無誤後簽名）</div>
    </div>
  </div>
  <div class="actions"><button class="btn" onclick="window.print()">🖨️ 列印送貨單 / 另存 PDF</button></div>
</body>
</html>
"""
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(html_content)
        return filepath

    def generate_receipt_by_order_id(self, order_id: str):
        mask = self.shipments_df["訂單編號"].astype(str) == str(order_id)
        if not mask.any():
            raise ValueError(f"找不到訂單編號 {order_id} 的出貨紀錄。")
        sub = self.shipments_df.loc[mask]
        first = sub.iloc[0]
        return self.generate_delivery_receipt(
            order_id=str(order_id),
            date_str=str(first["出貨日期"]),
            customer=str(first["客戶名稱"]),
            records=sub.to_dict(orient="records"),
            note=str(first["備註"]),
        )

    def add_multi_item_shipment(self, date_str: str, customer: str, cart_items: list, note: str = ""):
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
        except ValueError:
            raise ValueError("日期格式錯誤，請使用 YYYY-MM-DD。")
        if not customer:
            raise ValueError("請選擇客戶名稱。")
        if not cart_items:
            raise ValueError("出貨清單是空的，請先加入至少一項商品！")

        needed_by_item = {}
        for entry in cart_items:
            it = entry["item"]
            qty = float(entry["qty"])
            price = float(entry["price"])
            if qty <= 0 or price <= 0:
                raise ValueError(f"【{it}】的數量與單價必須大於 0。")
            needed_by_item[it] = needed_by_item.get(it, 0.0) + qty

        for it, total_qty in needed_by_item.items():
            mask = self.inventory_df["品項名稱"] == it
            if not mask.any():
                raise ValueError(f"找不到商品品項：{it}")
            cur_stock = float(self.inventory_df.loc[mask, "目前庫存"].iloc[0])
            if total_qty > cur_stock:
                raise ValueError(f"【{it}】庫存不足！目前剩餘 {cur_stock:g}，本次合計需出貨 {total_qty:g}。")

        order_id = self._next_order_id(date_str)
        next_id = int(self.shipments_df["紀錄編號"].max()) + 1 if not self.shipments_df.empty else 1

        new_records = []
        price_alerts = []
        grand_total = 0.0

        for entry in cart_items:
            it = entry["item"]
            qty = float(entry["qty"])
            price = float(entry["price"])
            last_p = self.get_last_price("shipment", it)
            prev_p, diff, status = self.evaluate_price_change(price, last_p)
            subtotal = round(qty * price, 2)
            grand_total += subtotal

            mask = self.inventory_df["品項名稱"] == it
            self.inventory_df.loc[mask, "目前庫存"] -= qty

            rec = {
                "紀錄編號": next_id,
                "訂單編號": order_id,
                "出貨日期": date_str,
                "客戶名稱": customer,
                "品項名稱": it,
                "數量": qty,
                "出貨單價": price,
                "上次單價": prev_p,
                "價差": diff,
                "異動狀態": status,
                "總金額": subtotal,
                "備註": note.strip(),
            }
            new_records.append(rec)
            self.shipments_df = pd.concat([self.shipments_df, pd.DataFrame([rec])], ignore_index=True)
            next_id += 1

            if diff > 0:
                price_alerts.append(f"💰 【{it}】出貨價上漲：${last_p:g} → ${price:g} ({status})")
            elif diff < 0:
                price_alerts.append(f"⚠️ 【{it}】出貨價下降：${last_p:g} → ${price:g} ({status})")

        self.recalculate_auto_safe_stock(save=True)

        low_alerts = []
        for it in needed_by_item.keys():
            info = self.get_stock_info(it)
            if info and info["目前庫存"] < info["安全庫存"]:
                low_alerts.append(
                    f"🚨 【{it}】目前庫存 {info['目前庫存']:g} {info['單位']}，已低於安全庫存 {info['安全庫存']:g}！"
                )

        receipt_path = self.generate_delivery_receipt(order_id, date_str, customer, new_records, note.strip())

        notify_results = []
        if low_alerts and self.notifier.config.get("auto_send_on_low_stock"):
            subject, body = self.build_reminder_message()
            notify_results = self.notifier.send_all_enabled(subject, body)

        return {
            "order_id": order_id,
            "grand_total": grand_total,
            "price_alerts": price_alerts,
            "low_alerts": low_alerts,
            "receipt_path": receipt_path,
            "notify_results": notify_results,
        }

    def delete_shipment(self, record_id: int):
        mask = self.shipments_df["紀錄編號"] == record_id
        if not mask.any():
            raise ValueError("找不到該筆出貨紀錄。")
        rec = self.shipments_df.loc[mask].iloc[0]
        inv_mask = self.inventory_df["品項名稱"] == rec["品項名稱"]
        if inv_mask.any():
            self.inventory_df.loc[inv_mask, "目前庫存"] += float(rec["數量"])
        self.shipments_df = self.shipments_df[~mask].reset_index(drop=True)
        self.recalculate_auto_safe_stock(save=True)

    def restock_item(
        self, item_name: str, qty: float, unit_price: float, date_str: str = None, note: str = "補貨入庫"
    ):
        date_str = date_str or datetime.today().strftime("%Y-%m-%d")
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
        except ValueError:
            raise ValueError("日期格式錯誤，請使用 YYYY-MM-DD。")
        if qty <= 0 or unit_price <= 0:
            raise ValueError("進貨數量與單價必須大於 0。")
        mask = self.inventory_df["品項名稱"] == item_name
        if not mask.any():
            raise ValueError("找不到指定品項。")

        last_price = self.get_last_price("restock", item_name)
        prev_p, diff, status = self.evaluate_price_change(unit_price, last_price)
        total = round(qty * unit_price, 2)

        self.inventory_df.loc[mask, "目前庫存"] += float(qty)
        new_stock = float(self.inventory_df.loc[mask, "目前庫存"].iloc[0])

        next_id = int(self.restocks_df["紀錄編號"].max()) + 1 if not self.restocks_df.empty else 1
        new_rec = pd.DataFrame(
            [{
                "紀錄編號": next_id,
                "進貨日期": date_str,
                "品項名稱": item_name,
                "數量": float(qty),
                "進貨單價": float(unit_price),
                "上次單價": prev_p,
                "價差": diff,
                "異動狀態": status,
                "總金額": total,
                "備註": note.strip(),
            }]
        )
        self.restocks_df = pd.concat([self.restocks_df, new_rec], ignore_index=True)
        self.save_all()

        return {
            "new_stock": new_stock,
            "last_price": last_price,
            "diff": diff,
            "status": status,
            "total": total,
        }

    def get_low_stock_df(self):
        df = self.inventory_df[self.inventory_df["目前庫存"] < self.inventory_df["安全庫存"]].copy()
        if df.empty:
            return df
        df["短缺數量"] = df["安全庫存"] - df["目前庫存"]
        df["建議進貨量"] = np.maximum(df["短缺數量"], df["安全庫存"] * 2 - df["目前庫存"])
        return df

    def predict_next_week_orders(self, horizon_days: int = 7):
        if self.shipments_df.empty:
            return pd.DataFrame()

        df = self.shipments_df.copy()
        df["出貨日期_dt"] = pd.to_datetime(df["出貨日期"], errors="coerce")
        df = df.dropna(subset=["出貨日期_dt"])
        if df.empty:
            return pd.DataFrame()

        today = pd.Timestamp(datetime.today().date())
        stock_map = dict(zip(self.inventory_df["品項名稱"], self.inventory_df["目前庫存"]))

        predictions = []
        for (cust, item), grp in df.groupby(["客戶名稱", "品項名稱"]):
            daily = grp.groupby("出貨日期_dt")["數量"].sum().sort_index()
            if len(daily) < 2:
                continue
            intervals = np.diff(daily.index.to_numpy()).astype("timedelta64[D]").astype(int)
            intervals = intervals[intervals > 0]
            if len(intervals) == 0:
                continue

            avg_cycle = float(np.mean(intervals))
            avg_qty = float(np.round(np.mean(daily.values), 1))
            last_date = daily.index[-1]
            pred_date = last_date + pd.Timedelta(days=int(round(avg_cycle)))
            days_until = (pred_date - today).days

            if -3 <= days_until <= horizon_days:
                cur_stock = float(stock_map.get(item, 0.0))
                status = "庫存足夠" if cur_stock >= avg_qty else "⚠️ 需提前備貨"
                predictions.append(
                    {
                        "客戶名稱": cust,
                        "常訂品項": item,
                        "歷史次數": len(daily),
                        "平均週期(天)": round(avg_cycle, 1),
                        "上次出貨日": last_date.strftime("%Y-%m-%d"),
                        "預測下次叫貨日": pred_date.strftime("%Y-%m-%d"),
                        "預估數量": avg_qty,
                        "目前庫存": cur_stock,
                        "備貨建議": status,
                    }
                )

        if not predictions:
            return pd.DataFrame()
        return pd.DataFrame(predictions).sort_values("預測下次叫貨日").reset_index(drop=True)

    def build_reminder_message(self):
        today_str = datetime.today().strftime("%Y-%m-%d")
        low_df = self.get_low_stock_df()
        pred_df = self.predict_next_week_orders(horizon_days=7)

        subject = f"【米店補貨提醒】{today_str} 共 {len(low_df)} 項低庫存警示"
        lines = [f"米店智慧庫存系統提醒（{today_str}）：\n"]

        if not low_df.empty:
            lines.append("【一、低於安全庫存（請盡快補貨）】")
            for _, r in low_df.iterrows():
                lines.append(
                    f"- {r['品項名稱']}：現有 {r['目前庫存']:g} / 安全 {r['安全庫存']:g} {r['單位']}（建議進貨 {r['建議進貨量']:g} {r['單位']}）"
                )
        else:
            lines.append("【一、目前所有商品皆高於安全庫存】")

        if not pred_df.empty:
            lines.append("\n【二、未來 7 天預計叫貨客戶】")
            for _, r in pred_df.iterrows():
                lines.append(
                    f"- {r['預測下次叫貨日']}｜{r['客戶名稱']}：{r['常訂品項']} 約 {r['預估數量']:g}（{r['備貨建議']}）"
                )

        return subject, "\n".join(lines)


class RiceShopUI(tk.Tk):
    """米店智慧庫存與進貨管理系統 - 大字體 Tkinter 圖形介面"""

    SORT_OPTIONS = [
        "紀錄編號 (新 → 舊)",
        "紀錄編號 (舊 → 新)",
        "出貨日期 (新 → 舊)",
        "出貨日期 (舊 → 新)",
    ]

    def __init__(self, backend: RiceShopBackend):
        super().__init__()
        _select_installed_ui_font(self)
        self.backend = backend
        self.cart_items = []

        self.title("🌾 米店智慧庫存與進貨管理系統")
        self.geometry("1400x860")
        self.minsize(1220, 750)

        self._setup_style()
        self._build_header()

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))

        self.tab_inventory = ttk.Frame(self.notebook, padding=10)
        self.tab_shipment = ttk.Frame(self.notebook, padding=10)
        self.tab_restock = ttk.Frame(self.notebook, padding=10)
        self.tab_price = ttk.Frame(self.notebook, padding=10)
        self.tab_trend = ttk.Frame(self.notebook, padding=10)
        self.tab_finance = ttk.Frame(self.notebook, padding=10)
        self.tab_forecast = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_inventory, text=" 📦 庫存總覽 ")
        self.notebook.add(self.tab_shipment, text=" 🚚 出貨與送貨單 ")
        self.notebook.add(self.tab_restock, text=" 🚨 低庫存待補 ")
        self.notebook.add(self.tab_price, text=" 💰 進貨與價差 ")
        self.notebook.add(self.tab_trend, text=" 📈 價格走勢圖 ")
        self.notebook.add(self.tab_finance, text=" 📊 營收與成本 ")
        self.notebook.add(self.tab_forecast, text=" 🔮 客戶週期 ")

        self._build_inventory_tab()
        self._build_shipment_tab()
        self._build_restock_tab()
        self._build_price_tab()
        self._build_trend_tab()
        self._build_finance_tab()
        self._build_forecast_tab()

        self.refresh_all()

    def _setup_style(self):
        self.option_add("*TCombobox*Listbox.font", FONT_NORMAL)
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Treeview", rowheight=36, font=FONT_NORMAL)
        style.configure("Treeview.Heading", font=FONT_BOLD)
        style.configure("TLabel", font=FONT_NORMAL)
        style.configure("TButton", font=FONT_NORMAL, padding=(8, 4))
        style.configure("TEntry", font=FONT_NORMAL)
        style.configure("TCombobox", font=FONT_NORMAL)
        style.configure("TRadiobutton", font=FONT_NORMAL)
        style.configure("TLabelframe.Label", font=FONT_BOLD)
        style.configure("TNotebook.Tab", font=FONT_BOLD, padding=(10, 8))
        style.configure("Header.TLabel", font=FONT_HEADER)
        style.configure("Alert.TLabel", font=FONT_LARGE, foreground="#C0392B")
        style.configure("Ok.TLabel", font=FONT_LARGE, foreground="#1E8449")

    def _build_header(self):
        top = ttk.Frame(self, padding=(14, 10))
        top.pack(fill=tk.X)
        ttk.Label(top, text="🌾 米店智慧庫存與進貨管理系統", style="Header.TLabel").pack(side=tk.LEFT)
        ttk.Button(top, text="🔔 通知設定", command=self.open_notify_settings).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(top, text="📦 封存舊資料至 Excel", command=self.open_archive_dialog).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(top, text="🔄 同步 Excel 名單", command=self.sync_excel_now).pack(side=tk.RIGHT, padx=(6, 0))
        self.lbl_summary = ttk.Label(top, text="")
        self.lbl_summary.pack(side=tk.RIGHT, padx=(0, 10))

    def sync_excel_now(self):
        try:
            res = self.backend.sync_from_source_excel()
            self.refresh_all()
            lines = ["✅ 已完成與 Excel 名單同步！"]
            if res["added_items"]:
                lines.append(f"➕ 新增品項：{', '.join(res['added_items'])}")
            if res["removed_items"]:
                lines.append(f"➖ 移除品項：{', '.join(res['removed_items'])}")
            if res["added_customers"]:
                lines.append(f"➕ 新增客戶：{', '.join(res['added_customers'])}")
            if res["removed_customers"]:
                lines.append(f"➖ 移除客戶：{', '.join(res['removed_customers'])}")
            if len(lines) == 1:
                lines.append("（目前品項與客戶名單皆已是最新狀態）")
            messagebox.showinfo("Excel 同步結果", "\n".join(lines))
        except Exception as e:
            messagebox.showerror("同步失敗", str(e))

    def open_archive_dialog(self):
        """將使用者選取之歷史資料搬移至 Excel 封存並從系統清除"""
        selected_ship_ids = []
        for iid in self.ship_tree.selection():
            try:
                selected_ship_ids.append(int(self.ship_tree.item(iid, "values")[0]))
            except Exception:
                pass

        win = tk.Toplevel(self)
        win.title("📦 封存舊資料至 Excel（並從目前系統清除）")
        win.geometry("680x510")
        win.transient(self)
        win.grab_set()

        frm = ttk.Frame(win, padding=16)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frm,
            text="選擇要移出並封存的歷史資料（會先完整匯出至 Excel，再從系統清空）：",
            font=FONT_BOLD,
        ).pack(anchor=tk.W, pady=(0, 10))

        mode_var = tk.StringVar(value="selected_ids" if selected_ship_ids else "date_range")
        inc_ship_var = tk.BooleanVar(value=True)
        inc_restock_var = tk.BooleanVar(value=True)
        lbl_preview = ttk.Label(frm, text="", font=FONT_LARGE, foreground="#1F618D")

        today_d = date.today()
        default_start = (today_d - timedelta(days=30)).strftime("%Y-%m-%d")
        all_dates = []
        if not self.backend.shipments_df.empty:
            all_dates.extend(pd.to_datetime(self.backend.shipments_df["出貨日期"], errors="coerce").dropna().tolist())
        if not self.backend.restocks_df.empty:
            all_dates.extend(pd.to_datetime(self.backend.restocks_df["進貨日期"], errors="coerce").dropna().tolist())
        if all_dates:
            default_start = min(all_dates).strftime("%Y-%m-%d")

        def update_preview(*_):
            m = mode_var.get()
            try:
                arch_s, arch_r = self.backend.preview_archive_selection(
                    mode=m,
                    start_date=dp_start.get(),
                    end_date=dp_end.get(),
                    include_shipments=inc_ship_var.get(),
                    include_restocks=inc_restock_var.get(),
                    selected_shipment_ids=selected_ship_ids,
                )
                lbl_preview.config(
                    text=f"📋 預覽符合條件：出貨紀錄 {len(arch_s)} 筆 ｜ 進貨紀錄 {len(arch_r)} 筆",
                    foreground="#1F618D" if (len(arch_s) + len(arch_r)) > 0 else "#7F8C8D",
                )
            except ValueError as e:
                lbl_preview.config(text=f"⚠️ {e}", foreground="#C0392B")

        box1 = ttk.LabelFrame(frm, text="方式一：依日期區間封存", padding=10)
        box1.pack(fill=tk.X, pady=(0, 10))
        ttk.Radiobutton(
            box1, text="依下方日期區間搬移資料", variable=mode_var, value="date_range", command=update_preview
        ).grid(row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 8))

        ttk.Label(box1, text="起始日期：").grid(row=1, column=0, sticky=tk.E, padx=4, pady=4)
        dp_start = DatePickerEntry(box1, width=11, initial_date=default_start, on_change=update_preview)
        dp_start.grid(row=1, column=1, sticky=tk.W, padx=4, pady=4)

        ttk.Label(box1, text="結束日期：").grid(row=1, column=2, sticky=tk.E, padx=(14, 4), pady=4)
        dp_end = DatePickerEntry(box1, width=11, initial_date=today_d.strftime("%Y-%m-%d"), on_change=update_preview)
        dp_end.grid(row=1, column=3, sticky=tk.W, padx=4, pady=4)

        tk.Checkbutton(
            box1, text="包含出貨紀錄", variable=inc_ship_var, font=FONT_NORMAL, command=update_preview
        ).grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(6, 0))
        tk.Checkbutton(
            box1, text="包含進貨紀錄", variable=inc_restock_var, font=FONT_NORMAL, command=update_preview
        ).grid(row=2, column=2, columnspan=2, sticky=tk.W, pady=(6, 0))

        box2 = ttk.LabelFrame(frm, text="方式二：僅封存「出貨與送貨單」中目前選取的資料列", padding=10)
        box2.pack(fill=tk.X, pady=(0, 12))
        ttk.Radiobutton(
            box2,
            text=f"搬移目前已選取的出貨紀錄（共 {len(selected_ship_ids)} 筆；可按 Ctrl/Cmd 或 Shift 多選）",
            variable=mode_var,
            value="selected_ids",
            command=update_preview,
        ).pack(anchor=tk.W)

        lbl_preview.pack(anchor=tk.W, pady=(0, 8))
        ttk.Label(
            frm,
            text="⚠️ 注意：此操作會將封存資料自目前系統清空，但【不會回補】商品庫存數量。",
            foreground="#C0392B",
        ).pack(anchor=tk.W, pady=(0, 14))

        def execute_archive():
            m = mode_var.get()
            try:
                arch_s, arch_r = self.backend.preview_archive_selection(
                    mode=m,
                    start_date=dp_start.get(),
                    end_date=dp_end.get(),
                    include_shipments=inc_ship_var.get(),
                    include_restocks=inc_restock_var.get(),
                    selected_shipment_ids=selected_ship_ids,
                )
            except ValueError as e:
                messagebox.showerror("條件錯誤", str(e), parent=win)
                return

            if arch_s.empty and arch_r.empty:
                messagebox.showwarning("無符合資料", "目前沒有符合條件的資料可封存！", parent=win)
                return

            path = filedialog.asksaveasfilename(
                parent=win,
                title="選擇封存 Excel 儲存位置",
                defaultextension=".xlsx",
                initialfile=f"米店歷史封存資料_{datetime.today().strftime('%Y%m%d')}.xlsx",
                filetypes=[("Excel 檔案", "*.xlsx")],
            )
            if not path:
                return

            confirm_msg = (
                f"即將封存以下資料至 Excel，並從目前系統移除：\n\n"
                f"• 出貨紀錄：{len(arch_s)} 筆\n"
                f"• 進貨紀錄：{len(arch_r)} 筆\n"
                f"• 儲存路徑：{path}\n\n"
                f"確定要執行封存與清除嗎？"
            )
            if not messagebox.askyesno("最後確認", confirm_msg, parent=win):
                return

            try:
                res = self.backend.archive_and_clear_data(
                    output_path=path,
                    mode=m,
                    start_date=dp_start.get(),
                    end_date=dp_end.get(),
                    include_shipments=inc_ship_var.get(),
                    include_restocks=inc_restock_var.get(),
                    selected_shipment_ids=selected_ship_ids,
                )
                self.refresh_all()
                win.destroy()
                messagebox.showinfo(
                    "封存完成",
                    f"✅ 已成功封存並清除舊資料！\n\n"
                    f"• 移出出貨紀錄：{res['shipments_count']} 筆\n"
                    f"• 移出進貨紀錄：{res['restocks_count']} 筆\n"
                    f"• 封存檔位置：\n{res['output_path']}",
                )
            except Exception as e:
                messagebox.showerror("封存失敗", str(e), parent=win)

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="取消", command=win.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="📤 選擇位置並封存清除", command=execute_archive).pack(side=tk.RIGHT)

        update_preview()

    def open_notify_settings(self):
        win = tk.Toplevel(self)
        win.title("🔔 Gmail 與手機簡訊提醒設定")
        win.geometry("620x570")
        win.transient(self)
        win.grab_set()

        cfg = self.backend.notifier.config
        vars_map = {
            "auto_send_on_low_stock": tk.BooleanVar(value=bool(cfg.get("auto_send_on_low_stock"))),
            "gmail_enabled": tk.BooleanVar(value=bool(cfg.get("gmail_enabled"))),
            "gmail_sender": tk.StringVar(value=cfg.get("gmail_sender", "")),
            "gmail_app_password": tk.StringVar(value=cfg.get("gmail_app_password", "")),
            "gmail_receiver": tk.StringVar(value=cfg.get("gmail_receiver", "")),
            "sms_enabled": tk.BooleanVar(value=bool(cfg.get("sms_enabled"))),
            "twilio_sid": tk.StringVar(value=cfg.get("twilio_sid", "")),
            "twilio_token": tk.StringVar(value=cfg.get("twilio_token", "")),
            "twilio_from": tk.StringVar(value=cfg.get("twilio_from", "")),
            "sms_to": tk.StringVar(value=cfg.get("sms_to", "")),
        }

        frm = ttk.Frame(win, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        tk.Checkbutton(
            frm, text="出貨後若觸發低庫存，自動發送通知", variable=vars_map["auto_send_on_low_stock"], font=FONT_NORMAL
        ).pack(anchor=tk.W, pady=(0, 10))

        gbox = ttk.LabelFrame(frm, text="📧 Gmail 通知設定（需至 Google 帳戶申請 16 碼應用程式密碼）", padding=10)
        gbox.pack(fill=tk.X, pady=(0, 10))
        tk.Checkbutton(gbox, text="啟用 Gmail 提醒", variable=vars_map["gmail_enabled"], font=FONT_NORMAL).grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=4
        )
        for i, (label, key, show) in enumerate([
            ("寄件 Gmail：", "gmail_sender", ""),
            ("應用程式密碼：", "gmail_app_password", "*"),
            ("收件信箱：", "gmail_receiver", ""),
        ], start=1):
            ttk.Label(gbox, text=label).grid(row=i, column=0, sticky=tk.E, padx=6, pady=4)
            ttk.Entry(gbox, textvariable=vars_map[key], width=34, show=show, font=FONT_NORMAL).grid(row=i, column=1, sticky=tk.W, pady=4)

        sbox = ttk.LabelFrame(frm, text="📱 手機簡訊設定（Twilio SMS API，格式含國碼如 +886912345678）", padding=10)
        sbox.pack(fill=tk.X, pady=(0, 12))
        tk.Checkbutton(sbox, text="啟用手機簡訊提醒", variable=vars_map["sms_enabled"], font=FONT_NORMAL).grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=4
        )
        for i, (label, key, show) in enumerate([
            ("Twilio SID：", "twilio_sid", ""),
            ("Auth Token：", "twilio_token", "*"),
            ("發送門號：", "twilio_from", ""),
            ("接收手機號：", "sms_to", ""),
        ], start=1):
            ttk.Label(sbox, text=label).grid(row=i, column=0, sticky=tk.E, padx=6, pady=4)
            ttk.Entry(sbox, textvariable=vars_map[key], width=34, show=show, font=FONT_NORMAL).grid(row=i, column=1, sticky=tk.W, pady=4)

        def save_cfg():
            cfg = {k: v.get() for k, v in vars_map.items()}
            missing = []
            if cfg["gmail_enabled"] and not all(
                str(cfg[key]).strip() for key in ("gmail_sender", "gmail_app_password", "gmail_receiver")
            ):
                missing.append("Gmail")
            if cfg["sms_enabled"] and not all(
                str(cfg[key]).strip() for key in ("twilio_sid", "twilio_token", "twilio_from", "sms_to")
            ):
                missing.append("手機簡訊")
            if missing and not messagebox.askyesno(
                "設定不完整",
                f"{'、'.join(missing)} 已啟用但欄位尚未填完整，仍要儲存嗎？\n"
                "（未填完整的通道發送時會自動略過）",
                parent=win,
            ):
                return
            self.backend.notifier.save_config(cfg)
            messagebox.showinfo("已儲存", "通知設定已儲存至 notify_config.json！", parent=win)

        def test_send():
            self.backend.notifier.save_config({k: v.get() for k, v in vars_map.items()})
            subject, body = self.backend.build_reminder_message()
            res = self.backend.notifier.send_all_enabled(f"[測試] {subject}", body)
            messagebox.showinfo("測試結果", "\n".join(res), parent=win)

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="💾 儲存設定", command=save_cfg).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="🧪 儲存並發送測試訊息", command=test_send).pack(side=tk.RIGHT, padx=4)

    @staticmethod
    def _format_price_alert(kind_label: str, item_name: str, unit_price: float, res: dict):
        last_p = res["last_price"]
        diff = res["diff"]
        status = res["status"]
        if last_p is None:
            return f"（{kind_label}單價：${unit_price:g}｜首次紀錄）"
        if kind_label == "出貨":
            if diff > 0:
                return f"💰 出貨價上漲通知！【{item_name}】本次出貨單價 ${unit_price:g}，比上次 (${last_p:g}) {status}"
            if diff < 0:
                return f"⚠️ 出貨價下降提醒！【{item_name}】本次出貨單價 ${unit_price:g}，比上次 (${last_p:g}) {status}"
        else:
            if diff > 0:
                return f"⚠️ 進貨成本上漲提醒！【{item_name}】本次進貨單價 ${unit_price:g}，比上次 (${last_p:g}) {status}"
            if diff < 0:
                return f"📉 進貨成本下降通知！【{item_name}】本次進貨單價 ${unit_price:g}，比上次 (${last_p:g}) {status}"
        return f"（{kind_label}單價：${unit_price:g}｜與上次持平）"

    @staticmethod
    def _tag_from_diff(diff_val):
        if pd.isna(diff_val):
            return ""
        if float(diff_val) > 0:
            return "up"
        if float(diff_val) < 0:
            return "down"
        return ""

    # ---------------- 分頁一：庫存總覽與盤點 ----------------
    def _build_inventory_tab(self):
        bar = ttk.Frame(self.tab_inventory)
        bar.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(bar, text="🔍 搜尋品項：").pack(side=tk.LEFT)
        self.inv_search_var = tk.StringVar()
        self.inv_search_var.trace_add("write", lambda *_: self.refresh_inventory_table())
        ttk.Entry(bar, textvariable=self.inv_search_var, width=20, font=FONT_NORMAL).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Button(bar, text="➕ 新增品項", command=self.open_add_item_dialog).pack(side=tk.RIGHT)

        cols = ("品項名稱", "規格", "目前庫存", "安全庫存", "安全庫存模式", "單位", "最近進貨價", "狀態")
        self.inv_tree = ttk.Treeview(self.tab_inventory, columns=cols, show="headings", height=13)
        for col, w in zip(cols, [210, 120, 105, 105, 125, 70, 120, 165]):
            self.inv_tree.heading(col, text=col)
            self.inv_tree.column(col, width=w, anchor=tk.CENTER if col != "品項名稱" else tk.W)
        self.inv_tree.tag_configure("low", background="#FFE4E1", foreground="#A93226")
        self.inv_tree.tag_configure("ok", background="#FFFFFF")
        self.inv_tree.pack(fill=tk.BOTH, expand=True)
        self.inv_tree.bind("<<TreeviewSelect>>", self.on_inventory_select)

        ctrl = ttk.LabelFrame(self.tab_inventory, text="選取品項快速操作（手動盤點 / 安全庫存設定）", padding=10)
        ctrl.pack(fill=tk.X, pady=(10, 0))

        ttk.Label(ctrl, text="品項：").grid(row=0, column=0, sticky=tk.E, pady=4)
        self.lbl_sel_item = ttk.Label(ctrl, text="（請點選上方列表）", width=18, font=FONT_BOLD)
        self.lbl_sel_item.grid(row=0, column=1, padx=6, sticky=tk.W)

        ttk.Label(ctrl, text="目前庫存：").grid(row=0, column=2, padx=(10, 2))
        self.var_edit_stock = tk.StringVar()
        ttk.Entry(ctrl, textvariable=self.var_edit_stock, width=8, font=FONT_NORMAL).grid(row=0, column=3)

        ttk.Label(ctrl, text="手動安全庫存：").grid(row=0, column=4, padx=(10, 2))
        self.var_edit_safety = tk.StringVar()
        ttk.Entry(ctrl, textvariable=self.var_edit_safety, width=8, font=FONT_NORMAL).grid(row=0, column=5)

        ttk.Button(ctrl, text="💾 儲存盤點(鎖定手動)", command=self.save_inventory_edit).grid(row=0, column=6, padx=8)
        ttk.Button(ctrl, text="🔄 恢復自動計算安全庫存", command=self.reset_selected_safety_auto).grid(row=0, column=7, padx=4)

    def on_inventory_select(self, _event=None):
        sel = self.inv_tree.selection()
        if not sel:
            return
        vals = self.inv_tree.item(sel[0], "values")
        self.lbl_sel_item.config(text=vals[0])
        self.var_edit_stock.set(vals[2])
        self.var_edit_safety.set(vals[3])

    def save_inventory_edit(self):
        item = self.lbl_sel_item.cget("text")
        if item.startswith("（"):
            messagebox.showwarning("提示", "請先從上方列表點選一個品項。")
            return
        try:
            self.backend.update_inventory_item(
                item, float(self.var_edit_stock.get()), float(self.var_edit_safety.get()), manual_safety=True
            )
            self.refresh_all()
            messagebox.showinfo("完成", f"已更新【{item}】的庫存與手動安全庫存！")
        except ValueError as e:
            messagebox.showerror("輸入錯誤", str(e))

    def reset_selected_safety_auto(self):
        item = self.lbl_sel_item.cget("text")
        if item.startswith("（"):
            messagebox.showwarning("提示", "請先從上方列表點選一個品項。")
            return
        self.backend.reset_item_safety_to_auto(item)
        self.refresh_all()
        messagebox.showinfo("已切換", f"【{item}】的安全庫存已恢復為「自動計算」模式！")

    def open_add_item_dialog(self):
        win = tk.Toplevel(self)
        win.title("新增米店品項")
        win.geometry("460x310")
        win.transient(self)
        win.grab_set()

        fields = [
            ("品項名稱", ""),
            ("規格", "標準包裝"),
            ("初始庫存", "20"),
            ("安全庫存(留空=自動)", ""),
            ("單位", "包"),
        ]
        vars_map = {}
        for i, (label, default) in enumerate(fields):
            ttk.Label(win, text=f"{label}：").grid(row=i, column=0, padx=12, pady=8, sticky=tk.E)
            v = tk.StringVar(value=default)
            ttk.Entry(win, textvariable=v, width=20, font=FONT_NORMAL).grid(row=i, column=1, padx=8, pady=8)
            vars_map[label] = v

        def submit():
            try:
                self.backend.add_new_item(
                    vars_map["品項名稱"].get(),
                    vars_map["規格"].get(),
                    float(vars_map["初始庫存"].get()),
                    vars_map["安全庫存(留空=自動)"].get(),
                    vars_map["單位"].get(),
                )
                self.refresh_all()
                win.destroy()
                messagebox.showinfo("成功", "已新增品項！")
            except ValueError as e:
                messagebox.showerror("錯誤", str(e), parent=win)

        ttk.Button(win, text="確認新增", command=submit).grid(row=len(fields), column=0, columnspan=2, pady=14)

    # ---------------- 分頁二：多品項出貨與送貨單（含日期／編號排序） ----------------
    def _build_shipment_tab(self):
        order_box = ttk.LabelFrame(self.tab_shipment, text="建立客戶訂單（支援單筆訂單多個品項，合併開立一張送貨單）", padding=10)
        order_box.pack(fill=tk.X, pady=(0, 8))

        row1 = ttk.Frame(order_box)
        row1.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(row1, text="出貨日期：").pack(side=tk.LEFT)
        self.dp_ship_date = DatePickerEntry(row1, width=11)
        self.dp_ship_date.pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(row1, text="客戶名稱：").pack(side=tk.LEFT)
        self.cb_ship_customer = ttk.Combobox(row1, state="readonly", width=15, font=FONT_NORMAL)
        self.cb_ship_customer.pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(row1, text="整筆備註：").pack(side=tk.LEFT)
        self.var_ship_note = tk.StringVar()
        ttk.Entry(row1, textvariable=self.var_ship_note, width=28, font=FONT_NORMAL).pack(side=tk.LEFT, fill=tk.X, expand=True)

        row2 = ttk.Frame(order_box)
        row2.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(row2, text="選擇品項：").pack(side=tk.LEFT)
        self.cb_ship_item = ttk.Combobox(row2, state="readonly", width=18, font=FONT_NORMAL)
        self.cb_ship_item.pack(side=tk.LEFT, padx=(0, 10))
        self.cb_ship_item.bind("<<ComboboxSelected>>", self.update_ship_item_hint)

        ttk.Label(row2, text="數量：").pack(side=tk.LEFT)
        self.var_ship_qty = tk.StringVar()
        ttk.Entry(row2, textvariable=self.var_ship_qty, width=7, font=FONT_NORMAL).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(row2, text="本次出貨單價：").pack(side=tk.LEFT)
        self.var_ship_price = tk.StringVar()
        ttk.Entry(row2, textvariable=self.var_ship_price, width=9, font=FONT_NORMAL).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(row2, text="➕ 加入出貨清單", command=self.add_to_cart).pack(side=tk.LEFT, padx=(0, 10))
        self.lbl_ship_hint = ttk.Label(row2, text="現有庫存：- ｜ 上次出貨價：-", foreground="#2C3E50")
        self.lbl_ship_hint.pack(side=tk.LEFT)

        cart_cols = ("品項名稱", "數量", "單價", "小計", "價格異動預覽")
        self.cart_tree = ttk.Treeview(order_box, columns=cart_cols, show="headings", height=4)
        for col, w in zip(cart_cols, [220, 90, 110, 120, 260]):
            self.cart_tree.heading(col, text=col)
            self.cart_tree.column(col, width=w, anchor=tk.CENTER if col != "品項名稱" else tk.W)
        self.cart_tree.pack(fill=tk.X, pady=(4, 6))
        self.cart_tree.bind("<Double-1>", lambda _e: self.edit_cart_item())
        ttk.Label(
            order_box,
            text="小提示：雙擊清單項目，或按「✏️ 修改選取項」，可直接調整數量與單價。",
            foreground="#7F8C8D",
        ).pack(anchor=tk.W, pady=(0, 4))

        row3 = ttk.Frame(order_box)
        row3.pack(fill=tk.X)
        ttk.Button(row3, text="❌ 移除選取項", command=self.remove_from_cart).pack(side=tk.LEFT)
        ttk.Button(row3, text="✏️ 修改選取項", command=self.edit_cart_item).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(row3, text="🧹 清空清單", command=self.clear_cart).pack(side=tk.LEFT, padx=8)
        self.lbl_cart_total = ttk.Label(row3, text="本單合計：$0（共 0 項）", font=FONT_LARGE, foreground="#1F618D")
        self.lbl_cart_total.pack(side=tk.LEFT, padx=18)
        ttk.Button(row3, text="✅ 確認整筆訂單並開立送貨單", command=self.submit_cart_order).pack(side=tk.RIGHT)

        # 篩選、排序與操作列
        fbar = ttk.Frame(self.tab_shipment)
        fbar.pack(fill=tk.X, pady=(4, 6))
        ttk.Label(fbar, text="🔍 篩選：").pack(side=tk.LEFT)
        self.ship_filter_var = tk.StringVar()
        self.ship_filter_var.trace_add("write", lambda *_: self.refresh_shipment_table())
        ttk.Entry(fbar, textvariable=self.ship_filter_var, width=16, font=FONT_NORMAL).pack(side=tk.LEFT, padx=(2, 10))

        ttk.Label(fbar, text="🔀 排序：").pack(side=tk.LEFT)
        self.ship_sort_var = tk.StringVar(value=self.SORT_OPTIONS[0])
        self.cb_ship_sort = ttk.Combobox(
            fbar, textvariable=self.ship_sort_var, values=self.SORT_OPTIONS, state="readonly", width=18, font=FONT_NORMAL
        )
        self.cb_ship_sort.pack(side=tk.LEFT, padx=(2, 10))
        self.cb_ship_sort.bind("<<ComboboxSelected>>", lambda *_: self.refresh_shipment_table())

        ttk.Button(fbar, text="🗑️ 刪除明細(回補)", command=self.delete_selected_shipment).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(fbar, text="📦 封存選取／舊資料", command=self.open_archive_dialog).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(fbar, text="🧾 開啟／補印送貨單", command=self.open_selected_receipt).pack(side=tk.RIGHT)

        cols = ("紀錄編號", "訂單編號", "出貨日期", "客戶名稱", "品項名稱", "數量", "出貨單價", "異動狀態", "總金額")
        self.ship_tree = ttk.Treeview(self.tab_shipment, columns=cols, show="headings", height=7, selectmode="extended")
        widths = [95, 165, 130, 115, 185, 75, 100, 195, 105]
        for col, w in zip(cols, widths):
            if col == "紀錄編號":
                self.ship_tree.heading(col, text="紀錄編號 ▼", command=lambda: self.toggle_shipment_sort("no"))
            elif col == "出貨日期":
                self.ship_tree.heading(col, text="出貨日期", command=lambda: self.toggle_shipment_sort("date"))
            else:
                self.ship_tree.heading(col, text=col)
            self.ship_tree.column(col, width=w, anchor=tk.CENTER if col not in ("客戶名稱", "品項名稱") else tk.W)
        self.ship_tree.tag_configure("up", background="#FFE4E1", foreground="#C0392B")
        self.ship_tree.tag_configure("down", background="#E8F8F5", foreground="#1E8449")
        self.ship_tree.pack(fill=tk.BOTH, expand=True)

    def toggle_shipment_sort(self, field: str):
        cur = self.ship_sort_var.get()
        if field == "no":
            self.ship_sort_var.set("紀錄編號 (舊 → 新)" if cur == "紀錄編號 (新 → 舊)" else "紀錄編號 (新 → 舊)")
        elif field == "date":
            self.ship_sort_var.set("出貨日期 (舊 → 新)" if cur == "出貨日期 (新 → 舊)" else "出貨日期 (新 → 舊)")
        self.refresh_shipment_table()

    def update_ship_item_hint(self, _event=None):
        item = self.cb_ship_item.get()
        info = self.backend.get_stock_info(item)
        last_p = self.backend.get_last_price("shipment", item)
        prev_item = getattr(self, "_last_ship_hint_item", None)

        # 切換品項時自動帶入上次出貨價；若該品項沒有紀錄則清空，避免誤用其他品項的價格。
        if prev_item != item:
            self.var_ship_price.set(f"{last_p:g}" if last_p is not None else "")
        elif last_p is not None and not self.var_ship_price.get().strip():
            self.var_ship_price.set(f"{last_p:g}")
        self._last_ship_hint_item = item

        price_txt = f"${last_p:g}" if last_p is not None else "尚無紀錄"
        if info:
            self.lbl_ship_hint.config(text=f"現有庫存：{info['目前庫存']:g} {info['單位']} ｜ 上次出貨價：{price_txt}")
        else:
            self.lbl_ship_hint.config(text="現有庫存：- ｜ 上次出貨價：-")

    def add_to_cart(self):
        item = self.cb_ship_item.get()
        if not item:
            messagebox.showwarning("提示", "請先選擇商品品項。")
            return
        try:
            qty = float(self.var_ship_qty.get())
            price = float(self.var_ship_price.get())
            if qty <= 0 or price <= 0:
                raise ValueError("數量與單價皆須大於 0。")
        except ValueError as e:
            messagebox.showerror("輸入錯誤", f"請輸入正確的數字！\n({e})")
            return

        info = self.backend.get_stock_info(item)
        already_in_cart = sum(x["qty"] for x in self.cart_items if x["item"] == item)
        if info and (already_in_cart + qty) > info["目前庫存"]:
            messagebox.showerror(
                "庫存不足",
                f"【{item}】目前庫存僅 {info['目前庫存']:g}，清單中已有 {already_in_cart:g}，無法再加入 {qty:g}！",
            )
            return

        last_p = self.backend.get_last_price("shipment", item)
        _, _, status = self.backend.evaluate_price_change(price, last_p)
        self.cart_items.append({"item": item, "qty": qty, "price": price, "status": status})
        self.var_ship_qty.set("")
        self.var_ship_price.set("")
        self.refresh_cart_view()

    def remove_from_cart(self):
        sel = self.cart_tree.selection()
        if not sel:
            return
        idx = self.cart_tree.index(sel[0])
        if 0 <= idx < len(self.cart_items):
            self.cart_items.pop(idx)
            self.refresh_cart_view()

    def edit_cart_item(self):
        sel = self.cart_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "請先選取要修改的出貨清單項目。")
            return
        idx = self.cart_tree.index(sel[0])
        if not (0 <= idx < len(self.cart_items)):
            return

        entry = self.cart_items[idx]
        item = entry["item"]
        info = self.backend.get_stock_info(item)
        stock_txt = f"{info['目前庫存']:g} {info['單位']}" if info else "-"
        last_p = self.backend.get_last_price("shipment", item)
        last_txt = f"${last_p:g}" if last_p is not None else "尚無紀錄"

        win = tk.Toplevel(self)
        win.title(f"修改出貨項目 - {item}")
        win.geometry("430x260")
        win.transient(self)
        win.grab_set()

        ttk.Label(win, text=f"品項：{item}", font=FONT_BOLD).pack(pady=(14, 2))
        ttk.Label(win, text=f"目前庫存：{stock_txt} ｜ 上次出貨價：{last_txt}").pack(pady=(0, 8))

        frm = ttk.Frame(win)
        frm.pack(pady=4)
        ttk.Label(frm, text="數量：").grid(row=0, column=0, padx=6, pady=6, sticky=tk.E)
        v_qty = tk.StringVar(value=f"{entry['qty']:g}")
        ttk.Entry(frm, textvariable=v_qty, width=14, font=FONT_NORMAL).grid(row=0, column=1, padx=6, pady=6)
        ttk.Label(frm, text="單價：").grid(row=1, column=0, padx=6, pady=6, sticky=tk.E)
        v_price = tk.StringVar(value=f"{entry['price']:g}")
        ent_price = ttk.Entry(frm, textvariable=v_price, width=14, font=FONT_NORMAL)
        ent_price.grid(row=1, column=1, padx=6, pady=6)
        ent_price.focus_set()

        def confirm():
            try:
                qty = float(v_qty.get())
                price = float(v_price.get())
                if qty <= 0 or price <= 0:
                    raise ValueError("數量與單價必須大於 0。")

                info_now = self.backend.get_stock_info(item)
                other_qty = sum(
                    x["qty"] for j, x in enumerate(self.cart_items) if j != idx and x["item"] == item
                )
                if info_now and (other_qty + qty) > info_now["目前庫存"]:
                    raise ValueError(
                        f"庫存不足！目前庫存 {info_now['目前庫存']:g}，清單其他列已佔用 {other_qty:g}。"
                    )

                last_price = self.backend.get_last_price("shipment", item)
                _, _, status = self.backend.evaluate_price_change(price, last_price)
                self.cart_items[idx] = {"item": item, "qty": qty, "price": price, "status": status}
                self.refresh_cart_view()
                win.destroy()
            except ValueError as e:
                messagebox.showerror("輸入錯誤", str(e), parent=win)

        ttk.Button(win, text="確認修改", command=confirm).pack(pady=14)

    def clear_cart(self):
        self.cart_items.clear()
        self.refresh_cart_view()

    def refresh_cart_view(self):
        for r in self.cart_tree.get_children():
            self.cart_tree.delete(r)
        total = 0.0
        for entry in self.cart_items:
            sub = round(entry["qty"] * entry["price"], 2)
            total += sub
            self.cart_tree.insert(
                "",
                tk.END,
                values=(entry["item"], f"{entry['qty']:g}", f"${entry['price']:g}", f"${sub:g}", entry["status"]),
            )
        self.lbl_cart_total.config(text=f"本單合計：${total:,.0f}（共 {len(self.cart_items)} 項）")

    def submit_cart_order(self):
        if not self.cart_items and self.var_ship_qty.get().strip() and self.var_ship_price.get().strip():
            self.add_to_cart()
        if not self.cart_items:
            messagebox.showwarning("清單為空", "請先將至少一項商品加入出貨清單！")
            return

        try:
            res = self.backend.add_multi_item_shipment(
                self.dp_ship_date.get(),
                self.cb_ship_customer.get(),
                self.cart_items,
                self.var_ship_note.get(),
            )
        except ValueError as e:
            messagebox.showerror("訂單建立失敗", str(e))
            return
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror(
                "訂單建立失敗",
                f"系統發生未預期錯誤：\n{e}\n\n"
                "請確認 Excel 檔案沒有被其他程式（例如 Excel）鎖定，並稍後再試。",
            )
            return

        self.cart_items.clear()
        self.var_ship_note.set("")
        self.refresh_cart_view()
        try:
            self.refresh_all()
        except Exception as e:
            traceback.print_exc()
            messagebox.showwarning("畫面更新失敗", f"訂單已成立，但畫面更新時發生錯誤：\n{e}")

        lines = [
            f"✅ 訂單 {res['order_id']} 已成立！總金額：${res['grand_total']:,.0f}",
            f"🧾 合併送貨單已產生：{os.path.basename(res['receipt_path'])}",
        ]
        if res["price_alerts"]:
            lines.append("\n" + "\n".join(res["price_alerts"]))
        if res["low_alerts"]:
            lines.append("\n" + "\n".join(res["low_alerts"]))
        if res["notify_results"]:
            lines.append("\n自動通知狀態：\n" + "\n".join(res["notify_results"]))

        lines.append("\n是否立即在瀏覽器開啟送貨單（可直接列印或另存 PDF）？")
        if messagebox.askyesno("出貨完成＆送貨單已產生", "\n".join(lines)):
            try:
                webbrowser.open(f"file://{os.path.abspath(res['receipt_path'])}")
            except Exception as e:
                traceback.print_exc()
                messagebox.showerror("無法開啟送貨單", f"送貨單已產生，但無法開啟瀏覽器：\n{e}")

    def open_selected_receipt(self):
        sel = self.ship_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "請先從下方表格選取任一筆出貨紀錄。")
            return
        order_id = str(self.ship_tree.item(sel[0], "values")[1])
        try:
            path = self.backend.generate_receipt_by_order_id(order_id)
            webbrowser.open(f"file://{os.path.abspath(path)}")
        except Exception as e:
            messagebox.showerror("無法開啟送貨單", str(e))

    def delete_selected_shipment(self):
        sel = self.ship_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "請先選取要刪除的出貨明細。")
            return
        vals = self.ship_tree.item(sel[0], "values")
        rec_id = int(vals[0])
        if messagebox.askyesno("確認刪除", f"確定刪除紀錄 #{rec_id}（{vals[3]} / {vals[4]} x {vals[5]}）並回補庫存？"):
            self.backend.delete_shipment(rec_id)
            self.refresh_all()

    # ---------------- 分頁三：低庫存提醒與待進貨清單 ----------------
    def _build_restock_tab(self):
        top = ttk.Frame(self.tab_restock)
        top.pack(fill=tk.X, pady=(0, 8))
        self.lbl_restock_status = ttk.Label(top, text="")
        self.lbl_restock_status.pack(side=tk.LEFT)

        ttk.Button(top, text="📨 寄送 Gmail/簡訊提醒", command=self.send_manual_reminder).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="📤 匯出 Excel 清單", command=self.export_restock_excel).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="✅ 依建議量補貨", command=self.restock_selected_low_item).pack(side=tk.RIGHT, padx=4)

        cols = ("品項名稱", "規格", "目前庫存", "安全庫存", "安全模式", "短缺數量", "建議進貨量", "上次進貨價", "單位")
        self.restock_tree = ttk.Treeview(self.tab_restock, columns=cols, show="headings", height=14)
        for col, w in zip(cols, [210, 115, 100, 100, 110, 100, 110, 115, 70]):
            self.restock_tree.heading(col, text=col)
            self.restock_tree.column(col, width=w, anchor=tk.CENTER if col != "品項名稱" else tk.W)
        self.restock_tree.tag_configure("low", background="#FFE4E1", foreground="#A93226")
        self.restock_tree.pack(fill=tk.BOTH, expand=True)

    def send_manual_reminder(self):
        subject, body = self.backend.build_reminder_message()
        res = self.backend.notifier.send_all_enabled(subject, body)
        messagebox.showinfo("提醒發送結果", "\n".join(res))

    def restock_selected_low_item(self):
        sel = self.restock_tree.selection()
        if not sel:
            messagebox.showwarning("提示", "請先點選一項待補貨商品。")
            return
        vals = self.restock_tree.item(sel[0], "values")
        item_name, suggest_qty = vals[0], float(vals[6])
        last_p = self.backend.get_last_price("restock", item_name)
        last_txt = f"${last_p:g}" if last_p is not None else "尚無紀錄"

        win = tk.Toplevel(self)
        win.title(f"補貨單價確認 - {item_name}")
        win.geometry("430x250")
        win.transient(self)
        win.grab_set()

        ttk.Label(win, text=f"品項：{item_name}", font=FONT_BOLD).pack(pady=(14, 2))
        ttk.Label(win, text=f"上次進貨價：{last_txt}").pack(pady=(0, 8))
        frm = ttk.Frame(win)
        frm.pack(pady=4)

        ttk.Label(frm, text="進貨數量：").grid(row=0, column=0, padx=6, pady=6, sticky=tk.E)
        v_qty = tk.StringVar(value=f"{suggest_qty:g}")
        ttk.Entry(frm, textvariable=v_qty, width=14, font=FONT_NORMAL).grid(row=0, column=1, padx=6, pady=6)

        ttk.Label(frm, text="本次進貨單價：").grid(row=1, column=0, padx=6, pady=6, sticky=tk.E)
        v_price = tk.StringVar()
        ent_p = ttk.Entry(frm, textvariable=v_price, width=14, font=FONT_NORMAL)
        ent_p.grid(row=1, column=1, padx=6, pady=6)
        ent_p.focus_set()

        def confirm():
            try:
                q = float(v_qty.get())
                p = float(v_price.get())
                res = self.backend.restock_item(item_name, q, p, note="依待進貨清單補貨")
                self.refresh_all()
                win.destroy()
                msg = f"【{item_name}】已補貨 +{q:g}（總金額 ${res['total']:g}）\n" + self._format_price_alert(
                    "進貨", item_name, p, res
                )
                if res["diff"] != 0:
                    messagebox.showwarning("補貨完成＆價格異動提醒", msg)
                else:
                    messagebox.showinfo("補貨完成", msg)
            except ValueError as e:
                messagebox.showerror("輸入錯誤", str(e), parent=win)

        ttk.Button(win, text="確認入庫並記錄價格", command=confirm).pack(pady=14)

    def export_restock_excel(self):
        df = self.backend.get_low_stock_df()
        if df.empty:
            messagebox.showinfo("提示", "目前所有商品庫存充足，沒有待進貨品項！")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"待進貨清單_{datetime.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if path:
            df.to_excel(path, index=False)
            messagebox.showinfo("匯出成功", f"已將待進貨清單儲存至：\n{path}")

    # ---------------- 分頁四：進貨與價格追蹤 ----------------
    def _build_price_tab(self):
        form = ttk.LabelFrame(self.tab_price, text="進貨入庫登記（每次輸入進貨單價，自動與上次比對漲跌）", padding=10)
        form.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(form, text="進貨日期：").grid(row=0, column=0, padx=4, pady=6, sticky=tk.E)
        self.dp_restock_date = DatePickerEntry(form, width=11)
        self.dp_restock_date.grid(row=0, column=1, padx=4, pady=6, sticky=tk.W)

        ttk.Label(form, text="商品品項：").grid(row=0, column=2, padx=4, pady=6, sticky=tk.E)
        self.cb_restock_item = ttk.Combobox(form, state="readonly", width=19, font=FONT_NORMAL)
        self.cb_restock_item.grid(row=0, column=3, padx=4, pady=6)
        self.cb_restock_item.bind("<<ComboboxSelected>>", self.update_restock_item_hint)

        self.lbl_restock_hint = ttk.Label(form, text="上次進貨價：-")
        self.lbl_restock_hint.grid(row=0, column=4, columnspan=3, padx=8, pady=6, sticky=tk.W)

        ttk.Label(form, text="進貨數量：").grid(row=1, column=0, padx=4, pady=6, sticky=tk.E)
        self.var_restock_qty = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_restock_qty, width=14, font=FONT_NORMAL).grid(row=1, column=1, padx=4, pady=6, sticky=tk.W)

        ttk.Label(form, text="本次進貨單價：").grid(row=1, column=2, padx=4, pady=6, sticky=tk.E)
        self.var_restock_price = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_restock_price, width=19, font=FONT_NORMAL).grid(row=1, column=3, padx=4, pady=6)

        ttk.Label(form, text="廠商／備註：").grid(row=1, column=4, padx=4, pady=6, sticky=tk.E)
        self.var_restock_note = tk.StringVar()
        ttk.Entry(form, textvariable=self.var_restock_note, width=20, font=FONT_NORMAL).grid(row=1, column=5, padx=4, pady=6)

        ttk.Button(form, text="📥 登記進貨並比對價格", command=self.submit_restock_form).grid(row=1, column=6, padx=8, pady=6)

        fbar = ttk.Frame(self.tab_price)
        fbar.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(fbar, text="檢視類別：").pack(side=tk.LEFT)
        self.price_view_mode = tk.StringVar(value="restock")
        ttk.Radiobutton(fbar, text="進貨價格紀錄", variable=self.price_view_mode, value="restock", command=self.refresh_price_table).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(fbar, text="出貨價格紀錄", variable=self.price_view_mode, value="shipment", command=self.refresh_price_table).pack(side=tk.LEFT, padx=6)

        ttk.Label(fbar, text=" ｜ 篩選品項：").pack(side=tk.LEFT, padx=(10, 2))
        self.cb_price_filter_item = ttk.Combobox(fbar, state="readonly", width=19, font=FONT_NORMAL)
        self.cb_price_filter_item.pack(side=tk.LEFT, padx=4)
        self.cb_price_filter_item.bind("<<ComboboxSelected>>", lambda *_: self.refresh_price_table())

        ttk.Label(fbar, text="（紅字＝漲價 📈 ｜ 綠字＝降價 📉）", foreground="#7F8C8D").pack(side=tk.RIGHT)

        cols = ("紀錄編號", "日期", "品項名稱", "數量", "當次單價", "上次單價", "價差", "異動狀態", "總金額", "備註")
        self.price_tree = ttk.Treeview(self.tab_price, columns=cols, show="headings", height=11)
        widths = [75, 115, 185, 75, 100, 100, 85, 195, 105, 165]
        for col, w in zip(cols, widths):
            self.price_tree.heading(col, text=col)
            self.price_tree.column(col, width=w, anchor=tk.CENTER if col not in ("品項名稱", "備註") else tk.W)
        self.price_tree.tag_configure("up", background="#FFE4E1", foreground="#C0392B")
        self.price_tree.tag_configure("down", background="#E8F8F5", foreground="#1E8449")
        self.price_tree.pack(fill=tk.BOTH, expand=True)

    def update_restock_item_hint(self, _event=None):
        item = self.cb_restock_item.get()
        last_p = self.backend.get_last_price("restock", item)
        info = self.backend.get_stock_info(item)
        price_txt = f"${last_p:g}" if last_p is not None else "尚無紀錄"
        stock_txt = f"{info['目前庫存']:g} {info['單位']}" if info else "-"
        self.lbl_restock_hint.config(text=f"目前庫存：{stock_txt} ｜ 上次進貨價：{price_txt}")

    def submit_restock_form(self):
        item = self.cb_restock_item.get()
        try:
            qty = float(self.var_restock_qty.get())
            price = float(self.var_restock_price.get())
            res = self.backend.restock_item(
                item,
                qty,
                price,
                date_str=self.dp_restock_date.get(),
                note=self.var_restock_note.get() or "一般進貨",
            )
            self.var_restock_qty.set("")
            self.var_restock_price.set("")
            self.var_restock_note.set("")
            self.refresh_all()

            msg = f"【{item}】進貨登記完成！目前庫存：{res['new_stock']:g}｜總金額：${res['total']:g}\n" + self._format_price_alert(
                "進貨", item, price, res
            )
            if res["diff"] != 0:
                messagebox.showwarning("進貨完成＆價格異動提醒", msg)
            else:
                messagebox.showinfo("進貨完成", msg)
        except ValueError as e:
            messagebox.showerror("輸入錯誤", f"請確認日期、數量與單價皆正確！\n({e})")

    # ---------------- 分頁五：各品項價格走勢圖 ----------------
    def _build_trend_tab(self):
        top = ttk.Frame(self.tab_trend)
        top.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(top, text="選擇品項：").pack(side=tk.LEFT)
        self.cb_trend_item = ttk.Combobox(top, state="readonly", width=22, font=FONT_NORMAL)
        self.cb_trend_item.pack(side=tk.LEFT, padx=(4, 14))
        self.cb_trend_item.bind("<<ComboboxSelected>>", lambda *_: self.refresh_trend_chart())

        self.var_show_ship_line = tk.BooleanVar(value=True)
        self.var_show_restock_line = tk.BooleanVar(value=True)
        tk.Checkbutton(
            top, text="顯示出貨單價（紅線）", variable=self.var_show_ship_line, font=FONT_NORMAL, command=self.refresh_trend_chart
        ).pack(side=tk.LEFT, padx=6)
        tk.Checkbutton(
            top, text="顯示進貨單價（藍線）", variable=self.var_show_restock_line, font=FONT_NORMAL, command=self.refresh_trend_chart
        ).pack(side=tk.LEFT, padx=6)

        self.lbl_trend_stats = ttk.Label(self.tab_trend, text="", font=FONT_BOLD, foreground="#2C3E50")
        self.lbl_trend_stats.pack(anchor=tk.W, pady=(0, 8))

        self.trend_chart_frame = ttk.Frame(self.tab_trend)
        self.trend_chart_frame.pack(fill=tk.BOTH, expand=True)

        if HAS_MATPLOTLIB:
            self.trend_fig = Figure(figsize=(10, 5.2), dpi=100)
            self.trend_ax = self.trend_fig.add_subplot(111)
            self.trend_canvas = FigureCanvasTkAgg(self.trend_fig, master=self.trend_chart_frame)
            self.trend_canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        else:
            ttk.Label(
                self.trend_chart_frame,
                text="⚠️ 尚未安裝 matplotlib，請在終端機執行：pip install matplotlib 後重啟程式即可顯示價格走勢圖！",
                style="Alert.TLabel",
            ).pack(pady=40)

    def refresh_trend_chart(self):
        item = self.cb_trend_item.get()
        ship_s, restock_s = self.backend.get_item_price_series(item)

        stat_parts = [f"品項：【{item}】"]
        if not ship_s.empty:
            stat_parts.append(
                f"出貨價最新 ${ship_s['單價'].iloc[-1]:g}（高 ${ship_s['單價'].max():g} / 低 ${ship_s['單價'].min():g}）"
            )
        else:
            stat_parts.append("出貨價：尚無紀錄")

        if not restock_s.empty:
            stat_parts.append(
                f"進貨價最新 ${restock_s['單價'].iloc[-1]:g}（高 ${restock_s['單價'].max():g} / 低 ${restock_s['單價'].min():g}）"
            )
        else:
            stat_parts.append("進貨價：尚無紀錄")
        self.lbl_trend_stats.config(text=" ｜ ".join(stat_parts))

        if not HAS_MATPLOTLIB:
            return

        self.trend_ax.clear()
        plotted = False

        all_dates = sorted(
            set(ship_s["日期"].tolist() if self.var_show_ship_line.get() else [])
            | set(restock_s["日期"].tolist() if self.var_show_restock_line.get() else [])
        )
        date_to_x = {d: i for i, d in enumerate(all_dates)}

        if self.var_show_ship_line.get() and not ship_s.empty:
            xs = [date_to_x[d] for d in ship_s["日期"]]
            ys = ship_s["單價"].tolist()
            self.trend_ax.plot(xs, ys, marker="o", linewidth=2.5, markersize=8, color="#E74C3C", label="出貨單價 (營收)")
            for x, y in zip(xs, ys):
                self.trend_ax.annotate(
                    f"${y:g}", (x, y), textcoords="offset points", xytext=(0, 10),
                    ha="center", fontsize=11, color="#C0392B", fontweight="bold"
                )
            plotted = True

        if self.var_show_restock_line.get() and not restock_s.empty:
            xs = [date_to_x[d] for d in restock_s["日期"]]
            ys = restock_s["單價"].tolist()
            self.trend_ax.plot(xs, ys, marker="s", linewidth=2.5, markersize=8, color="#2980B9", label="進貨單價 (成本)")
            for x, y in zip(xs, ys):
                self.trend_ax.annotate(
                    f"${y:g}", (x, y), textcoords="offset points", xytext=(0, -18),
                    ha="center", fontsize=11, color="#1F618D", fontweight="bold"
                )
            plotted = True

        self.trend_ax.set_title(f"{item} - 歷史價格走勢圖", fontsize=15, fontweight="bold", pad=12)
        self.trend_ax.set_ylabel("單價 (NT$)", fontsize=13)
        self.trend_ax.grid(True, linestyle="--", alpha=0.5)

        if plotted and all_dates:
            self.trend_ax.set_xticks(range(len(all_dates)))
            self.trend_ax.set_xticklabels(all_dates, rotation=25, ha="right", fontsize=11)
            self.trend_ax.legend(fontsize=12, loc="best")
            self.trend_ax.margins(y=0.22)
        else:
            self.trend_ax.text(
                0.5, 0.5, "目前此品項尚無進貨或出貨價格紀錄\n（新增紀錄後將自動繪製走勢圖）",
                ha="center", va="center", fontsize=14, color="#7F8C8D", transform=self.trend_ax.transAxes
            )

        self.trend_fig.tight_layout()
        self.trend_canvas.draw()

    # ---------------- 分頁六：日／週／月／年 營收與成本報表 ----------------
    def _build_finance_tab(self):
        top = ttk.Frame(self.tab_finance)
        top.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(top, text="統計週期：").pack(side=tk.LEFT)
        self.finance_freq = tk.StringVar(value="M")
        for label, code in [("📅 日報 (Daily)", "D"), ("📆 週報 (Weekly)", "W"), ("🗓️ 月報 (Monthly)", "M"), ("📈 年報 (Yearly)", "Y")]:
            ttk.Radiobutton(
                top, text=label, variable=self.finance_freq, value=code, command=self.refresh_finance_view
            ).pack(side=tk.LEFT, padx=8)

        ttk.Button(top, text="📤 匯出營收成本 Excel", command=self.export_finance_excel).pack(side=tk.RIGHT)

        kpi = ttk.LabelFrame(self.tab_finance, text="累計財務摘要（依目前系統內紀錄）", padding=10)
        kpi.pack(fill=tk.X, pady=(0, 8))
        self.lbl_kpi_rev = ttk.Label(kpi, text="總營收：$0", font=FONT_LARGE, foreground="#C0392B")
        self.lbl_kpi_rev.pack(side=tk.LEFT, padx=(8, 28))
        self.lbl_kpi_cost = ttk.Label(kpi, text="總進貨成本：$0", font=FONT_LARGE, foreground="#1F618D")
        self.lbl_kpi_cost.pack(side=tk.LEFT, padx=(0, 28))
        self.lbl_kpi_net = ttk.Label(kpi, text="收支淨額（營收 - 進貨）：$0", font=FONT_LARGE, foreground="#1E8449")
        self.lbl_kpi_net.pack(side=tk.LEFT)

        self.fin_chart_frame = ttk.Frame(self.tab_finance)
        self.fin_chart_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        if HAS_MATPLOTLIB:
            self.fin_fig = Figure(figsize=(10, 3.2), dpi=100)
            self.fin_ax = self.fin_fig.add_subplot(111)
            self.fin_canvas = FigureCanvasTkAgg(self.fin_fig, master=self.fin_chart_frame)
            self.fin_canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        else:
            ttk.Label(
                self.fin_chart_frame,
                text="ℹ️ 安裝 matplotlib (pip install matplotlib) 後，此處將顯示營收與成本對比長條圖。",
            ).pack(pady=10)

        cols = ("期間", "出貨筆數", "總營收 (NT$)", "進貨筆數", "總進貨成本 (NT$)", "收支淨額 (NT$)")
        self.fin_tree = ttk.Treeview(self.tab_finance, columns=cols, show="headings", height=7)
        for col, w in zip(cols, [200, 110, 180, 110, 180, 180]):
            self.fin_tree.heading(col, text=col)
            self.fin_tree.column(col, width=w, anchor=tk.CENTER)
        self.fin_tree.tag_configure("pos", foreground="#1E8449")
        self.fin_tree.tag_configure("neg", foreground="#C0392B")
        self.fin_tree.pack(fill=tk.BOTH, expand=True)

    def refresh_finance_view(self):
        freq = self.finance_freq.get()
        df = self.backend.get_revenue_cost_summary(freq=freq)

        tot_rev = float(df["總營收"].sum()) if not df.empty else 0.0
        tot_cost = float(df["總進貨成本"].sum()) if not df.empty else 0.0
        tot_net = tot_rev - tot_cost

        self.lbl_kpi_rev.config(text=f"💰 累計總營收：${tot_rev:,.0f}")
        self.lbl_kpi_cost.config(text=f"📦 累計進貨成本：${tot_cost:,.0f}")
        net_color = "#1E8449" if tot_net >= 0 else "#C0392B"
        self.lbl_kpi_net.config(text=f"📊 累計收支淨額：${tot_net:,.0f}", foreground=net_color)

        for r in self.fin_tree.get_children():
            self.fin_tree.delete(r)
        for _, row in df.iterrows():
            tag = "pos" if row["收支淨額"] >= 0 else "neg"
            self.fin_tree.insert(
                "",
                tk.END,
                values=(
                    row["期間"],
                    int(row["出貨筆數"]),
                    f"${row['總營收']:,.0f}",
                    int(row["進貨筆數"]),
                    f"${row['總進貨成本']:,.0f}",
                    f"${row['收支淨額']:,.0f}",
                ),
                tags=(tag,),
            )

        if not HAS_MATPLOTLIB:
            return

        self.fin_ax.clear()
        freq_title = {"D": "每日", "W": "每週", "M": "每月", "Y": "每年"}.get(freq, "")
        self.fin_ax.set_title(f"{freq_title}營收與進貨成本對比圖", fontsize=14, fontweight="bold")
        self.fin_ax.set_ylabel("金額 (NT$)", fontsize=12)
        self.fin_ax.grid(True, axis="y", linestyle="--", alpha=0.5)

        if not df.empty:
            plot_df = df.sort_values("期間", ascending=True).tail(12)
            x = np.arange(len(plot_df))
            width = 0.36
            self.fin_ax.bar(x - width / 2, plot_df["總營收"], width, label="總營收", color="#E74C3C")
            self.fin_ax.bar(x + width / 2, plot_df["總進貨成本"], width, label="總進貨成本", color="#3498DB")
            self.fin_ax.set_xticks(x)
            self.fin_ax.set_xticklabels(plot_df["期間"].tolist(), rotation=20, ha="right", fontsize=11)
            self.fin_ax.legend(fontsize=11)
        else:
            self.fin_ax.text(
                0.5, 0.5, "尚無出貨或進貨金額紀錄",
                ha="center", va="center", fontsize=13, color="#7F8C8D", transform=self.fin_ax.transAxes
            )

        self.fin_fig.tight_layout()
        self.fin_canvas.draw()

    def export_finance_excel(self):
        freq = self.finance_freq.get()
        df = self.backend.get_revenue_cost_summary(freq=freq)
        if df.empty:
            messagebox.showinfo("提示", "目前尚無營收或成本紀錄可匯出。")
            return
        freq_name = {"D": "日報", "W": "週報", "M": "月報", "Y": "年報"}.get(freq, "報表")
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"米店營收成本_{freq_name}_{datetime.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if path:
            df.to_excel(path, index=False)
            messagebox.showinfo("匯出成功", f"已將營收與成本報表儲存至：\n{path}")

    # ---------------- 分頁七：客戶訂貨週期預測 ----------------
    def _build_forecast_tab(self):
        top = ttk.Frame(self.tab_forecast)
        top.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(
            top,
            text="根據歷史出貨紀錄預測未來 7 天預計叫貨的客戶（此預測量亦會自動作為該品項預設安全庫存）：",
        ).pack(side=tk.LEFT)

        cols = ("客戶名稱", "常訂品項", "歷史次數", "平均週期(天)", "上次出貨日", "預測下次叫貨日", "預估數量", "目前庫存", "備貨建議")
        self.forecast_tree = ttk.Treeview(self.tab_forecast, columns=cols, show="headings", height=14)
        for col, w in zip(cols, [120, 190, 90, 120, 125, 135, 100, 100, 150]):
            self.forecast_tree.heading(col, text=col)
            self.forecast_tree.column(col, width=w, anchor=tk.CENTER)
        self.forecast_tree.tag_configure("warn", background="#FFF3CD", foreground="#856404")
        self.forecast_tree.pack(fill=tk.BOTH, expand=True)

    # ---------------- 畫面同步更新 ----------------
    def refresh_all(self):
        self.refresh_dropdowns()
        self.refresh_inventory_table()
        self.refresh_shipment_table()
        self.refresh_restock_table()
        self.refresh_price_table()
        self.refresh_trend_chart()
        self.refresh_finance_view()
        self.refresh_forecast_table()

        total = len(self.backend.inventory_df)
        low_cnt = len(self.backend.get_low_stock_df())
        if low_cnt > 0:
            self.lbl_summary.config(text=f"總品項：{total} ｜ ⚠️ 低庫存警示：{low_cnt} 項", style="Alert.TLabel")
        else:
            self.lbl_summary.config(text=f"總品項：{total} ｜ ✅ 庫存正常", style="Ok.TLabel")

    def refresh_dropdowns(self):
        customers = self.backend.get_customer_list()
        items = self.backend.get_item_list()
        filter_items = ["（全部品項）"] + items

        self.cb_ship_customer["values"] = customers
        self.cb_ship_item["values"] = items
        self.cb_restock_item["values"] = items
        self.cb_price_filter_item["values"] = filter_items
        self.cb_trend_item["values"] = items

        if not customers:
            self.cb_ship_customer.set("")
        elif self.cb_ship_customer.get() not in customers:
            self.cb_ship_customer.current(0)

        if not items:
            self.cb_ship_item.set("")
            self.cb_restock_item.set("")
            self.cb_trend_item.set("")
        else:
            if self.cb_ship_item.get() not in items:
                self.cb_ship_item.current(0)
            if self.cb_restock_item.get() not in items:
                self.cb_restock_item.current(0)
            if self.cb_trend_item.get() not in items:
                self.cb_trend_item.current(0)

        if self.cb_price_filter_item.get() not in filter_items:
            self.cb_price_filter_item.current(0)

        self.update_ship_item_hint()
        self.update_restock_item_hint()

    def refresh_inventory_table(self):
        for r in self.inv_tree.get_children():
            self.inv_tree.delete(r)
        kw = self.inv_search_var.get().strip().lower()
        for _, row in self.backend.inventory_df.iterrows():
            if kw and kw not in str(row["品項名稱"]).lower():
                continue
            is_low = row["目前庫存"] < row["安全庫存"]
            status = "⚠️ 低於安全庫存" if is_low else "✅ 正常"
            tag = "low" if is_low else "ok"
            last_rp = self.backend.get_last_price("restock", row["品項名稱"])
            last_rp_str = f"${last_rp:g}" if last_rp is not None else "-"
            self.inv_tree.insert(
                "",
                tk.END,
                values=(
                    row["品項名稱"],
                    row["規格"],
                    f"{row['目前庫存']:g}",
                    f"{row['安全庫存']:g}",
                    row["安全庫存模式"],
                    row["單位"],
                    last_rp_str,
                    status,
                ),
                tags=(tag,),
            )

    def refresh_shipment_table(self):
        for r in self.ship_tree.get_children():
            self.ship_tree.delete(r)

        sort_mode = self.ship_sort_var.get()
        self.ship_tree.heading(
            "紀錄編號",
            text="紀錄編號 ▼" if sort_mode == "紀錄編號 (新 → 舊)" else ("紀錄編號 ▲" if sort_mode == "紀錄編號 (舊 → 新)" else "紀錄編號"),
        )
        self.ship_tree.heading(
            "出貨日期",
            text="出貨日期 ▼" if sort_mode == "出貨日期 (新 → 舊)" else ("出貨日期 ▲" if sort_mode == "出貨日期 (舊 → 新)" else "出貨日期"),
        )

        if self.backend.shipments_df.empty:
            return

        df = self.backend.shipments_df.copy()
        df["_sort_no"] = pd.to_numeric(df["紀錄編號"], errors="coerce").fillna(0)
        df["_sort_dt"] = pd.to_datetime(df["出貨日期"], errors="coerce")

        if sort_mode == "紀錄編號 (新 → 舊)":
            df = df.sort_values("_sort_no", ascending=False)
        elif sort_mode == "紀錄編號 (舊 → 新)":
            df = df.sort_values("_sort_no", ascending=True)
        elif sort_mode == "出貨日期 (新 → 舊)":
            df = df.sort_values(["_sort_dt", "_sort_no"], ascending=[False, False], na_position="last")
        elif sort_mode == "出貨日期 (舊 → 新)":
            df = df.sort_values(["_sort_dt", "_sort_no"], ascending=[True, True], na_position="last")

        kw = self.ship_filter_var.get().strip().lower()
        for _, row in df.iterrows():
            text_blob = f"{row['訂單編號']} {row['客戶名稱']} {row['品項名稱']} {row['備註']}".lower()
            if kw and kw not in text_blob:
                continue
            up = "-" if pd.isna(row["出貨單價"]) else f"${row['出貨單價']:g}"
            tot = "-" if pd.isna(row["總金額"]) else f"${row['總金額']:g}"
            tag = self._tag_from_diff(row["價差"])
            self.ship_tree.insert(
                "",
                tk.END,
                values=(
                    int(row["紀錄編號"]),
                    row["訂單編號"],
                    row["出貨日期"],
                    row["客戶名稱"],
                    row["品項名稱"],
                    f"{row['數量']:g}",
                    up,
                    row["異動狀態"],
                    tot,
                ),
                tags=(tag,) if tag else (),
            )

    def refresh_restock_table(self):
        for r in self.restock_tree.get_children():
            self.restock_tree.delete(r)
        low_df = self.backend.get_low_stock_df()
        if low_df.empty:
            self.lbl_restock_status.config(text="✅ 目前所有品項皆高於安全庫存，無須補貨！", style="Ok.TLabel")
            return
        self.lbl_restock_status.config(
            text=f"🚨 共有 {len(low_df)} 項商品低於安全庫存，請依清單確認進貨：", style="Alert.TLabel"
        )
        for _, row in low_df.iterrows():
            last_rp = self.backend.get_last_price("restock", row["品項名稱"])
            last_rp_str = f"${last_rp:g}" if last_rp is not None else "-"
            self.restock_tree.insert(
                "",
                tk.END,
                values=(
                    row["品項名稱"],
                    row["規格"],
                    f"{row['目前庫存']:g}",
                    f"{row['安全庫存']:g}",
                    row["安全庫存模式"],
                    f"{row['短缺數量']:g}",
                    f"{row['建議進貨量']:g}",
                    last_rp_str,
                    row["單位"],
                ),
                tags=("low",),
            )

    def refresh_price_table(self):
        for r in self.price_tree.get_children():
            self.price_tree.delete(r)
        mode = self.price_view_mode.get()
        if mode == "restock":
            df, date_col, price_col = self.backend.restocks_df, "進貨日期", "進貨單價"
        else:
            df, date_col, price_col = self.backend.shipments_df, "出貨日期", "出貨單價"

        if df.empty:
            return
        df = df.sort_values("紀錄編號", ascending=False)
        sel_item = self.cb_price_filter_item.get()

        for _, row in df.iterrows():
            if sel_item and sel_item != "（全部品項）" and row["品項名稱"] != sel_item:
                continue
            p_str = "-" if pd.isna(row[price_col]) else f"${row[price_col]:g}"
            prev_str = "-" if pd.isna(row["上次單價"]) else f"${row['上次單價']:g}"
            diff_str = "-" if pd.isna(row["價差"]) else (f"+{row['價差']:g}" if row["價差"] > 0 else f"{row['價差']:g}")
            tot_str = "-" if pd.isna(row["總金額"]) else f"${row['總金額']:g}"
            note_str = row["備註"] if mode == "restock" else f"[{row['客戶名稱']}] {row['備註']}".strip()
            tag = self._tag_from_diff(row["價差"])

            self.price_tree.insert(
                "",
                tk.END,
                values=(
                    int(row["紀錄編號"]),
                    row[date_col],
                    row["品項名稱"],
                    f"{row['數量']:g}",
                    p_str,
                    prev_str,
                    diff_str,
                    row["異動狀態"],
                    tot_str,
                    note_str,
                ),
                tags=(tag,) if tag else (),
            )

    def refresh_forecast_table(self):
        for r in self.forecast_tree.get_children():
            self.forecast_tree.delete(r)
        pred_df = self.backend.predict_next_week_orders(horizon_days=7)
        for _, row in pred_df.iterrows():
            tag = "warn" if "⚠️" in row["備貨建議"] else ""
            self.forecast_tree.insert(
                "",
                tk.END,
                values=(
                    row["客戶名稱"],
                    row["常訂品項"],
                    row["歷史次數"],
                    row["平均週期(天)"],
                    row["上次出貨日"],
                    row["預測下次叫貨日"],
                    f"{row['預估數量']:g}",
                    f"{row['目前庫存']:g}",
                    row["備貨建議"],
                ),
                tags=(tag,),
            )


if __name__ == "__main__":
    app = RiceShopUI(RiceShopBackend())
    app.mainloop()
