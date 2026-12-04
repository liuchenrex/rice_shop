import sqlite3
from datetime import date, datetime
import pandas as pd
import streamlit as st
import plotly.express as px

DB = "rice_shop.db"

st.set_page_config(page_title="米店庫存與營運管理", page_icon="🌾", layout="wide")

def connect():
    return sqlite3.connect(DB, check_same_thread=False)

def init_db():
    with connect() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            unit TEXT NOT NULL DEFAULT '公斤',
            stock REAL NOT NULL DEFAULT 0,
            avg_cost REAL NOT NULL DEFAULT 0,
            alert_level REAL NOT NULL DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            kind TEXT NOT NULL,
            qty REAL NOT NULL,
            unit_price REAL NOT NULL,
            total REAL NOT NULL,
            cogs REAL NOT NULL DEFAULT 0,
            profit REAL NOT NULL DEFAULT 0,
            note TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(product_id) REFERENCES products(id)
        );
        CREATE TABLE IF NOT EXISTS price_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            price_type TEXT NOT NULL,
            price REAL NOT NULL,
            recorded_on TEXT NOT NULL,
            note TEXT,
            FOREIGN KEY(product_id) REFERENCES products(id)
        );
        CREATE TABLE IF NOT EXISTS reminders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            kind TEXT NOT NULL,
            qty REAL NOT NULL,
            due_date TEXT NOT NULL,
            note TEXT,
            done INTEGER NOT NULL DEFAULT 0,
            FOREIGN KEY(product_id) REFERENCES products(id)
        );
        """)
init_db()

def products_df():
    with connect() as con:
        return pd.read_sql_query("SELECT * FROM products ORDER BY name", con)

def transactions_df():
    with connect() as con:
        return pd.read_sql_query("""
            SELECT t.*, p.name AS product_name
            FROM transactions t JOIN products p ON p.id=t.product_id
            ORDER BY t.created_at DESC, t.id DESC
        """, con)

def reminders_df():
    with connect() as con:
        return pd.read_sql_query("""
            SELECT r.*, p.name AS product_name
            FROM reminders r JOIN products p ON p.id=r.product_id
            ORDER BY r.due_date, r.id
        """, con)

st.title("🌾 米店庫存與營運管理系統")
st.caption("管理米種、庫存、進出貨、價格、毛利與預定進出貨提醒。資料會保存在本機 rice_shop.db。")

tabs = st.tabs(["營運總覽", "商品與庫存", "新增進出貨", "價格紀錄與趨勢", "進出貨提醒", "完整紀錄"])

# Dashboard
with tabs[0]:
    p = products_df()
    t = transactions_df()
    r = reminders_df()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("米種數量", len(p))
    c2.metric("目前總庫存（公斤）", f"{p.stock.sum():,.1f}" if not p.empty else "0")
    sales = t[t.kind == "銷貨"] if not t.empty else pd.DataFrame()
    purchases = t[t.kind == "進貨"] if not t.empty else pd.DataFrame()
    c3.metric("累計銷貨收入", f"${sales.total.sum():,.0f}" if not sales.empty else "$0")
    c4.metric("累計銷貨毛利", f"${sales.profit.sum():,.0f}" if not sales.empty else "$0")

    st.subheader("庫存警示")
    if p.empty:
        st.info("請先到「商品與庫存」新增米種。")
    else:
        low = p[(p.stock <= p.alert_level) & (p.alert_level > 0)]
        if low.empty:
            st.success("目前沒有低庫存警示。")
        else:
            st.warning("以下米種已達到或低於設定的安全庫存量：")
            st.dataframe(low[["name", "stock", "alert_level", "unit"]], use_container_width=True, hide_index=True)

    st.subheader("即將到期／逾期的進出貨提醒")
    if r.empty:
        st.info("目前沒有預定進出貨提醒。")
    else:
        pending = r[r.done == 0].copy()
        if not pending.empty:
            pending["due_date"] = pd.to_datetime(pending["due_date"]).dt.date
            today = date.today()
            overdue = pending[pending.due_date < today]
            upcoming = pending[pending.due_date >= today].head(8)
            if not overdue.empty:
                st.error(f"有 {len(overdue)} 筆提醒已逾期，請至「進出貨提醒」查看。")
            if not upcoming.empty:
                st.dataframe(upcoming[["due_date", "product_name", "kind", "qty", "note"]], use_container_width=True, hide_index=True)
        else:
            st.success("所有提醒均已完成。")

# Products
with tabs[1]:
    st.subheader("新增米種")
    with st.form("new_product", clear_on_submit=True):
        name = st.text_input("米種名稱（例如：台梗九號、糙米）")
        unit = st.selectbox("庫存單位", ["公斤", "包", "台斤", "公噸"])
        alert = st.number_input("安全庫存警戒值", min_value=0.0, value=50.0, step=5.0)
        submitted = st.form_submit_button("新增米種")
        if submitted:
            if not name.strip():
                st.error("請輸入米種名稱。")
            else:
                try:
                    with connect() as con:
                        con.execute("INSERT INTO products(name,unit,alert_level) VALUES(?,?,?)",
                                    (name.strip(), unit, alert))
                    st.success("米種新增成功。")
                    st.rerun()
                except sqlite3.IntegrityError:
                    st.error("這個米種已經存在。")

    st.subheader("目前庫存")
    p = products_df()
    if p.empty:
        st.info("尚未建立商品。")
    else:
        view = p.rename(columns={"name":"米種", "unit":"單位", "stock":"目前庫存",
                                 "avg_cost":"平均進貨成本／單位", "alert_level":"安全庫存警戒值"})
        st.dataframe(view[["米種","單位","目前庫存","平均進貨成本／單位","安全庫存警戒值"]],
                     use_container_width=True, hide_index=True)
        with st.expander("調整商品安全庫存警戒值"):
            choices = {f"{row['name']}（目前 {row['stock']:g}）": int(row["id"]) for _, row in p.iterrows()}
            selected = st.selectbox("選擇米種", list(choices))
            new_alert = st.number_input("新的警戒值", min_value=0.0, value=float(p.loc[p.id == choices[selected], "alert_level"].iloc[0]))
            if st.button("更新警戒值"):
                with connect() as con:
                    con.execute("UPDATE products SET alert_level=? WHERE id=?", (new_alert, choices[selected]))
                st.success("警戒值已更新。")
                st.rerun()

# Transactions
with tabs[2]:
    st.subheader("登記進貨或銷貨")
    p = products_df()
    if p.empty:
        st.info("請先新增米種。")
    else:
        options = {row["name"]: row for _, row in p.iterrows()}
        with st.form("transaction_form", clear_on_submit=True):
            product_name = st.selectbox("米種", list(options))
            kind = st.radio("交易類型", ["進貨", "銷貨"], horizontal=True)
            qty = st.number_input(f"數量（{options[product_name]['unit']}）", min_value=0.01, value=10.0, step=1.0)
            price = st.number_input("每單位價格（元）", min_value=0.0, value=30.0, step=1.0)
            note = st.text_input("備註（供應商、客戶、單號等，可留空）")
            ok = st.form_submit_button("儲存交易")
            if ok:
                item = options[product_name]
                pid = int(item["id"])
                stock = float(item["stock"])
                avg = float(item["avg_cost"])
                total = qty * price
                cogs = profit = 0.0
                if kind == "銷貨":
                    if qty > stock:
                        st.error(f"庫存不足，目前只有 {stock:g} {item['unit']}。")
                    else:
                        cogs = qty * avg
                        profit = total - cogs
                        with connect() as con:
                            con.execute("UPDATE products SET stock=? WHERE id=?", (stock-qty, pid))
                            con.execute("""INSERT INTO transactions
                                (product_id,kind,qty,unit_price,total,cogs,profit,note,created_at)
                                VALUES(?,?,?,?,?,?,?,?,?)""",
                                (pid, kind, qty, price, total, cogs, profit, note, datetime.now().isoformat(timespec="seconds")))
                            con.execute("""INSERT INTO price_history(product_id,price_type,price,recorded_on,note)
                                VALUES(?,?,?,?,?)""", (pid, "銷售價", price, date.today().isoformat(), note))
                        st.success(f"銷貨已記錄，估算毛利 ${profit:,.0f}。")
                        st.rerun()
                else:
                    new_stock = stock + qty
                    new_avg = ((stock * avg) + total) / new_stock if new_stock else price
                    with connect() as con:
                        con.execute("UPDATE products SET stock=?, avg_cost=? WHERE id=?", (new_stock, new_avg, pid))
                        con.execute("""INSERT INTO transactions
                            (product_id,kind,qty,unit_price,total,cogs,profit,note,created_at)
                            VALUES(?,?,?,?,?,?,?,?,?)""",
                            (pid, kind, qty, price, total, 0, 0, note, datetime.now().isoformat(timespec="seconds")))
                        con.execute("""INSERT INTO price_history(product_id,price_type,price,recorded_on,note)
                            VALUES(?,?,?,?,?)""", (pid, "進貨價", price, date.today().isoformat(), note))
                    st.success("進貨已記錄，庫存與加權平均成本已更新。")
                    st.rerun()
    st.caption("毛利採移動加權平均成本估算：銷貨收入－銷貨成本；尚未扣除租金、人事、水電等營業費用。")

# Price history
with tabs[3]:
    st.subheader("新增價格紀錄")
    p = products_df()
    if p.empty:
        st.info("請先新增米種。")
    else:
        choices = {row["name"]: int(row["id"]) for _, row in p.iterrows()}
        with st.form("price_form", clear_on_submit=True):
            pn = st.selectbox("米種", list(choices), key="price_product")
            pt = st.selectbox("價格類型", ["進貨價", "銷售價"])
            pv = st.number_input("每單位價格（元）", min_value=0.0, value=30.0, step=0.5)
            pdte = st.date_input("紀錄日期", value=date.today())
            pnote = st.text_input("備註", key="price_note")
            save_price = st.form_submit_button("儲存價格")
            if save_price:
                with connect() as con:
                    con.execute("INSERT INTO price_history(product_id,price_type,price,recorded_on,note) VALUES(?,?,?,?,?)",
                                (choices[pn], pt, pv, pdte.isoformat(), pnote))
                st.success("價格紀錄已儲存。")
                st.rerun()

    with connect() as con:
        hist = pd.read_sql_query("""SELECT h.*, p.name AS product_name
            FROM price_history h JOIN products p ON p.id=h.product_id
            ORDER BY h.recorded_on""", con)
    if not hist.empty:
        st.subheader("價格變動趨勢")
        product_filter = st.selectbox("選擇要分析的米種", sorted(hist.product_name.unique()))
        type_filter = st.multiselect("價格類型", ["進貨價", "銷售價"], default=["進貨價", "銷售價"])
        chart_data = hist[(hist.product_name == product_filter) & (hist.price_type.isin(type_filter))].copy()
        if not chart_data.empty:
            chart_data["recorded_on"] = pd.to_datetime(chart_data["recorded_on"])
            fig = px.line(chart_data, x="recorded_on", y="price", color="price_type",
                          markers=True, title=f"{product_filter}價格走勢", labels={
                              "recorded_on":"日期", "price":"每單位價格（元）", "price_type":"價格類型"})
            st.plotly_chart(fig, use_container_width=True)
            for typ, group in chart_data.groupby("price_type"):
                group = group.sort_values("recorded_on")
                if len(group) >= 2:
                    first, last = float(group.price.iloc[0]), float(group.price.iloc[-1])
                    change = last - first
                    pct = change / first * 100 if first else 0
                    st.write(f"**{typ}：** 首筆 ${first:,.2f} → 最新 ${last:,.2f}，變動 {change:+,.2f} 元（{pct:+.2f}%）。")
                elif len(group) == 1:
                    st.write(f"**{typ}：** 目前只有一筆資料，累積更多紀錄後即可比較趨勢。")
        st.dataframe(hist[["recorded_on","product_name","price_type","price","note"]],
                     use_container_width=True, hide_index=True)
    else:
        st.info("尚無價格紀錄。新增進出貨時會自動留下價格，也可在上方手動補登。")

# Reminders
with tabs[4]:
    st.subheader("新增預定進出貨提醒")
    p = products_df()
    if p.empty:
        st.info("請先新增米種。")
    else:
        choices = {row["name"]: int(row["id"]) for _, row in p.iterrows()}
        with st.form("reminder_form", clear_on_submit=True):
            pn = st.selectbox("米種", list(choices), key="rem_product")
            kind = st.selectbox("提醒類型", ["預計進貨", "預計銷貨"])
            qty = st.number_input("預計數量", min_value=0.01, value=100.0, step=5.0)
            due = st.date_input("預定日期", value=date.today())
            note = st.text_input("備註（供應商／客戶／聯絡事項）", key="rem_note")
            save = st.form_submit_button("新增提醒")
            if save:
                with connect() as con:
                    con.execute("INSERT INTO reminders(product_id,kind,qty,due_date,note) VALUES(?,?,?,?,?)",
                                (choices[pn], kind, qty, due.isoformat(), note))
                st.success("提醒已新增。")
                st.rerun()
    r = reminders_df()
    if not r.empty:
        st.subheader("提醒清單")
        for _, row in r.iterrows():
            due_date = date.fromisoformat(row["due_date"])
            status = "已完成" if row["done"] else ("已逾期" if due_date < date.today() else "待處理")
            left, mid, right = st.columns([5, 2, 1])
            left.write(f"**{row['product_name']}｜{row['kind']} {row['qty']:g}**")
            left.caption(f"{due_date}｜{row['note'] or '無備註'}｜{status}")
            if not row["done"] and right.button("標記完成", key=f"done_{row['id']}"):
                with connect() as con:
                    con.execute("UPDATE reminders SET done=1 WHERE id=?", (int(row["id"]),))
                st.rerun()
            if row["done"]:
                mid.caption("✓ 完成")
    else:
        st.info("目前沒有提醒。")

# Records
with tabs[5]:
    st.subheader("進出貨紀錄")
    t = transactions_df()
    if t.empty:
        st.info("尚無交易紀錄。")
    else:
        st.dataframe(t[["created_at","product_name","kind","qty","unit_price","total","cogs","profit","note"]]
                     .rename(columns={"created_at":"時間","product_name":"米種","kind":"類型","qty":"數量",
                                      "unit_price":"單價","total":"交易金額","cogs":"銷貨成本","profit":"毛利","note":"備註"}),
                     use_container_width=True, hide_index=True)
        st.download_button("下載交易紀錄 CSV", t.to_csv(index=False).encode("utf-8-sig"),
                           file_name="米店交易紀錄.csv", mime="text/csv")
