import streamlit as st
import pandas as pd
import sqlite3
import os
import io
from datetime import datetime, date
import plotly.express as px
import plotly.graph_objects as go

# ─── Page Config ───────────────────────────────────────────────
st.set_page_config(
    page_title="نظام إدارة متجر ناصر",
    page_icon="🏪",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── RTL + Custom CSS ──────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;900&display=swap');

* { font-family: 'Cairo', sans-serif !important; direction: rtl; }

html, body, [class*="css"] {
    font-family: 'Cairo', sans-serif !important;
    direction: rtl;
    background: #f0f2f6;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%);
    direction: rtl;
}
[data-testid="stSidebar"] * { color: #e0e0e0 !important; direction: rtl; }
[data-testid="stSidebar"] .stRadio label {
    font-size: 16px !important;
    padding: 8px 12px;
    border-radius: 8px;
    transition: all 0.2s;
}
[data-testid="stSidebar"] .stRadio label:hover { background: rgba(255,255,255,0.1); }

/* Metric Cards */
.metric-card {
    background: white;
    border-radius: 16px;
    padding: 24px;
    text-align: center;
    box-shadow: 0 4px 20px rgba(0,0,0,0.08);
    border-right: 5px solid;
    margin-bottom: 16px;
    transition: transform 0.2s;
}
.metric-card:hover { transform: translateY(-3px); }
.metric-card .value {
    font-size: 32px;
    font-weight: 900;
    margin: 8px 0;
}
.metric-card .label {
    font-size: 14px;
    color: #666;
    font-weight: 600;
}
.metric-card .icon { font-size: 36px; }

.card-green  { border-color: #00c853; }
.card-blue   { border-color: #2979ff; }
.card-orange { border-color: #ff6d00; }
.card-red    { border-color: #d50000; }
.card-purple { border-color: #aa00ff; }

.card-green  .value { color: #00c853; }
.card-blue   .value { color: #2979ff; }
.card-orange .value { color: #ff6d00; }
.card-red    .value { color: #d50000; }
.card-purple .value { color: #aa00ff; }

/* Section header */
.section-header {
    background: linear-gradient(135deg, #1a1a2e, #0f3460);
    color: white !important;
    padding: 16px 24px;
    border-radius: 12px;
    margin-bottom: 24px;
    font-size: 22px;
    font-weight: 700;
}

/* Table */
.dataframe { direction: rtl !important; }
thead th { background: #1a1a2e !important; color: white !important; text-align: right !important; }
tbody tr:nth-child(even) { background: #f8f9fa !important; }

/* Buttons */
.stButton > button {
    background: linear-gradient(135deg, #1a1a2e, #0f3460) !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    padding: 10px 24px !important;
    font-family: 'Cairo', sans-serif !important;
    font-size: 15px !important;
    font-weight: 600 !important;
    width: 100%;
    transition: all 0.2s !important;
}
.stButton > button:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 6px 20px rgba(0,0,0,0.3) !important;
}

/* Inputs */
.stNumberInput input, .stTextInput input, .stSelectbox select {
    text-align: right !important;
    direction: rtl !important;
    font-family: 'Cairo', sans-serif !important;
}

/* Alert boxes */
.stSuccess, .stError, .stWarning, .stInfo {
    direction: rtl !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
}

/* Logo area */
.logo-box {
    text-align: center;
    padding: 20px 10px 10px;
    border-bottom: 1px solid rgba(255,255,255,0.15);
    margin-bottom: 16px;
}
.logo-box .shop-name { font-size: 22px; font-weight: 900; color: #fff; }
.logo-box .shop-sub  { font-size: 12px; color: #aaa; }

.profit-positive { color: #00c853; font-weight: 700; }
.profit-negative { color: #d50000; font-weight: 700; }

.stTabs [data-baseweb="tab"] {
    font-family: 'Cairo', sans-serif !important;
    font-size: 15px !important;
    font-weight: 600 !important;
}
</style>
""", unsafe_allow_html=True)

# ─── Database ──────────────────────────────────────────────────
DB_PATH = "data/nasor_shop.db"
os.makedirs("data", exist_ok=True)

def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

def init_db():
    conn = get_conn()
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS daily_sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sale_date TEXT NOT NULL,
        total_sales REAL DEFAULT 0,
        notes TEXT,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS inventory (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_name TEXT NOT NULL,
        quantity REAL DEFAULT 0,
        unit_price REAL DEFAULT 0,
        cost_price REAL DEFAULT 0,
        updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        expense_date TEXT NOT NULL,
        category TEXT,
        amount REAL DEFAULT 0,
        description TEXT,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS product_sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sale_date TEXT NOT NULL,
        product_name TEXT,
        qty_sold REAL DEFAULT 0,
        unit_price REAL DEFAULT 0,
        total_amount REAL DEFAULT 0,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    conn.commit()
    conn.close()

init_db()

# ─── Load Excel Data ───────────────────────────────────────────
@st.cache_data
def load_march_data():
    try:
        xl = pd.read_excel("data/nasor_march_Pro.xlsx", sheet_name=None)
        # Summary sheet
        summary_df = xl.get("تحليل الشهر", pd.DataFrame())
        
        # Daily sales from summary (rows 3+, col 0 = day, col 1 = sales)
        daily = []
        if not summary_df.empty:
            for i in range(3, min(34, len(summary_df))):
                row = summary_df.iloc[i]
                day_label = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
                sales_val = row.iloc[1] if pd.notna(row.iloc[1]) else 0
                if "يوم" in day_label and isinstance(sales_val, (int, float)):
                    try:
                        day_num = int(''.join(filter(str.isdigit, day_label)))
                        daily.append({"اليوم": day_num, "المبيعات": float(sales_val)})
                    except:
                        pass
        
        # Product sales from summary (rows 3+, col 3 = product, col 4 = qty, col 5 = income)
        products = []
        if not summary_df.empty:
            for i in range(3, len(summary_df)):
                row = summary_df.iloc[i]
                prod = row.iloc[3] if pd.notna(row.iloc[3]) else None
                qty  = row.iloc[4] if pd.notna(row.iloc[4]) else 0
                inc  = row.iloc[5] if pd.notna(row.iloc[5]) else 0
                if prod and str(prod) not in ["0", "nan", "اسم الصنف"] and isinstance(qty, (int, float)) and float(qty) > 0:
                    products.append({"المنتج": str(prod), "الكمية": float(qty), "الإيراد": float(inc)})
        
        # Sheet 1 = day 1 inventory
        inv_df = xl.get("1", pd.DataFrame())
        inventory = []
        if not inv_df.empty:
            for _, row in inv_df.iterrows():
                name = row.iloc[0]
                if pd.notna(name) and str(name) not in ["0", "nan", "اسم الصنف"]:
                    inventory.append({
                        "المنتج": str(name),
                        "الكمية_الابتدائية": float(row.iloc[1]) if pd.notna(row.iloc[1]) else 0,
                        "الكمية_المباعة": float(row.iloc[4]) if pd.notna(row.iloc[4]) else 0,
                        "سعر_البيع": float(row.iloc[5]) if pd.notna(row.iloc[5]) else 0,
                        "الإيراد": float(row.iloc[6]) if pd.notna(row.iloc[6]) else 0,
                    })
        
        total_sales = float(summary_df.iloc[0, 0]) if not summary_df.empty and pd.notna(summary_df.iloc[0, 0]) else 0
        
        return {
            "daily": pd.DataFrame(daily),
            "products": pd.DataFrame(products),
            "inventory": pd.DataFrame(inventory),
            "total_sales": total_sales,
        }
    except Exception as e:
        return {"daily": pd.DataFrame(), "products": pd.DataFrame(), "inventory": pd.DataFrame(), "total_sales": 0}

@st.cache_data
def load_profit_loss():
    try:
        xl = pd.read_excel("data/nasor_Profit_Loss.xlsx", sheet_name="حساب الأرباح والخسائر", header=None)
        total_purchases = float(xl.iloc[0, 2]) if pd.notna(xl.iloc[0, 2]) else 0
        total_sales_pl  = float(xl.iloc[0, 6]) if pd.notna(xl.iloc[0, 6]) else 0
        net_profit      = float(xl.iloc[0, 6]) if pd.notna(xl.iloc[0, 6]) else 0

        items = []
        for i in range(3, len(xl)):
            row = xl.iloc[i]
            name = row.iloc[0]
            if pd.notna(name) and str(name) not in ["0", "nan"]:
                qty_bought  = float(row.iloc[1]) if pd.notna(row.iloc[1]) else 0
                cost_unit   = float(row.iloc[2]) if pd.notna(row.iloc[2]) else 0
                total_cost  = float(row.iloc[3]) if pd.notna(row.iloc[3]) else 0
                qty_sold    = float(row.iloc[4]) if pd.notna(row.iloc[4]) else 0
                total_rev   = float(row.iloc[5]) if pd.notna(row.iloc[5]) else 0
                cogs        = float(row.iloc[6]) if pd.notna(row.iloc[6]) else 0
                profit      = float(row.iloc[7]) if pd.notna(row.iloc[7]) else 0
                if qty_bought > 0 or qty_sold > 0:
                    items.append({
                        "المنتج": str(name),
                        "الكمية_المشتراة": qty_bought,
                        "تكلفة_الوحدة": cost_unit,
                        "إجمالي_التكلفة": total_cost,
                        "الكمية_المباعة": qty_sold,
                        "إجمالي_الإيراد": total_rev,
                        "تكلفة_البضاعة_المباعة": cogs,
                        "صافي_الربح": profit,
                    })
        return {
            "total_purchases": total_purchases,
            "total_sales": total_sales_pl,
            "net_profit": net_profit,
            "items": pd.DataFrame(items),
        }
    except Exception as e:
        return {"total_purchases": 0, "total_sales": 0, "net_profit": 0, "items": pd.DataFrame()}

# ─── Helper ────────────────────────────────────────────────────
def fmt(n): return f"{n:,.0f}"
def get_db_sales():
    conn = get_conn()
    df = pd.read_sql("SELECT * FROM daily_sales ORDER BY sale_date DESC", conn)
    conn.close()
    return df
def get_db_inventory():
    conn = get_conn()
    df = pd.read_sql("SELECT * FROM inventory ORDER BY product_name", conn)
    conn.close()
    return df
def get_db_expenses():
    conn = get_conn()
    df = pd.read_sql("SELECT * FROM expenses ORDER BY expense_date DESC", conn)
    conn.close()
    return df
def get_product_sales():
    conn = get_conn()
    df = pd.read_sql("SELECT * FROM product_sales ORDER BY sale_date DESC", conn)
    conn.close()
    return df

# ─── Sidebar ───────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div class="logo-box">
        <div style="font-size:48px">🏪</div>
        <div class="shop-name">متجر ناصر</div>
        <div class="shop-sub">نظام إدارة متكامل</div>
    </div>
    """, unsafe_allow_html=True)

    page = st.radio("القائمة الرئيسية", [
        "🏠 لوحة التحكم",
        "📊 تحليل مارس",
        "➕ إدخال يومي",
        "📦 المخزون",
        "💰 المصروفات",
        "📈 التقارير المالية",
        "📥 تصدير البيانات",
    ], label_visibility="collapsed")

    st.markdown("---")
    now = datetime.now()
    st.markdown(f"<div style='text-align:center;color:#aaa;font-size:12px'>📅 {now.strftime('%Y-%m-%d')}<br>🕐 {now.strftime('%H:%M')}</div>", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════
# PAGE: DASHBOARD
# ══════════════════════════════════════════════════════════════
if page == "🏠 لوحة التحكم":
    march = load_march_data()
    pl    = load_profit_loss()

    st.markdown('<div class="section-header">🏠 لوحة التحكم — نظرة عامة</div>', unsafe_allow_html=True)

    total_sales   = march["total_sales"]
    db_sales_df   = get_db_sales()
    db_total      = db_sales_df["total_sales"].sum() if not db_sales_df.empty else 0
    grand_sales   = total_sales + db_total

    db_exp_df  = get_db_expenses()
    total_exp  = db_exp_df["amount"].sum() if not db_exp_df.empty else 0
    net_profit = pl["net_profit"]

    inv_df = get_db_inventory()
    inv_count = len(inv_df) if not inv_df.empty else len(march["inventory"])

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f"""<div class="metric-card card-blue">
            <div class="icon">💰</div>
            <div class="value">{fmt(grand_sales)}</div>
            <div class="label">إجمالي المبيعات (ج.م)</div>
        </div>""", unsafe_allow_html=True)
    with c2:
        color = "card-green" if net_profit >= 0 else "card-red"
        st.markdown(f"""<div class="metric-card {color}">
            <div class="icon">📈</div>
            <div class="value">{fmt(net_profit)}</div>
            <div class="label">صافي الربح (ج.م)</div>
        </div>""", unsafe_allow_html=True)
    with c3:
        st.markdown(f"""<div class="metric-card card-orange">
            <div class="icon">🧾</div>
            <div class="value">{fmt(total_exp)}</div>
            <div class="label">إجمالي المصروفات (ج.م)</div>
        </div>""", unsafe_allow_html=True)
    with c4:
        st.markdown(f"""<div class="metric-card card-purple">
            <div class="icon">📦</div>
            <div class="value">{inv_count}</div>
            <div class="label">عدد المنتجات في المخزون</div>
        </div>""", unsafe_allow_html=True)

    st.markdown("---")
    col_left, col_right = st.columns([3, 2])

    with col_left:
        st.subheader("📅 مبيعات مارس - يوم بيوم")
        daily_df = march["daily"]
        if not daily_df.empty:
            active = daily_df[daily_df["المبيعات"] > 0]
            fig = px.bar(
                active, x="اليوم", y="المبيعات",
                color="المبيعات", color_continuous_scale="Blues",
                labels={"اليوم": "اليوم", "المبيعات": "المبيعات (ج.م)"},
                text="المبيعات",
            )
            fig.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
            fig.update_layout(
                plot_bgcolor='white', paper_bgcolor='white',
                font_family="Cairo", height=360,
                showlegend=False, coloraxis_showscale=False,
                xaxis_title="اليوم", yaxis_title="المبيعات (ج.م)"
            )
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("لا تتوفر بيانات يومية")

    with col_right:
        st.subheader("🏆 أفضل المنتجات مبيعاً")
        prod_df = march["products"]
        if not prod_df.empty:
            top = prod_df.nlargest(8, "الإيراد")
            fig2 = px.bar(
                top, x="الإيراد", y="المنتج",
                orientation='h', color="الإيراد",
                color_continuous_scale="Greens",
                text="الإيراد",
            )
            fig2.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
            fig2.update_layout(
                plot_bgcolor='white', paper_bgcolor='white',
                font_family="Cairo", height=360,
                showlegend=False, coloraxis_showscale=False,
                xaxis_title="الإيراد (ج.م)", yaxis_title=""
            )
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("لا تتوفر بيانات منتجات")

    # Recent DB sales
    if not db_sales_df.empty:
        st.subheader("🕐 آخر المبيعات المُدخلة")
        display = db_sales_df.head(5)[["sale_date", "total_sales", "notes"]].copy()
        display.columns = ["التاريخ", "المبيعات (ج.م)", "ملاحظات"]
        st.dataframe(display, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════
# PAGE: MARCH ANALYSIS
# ══════════════════════════════════════════════════════════════
elif page == "📊 تحليل مارس":
    march = load_march_data()
    pl    = load_profit_loss()

    st.markdown('<div class="section-header">📊 تحليل شهر مارس التفصيلي</div>', unsafe_allow_html=True)

    # KPIs
    total_sales = march["total_sales"]
    prod_df     = march["products"]
    items_pl    = pl["items"]

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown(f"""<div class="metric-card card-blue">
            <div class="icon">💰</div>
            <div class="value">{fmt(total_sales)}</div>
            <div class="label">إجمالي مبيعات مارس (ج.م)</div>
        </div>""", unsafe_allow_html=True)
    with c2:
        total_cogs = items_pl["تكلفة_البضاعة_المباعة"].sum() if not items_pl.empty else 0
        st.markdown(f"""<div class="metric-card card-orange">
            <div class="icon">🛒</div>
            <div class="value">{fmt(total_cogs)}</div>
            <div class="label">تكلفة البضاعة المباعة (ج.م)</div>
        </div>""", unsafe_allow_html=True)
    with c3:
        net = items_pl["صافي_الربح"].sum() if not items_pl.empty else pl["net_profit"]
        color = "card-green" if net >= 0 else "card-red"
        st.markdown(f"""<div class="metric-card {color}">
            <div class="icon">📈</div>
            <div class="value">{fmt(net)}</div>
            <div class="label">صافي الربح (ج.م)</div>
        </div>""", unsafe_allow_html=True)

    tab1, tab2, tab3 = st.tabs(["📊 مبيعات المنتجات", "💹 الأرباح والخسائر", "📦 جرد اليوم الأول"])

    with tab1:
        if not prod_df.empty:
            col1, col2 = st.columns(2)
            with col1:
                fig = px.pie(prod_df, values="الإيراد", names="المنتج",
                             title="توزيع الإيرادات حسب المنتج", hole=0.4)
                fig.update_layout(font_family="Cairo", height=400)
                st.plotly_chart(fig, use_container_width=True)
            with col2:
                fig2 = px.bar(prod_df.sort_values("الكمية", ascending=False),
                              x="المنتج", y="الكمية",
                              title="الكميات المباعة حسب المنتج",
                              color="الكمية", color_continuous_scale="Blues")
                fig2.update_layout(font_family="Cairo", height=400, showlegend=False, coloraxis_showscale=False)
                st.plotly_chart(fig2, use_container_width=True)

            st.subheader("📋 جدول مبيعات المنتجات")
            display = prod_df.copy()
            display["الإيراد"] = display["الإيراد"].apply(lambda x: f"{x:,.0f} ج.م")
            st.dataframe(display, use_container_width=True, hide_index=True)

    with tab2:
        if not items_pl.empty:
            fig3 = px.bar(items_pl.sort_values("صافي_الربح", ascending=True),
                          x="صافي_الربح", y="المنتج", orientation='h',
                          title="صافي الربح لكل منتج",
                          color="صافي_الربح",
                          color_continuous_scale=["#d50000", "#ff6d00", "#00c853"])
            fig3.update_layout(font_family="Cairo", height=500, coloraxis_showscale=False)
            st.plotly_chart(fig3, use_container_width=True)

            st.subheader("📋 جدول الأرباح والخسائر التفصيلي")
            display2 = items_pl.copy()
            for col in ["إجمالي_التكلفة", "إجمالي_الإيراد", "تكلفة_البضاعة_المباعة", "صافي_الربح"]:
                if col in display2.columns:
                    display2[col] = display2[col].apply(lambda x: f"{x:,.0f} ج.م")
            display2.columns = ["المنتج", "الكمية المشتراة", "تكلفة الوحدة", "إجمالي التكلفة",
                                 "الكمية المباعة", "إجمالي الإيراد", "تكلفة البضاعة المباعة", "صافي الربح"]
            st.dataframe(display2, use_container_width=True, hide_index=True)

    with tab3:
        inv_df = march["inventory"]
        if not inv_df.empty:
            inv_display = inv_df.copy()
            inv_display["الإيراد"] = inv_display["الإيراد"].apply(lambda x: f"{x:,.0f} ج.م")
            inv_display["سعر_البيع"] = inv_display["سعر_البيع"].apply(lambda x: f"{x:,.0f} ج.م")
            inv_display.columns = ["المنتج", "الكمية الابتدائية", "الكمية المباعة", "سعر البيع", "الإيراد"]
            st.dataframe(inv_display, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════
# PAGE: DAILY ENTRY
# ══════════════════════════════════════════════════════════════
elif page == "➕ إدخال يومي":
    st.markdown('<div class="section-header">➕ إدخال المبيعات اليومية</div>', unsafe_allow_html=True)

    march = load_march_data()
    products_list = []
    if not march["inventory"].empty:
        products_list = march["inventory"]["المنتج"].tolist()

    tab1, tab2 = st.tabs(["💰 إجمالي اليوم", "📦 مبيعات تفصيلية"])

    with tab1:
        with st.form("daily_form"):
            col1, col2 = st.columns(2)
            with col1:
                sale_date  = st.date_input("📅 التاريخ", value=date.today())
            with col2:
                total_amt  = st.number_input("💰 إجمالي المبيعات (ج.م)", min_value=0.0, step=100.0, format="%.0f")
            notes = st.text_input("📝 ملاحظات")
            submitted = st.form_submit_button("✅ حفظ المبيعات")
            if submitted:
                conn = get_conn()
                conn.execute("INSERT INTO daily_sales (sale_date, total_sales, notes) VALUES (?,?,?)",
                             (str(sale_date), total_amt, notes))
                conn.commit(); conn.close()
                st.success(f"✅ تم حفظ مبيعات {sale_date} بقيمة {fmt(total_amt)} ج.م")
                st.rerun()

        st.subheader("📋 سجل المبيعات اليومية")
        df = get_db_sales()
        if not df.empty:
            total_sum = df["total_sales"].sum()
            st.info(f"📊 إجمالي كل المبيعات المدخلة: **{fmt(total_sum)} ج.م**")
            display = df[["sale_date", "total_sales", "notes"]].copy()
            display.columns = ["التاريخ", "المبيعات (ج.م)", "ملاحظات"]
            st.dataframe(display, use_container_width=True, hide_index=True)
        else:
            st.info("لا توجد بيانات مدخلة بعد")

    with tab2:
        with st.form("product_sale_form"):
            c1, c2 = st.columns(2)
            with c1:
                ps_date = st.date_input("📅 التاريخ", value=date.today(), key="ps_date")
                ps_product = st.selectbox("📦 المنتج", options=["-- اختر --"] + products_list)
            with c2:
                ps_qty   = st.number_input("الكمية", min_value=0.0, step=0.5, format="%.1f")
                ps_price = st.number_input("سعر الوحدة (ج.م)", min_value=0.0, step=100.0, format="%.0f")
            ps_total = ps_qty * ps_price
            st.info(f"💰 الإجمالي: {fmt(ps_total)} ج.م")
            ps_submit = st.form_submit_button("✅ إضافة")
            if ps_submit and ps_product != "-- اختر --" and ps_qty > 0:
                conn = get_conn()
                conn.execute("""INSERT INTO product_sales (sale_date, product_name, qty_sold, unit_price, total_amount)
                                VALUES (?,?,?,?,?)""",
                             (str(ps_date), ps_product, ps_qty, ps_price, ps_total))
                conn.commit(); conn.close()
                st.success(f"✅ تمت إضافة بيع {ps_product}")
                st.rerun()

        ps_df = get_product_sales()
        if not ps_df.empty:
            st.subheader("📋 سجل مبيعات المنتجات")
            display = ps_df[["sale_date", "product_name", "qty_sold", "unit_price", "total_amount"]].copy()
            display.columns = ["التاريخ", "المنتج", "الكمية", "سعر الوحدة", "الإجمالي"]
            st.dataframe(display, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════
# PAGE: INVENTORY
# ══════════════════════════════════════════════════════════════
elif page == "📦 المخزون":
    st.markdown('<div class="section-header">📦 إدارة المخزون</div>', unsafe_allow_html=True)

    march = load_march_data()
    inv_march = march["inventory"]

    tab1, tab2 = st.tabs(["📊 مخزون مارس", "🆕 إضافة / تعديل"])

    with tab1:
        if not inv_march.empty:
            low_stock = inv_march[inv_march["الكمية_الابتدائية"] <= 2]
            if not low_stock.empty:
                st.warning(f"⚠️ {len(low_stock)} منتجات بكمية منخفضة!")

            c1, c2, c3 = st.columns(3)
            with c1:
                st.markdown(f"""<div class="metric-card card-blue">
                    <div class="icon">📦</div>
                    <div class="value">{len(inv_march)}</div>
                    <div class="label">إجمالي المنتجات</div>
                </div>""", unsafe_allow_html=True)
            with c2:
                st.markdown(f"""<div class="metric-card card-green">
                    <div class="icon">✅</div>
                    <div class="value">{len(inv_march[inv_march['الكمية_الابتدائية'] > 0])}</div>
                    <div class="label">منتجات متوفرة</div>
                </div>""", unsafe_allow_html=True)
            with c3:
                st.markdown(f"""<div class="metric-card card-red">
                    <div class="icon">⚠️</div>
                    <div class="value">{len(low_stock)}</div>
                    <div class="label">كمية منخفضة</div>
                </div>""", unsafe_allow_html=True)

            fig = px.bar(inv_march.sort_values("الكمية_الابتدائية", ascending=False),
                         x="المنتج", y="الكمية_الابتدائية",
                         title="الكميات المتاحة لكل منتج",
                         color="الكمية_الابتدائية", color_continuous_scale="Blues")
            fig.update_layout(font_family="Cairo", height=400, showlegend=False, coloraxis_showscale=False)
            st.plotly_chart(fig, use_container_width=True)

            st.subheader("📋 جدول المخزون التفصيلي")
            disp = inv_march.copy()
            disp["سعر_البيع"] = disp["سعر_البيع"].apply(lambda x: f"{x:,.0f} ج.م")
            disp["الإيراد"]   = disp["الإيراد"].apply(lambda x: f"{x:,.0f} ج.م")
            disp.columns = ["المنتج", "الكمية الابتدائية", "الكمية المباعة", "سعر البيع", "الإيراد"]
            st.dataframe(disp, use_container_width=True, hide_index=True)

    with tab2:
        with st.form("inv_form"):
            c1, c2, c3 = st.columns(3)
            with c1: inv_name  = st.text_input("📦 اسم المنتج")
            with c2: inv_qty   = st.number_input("الكمية", min_value=0.0, step=0.5, format="%.1f")
            with c3: inv_price = st.number_input("سعر البيع (ج.م)", min_value=0.0, step=100.0, format="%.0f")
            inv_cost = st.number_input("تكلفة الشراء (ج.م)", min_value=0.0, step=100.0, format="%.0f")
            inv_sub  = st.form_submit_button("✅ إضافة للمخزون")
            if inv_sub and inv_name:
                conn = get_conn()
                conn.execute("""INSERT INTO inventory (product_name, quantity, unit_price, cost_price, updated_at)
                                VALUES (?,?,?,?,?)""",
                             (inv_name, inv_qty, inv_price, inv_cost, str(datetime.now())))
                conn.commit(); conn.close()
                st.success(f"✅ تمت إضافة {inv_name}")
                st.rerun()

        db_inv = get_db_inventory()
        if not db_inv.empty:
            st.subheader("📋 المخزون المُضاف يدوياً")
            disp2 = db_inv[["product_name", "quantity", "unit_price", "cost_price", "updated_at"]].copy()
            disp2.columns = ["المنتج", "الكمية", "سعر البيع", "تكلفة الشراء", "تاريخ التحديث"]
            st.dataframe(disp2, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════
# PAGE: EXPENSES
# ══════════════════════════════════════════════════════════════
elif page == "💰 المصروفات":
    st.markdown('<div class="section-header">💰 إدارة المصروفات</div>', unsafe_allow_html=True)

    categories = ["إيجار", "رواتب", "كهرباء وماء", "مصاريف توصيل", "مصاريف تشغيلية", "أخرى"]

    with st.form("exp_form"):
        c1, c2 = st.columns(2)
        with c1:
            exp_date = st.date_input("📅 التاريخ", value=date.today())
            exp_cat  = st.selectbox("📂 الفئة", options=categories)
        with c2:
            exp_amount = st.number_input("💰 المبلغ (ج.م)", min_value=0.0, step=50.0, format="%.0f")
            exp_desc   = st.text_input("📝 الوصف")
        exp_sub = st.form_submit_button("✅ إضافة مصروف")
        if exp_sub and exp_amount > 0:
            conn = get_conn()
            conn.execute("INSERT INTO expenses (expense_date, category, amount, description) VALUES (?,?,?,?)",
                         (str(exp_date), exp_cat, exp_amount, exp_desc))
            conn.commit(); conn.close()
            st.success(f"✅ تمت إضافة مصروف {exp_cat} بقيمة {fmt(exp_amount)} ج.م")
            st.rerun()

    df = get_db_expenses()
    if not df.empty:
        total = df["amount"].sum()
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(f"""<div class="metric-card card-red">
                <div class="icon">🧾</div>
                <div class="value">{fmt(total)}</div>
                <div class="label">إجمالي المصروفات (ج.م)</div>
            </div>""", unsafe_allow_html=True)
        with c2:
            top_cat = df.groupby("category")["amount"].sum().idxmax()
            st.markdown(f"""<div class="metric-card card-orange">
                <div class="icon">📂</div>
                <div class="value" style="font-size:20px">{top_cat}</div>
                <div class="label">أعلى فئة مصاريف</div>
            </div>""", unsafe_allow_html=True)
        with c3:
            avg = df["amount"].mean()
            st.markdown(f"""<div class="metric-card card-purple">
                <div class="icon">📊</div>
                <div class="value">{fmt(avg)}</div>
                <div class="label">متوسط المصروف (ج.م)</div>
            </div>""", unsafe_allow_html=True)

        col1, col2 = st.columns(2)
        with col1:
            cat_sum = df.groupby("category")["amount"].sum().reset_index()
            fig = px.pie(cat_sum, values="amount", names="category",
                         title="توزيع المصروفات حسب الفئة", hole=0.4)
            fig.update_layout(font_family="Cairo", height=350)
            st.plotly_chart(fig, use_container_width=True)

        with col2:
            daily_exp = df.groupby("expense_date")["amount"].sum().reset_index()
            fig2 = px.line(daily_exp, x="expense_date", y="amount",
                           title="المصروفات عبر الزمن", markers=True)
            fig2.update_layout(font_family="Cairo", height=350)
            st.plotly_chart(fig2, use_container_width=True)

        st.subheader("📋 سجل المصروفات")
        disp = df[["expense_date", "category", "amount", "description"]].copy()
        disp.columns = ["التاريخ", "الفئة", "المبلغ (ج.م)", "الوصف"]
        st.dataframe(disp, use_container_width=True, hide_index=True)

        if st.button("🗑️ مسح كل المصروفات", type="secondary"):
            conn = get_conn()
            conn.execute("DELETE FROM expenses")
            conn.commit(); conn.close()
            st.rerun()
    else:
        st.info("لم تُضف أي مصروفات بعد")

# ══════════════════════════════════════════════════════════════
# PAGE: FINANCIAL ANALYSIS
# ══════════════════════════════════════════════════════════════
elif page == "📈 التقارير المالية":
    st.markdown('<div class="section-header">📈 التقارير المالية</div>', unsafe_allow_html=True)

    march = load_march_data()
    pl    = load_profit_loss()
    items = pl["items"]

    db_sales = get_db_sales()
    db_exp   = get_db_expenses()

    march_sales = march["total_sales"]
    extra_sales = db_sales["total_sales"].sum() if not db_sales.empty else 0
    total_sales = march_sales + extra_sales
    total_exp   = db_exp["amount"].sum() if not db_exp.empty else 0
    total_cogs  = items["تكلفة_البضاعة_المباعة"].sum() if not items.empty else 0
    gross_profit = total_sales - total_cogs
    net_profit   = gross_profit - total_exp
    margin       = (gross_profit / total_sales * 100) if total_sales > 0 else 0

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f"""<div class="metric-card card-blue">
            <div class="icon">💰</div>
            <div class="value">{fmt(total_sales)}</div>
            <div class="label">إجمالي الإيرادات</div>
        </div>""", unsafe_allow_html=True)
    with c2:
        st.markdown(f"""<div class="metric-card card-orange">
            <div class="icon">🛒</div>
            <div class="value">{fmt(total_cogs)}</div>
            <div class="label">تكلفة البضاعة المباعة</div>
        </div>""", unsafe_allow_html=True)
    with c3:
        gc = "card-green" if gross_profit >= 0 else "card-red"
        st.markdown(f"""<div class="metric-card {gc}">
            <div class="icon">📊</div>
            <div class="value">{fmt(gross_profit)}</div>
            <div class="label">إجمالي الربح</div>
        </div>""", unsafe_allow_html=True)
    with c4:
        nc = "card-green" if net_profit >= 0 else "card-red"
        st.markdown(f"""<div class="metric-card {nc}">
            <div class="icon">🏆</div>
            <div class="value">{fmt(net_profit)}</div>
            <div class="label">صافي الربح</div>
        </div>""", unsafe_allow_html=True)

    st.markdown("---")
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("📊 قائمة الدخل المُبسطة")
        income_data = {
            "البند": ["إجمالي الإيرادات", "تكلفة البضاعة المباعة", "إجمالي الربح", "المصروفات التشغيلية", "صافي الربح"],
            "المبلغ (ج.م)": [total_sales, -total_cogs, gross_profit, -total_exp, net_profit]
        }
        inc_df = pd.DataFrame(income_data)

        def color_row(val):
            if val < 0: return 'color: #d50000; font-weight: bold'
            elif val > 0: return 'color: #00c853; font-weight: bold'
            return ''

        styled = inc_df.style.applymap(color_row, subset=["المبلغ (ج.م)"])
        st.dataframe(styled, use_container_width=True, hide_index=True)

    with col2:
        st.subheader("📉 تحليل الربحية")
        fig = go.Figure(go.Waterfall(
            name="تحليل", orientation="v",
            measure=["absolute", "relative", "total", "relative", "total"],
            x=["الإيرادات", "(-) تكلفة البضاعة", "إجمالي الربح", "(-) المصروفات", "صافي الربح"],
            y=[total_sales, -total_cogs, 0, -total_exp, 0],
            connector={"line": {"color": "rgb(63, 63, 63)"}},
            increasing={"marker": {"color": "#00c853"}},
            decreasing={"marker": {"color": "#d50000"}},
            totals={"marker": {"color": "#2979ff"}},
        ))
        fig.update_layout(font_family="Cairo", height=380, plot_bgcolor="white", paper_bgcolor="white")
        st.plotly_chart(fig, use_container_width=True)

    if not items.empty:
        st.subheader("🏆 أفضل وأسوأ المنتجات ربحية")
        col1, col2 = st.columns(2)
        with col1:
            top5 = items.nlargest(5, "صافي_الربح")[["المنتج", "صافي_الربح"]]
            fig = px.bar(top5, x="المنتج", y="صافي_الربح", title="أفضل 5 منتجات",
                         color_discrete_sequence=["#00c853"])
            fig.update_layout(font_family="Cairo", height=300)
            st.plotly_chart(fig, use_container_width=True)
        with col2:
            bot5 = items.nsmallest(5, "صافي_الربح")[["المنتج", "صافي_الربح"]]
            fig2 = px.bar(bot5, x="المنتج", y="صافي_الربح", title="أقل 5 منتجات",
                          color_discrete_sequence=["#d50000"])
            fig2.update_layout(font_family="Cairo", height=300)
            st.plotly_chart(fig2, use_container_width=True)

# ══════════════════════════════════════════════════════════════
# PAGE: EXPORT
# ══════════════════════════════════════════════════════════════
elif page == "📥 تصدير البيانات":
    st.markdown('<div class="section-header">📥 تصدير التقارير إلى Excel</div>', unsafe_allow_html=True)

    march = load_march_data()
    pl    = load_profit_loss()

    def to_excel_bytes(frames_dict):
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            for sheet_name, df in frames_dict.items():
                if not df.empty:
                    df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        return output.getvalue()

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("📊 تقرير مارس الكامل")
        if st.button("⬇️ تحميل تقرير مارس"):
            data = {
                "مبيعات يومية": march["daily"],
                "مبيعات المنتجات": march["products"],
                "جرد اليوم الأول": march["inventory"],
                "الأرباح والخسائر": pl["items"],
            }
            excel_bytes = to_excel_bytes(data)
            st.download_button("📥 اضغط للتنزيل", data=excel_bytes,
                               file_name="تقرير_مارس.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with col2:
        st.subheader("💰 تقرير المصروفات والمبيعات")
        if st.button("⬇️ تحميل تقرير العمليات"):
            data = {
                "المبيعات اليومية": get_db_sales(),
                "مبيعات المنتجات": get_product_sales(),
                "المصروفات": get_db_expenses(),
                "المخزون": get_db_inventory(),
            }
            excel_bytes = to_excel_bytes(data)
            st.download_button("📥 اضغط للتنزيل", data=excel_bytes,
                               file_name="تقرير_العمليات.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.markdown("---")
    st.subheader("📋 معاينة البيانات قبل التصدير")
    preview = st.selectbox("اختر جدولاً للمعاينة",
                           ["مبيعات يومية مارس", "مبيعات المنتجات", "الأرباح والخسائر",
                            "المبيعات المدخلة", "المصروفات"])
    if preview == "مبيعات يومية مارس":
        st.dataframe(march["daily"], use_container_width=True, hide_index=True)
    elif preview == "مبيعات المنتجات":
        st.dataframe(march["products"], use_container_width=True, hide_index=True)
    elif preview == "الأرباح والخسائر":
        st.dataframe(pl["items"], use_container_width=True, hide_index=True)
    elif preview == "المبيعات المدخلة":
        st.dataframe(get_db_sales(), use_container_width=True, hide_index=True)
    elif preview == "المصروفات":
        st.dataframe(get_db_expenses(), use_container_width=True, hide_index=True)
