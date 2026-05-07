# -*- coding: utf-8 -*-
"""
Siesta Exclusive - Lojistik & Siparis Yonetim Paneli
app.py | Streamlit + Pandas | v3
Akis: Stok dosyasi yukle -> Siparis dosyasi yukle -> Konteyner doluluk gor
Desteklenen formatlar: .xlsx .xls .csv .txt .pdf
"""

import re
import io
import pandas as pd
import streamlit as st

# PDF okuma icin PyMuPDF (fitz) - yoksa uyari verir
try:
    import fitz  # PyMuPDF
    PDF_OK = True
except ImportError:
    PDF_OK = False

# ─────────────────────────────────────────────────────────────────────────────
# 0. SAYFA AYARLARI & CSS
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Siesta | Lojistik Panel",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;700;800&family=DM+Mono:wght@400;500&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Mono', monospace;
    background-color: #080D18;
    color: #CBD5E1;
}
h1, h2, h3, h4 {
    font-family: 'Syne', sans-serif !important;
    color: #F1F5F9 !important;
}
section[data-testid="stSidebar"] {
    background: #0A1020 !important;
    border-right: 1px solid #1E293B !important;
}
[data-testid="metric-container"] {
    background: #0F172A;
    border: 1px solid #1E293B;
    border-radius: 10px;
    padding: 14px 18px !important;
}
[data-testid="stMetricValue"] { color: #00D4AA !important; font-family: 'Syne', sans-serif !important; }
[data-testid="stMetricLabel"] { color: #475569 !important; font-size: 11px !important; letter-spacing: 0.08em; }
[data-testid="stMetricDelta"]  { font-size: 11px !important; }
[data-testid="stDataFrame"] { border: 1px solid #1E293B; border-radius: 8px; }
.stButton > button {
    background: #1E293B; border: 1px solid #334155;
    color: #94A3B8; border-radius: 8px;
    font-family: 'DM Mono', monospace; font-size: 12px; transition: all 0.2s;
}
.stButton > button:hover { border-color: #00D4AA; color: #00D4AA; }
div[data-baseweb="select"] > div,
div[data-baseweb="input"] > div {
    background: #0F172A !important; border-color: #1E293B !important;
    color: #CBD5E1 !important; font-family: 'DM Mono', monospace !important;
}
.stProgress > div > div > div > div {
    background: linear-gradient(90deg, #00A98F, #00D4AA) !important;
}
hr { border-color: #1E293B !important; }
details summary { color: #64748B !important; font-size: 12px; }
td, th { font-family: 'DM Mono', monospace !important; font-size: 12px !important; }
[data-testid="stFileUploader"] {
    background: #0F172A; border: 1px dashed #334155; border-radius: 10px; padding: 8px;
}
.info-box {
    background: #0F172A; border: 1px solid #1E293B; border-radius: 8px;
    padding: 10px 14px; font-size: 11px; color: #64748B; margin-bottom: 8px;
}
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# 1. ANA KATALOG
# ─────────────────────────────────────────────────────────────────────────────
MASTER_RAW = """code,name,collection,color,pcs_in_box,box_m3
804,Sunset Sandalye,Garden,Antrasit,4,0.359
805,Sunrise Koltuk,Garden,Kum Beji,2,0.520
810,Miami Masa,Garden,Kahverengi,1,1.250
811,Miami Sandalye,Garden,Kahverengi,4,0.340
820,Opera Kanepe 2li,Contract,Krem,1,0.980
821,Opera Koltuk,Contract,Krem,2,0.490
822,Opera Sehpa,Contract,Krom,4,0.200
830,Rattan Lounge,Rattan,Dogal,1,1.100
831,Rattan Yemek Seti,Rattan,Dogal,1,1.450
840,Cross Bar Sandalye,Contract,Siyah,4,0.280
841,Sky Tabure,Garden,Mavi,6,0.180
850,Carmen Koltuk,Rattan,Beyaz,2,0.415
860,Tropic Sezlong,Garden,Turkuaz,2,0.720
870,Paris Sandalye,Garden,Gri,24,1.296
880,Ember Masa,Contract,Turuncu,1,0.680
"""

@st.cache_data
def load_master():
    return pd.read_csv(io.StringIO(MASTER_RAW), dtype={"code": str})

MASTER = load_master()

CONTAINER_TYPES = {
    "20 DC  (~30 m3)":     30.0,
    "40 HC  (~70 m3)":     70.0,
    "Mega Truck (~85 m3)": 85.0,
}

DEMO_STOCK_CSV = """ERP_Kodu,Toplam_Stok,Rezerve
1MGAKO00-804-G01,312,8
1MGAKO00-805-G01,180,12
1MGAKO00-810-G01,45,5
1MGAKO00-811-G01,500,20
1MGAKO00-820-G01,88,10
1MGAKO00-821-G01,160,0
1MGAKO00-822-G01,290,50
1MGAKO00-830-G01,75,5
1MGAKO00-831-G01,30,0
1MGAKO00-840-G01,411,25
1MGAKO00-841-G01,124,22
1MGAKO00-850-G01,148,26
1MGAKO00-860-G01,92,0
1MGAKO00-870-G01,240,28
1MGAKO00-880-G01,67,0
"""

DEMO_ORDER_CSV = """Urun_Kodu,Talep_Adet
804,40
811,80
840,56
841,120
850,20
860,14
870,48
"""


# ─────────────────────────────────────────────────────────────────────────────
# 2. ERP KODU COZUMLEME
# ─────────────────────────────────────────────────────────────────────────────
def extract_product_code(erp_code):
    if not isinstance(erp_code, str):
        return None
    # 1MGAKO00-804-G01 -> 804
    m = re.search(r"-(\d{3,4})-", erp_code)
    if m:
        return m.group(1)
    # Yedek: 3-4 haneli sayi blogunu al
    m2 = re.search(r"\b(\d{3,4})\b", erp_code)
    return m2.group(1) if m2 else None


# ─────────────────────────────────────────────────────────────────────────────
# 3. DOSYA OKUMA (xlsx, xls, csv, txt, pdf)
# ─────────────────────────────────────────────────────────────────────────────
def read_uploaded_file(uploaded_file):
    """
    Desteklenen formatlar: xlsx, xls, csv, txt, pdf
    Geri donus: (DataFrame veya None, hata_mesaji veya None)
    """
    name = uploaded_file.name.lower()

    # ── Excel ──
    if name.endswith(".xlsx") or name.endswith(".xls"):
        try:
            df = pd.read_excel(uploaded_file, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df, None
        except Exception as e:
            return None, f"Excel okunamadi: {e}"

    # ── CSV ──
    if name.endswith(".csv"):
        try:
            raw = uploaded_file.read()
            # Farkli encoding dene
            for enc in ["utf-8", "latin-1", "cp1254", "cp1252"]:
                try:
                    text = raw.decode(enc)
                    break
                except Exception:
                    continue
            # Ayirici tespit et
            sep = ";" if text.count(";") > text.count(",") else ","
            df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df, None
        except Exception as e:
            return None, f"CSV okunamadi: {e}"

    # ── TXT ──
    if name.endswith(".txt"):
        try:
            raw = uploaded_file.read()
            for enc in ["utf-8", "latin-1", "cp1254"]:
                try:
                    text = raw.decode(enc)
                    break
                except Exception:
                    continue
            sep = "\t" if "\t" in text else (";" if ";" in text else ",")
            df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df, None
        except Exception as e:
            return None, f"TXT okunamadi: {e}"

    # ── PDF ──
    if name.endswith(".pdf"):
        if not PDF_OK:
            return None, (
                "PDF okumak icin PyMuPDF kurulu degil.\n"
                "Terminal'de su komutu calistirin:\n"
                "  pip install PyMuPDF --break-system-packages\n"
                "Ardindan uygulamayi yeniden baslatın."
            )
        try:
            raw = uploaded_file.read()
            doc = fitz.open(stream=raw, filetype="pdf")
            lines = []
            for page in doc:
                lines.append(page.get_text())
            full_text = "\n".join(lines)
            # PDF metnini DataFrame'e cevir - satirlari parse et
            rows = []
            for line in full_text.split("\n"):
                line = line.strip()
                if not line:
                    continue
                # Tab veya cok bosluk ayirici olarak kullan
                parts = re.split(r"\t|  {2,}", line)
                if len(parts) >= 2:
                    rows.append(parts)
            if not rows:
                return None, "PDF'den veri satirlari cikartilamadi. Lutfen CSV veya Excel kullanin."
            # Ilk satiri baslik yap
            df = pd.DataFrame(rows[1:], columns=[str(c).strip() for c in rows[0]])
            return df, None
        except Exception as e:
            return None, f"PDF okunamadi: {e}"

    return None, f"Desteklenmeyen dosya formati: {name}"


# ─────────────────────────────────────────────────────────────────────────────
# 4. STOK DOSYASI ISLEME
# ─────────────────────────────────────────────────────────────────────────────
def process_stock_df(df):
    """Ham DataFrame'i stok tablosuna donustur."""
    col_map = {}
    for col in df.columns:
        lc = col.lower()
        if any(k in lc for k in ["erp", "malzeme", "stok kodu", "urun kodu", "kod"]) and "erp_code" not in col_map:
            col_map["erp_code"] = col
        elif any(k in lc for k in ["toplam", "total"]) and "total_stock" not in col_map:
            col_map["total_stock"] = col
        elif any(k in lc for k in ["rezerve", "reserved", "sipari", "kilitli"]) and "reserved" not in col_map:
            col_map["reserved"] = col
        elif any(k in lc for k in ["kalan", "available", "serbest", "kullan"]) and "available" not in col_map:
            col_map["available"] = col

    missing = [r for r in ["erp_code", "total_stock", "reserved"] if r not in col_map]
    if missing:
        st.error(
            f"Stok dosyasinda sutunlar tanimlanamadi: **{missing}**\n\n"
            f"Mevcut sutunlar: `{list(df.columns)}`\n\n"
            "Beklenen sutun adlari: `ERP_Kodu` · `Toplam_Stok` · `Rezerve`"
        )
        return pd.DataFrame()

    df = df.rename(columns={v: k for k, v in col_map.items()})
    df = df[[c for c in col_map if c in df.columns]].copy()

    for c in ["total_stock", "reserved"]:
        df[c] = pd.to_numeric(
            df[c].astype(str).str.replace(",", ".").str.replace(" ", ""),
            errors="coerce"
        ).fillna(0).astype(int)

    if "available" not in df.columns:
        df["available"] = df["total_stock"] - df["reserved"]
    else:
        df["available"] = pd.to_numeric(
            df["available"].astype(str).str.replace(",", ".").str.replace(" ", ""),
            errors="coerce"
        ).fillna(0).astype(int)

    df["code"] = df["erp_code"].apply(extract_product_code)
    return df.merge(
        MASTER[["code", "name", "collection", "color", "pcs_in_box", "box_m3"]],
        on="code", how="left"
    )


# ─────────────────────────────────────────────────────────────────────────────
# 5. SIPARIS DOSYASI ISLEME
# ─────────────────────────────────────────────────────────────────────────────
def process_order_df(df):
    """Ham DataFrame'i siparis tablosuna donustur."""
    col_map = {}
    for col in df.columns:
        lc = col.lower()
        if any(k in lc for k in ["kod", "code", "urun", "item", "sku", "no"]) and "order_code" not in col_map:
            col_map["order_code"] = col
        elif any(k in lc for k in ["adet", "talep", "qty", "quantity", "miktar", "pcs", "requested", "koli"]) and "requested_pcs" not in col_map:
            col_map["requested_pcs"] = col

    missing = [r for r in ["order_code", "requested_pcs"] if r not in col_map]
    if missing:
        st.error(
            f"Siparis dosyasinda sutunlar tanimlanamadi: **{missing}**\n\n"
            f"Mevcut sutunlar: `{list(df.columns)}`\n\n"
            "Beklenen sutun adlari: `Urun_Kodu` · `Talep_Adet`"
        )
        return pd.DataFrame()

    df = df.rename(columns={col_map["order_code"]: "order_code", col_map["requested_pcs"]: "requested_pcs"})
    df = df[["order_code", "requested_pcs"]].copy()
    df["order_code"]    = df["order_code"].astype(str).str.strip()
    df["requested_pcs"] = pd.to_numeric(
        df["requested_pcs"].astype(str).str.replace(",", ".").str.replace(" ", ""),
        errors="coerce"
    ).fillna(0).astype(int)
    df = df[df["requested_pcs"] > 0].copy()
    df["code"] = df["order_code"].apply(
        lambda x: extract_product_code(x) if "-" in str(x) else str(x).strip()
    )
    return df


# ─────────────────────────────────────────────────────────────────────────────
# 6. SIPARIS HESAPLAMA
# ─────────────────────────────────────────────────────────────────────────────
def compute_order(order_df, stock_df):
    rows = []
    for _, item in order_df.iterrows():
        code    = str(item["code"]).strip()
        req_pcs = int(item["requested_pcs"])
        erp_raw = item.get("order_code", code)

        master_row = MASTER[MASTER["code"] == code]
        if master_row.empty:
            rows.append({
                "Kod": code, "ERP Kodu": erp_raw,
                "Urun Adi": "--- Katalogda Yok ---",
                "Koleksiyon": "---", "Renk": "---",
                "Talep (Adet)": req_pcs, "Koli Ici Adet": "---",
                "Tam Koli": 0, "Kalan Adet": req_pcs,
                "Koli Hacmi m3": "---", "Toplam m3": 0.0,
                "Mevcut Stok": 0, "Durum": "Katalogda Yok",
            })
            continue

        mr         = master_row.iloc[0]
        pcs_in_box = int(mr["pcs_in_box"])
        box_m3     = float(mr["box_m3"])

        avail = 0
        if not stock_df.empty and "code" in stock_df.columns:
            s = stock_df[stock_df["code"] == code]
            if not s.empty:
                avail = int(s["available"].sum())

        full_boxes    = req_pcs // pcs_in_box
        remainder_pcs = req_pcs % pcs_in_box
        total_m3      = round(full_boxes * box_m3, 4)

        if avail >= req_pcs:
            durum = "Yeterli"
        elif avail >= full_boxes * pcs_in_box:
            durum = "Kismi (Tam Koli OK)"
        elif avail > 0:
            durum = f"Kismi ({avail} adet)"
        else:
            durum = "Stokta Yok"

        rows.append({
            "Kod":          code,
            "ERP Kodu":     erp_raw,
            "Urun Adi":     mr["name"],
            "Koleksiyon":   mr["collection"],
            "Renk":         mr["color"],
            "Talep (Adet)": req_pcs,
            "Koli Ici Adet":pcs_in_box,
            "Tam Koli":     full_boxes,
            "Kalan Adet":   remainder_pcs,
            "Koli Hacmi m3":box_m3,
            "Toplam m3":    total_m3,
            "Mevcut Stok":  avail,
            "Durum":        durum,
        })
    return pd.DataFrame(rows)


# ─────────────────────────────────────────────────────────────────────────────
# 7. SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## Siesta")
    st.markdown(
        "<div style='color:#475569;font-size:10px;letter-spacing:0.1em;margin-bottom:20px'>"
        "LOJISTIK OPTIMIZASYON PANELI</div>",
        unsafe_allow_html=True
    )
    st.divider()

    st.markdown("### 1. Stok Dosyasi")
    st.markdown(
        "<div class='info-box'>Beklenen sutunlar:<br>"
        "<b>ERP_Kodu</b> · <b>Toplam_Stok</b> · <b>Rezerve</b><br>"
        "Format: xlsx · xls · csv · txt · pdf</div>",
        unsafe_allow_html=True
    )
    uploaded_stock = st.file_uploader(
        "Stok dosyasi sec",
        type=["xlsx", "xls", "csv", "txt", "pdf"],
        key="stock_upload",
        label_visibility="collapsed",
    )

    st.divider()

    st.markdown("### 2. Siparis Dosyasi")
    st.markdown(
        "<div class='info-box'>Beklenen sutunlar:<br>"
        "<b>Urun_Kodu</b> · <b>Talep_Adet</b><br>"
        "Format: xlsx · xls · csv · txt · pdf</div>",
        unsafe_allow_html=True
    )
    uploaded_order = st.file_uploader(
        "Siparis dosyasi sec",
        type=["xlsx", "xls", "csv", "txt", "pdf"],
        key="order_upload",
        label_visibility="collapsed",
    )

    st.divider()

    st.markdown("### 3. Konteyner Tipi")
    container_label = st.selectbox(
        "Konteyner",
        list(CONTAINER_TYPES.keys()),
        index=1,
        label_visibility="collapsed",
    )
    container_cap = CONTAINER_TYPES[container_label]

    st.divider()

    use_demo = st.checkbox(
        "Demo verisiyle goster",
        value=not bool(uploaded_stock or uploaded_order)
    )

    st.divider()
    st.markdown("#### Sablon Indir")
    st.download_button(
        "Stok Sablonu (.csv)",
        data="ERP_Kodu,Toplam_Stok,Rezerve\n1MGAKO00-804-G01,100,10\n1MGAKO00-811-G01,200,20\n",
        file_name="siesta_stok_sablonu.csv",
        mime="text/csv",
        use_container_width=True,
    )
    st.download_button(
        "Siparis Sablonu (.csv)",
        data="Urun_Kodu,Talep_Adet\n804,40\n811,80\n840,56\n",
        file_name="siesta_siparis_sablonu.csv",
        mime="text/csv",
        use_container_width=True,
    )

    if not PDF_OK:
        st.divider()
        st.warning(
            "PDF destegi icin terminal'de:\n\n"
            "`pip install PyMuPDF --break-system-packages`"
        )

    st.markdown(
        "<div style='color:#1E293B;font-size:10px;margin-top:16px'>Siesta Exclusive 2025</div>",
        unsafe_allow_html=True
    )


# ─────────────────────────────────────────────────────────────────────────────
# 8. VERI YUKLEME
# ─────────────────────────────────────────────────────────────────────────────
stock_df  = pd.DataFrame()
stock_src = "---"
order_df_raw = pd.DataFrame()
order_src    = "---"

if uploaded_stock:
    raw_df, err = read_uploaded_file(uploaded_stock)
    if err:
        st.sidebar.error(err)
    elif raw_df is not None:
        stock_df  = process_stock_df(raw_df)
        stock_src = f"{uploaded_stock.name}"
elif use_demo:
    raw_df, _  = read_uploaded_file(
        type("FakeFile", (), {"name": "demo_stok.csv", "read": lambda s: DEMO_STOCK_CSV.encode(), "seek": lambda s, x: None})()
    )
    # Demo icin direkt parse et
    stock_df  = process_stock_df(
        pd.read_csv(io.StringIO(DEMO_STOCK_CSV), dtype=str)
    )
    stock_src = "Demo stok verisi"

if uploaded_order:
    raw_df, err = read_uploaded_file(uploaded_order)
    if err:
        st.sidebar.error(err)
    elif raw_df is not None:
        order_df_raw = process_order_df(raw_df)
        order_src    = f"{uploaded_order.name}"
elif use_demo:
    order_df_raw = process_order_df(
        pd.read_csv(io.StringIO(DEMO_ORDER_CSV), dtype={"Urun_Kodu": str})
    )
    order_src = "Demo siparis verisi"


# ─────────────────────────────────────────────────────────────────────────────
# 9. SAYFA BASLIGI
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("<h1 style='margin-bottom:4px'>Lojistik & Siparis Yonetim Paneli</h1>", unsafe_allow_html=True)
st.markdown(
    f"<div style='color:#475569;font-size:11px;margin-bottom:24px'>"
    f"Stok: <span style='color:#94A3B8'>{stock_src}</span>"
    f" &nbsp;·&nbsp; Siparis: <span style='color:#94A3B8'>{order_src}</span>"
    f" &nbsp;·&nbsp; Konteyner: <span style='color:#00D4AA'>{container_label}</span>"
    f" &nbsp;·&nbsp; Kapasite: <span style='color:#00D4AA'>{container_cap} m3</span>"
    f"</div>",
    unsafe_allow_html=True
)

tab1, tab2, tab3 = st.tabs(["Siparis Analizi", "Guncel Stok", "Ana Katalog"])


# ─────────────────────────────────────────────────────────────────────────────
# TAB 1 - SIPARIS ANALIZI
# ─────────────────────────────────────────────────────────────────────────────
with tab1:

    if order_df_raw.empty:
        st.info(
            "**Kullanim akisi:**\n\n"
            "1. Sol panelden Stok Dosyasi yukleyin\n"
            "2. Sol panelden Siparis Dosyasi yukleyin\n"
            "3. Konteyner tipini secin\n\n"
            "Desteklenen formatlar: **xlsx · xls · csv · txt · pdf**\n\n"
            "Hazir sablon icin sol paneldeki 'Sablon Indir' butonlarini kullanin."
        )
        st.stop()

    result_df = compute_order(order_df_raw, stock_df)

    if result_df.empty:
        st.warning("Siparis dosyasi islendi fakat sonuc uretilemedi.")
        st.stop()

    # KPI
    total_m3    = result_df["Toplam m3"].sum()
    total_boxes = result_df["Tam Koli"].sum()
    total_pcs   = result_df["Talep (Adet)"].sum()
    fill_pct    = total_m3 / container_cap * 100
    rem_m3      = container_cap - total_m3
    ok_n    = result_df["Durum"].str.startswith("Yeterli").sum()
    warn_n  = result_df["Durum"].str.startswith("Kismi").sum()
    err_n   = result_df["Durum"].str.contains("Yok").sum()

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Toplam Hacim",       f"{total_m3:.3f} m3")
    k2.metric("Toplam Koli",        f"{total_boxes:,}")
    k3.metric("Toplam Talep Adeti", f"{total_pcs:,}")
    k4.metric(
        "Konteyner Doluluk",
        f"%{fill_pct:.1f}",
        delta=f"{rem_m3:+.2f} m3" if rem_m3 >= 0 else f"{rem_m3:.2f} m3 TASIYOR",
        delta_color="normal" if rem_m3 >= 0 else "inverse"
    )
    k5.metric("Stok Durumu", f"OK:{ok_n}  Kismi:{warn_n}  Yok:{err_n}",
              delta=f"{len(result_df)} urun kalemi")

    # Konteyner barlar
    st.divider()
    st.markdown("#### Konteyner Doluluk Analizi")
    bar_cols = st.columns(3)
    for i, (lbl, cap) in enumerate(CONTAINER_TYPES.items()):
        pct  = min(100.0, total_m3 / cap * 100)
        rem  = max(0.0, cap - total_m3)
        over = total_m3 > cap
        n    = int(-(-total_m3 // cap))
        selected = lbl == container_label
        with bar_cols[i]:
            color_txt = "#00D4AA" if selected else "#64748B"
            st.markdown(
                f"<div style='font-size:11px;color:{color_txt};"
                f"font-weight:{'700' if selected else '400'};margin-bottom:4px'>"
                f"{lbl}{'  <<' if selected else ''}</div>",
                unsafe_allow_html=True
            )
            st.progress(pct / 100.0)
            if over:
                st.markdown(
                    f"<div style='color:#f87171;font-size:11px'>"
                    f"{total_m3:.2f}/{cap} m3 · {n} konteyner gerekli</div>",
                    unsafe_allow_html=True
                )
            else:
                st.markdown(
                    f"<div style='color:#94A3B8;font-size:11px'>"
                    f"{total_m3:.2f}/{cap} m3 · %{pct:.0f} dolu · {rem:.2f} m3 bos</div>",
                    unsafe_allow_html=True
                )

    if fill_pct > 100:
        n_req = int(-(-total_m3 // container_cap))
        st.error(
            f"Secili konteyner yetersiz. {total_m3:.2f} m3 icin "
            f"**{n_req} adet** {container_label.split('(')[0].strip()} gerekiyor."
        )
    elif fill_pct > 90:
        st.warning(f"Konteyner %{fill_pct:.0f} dolu -- neredeyse kapasite sinirinda.")
    else:
        st.success(
            f"Siparis {container_label.split('(')[0].strip()} konteynerine uyuyor. "
            f"{rem_m3:.2f} m3 bos alan kaliyor."
        )

    # Detay tablo
    st.divider()
    st.markdown("#### Siparis Detay Tablosu")

    VIEW_COLS = [
        "Kod", "Urun Adi", "Koleksiyon", "Renk",
        "Talep (Adet)", "Koli Ici Adet", "Tam Koli",
        "Kalan Adet", "Koli Hacmi m3", "Toplam m3",
        "Mevcut Stok", "Durum"
    ]
    VIEW_COLS = [c for c in VIEW_COLS if c in result_df.columns]

    def highlight_durum(val):
        if isinstance(val, str):
            if val.startswith("Yeterli"):   return "color:#4ade80;font-weight:600"
            if val.startswith("Kismi"):      return "color:#fb923c;font-weight:600"
            if "Yok" in val:                 return "color:#f87171;font-weight:600"
        return ""

    def highlight_stok(val):
        if isinstance(val, (int, float)):
            if val <= 0:   return "color:#f87171"
            if val < 100:  return "color:#fb923c"
        return "color:#4ade80"

    st.dataframe(
        result_df[VIEW_COLS]
        .style
        .applymap(highlight_durum, subset=["Durum"])
        .applymap(highlight_stok,  subset=["Mevcut Stok"]),
        use_container_width=True,
        hide_index=True,
    )

    # Koleksiyon ozet
    if "Koleksiyon" in result_df.columns:
        st.divider()
        st.markdown("#### Koleksiyon Bazli Ozet")
        summary = (
            result_df[result_df["Koleksiyon"] != "---"]
            .groupby("Koleksiyon")
            .agg(
                Urun_Kalemi  =("Kod",           "count"),
                Toplam_Koli  =("Tam Koli",       "sum"),
                Toplam_m3    =("Toplam m3",       "sum"),
                Toplam_Adet  =("Talep (Adet)",    "sum"),
            )
            .reset_index()
        )
        summary["Konteyner %"] = (summary["Toplam_m3"] / container_cap * 100).round(1)
        st.dataframe(summary, use_container_width=True, hide_index=True)
    else:
        summary = pd.DataFrame()

    # Excel indir
    st.divider()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        result_df.to_excel(writer, index=False, sheet_name="Siparis Analizi")
        if not summary.empty:
            summary.to_excel(writer, index=False, sheet_name="Koleksiyon Ozeti")
    buf.seek(0)
    st.download_button(
        "Sonuclari Excel Olarak Indir",
        data=buf,
        file_name="siesta_siparis_analizi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 2 - GUNCEL STOK
# ─────────────────────────────────────────────────────────────────────────────
with tab2:
    st.markdown("### Guncel Stok Durumu")

    if stock_df.empty:
        st.info("Sol panelden bir stok dosyasi yukleyin veya demo secenegini acin.")
        st.stop()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Toplam SKU",             len(stock_df))
    c2.metric("Toplam Stok (Adet)",     f"{stock_df['total_stock'].sum():,}")
    c3.metric("Rezerve (Adet)",         f"{stock_df['reserved'].sum():,}")
    c4.metric("Kullanilabilir (Adet)",  f"{stock_df['available'].sum():,}")
    st.divider()

    cf1, cf2 = st.columns(2)
    with cf1:
        colls = ["Tumü"] + (
            sorted(stock_df["collection"].dropna().unique().tolist())
            if "collection" in stock_df.columns else []
        )
        sel_col = st.selectbox("Koleksiyona gore filtrele", colls, key="stock_filter")
    with cf2:
        sq = st.text_input("Urun adi / kod ara", placeholder="örn. 804", key="stock_srch")

    disp = stock_df.copy()
    if sel_col != "Tumü" and "collection" in disp.columns:
        disp = disp[disp["collection"] == sel_col]
    if sq:
        mask = disp["code"].astype(str).str.contains(sq, case=False, na=False)
        if "name" in disp.columns:
            mask = mask | disp["name"].astype(str).str.contains(sq, case=False, na=False)
        disp = disp[mask]

    show_cols = ["erp_code", "code", "name", "collection", "color",
                 "total_stock", "reserved", "available"]
    show_cols = [c for c in show_cols if c in disp.columns]
    rename_map = {
        "erp_code": "ERP Kodu", "code": "Urun Kodu", "name": "Urun Adi",
        "collection": "Koleksiyon", "color": "Renk",
        "total_stock": "Toplam Stok", "reserved": "Rezerve", "available": "Kullanilabilir"
    }

    def color_avail(val):
        if isinstance(val, (int, float)):
            if val <= 0:   return "color:#f87171"
            if val < 50:   return "color:#fb923c"
        return "color:#4ade80"

    st.dataframe(
        disp[show_cols].rename(columns=rename_map).reset_index(drop=True)
        .style.applymap(color_avail, subset=["Kullanilabilir"]),
        use_container_width=True,
        hide_index=True,
    )

    with st.expander("ERP Kod Cozumleme Testi"):
        tc = st.text_input("ERP kodu gir", value="1MGAKO00-804-G01")
        if tc:
            ex = extract_product_code(tc)
            if ex:
                mt = MASTER[MASTER["code"] == ex]
                if not mt.empty:
                    st.success(f"Cozumlendi -- Kod: **{ex}** | Urun: **{mt.iloc[0]['name']}**")
                else:
                    st.warning(f"Kod cozumlendi ({ex}) fakat katalogda esleme yok.")
            else:
                st.error("Kod cozumlenemedi.")


# ─────────────────────────────────────────────────────────────────────────────
# TAB 3 - ANA KATALOG
# ─────────────────────────────────────────────────────────────────────────────
with tab3:
    st.markdown("### Ana Urun Katalogu")
    st.markdown(
        "<div style='color:#64748B;font-size:11px;margin-bottom:16px'>"
        "Tum hesaplamalar bu sabit katalog uzerinden yapilir. Fiyat ve gorsel bilgisi icermez.</div>",
        unsafe_allow_html=True
    )

    cf1, cf2 = st.columns(2)
    with cf1:
        fc = st.multiselect(
            "Koleksiyon filtrele",
            MASTER["collection"].unique().tolist(),
            default=[], key="cat_filter"
        )
    with cf2:
        cs = st.text_input("Urun adi / kod ara", placeholder="örn. 804 veya Sunset", key="cat_srch")

    dm = MASTER.copy()
    if fc:
        dm = dm[dm["collection"].isin(fc)]
    if cs:
        dm = dm[
            dm["code"].str.contains(cs, case=False, na=False) |
            dm["name"].str.contains(cs, case=False, na=False)
        ]

    dm = dm.copy()
    dm["20DC Maks Koli"]  = (30.0  / dm["box_m3"]).astype(int)
    dm["40HC Maks Koli"]  = (70.0  / dm["box_m3"]).astype(int)
    dm["85CBM Maks Koli"] = (85.0  / dm["box_m3"]).astype(int)

    rename_cat = {
        "code": "Kod", "name": "Urun Adi", "collection": "Koleksiyon",
        "color": "Renk", "pcs_in_box": "Koli Ici Adet", "box_m3": "Kutu m3",
        "20DC Maks Koli": "20DC Maks Koli",
        "40HC Maks Koli": "40HC Maks Koli",
        "85CBM Maks Koli": "85CBM Maks Koli",
    }
    st.dataframe(
        dm[[c for c in rename_cat if c in dm.columns]].rename(columns=rename_cat).reset_index(drop=True),
        use_container_width=True, hide_index=True
    )
    st.divider()
    st.markdown("#### Kutu Hacmi Karsilastirma (m3)")
    st.bar_chart(MASTER.set_index("name")["box_m3"].sort_values(ascending=False), color="#00D4AA")
