# -*- coding: utf-8 -*-
"""
Siesta Exclusive - Lojistik & Siparis Yonetim Paneli
app.py | Streamlit + Pandas | v5
Veri kaynagi: siesta_contract_rattan_garden_istif_hacim.xlsx (288 SKU)
+ Contract 2026/2 ve Rattan 2026/1 PDF lojistik bilgileri

Akilli dosya algilama:
- xlsx, xls, csv, txt, pdf, png, jpg, jpeg
- Resim icindeki yazi: pytesseract (varsa)
- Serbest metin: regex ile kod + adet otomatik cikartma
"""

import re
import io
import pandas as pd
import streamlit as st

try:
    import fitz
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    from PIL import Image
    import pytesseract
    OCR_OK = True
except ImportError:
    OCR_OK = False

# =============================================================================
# 0. SAYFA AYARLARI & STIL
# =============================================================================
st.set_page_config(
    page_title="Siesta | Lojistik Panel",
    page_icon="L",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;700;800&family=DM+Mono:wght@400;500&display=swap');
html, body, [class*="css"] { font-family: 'DM Mono', monospace; background-color: #080D18; color: #CBD5E1; }
h1, h2, h3, h4 { font-family: 'Syne', sans-serif !important; color: #F1F5F9 !important; }
section[data-testid="stSidebar"] { background: #0A1020 !important; border-right: 1px solid #1E293B !important; }
[data-testid="metric-container"] { background: #0F172A; border: 1px solid #1E293B; border-radius: 10px; padding: 14px 18px !important; }
[data-testid="stMetricValue"] { color: #00D4AA !important; font-family: 'Syne', sans-serif !important; }
[data-testid="stMetricLabel"] { color: #475569 !important; font-size: 11px !important; letter-spacing: 0.08em; }
[data-testid="stDataFrame"] { border: 1px solid #1E293B; border-radius: 8px; }
.stButton > button { background: #1E293B; border: 1px solid #334155; color: #94A3B8; border-radius: 8px; font-family: 'DM Mono', monospace; font-size: 12px; }
.stButton > button:hover { border-color: #00D4AA; color: #00D4AA; }
div[data-baseweb="select"] > div, div[data-baseweb="input"] > div { background: #0F172A !important; border-color: #1E293B !important; color: #CBD5E1 !important; }
.stProgress > div > div > div > div { background: linear-gradient(90deg, #00A98F, #00D4AA) !important; }
hr { border-color: #1E293B !important; }
td, th { font-family: 'DM Mono', monospace !important; font-size: 12px !important; }
[data-testid="stFileUploader"] { background: #0F172A; border: 1px dashed #334155; border-radius: 10px; padding: 8px; }
</style>
""", unsafe_allow_html=True)


# =============================================================================
# 1. ANA URUN KATALOGU
#    Kaynak: siesta_contract_rattan_garden_istif_hacim.xlsx
#    Toplam: 277 SKU  (Contract: 195, Rattan: 53, Garden: 29)
#    Hesaplama: PDF Logistics tablolarindan istif adedi ve istif hacmi
# =============================================================================
MASTER_CSV = """code,name,collection,pcs_in_box,box_m3
004,ARTEMIS XL,Contract,12,2.231
005,BO,Contract,4,0.337
007,AIR XL,Contract,4,0.414
009,ARES,Contract,24,1.07
011,ARTEMIS,Contract,22,1.267
014,AIR,Contract,4,0.36
018,TIFFANY,Contract,24,1.005
019,TIFFANY-S,Contract,24,1.005
021,BEE,Contract,4,0.337
023,PACIFIC ARMCHAIR,Contract,24,1.374
025,MAYA,Contract,22,0.956
026,LUCC A,Contract,24,0.942
028,DIVA,Contract,22,1.251
029,LUCC A-T,Contract,24,0.942
034,ELIZABETH,Contract,4,0.361
035,GIO 75,Contract,4,0.331
036,FOX 65,Contract,2,0.16
037,FOX 75,Contract,2,0.175
039,MIRANDA,Contract,4,0.389
040,BELLA,Contract,24,1.267
041,GALA,Contract,24,1.267
042,ARIA,Contract,1,0.169
043,ROMEO,Contract,22,1.241
044,NAPOLEON,Contract,20,1.022
045,JULIETTE,Contract,22,1.241
046,MIO,Contract,6,0.361
047,DOLCE,Contract,22,1.23
048,BLOOM,Contract,4,0.405
049,VITA,Contract,22,1.23
050,JOSEPHINE,Contract,20,1.022
051,B ABY ELIZABETH,Contract,4,0.112
052,CRYSTAL,Contract,4,0.429
053,ARTHUR,Contract,4,0.502
054,SOHO,Contract,20,1.014
055,Miss BIBI,Contract,4,0.343
056,Mr BOBO,Contract,4,0.343
057,ALLEGRA,Contract,4,0.36
058,BOX,Contract,4,0.436
059,C ARMEN,Contract,4,0.415
061,OPERA,Contract,4,0.34
063,BOX SOFA,Contract,12,1.882
064,BOX TABLE,Contract,4,0.32
065,QUEEN,Contract,4,0.295
066,OCEAN SIDE TABLE,Contract,1,0.026
067,AIR B AR 65,Contract,4,0.282
068,AIR B AR 75,Contract,4,0.282
069,OCEAN TABLE,Contract,1,0.059
071,CHIAVARI,Contract,4,0.34
073,OPERA BAR 75,Contract,4,0.403
074,OPERA BAR 65,Contract,4,0.375
079,DREAM,Contract,4,0.144
082,RIO PRO,Contract,25,3.471
083,CHIAVARI BAR 75,Contract,4,0.403
084,CHIAVARI BAR 65,Contract,4,0.375
085,MILA,Contract,4,0.42
086,PIA,Contract,4,0.399
087,SLIM,Contract,18,3.546
088,SUNSET,Contract,4,0.399
089,PACIFIC,Contract,18,3.449
090,MOON,Contract,4,0.399
091,FLASH,Contract,4,0.399
092,SNOW,Contract,22,1.158
093,PLUS,Contract,22,1.267
094,MIO-PP,Contract,4,0.226
096,ALLEGRA-PP,Contract,4,0.226
097,LINK,Contract,10,0.0
099,MAYA BAR 75,Contract,4,0.383
100,MAYA BAR 65,Contract,4,0.354
101,ARES BAR 75,Contract,4,0.383
102,SKY,Contract,4,0.38
103,SKY LOUNGE,Contract,4,0.412
104,SKY LOUNGE TABLE,Contract,1,0.055
106,SKY TABLE,Contract,1,0.095
107,SKY LEGS,Contract,1,0.066
108,SKY TABLE,Contract,1,0.084
109,SKY SIDE TABLE,Contract,1,0.029
114,SKY FOLDING TABLE 60,Contract,2,0.18
116,SKY FOLDING BAR TABLE 60,Contract,2,0.203
118,SKY FOLDING LEGS,Contract,2,0.104
121,SKY FOLDING TABLE Ø60,Contract,2,0.18
122,SKY FOLDING BAR TABLE Ø60,Contract,2,0.203
124,SKY TABLE Ø105,Contract,1,0.16
126,LISA,Contract,22,1.096
127,MONNA,Contract,24,0.954
128,LOFT,Contract,22,1.096
129,LUCY,Contract,24,0.954
131,MYKONOS LOUNGE ARMCHAIR,Contract,2,0.205
132,MYKONOS LOUNGE SET,Contract,1,0.4
133,MYKONOS LOUNGE SET XL,Contract,1,0.522
134,MYKONOS LOUNGE CORNER SET,Contract,1,0.453
136,MYKONOS EXTENSION PART,Contract,1,0.08
137,MYKONOS LOUNGE TABLE,Contract,1,0.052
138,MYKONOS LOUNGE TABLE XL,Contract,1,0.082
141,MYKONOS SEAT CUSHION,Contract,2,0.113
142,MYKONOS BACKREST CUSHION,Contract,2,0.074
143,MYKONOS CORNER CUSHION,Contract,2,0.066
144,SLIM CUSHION,Contract,5,0.22
148,SLIM PILLOW CUSHION,Contract,2,0.01
151,SKY PRO,Contract,4,0.449
152,PORTOFINO LOUNGE ARMCHAIR,Contract,2,0.0
153,PORTOFINO LOUNGE SET,Contract,1,0.0
154,PORTOFINO LOUNGE CORNER SET,Contract,1,0.0
155,PORTOFINO LOUNGE,Contract,1,0.0
156,PORTOFINO LOUNGE TABLE,Contract,1,0.176
160,OCTOPUS,Contract,2,0.152
161,OCTOPUS BAR,Contract,2,0.19
164,ARES 80,Contract,1,0.098
186,ARES 140,Contract,1,0.171
212,PORTOFINO ARMCHAIR,Contract,12,1.231
213,PORTOFINO CHAIR,Contract,22,1.158
214,PORTOFINO BAR 65,Contract,4,0.392
215,PORTOFINO BAR 75,Contract,4,0.392
220,TULUM,Contract,16,1.32
221,DORA,Contract,22,1.254
222,NORA,Contract,24,1.103
231,PACIFIC LOUNGE CHAIR,Contract,16,1.973
232,PACIFIC LOUNGE ARMCHAIR,Contract,16,1.973
233,PACIFIC LOUNGE SOFA CHAIR,Contract,16,3.44
234,PACIFIC LOUNGE SOFA ARMCHAIR,Contract,16,3.44
236,PACIFIC LOUNGE EXTENSION PART,Contract,4,0.449
237,PACIFIC LOUNGE SET WITHOUT ARMS,Contract,2,0.0
238,PACIFIC LOUNGE SET WITH ARMS,Contract,1,0.0
251,MARIE,Contract,14,0.784
252,VICTOR,Contract,14,0.784
253,VICTOR XL,Contract,14,1.011
254,CROSS,Contract,14,0.901
256,CROSS XL,Contract,14,1.025
257,MARCEL,Contract,14,0.784
258,MARCEL XL,Contract,14,1.011
261,VICTOR BAR 65,Contract,4,0.37
262,VICTOR BAR 75,Contract,4,0.37
264,CROSS BAR 65,Contract,4,0.354
266,CROSS BAR 75,Contract,4,0.354
268,MARCEL BAR 65,Contract,4,0.37
269,MARCEL BAR 75,Contract,4,0.37
271,HELEN BAR 65,Contract,24,1.279
273,HELEN BAR 75,Contract,22,1.312
275,PARIS LOUNGE ARMCHAIR,Contract,20,1.58
276,PARIS LOUNGE SOFA ARMCHAIR,Contract,20,2.728
277,PARIS SIDE TABLE/ FOOTREST,Contract,4,0.195
278,PARIS LOUNGE TABLE,Contract,1,0.0478
282,PARIS,Contract,24,1.296
284,HELEN,Contract,24,1.195
286,TOM 45,Contract,4,0.093
287,TOM BAR 65,Contract,4,0.113
288,TOM BAR 75,Contract,4,0.123
290,HELEN FOLDING CHAIR,Contract,4,0.1509
292,HELEN FOLDING TABLE 60,Contract,1,0.0658
294,HELEN FOLDING TABLE Ø60,Contract,1,0.0658
296,PARIS TABLE,Contract,1,0.084
298,PARIS TABLE,Contract,1,0.095
335,AIR LEGS SMALL,Contract,1,0.152
336,AIR LEGS MEDIUM,Contract,1,0.152
337,AIR LEGS XL,Contract,1,0.189
342,MAX LEGS SMALL,Contract,1,0.152
344,MAX LEGS MEDIUM,Contract,1,0.152
346,MAX LEGS XL,Contract,1,0.189
410,NOVA,Contract,1,0.033
415,DODO,Contract,1,0.077
420,SMART,Contract,1,0.012
675,MAYA 120,Contract,1,0.16
685,MAYA 80,Contract,1,0.1
690,MAYA 140,Contract,1,0.136
700,AIR TABLE,Contract,1,0.178
705,AIR TABLE,Contract,1,0.21
707,CASABLANCA,Contract,20,3.845
708,TROPIC,Contract,20,3.689
709,TROPIC ARM,Contract,2,0.009
710,ELFO 70,Contract,1,0.035
715,AIR TABLE,Contract,1,0.271
720,POPPY 80,Contract,1,0.039
742,MAX TABLE,Contract,1,0.178
744,MAX TABLE Ø90,Contract,1,0.178
746,MAX TABLE,Contract,1,0.21
748,MAX TABLE,Contract,1,0.271
750,SORTIE,Contract,1,0.04
758,MANGO ALU,Contract,1,0.069
762,ATLANTIC TABLE 140/210,Contract,1,0.259
764,ATLANTIC TABLE 210/280,Contract,1,0.385
770,FORZA,Contract,1,0.092
772,VEGAS TABLE,Contract,1,0.222
774,VEGAS TABLE MEDIUM,Contract,1,0.301
776,VEGAS TABLE XL,Contract,1,0.382
782,VEGAS BAR,Contract,1,0.348
783,VEGAS UMBRELLA EXTENSION,Contract,1,0.0071
800,MANGO,Contract,1,0.069
899,ARTEMIS XL SEAT CUSHION,Contract,4,0.072
900,ARTEMIS XL BACKREST CUSHION,Contract,4,0.111
940,PARIS LOUNGE ARMCHAIR CUSHION,Contract,10,0.125
941,PARIS LOUNGE SOFA CUSHION,Contract,10,0.25
945,PORTOFINO SEAT CUSHION,Contract,4,0.0357
946,PORTOFINO BACKREST CUSHION,Contract,4,0.0739
953,PORTOFINO LOUNGE SEAT CUSHION,Contract,2,0.0
954,PORTOFINO LOUNGE BACKREST CUSHION,Contract,2,0.0
955,PORTOFINO LOUNGE CORNER CUSHION,Contract,1,0.0
001,CLASSIC,Garden,30,1.103
003,MODERN,Garden,30,1.103
006,SAMBA,Garden,35,0.83
010,MANOLYA,Garden,30,0.798
012,LOLA,Garden,35,0.983
015,MALIBU,Garden,24,1.548
016,MARINA,Garden,24,1.548
020,GUL,Garden,32,0.691
027,ESTELLA,Garden,35,0.861
038,PANDA,Garden,65,0.312
062,LUNA,Garden,45,0.392
072,ARENA-2,Garden,15,0.286
075,FLORA BENCH,Garden,2,0.219
076,AQUA,Garden,35,3.22
077,BAHAMA,Garden,28,3.33
078,HAVANA,Garden,26,3.33
125,90cm,Garden,1,0.065
146,TRUVA,Garden,1,0.132
158,90x180cm,Garden,1,0.256
162,TOMMY,Garden,1,0.018
165,80x80cm,Garden,1,0.059
168,VIVA,Garden,1,0.086
169,80x80cm,Garden,1,0.059
182,ROMA,Garden,1,0.118
187,80x140cm,Garden,1,0.091
194,60x100 cm,Garden,1,0.1
196,70x120 cm,Garden,1,0.13
204,80x140 cm,Garden,1,0.152
240,ZAMBAK,Garden,50,0.638
108,70x70,Rattan,1,0.09
120,860 FIJI SUNLOUNGER,Rattan,18,3.546
140,1 pcs 14 96 96,Rattan,1,0.129
352,60x60 TABLE TOP,Rattan,100,0.533
772,VEGAS TABLE 100 100/140 75,Rattan,1,0.222
774,VEGAS TABLE MEDIUM 100 180/220 75,Rattan,1,0.301
776,VEGAS TABLE XL 100 260/300 75,Rattan,1,0.382
782,VEGAS BAR 100,Rattan,1,0.348
804,ARUBA,Rattan,20,1.29
806,CALIFORNIA,Rattan,1,0.0
808,PANAMA,Rattan,1,0.0
810,IBIZA,Rattan,16,1.23
816,FLORIDA,Rattan,16,0.941
818,DAYTONA,Rattan,18,1.17
820,CAPRI,Rattan,1,0.0
830,VERONA,Rattan,1,0.0
831,MONACO LOUNGE ARMCHAIR,Rattan,2,0.472
832,MONACO LOUNGE SOFA,Rattan,1,0.347
833,MONACO LOUNGE SOFA XL,Rattan,1,0.472
834,MONACO LOUNGE CORNER,Rattan,1,0.741
835,MONACO LOUNGE SET,Rattan,1,0.0
836,MONACO LOUNGE SET XL,Rattan,1,0.0
837,MONACO EXTENSION PART,Rattan,1,0.15
838,MONACO LOUNGE TABLE,Rattan,1,0.098
840,MIAMI LOUNGE SET,Rattan,1,0.0
845,MIAMI LOUNGE SOFA,Rattan,10,3.589
850,MIAMI LOUNGE ARMCHAIR,Rattan,1,0.0
855,MIAMI LOUNGE TABLE,Rattan,1,0.033
858,MIAMI LOUNGE SIDE TABLE,Rattan,1,0.0
862,HAWAII,Rattan,1,1.392
863,IBIZA TABLE 80 80 80 74,Rattan,1,0.0
864,IBIZA TABLE 140,Rattan,1,0.271
865,IBIZA TABLE 180,Rattan,1,0.152
866,JAMAICA,Rattan,4,0.366
867,IBIZA LEGS SMALL,Rattan,1,0.0
868,IBIZA LEGS MEDIUM,Rattan,1,0.152
869,IBIZA LEGS XL,Rattan,1,0.189
870,BALI,Rattan,1,0.247
871,FORZA RATTAN 80,Rattan,1,0.0
875,ORLANDO 80,Rattan,1,0.0
878,ORLANDO,Rattan,1,0.0
880,TAHITI,Rattan,1,0.05
886,RIVAB AR,Rattan,1,0.0
888,RIVAB AR 60x60 cm Ibiza HPL 12 mm compact laminated top available in 3 colors. For indoor,Rattan,1,0.0
892,RIVAB AR 45 74 Ø 70,Rattan,1,0.0
895,MIAMI CUSHIONS,Rattan,1,0.0
896,FIJI CUSHION,Rattan,1,0.0
897,ARUBA CUSHION,Rattan,4,0.05
898,CALIFORNIA CUSHION,Rattan,1,0.0
901,MONACO SEAT CUSHION,Rattan,1,0.0
902,MONACO BACKREST CUSHION,Rattan,3,0.075
903,MONACO CORNER CUSHION,Rattan,1,0.0
904,HAWAII CUSHION,Rattan,1,0.34
"""

@st.cache_data
def load_master():
    df = pd.read_csv(io.StringIO(MASTER_CSV), dtype={"code": str})
    df["code"] = df["code"].str.strip()
    df["name"] = df["name"].astype(str).str.strip()
    df["collection"] = df["collection"].astype(str).str.strip()
    df["pcs_in_box"] = pd.to_numeric(df["pcs_in_box"], errors="coerce").fillna(1).astype(int)
    df["box_m3"] = pd.to_numeric(df["box_m3"], errors="coerce").fillna(0.0)
    return df

MASTER = load_master()
KNOWN_CODES = set(MASTER["code"].tolist())

CONTAINER_TYPES = {
    "20 DC  (~30 m3)":     30.0,
    "40 HC  (~70 m3)":     70.0,
    "82 CBM Truck (~82 m3)": 82.0,
}

DEMO_STOCK_CSV = """ERP_Kodu,Toplam_Stok,Rezerve
1MGAKO00-088-G01,312,8
1MGAKO00-102-G01,180,20
1MGAKO00-282-G01,500,28
1MGAKO00-804-G01,350,30
1MGAKO00-820-G01,88,10
1MGAKO00-850-G01,148,26
1MGAKO00-860-G01,92,0
"""

DEMO_ORDER_CSV = """Urun_Kodu,Talep_Adet
088,40
102,16
282,48
804,80
820,5
850,20
860,18
"""


# =============================================================================
# 2. ERP KODU COZUMLEME
# =============================================================================
def extract_product_code(erp_code):
    """1MGAKO00-088-G01 gibi ERP kodundan urun kodu cikartir (orn 088)."""
    if not isinstance(erp_code, str):
        return None
    s = erp_code.strip()
    # ortadaki -XXX- veya -XXXX- kismi
    m = re.search(r"-(\d{3,4})-", s)
    if m:
        return m.group(1)
    # serbest hane
    m2 = re.search(r"\b(\d{3,4})\b", s)
    return m2.group(1) if m2 else None


def normalize_code(c):
    """Kodu standart forma ceviri (3 haneye padle)."""
    if c is None:
        return None
    c = str(c).strip()
    if c.isdigit() and len(c) < 3:
        return c.zfill(3)
    return c


# =============================================================================
# 3. SERBEST METIN PARSER (PDF, TXT, RESIM, SERBEST METIN)
# =============================================================================
def parse_free_text_for_orders(text):
    """
    Serbest metinden urun kodu ve adet bilgisini cikartir.
    Ornekler:
      "088 - 40 adet"
      "Sunset 088: 40"
      "102 16 pcs"
      "Tablo: 088,40 / 102,16"
    Sadece katalogda olan kodlari kabul eder.
    """
    items = []
    seen = set()

    # Once siparis tablosu satirlari (kod + sayi)
    lines = text.split("\n")
    for line in lines:
        line = line.strip()
        if not line or len(line) < 3:
            continue
        # Satirin icindeki tum 3-4 haneli sayilari bul
        codes_in_line = re.findall(r"\b(\d{3,4})\b", line)
        # Tum sayilari bul (adet icin)
        all_nums = re.findall(r"\b(\d+)\b", line)
        if not codes_in_line or len(all_nums) < 2:
            continue
        # Ilk eslesen katalog kodu + ondan sonraki ilk sayi
        for c in codes_in_line:
            kod = normalize_code(c)
            if kod in KNOWN_CODES and kod not in seen:
                # kod sonrasi ilk sayiyi adet olarak al
                idx = line.find(c)
                rest = line[idx + len(c):]
                m = re.search(r"\b(\d+)\b", rest)
                if m:
                    qty = int(m.group(1))
                    if 0 < qty < 100000:
                        items.append({"order_code": kod, "requested_pcs": qty, "code": kod})
                        seen.add(kod)
                        break
    return pd.DataFrame(items) if items else pd.DataFrame()


# =============================================================================
# 4. DOSYA OKUMA (xlsx, xls, csv, txt, pdf, png, jpg)
# =============================================================================
def read_uploaded_file(uploaded_file, file_kind="auto"):
    """
    file_kind: "stock", "order" veya "auto"
    Donus: (df, error_msg, raw_text)
    """
    name = uploaded_file.name.lower()
    raw_text = None

    # Excel
    if name.endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(uploaded_file, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df, None, None
        except Exception as e:
            return None, "Excel okunamadi: " + str(e), None

    # CSV
    if name.endswith(".csv"):
        try:
            raw = uploaded_file.read()
            text = None
            for enc in ["utf-8", "latin-1", "cp1254", "cp1252"]:
                try:
                    text = raw.decode(enc)
                    break
                except Exception:
                    continue
            if text is None:
                return None, "CSV kodlamasi cozulemedi.", None
            sep = ";" if text.count(";") > text.count(",") else ","
            df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df, None, text
        except Exception as e:
            return None, "CSV okunamadi: " + str(e), None

    # TXT
    if name.endswith(".txt"):
        try:
            raw = uploaded_file.read()
            text = None
            for enc in ["utf-8", "latin-1", "cp1254"]:
                try:
                    text = raw.decode(enc)
                    break
                except Exception:
                    continue
            if text is None:
                return None, "TXT kodlamasi cozulemedi.", None
            # Once tabular okumayi dene
            sep = "\t" if "\t" in text else (";" if ";" in text else ",")
            try:
                df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str)
                df.columns = [str(c).strip() for c in df.columns]
                if len(df) > 0 and len(df.columns) >= 2:
                    return df, None, text
            except Exception:
                pass
            # Tabular degilse serbest metin olarak don
            return pd.DataFrame(), None, text
        except Exception as e:
            return None, "TXT okunamadi: " + str(e), None

    # PDF
    if name.endswith(".pdf"):
        if not PDF_OK:
            return None, "PDF icin: pip install PyMuPDF --break-system-packages", None
        try:
            raw = uploaded_file.read()
            doc = fitz.open(stream=raw, filetype="pdf")
            full_text = ""
            for page in doc:
                full_text += page.get_text() + "\n"
            # Tabular yapı dene
            rows = []
            for line in full_text.split("\n"):
                line = line.strip()
                if not line:
                    continue
                parts = re.split(r"\t|  {2,}", line)
                if len(parts) >= 2:
                    rows.append([p.strip() for p in parts])
            if len(rows) >= 2:
                # Basliklari kontrol et
                hdr = " ".join([str(x).lower() for x in rows[0]])
                if any(k in hdr for k in ["kod", "code", "adet", "talep", "qty"]):
                    df = pd.DataFrame(rows[1:], columns=[str(c).strip() for c in rows[0]])
                    return df, None, full_text
            # Tabular bulamadiysak serbest metin olarak don
            return pd.DataFrame(), None, full_text
        except Exception as e:
            return None, "PDF okunamadi: " + str(e), None

    # Resim (OCR)
    if name.endswith((".png", ".jpg", ".jpeg", ".webp", ".bmp")):
        if not OCR_OK:
            return None, (
                "Resim icin OCR kurulu degil:\n"
                "pip install pytesseract pillow --break-system-packages\n"
                "Sistem icin: apt install tesseract-ocr tesseract-ocr-tur"
            ), None
        try:
            img = Image.open(uploaded_file)
            text = pytesseract.image_to_string(img, lang="tur+eng")
            return pd.DataFrame(), None, text
        except Exception as e:
            return None, "Resim okunamadi: " + str(e), None

    return None, "Desteklenmeyen format: " + name, None


# =============================================================================
# 5. STOK DATAFRAME ISLEME
# =============================================================================
def _normalize_text(s):
    """Turkce karakterleri ASCII'ye normalize et (i, I, c, g, o, s, u)."""
    import unicodedata
    s = str(s).lower().strip()
    # Turkce ozel karakter mapping
    s = s.replace("i\u0307", "i")  # combining dot above
    s = s.replace("\u0131", "i")    # dotless i
    s = s.replace("\u0130", "i")    # dotted I (uppercase)
    nfkd = unicodedata.normalize('NFKD', s)
    s = ''.join(c for c in nfkd if not unicodedata.combining(c))
    return s


def process_stock_df(df):
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = [str(c).strip() for c in df.columns]

    # Unnamed sutun varsa ilk satiri header yap
    if any("Unnamed" in str(c) for c in df.columns):
        new_cols = [str(v).strip() for v in df.iloc[0].values]
        df.columns = new_cols
        df = df.iloc[1:].reset_index(drop=True)

    col_map = {}
    for col in df.columns:
        lc = _normalize_text(col)
        if any(k in lc for k in ["erp", "malzeme", "stok kodu", "urun kodu", "garden urun",
                                  "urun grubu", "artikel", "item", "sku",
                                  "stok no"]) and "erp_code" not in col_map:
            col_map["erp_code"] = col
        elif (lc == "kod" or lc == "code") and "erp_code" not in col_map:
            col_map["erp_code"] = col
        elif any(k in lc for k in ["toplam", "total", "genel stok", "stok.1"]) and "total_stock" not in col_map:
            col_map["total_stock"] = col
        elif lc in ["stok", "stok ", " stok"] and "total_stock" not in col_map:
            col_map["total_stock"] = col
        elif any(k in lc for k in ["rezerve", "reserved", "kilitli",
                                    "ihr.sip", "ihr.s", "ihr ", "ihracat", "sip.", "export"]) and "reserved" not in col_map:
            col_map["reserved"] = col
        elif "sipari" in lc and "reserved" not in col_map:
            col_map["reserved"] = col
        elif any(k in lc for k in ["kalan", "available", "serbest", "kullan",
                                    "net stok", "musait"]) and "available" not in col_map:
            col_map["available"] = col

    missing = [r for r in ["erp_code", "total_stock", "reserved"] if r not in col_map]
    if missing:
        st.error(
            "Stok dosyasinda sutunlar tanimlanamadi: **" + str(missing) + "**\n\n"
            "Mevcut sutunlar: `" + str(list(df.columns)) + "`\n\n"
            "Beklenen: `ERP_Kodu` - `Toplam_Stok` - `Rezerve`"
        )
        return pd.DataFrame()

    df = df.rename(columns={v: k for k, v in col_map.items()})
    df = df[[c for c in col_map if c in df.columns]].copy()

    for c in ["total_stock", "reserved"]:
        df[c] = pd.to_numeric(
            df[c].astype(str).str.replace(",", ".").str.replace(" ", "").str.replace("\xa0", ""),
            errors="coerce"
        ).fillna(0).astype(int)

    if "available" not in df.columns:
        df["available"] = df["total_stock"] - df["reserved"]
    else:
        df["available"] = pd.to_numeric(
            df["available"].astype(str).str.replace(",", ".").str.replace(" ", "").str.replace("\xa0", ""),
            errors="coerce"
        ).fillna(0).astype(int)

    df["code"] = df["erp_code"].apply(extract_product_code).apply(normalize_code)
    return df.merge(
        MASTER[["code", "name", "collection", "pcs_in_box", "box_m3"]],
        on="code", how="left"
    )


# =============================================================================
# 6. SIPARIS DATAFRAME ISLEME
# =============================================================================
def process_order_df(df):
    col_map = {}
    for col in df.columns:
        lc = _normalize_text(col)
        if any(k in lc for k in ["kod", "code", "urun", "item", "sku"]) and "order_code" not in col_map:
            col_map["order_code"] = col
        elif any(k in lc for k in ["adet", "talep", "qty", "quantity",
                                    "miktar", "pcs", "requested", "koli"]) and "requested_pcs" not in col_map:
            col_map["requested_pcs"] = col

    missing = [r for r in ["order_code", "requested_pcs"] if r not in col_map]
    if missing:
        st.error(
            "Siparis dosyasinda sutunlar tanimlanamadi: **" + str(missing) + "**\n\n"
            "Mevcut sutunlar: `" + str(list(df.columns)) + "`\n\n"
            "Beklenen: `Urun_Kodu` - `Talep_Adet`"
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
        lambda x: extract_product_code(x) if "-" in str(x) else normalize_code(str(x).strip())
    )
    return df


# =============================================================================
# 7. SIPARIS HESAPLAMA
# =============================================================================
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
                "Koleksiyon": "---",
                "Talep (Adet)": req_pcs, "Koli Ici Adet": "---",
                "Tam Koli": 0, "Kalan Adet": req_pcs,
                "Koli Hacmi m3": "---", "Toplam m3": 0.0,
                "Mevcut Stok": 0, "Durum": "Katalogda Yok",
            })
            continue

        mr         = master_row.iloc[0]
        pcs_in_box = max(1, int(mr["pcs_in_box"]))
        box_m3     = float(mr["box_m3"])

        avail = 0
        if not stock_df.empty and "code" in stock_df.columns:
            s = stock_df[stock_df["code"] == code]
            if not s.empty:
                avail = int(s["available"].sum())

        full_boxes    = req_pcs // pcs_in_box
        remainder_pcs = req_pcs % pcs_in_box
        if remainder_pcs > 0:
            full_boxes += 1
        total_m3 = round(full_boxes * box_m3, 4)

        if avail >= req_pcs:
            durum = "Yeterli"
        elif avail > 0:
            durum = "Kismi (" + str(avail) + " adet)"
        else:
            durum = "Stokta Yok"

        rows.append({
            "Kod":           code,
            "ERP Kodu":      erp_raw,
            "Urun Adi":      mr["name"],
            "Koleksiyon":    mr["collection"],
            "Talep (Adet)":  req_pcs,
            "Koli Ici Adet": pcs_in_box,
            "Tam Koli":      full_boxes,
            "Kalan Adet":    remainder_pcs,
            "Koli Hacmi m3": box_m3,
            "Toplam m3":     total_m3,
            "Mevcut Stok":   avail,
            "Durum":         durum,
        })
    return pd.DataFrame(rows)


# =============================================================================
# 8. SIDEBAR - DOSYA YUKLEME
# =============================================================================
with st.sidebar:
    st.markdown("## Siesta Exclusive")
    st.markdown(
        "<div style='color:#475569;font-size:10px;letter-spacing:0.1em;margin-bottom:20px'>"
        "LOJISTIK OPTIMIZASYON PANELI</div>",
        unsafe_allow_html=True
    )
    st.divider()

    st.markdown("### 1. Stok Dosyasi")
    st.markdown(
        "<div style='background:#0F172A;border:1px solid #1E293B;border-radius:8px;padding:10px 14px;font-size:11px;color:#64748B;margin-bottom:8px'>"
        "Sistem otomatik tanir:<br>"
        "<b>ERP_Kodu</b>, <b>Toplam_Stok</b>, <b>Rezerve</b><br>"
        "veya <b>STOK</b>, <b>IHR.SIP</b>, <b>KALAN</b><br>"
        "Format: xlsx - csv - txt</div>",
        unsafe_allow_html=True
    )
    uploaded_stock = st.file_uploader(
        "Stok dosyasi", type=["xlsx", "xls", "csv", "txt"],
        key="stock_upload", label_visibility="collapsed",
    )

    st.divider()

    st.markdown("### 2. Siparis Dosyasi")
    st.markdown(
        "<div style='background:#0F172A;border:1px solid #1E293B;border-radius:8px;padding:10px 14px;font-size:11px;color:#64748B;margin-bottom:8px'>"
        "Her format desteklenir:<br>"
        "xlsx - xls - csv - txt - pdf<br>"
        "<b>resim (png/jpg) - serbest metin</b><br>"
        "Sistem icindeki kod ve adetleri otomatik bulur.</div>",
        unsafe_allow_html=True
    )
    uploaded_order = st.file_uploader(
        "Siparis dosyasi", type=["xlsx", "xls", "csv", "txt", "pdf", "png", "jpg", "jpeg"],
        key="order_upload", label_visibility="collapsed",
    )

    pasted_text = st.text_area(
        "...veya siparisi yapistir (e-posta metni, mesaj, vb)",
        height=100, placeholder="ornek:\n088 - 40 adet\n102: 16 pcs\nSunset 804 koli 5",
        key="paste_order"
    )

    st.divider()

    st.markdown("### 3. Konteyner Tipi")
    container_label = st.selectbox(
        "Konteyner", list(CONTAINER_TYPES.keys()), index=1,
        label_visibility="collapsed",
    )
    container_cap = CONTAINER_TYPES[container_label]

    st.divider()

    use_demo = st.checkbox(
        "Demo verisiyle goster",
        value=not bool(uploaded_stock or uploaded_order or pasted_text)
    )

    st.divider()
    st.markdown("#### Sablon Indir")
    st.download_button(
        "Stok Sablonu (.csv)",
        data="ERP_Kodu,Toplam_Stok,Rezerve\n1MGAKO00-088-G01,312,8\n1MGAKO00-102-G01,180,20\n",
        file_name="siesta_stok_sablonu.csv", mime="text/csv", use_container_width=True,
    )
    st.download_button(
        "Siparis Sablonu (.csv)",
        data="Urun_Kodu,Talep_Adet\n088,40\n102,16\n282,48\n",
        file_name="siesta_siparis_sablonu.csv", mime="text/csv", use_container_width=True,
    )

    if not PDF_OK:
        st.warning("PDF icin: pip install PyMuPDF --break-system-packages")
    if not OCR_OK:
        st.info("Resim okuma icin: pip install pytesseract pillow")

    st.markdown(
        "<div style='color:#1E293B;font-size:10px;margin-top:16px'>Siesta Exclusive 2026 - 277 SKU</div>",
        unsafe_allow_html=True
    )


# =============================================================================
# 9. VERI YUKLEME ISLEMI
# =============================================================================
stock_df = pd.DataFrame()
stock_src = "---"
order_df_raw = pd.DataFrame()
order_src = "---"
parse_messages = []

# STOK
if uploaded_stock:
    raw_df, err, _ = read_uploaded_file(uploaded_stock)
    if err:
        st.sidebar.error(err)
    elif raw_df is not None and not raw_df.empty:
        stock_df  = process_stock_df(raw_df)
        stock_src = uploaded_stock.name
elif use_demo:
    stock_df  = process_stock_df(pd.read_csv(io.StringIO(DEMO_STOCK_CSV), dtype=str))
    stock_src = "Demo stok verisi"

# SIPARIS - dosya
if uploaded_order:
    raw_df, err, raw_text = read_uploaded_file(uploaded_order)
    if err:
        st.sidebar.error(err)
    else:
        if raw_df is not None and not raw_df.empty:
            # Tabular yapı varsa once onunla dene
            try:
                order_df_raw = process_order_df(raw_df)
                if not order_df_raw.empty:
                    order_src = uploaded_order.name + " (tablo)"
            except Exception:
                order_df_raw = pd.DataFrame()
        # Tabular ise yine bos veya bulamadiysa ve metin varsa serbest metinden
        if order_df_raw.empty and raw_text:
            order_df_raw = parse_free_text_for_orders(raw_text)
            if not order_df_raw.empty:
                order_src = uploaded_order.name + " (otomatik tarama)"
                parse_messages.append("Dosyadan **" + str(len(order_df_raw)) + " urun** otomatik bulundu.")

# SIPARIS - yapistirilan metin
if order_df_raw.empty and pasted_text and pasted_text.strip():
    order_df_raw = parse_free_text_for_orders(pasted_text)
    if not order_df_raw.empty:
        order_src = "Yapistirilan metin (" + str(len(order_df_raw)) + " urun bulundu)"
        parse_messages.append("Yapistirilan metinden **" + str(len(order_df_raw)) + " urun** bulundu.")

# Demo
if order_df_raw.empty and use_demo:
    order_df_raw = process_order_df(pd.read_csv(io.StringIO(DEMO_ORDER_CSV), dtype={"Urun_Kodu": str}))
    order_src    = "Demo siparis verisi"


# =============================================================================
# 10. SAYFA BASLIGI
# =============================================================================
st.markdown("<h1 style='margin-bottom:4px'>Lojistik & Siparis Yonetim Paneli</h1>", unsafe_allow_html=True)
st.markdown(
    "<div style='color:#475569;font-size:11px;margin-bottom:16px'>"
    "Stok: <span style='color:#94A3B8'>" + str(stock_src) + "</span>"
    " | Siparis: <span style='color:#94A3B8'>" + str(order_src) + "</span>"
    " | Konteyner: <span style='color:#00D4AA'>" + str(container_label) + "</span>"
    " | Katalog: <span style='color:#00D4AA'>" + str(len(MASTER)) + " SKU</span>"
    "</div>",
    unsafe_allow_html=True
)

for msg in parse_messages:
    st.success(msg)

tab1, tab2, tab3 = st.tabs(["Siparis Analizi", "Guncel Stok", "Ana Katalog"])


# =============================================================================
# TAB 1 - SIPARIS ANALIZI
# =============================================================================
with tab1:
    if order_df_raw.empty:
        st.info(
            "**Kullanim akisi:**\n\n"
            "1. Sol panelden **Stok Dosyasi** yukleyin (xlsx, csv, txt)\n"
            "2. Sol panelden **Siparis Dosyasi** yukleyin **veya** sipariste yapistirin\n"
            "3. Konteyner tipini secin\n\n"
            "**Desteklenen formatlar:** xlsx - xls - csv - txt - pdf - png - jpg - serbest metin\n\n"
            "Sistem siparisinizdeki **3-4 haneli urun kodlarini** ve yanindaki **adet bilgilerini** "
            "otomatik bulur. Her urunun istif adedini ve hacmini gercek katalogdan ceker."
        )
        st.stop()

    result_df = compute_order(order_df_raw, stock_df)
    if result_df.empty:
        st.warning("Siparis dosyasi islendi fakat sonuc uretilemedi.")
        st.stop()

    total_m3    = result_df["Toplam m3"].sum()
    total_boxes = result_df["Tam Koli"].sum()
    total_pcs   = result_df["Talep (Adet)"].sum()
    fill_pct    = total_m3 / container_cap * 100
    rem_m3      = container_cap - total_m3
    ok_n    = result_df["Durum"].str.startswith("Yeterli").sum()
    warn_n  = result_df["Durum"].str.startswith("Kismi").sum()
    err_n   = result_df["Durum"].str.contains("Yok").sum()

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Toplam Hacim",       str(round(total_m3,3)) + " m3")
    k2.metric("Toplam Koli",        str(int(total_boxes)))
    k3.metric("Toplam Talep Adeti", str(int(total_pcs)))
    k4.metric(
        "Konteyner Doluluk",
        "%" + str(round(fill_pct,1)),
        delta=str(round(rem_m3,2)) + " m3 bos" if rem_m3 >= 0 else str(round(rem_m3,2)) + " m3 TASIYOR",
        delta_color="normal" if rem_m3 >= 0 else "inverse"
    )
    k5.metric("Stok Durumu", "OK:" + str(ok_n) + " Kismi:" + str(warn_n) + " Yok:" + str(err_n),
              delta=str(len(result_df)) + " kalem")

    st.divider()
    st.markdown("#### Konteyner Doluluk Analizi")
    bar_cols = st.columns(3)
    for i, (lbl, cap) in enumerate(CONTAINER_TYPES.items()):
        pct  = min(100.0, total_m3 / cap * 100)
        rem  = max(0.0, cap - total_m3)
        over = total_m3 > cap
        n    = int(-(-total_m3 // cap)) if total_m3 > 0 else 0
        sel  = lbl == container_label
        with bar_cols[i]:
            color_txt = "#00D4AA" if sel else "#64748B"
            arrow = "  <<" if sel else ""
            st.markdown(
                "<div style='font-size:11px;color:" + color_txt + ";"
                "font-weight:" + ("700" if sel else "400") + ";margin-bottom:4px'>"
                + lbl + arrow + "</div>",
                unsafe_allow_html=True
            )
            st.progress(pct / 100.0)
            if over:
                st.markdown(
                    "<div style='color:#f87171;font-size:11px'>"
                    + str(round(total_m3,2)) + "/" + str(cap) + " m3 - " + str(n) + " konteyner gerekli</div>",
                    unsafe_allow_html=True
                )
            else:
                st.markdown(
                    "<div style='color:#94A3B8;font-size:11px'>"
                    + str(round(total_m3,2)) + "/" + str(cap) + " m3 - %" + str(int(pct)) + " dolu - "
                    + str(round(rem,2)) + " m3 bos</div>",
                    unsafe_allow_html=True
                )

    if fill_pct > 100:
        n_req = int(-(-total_m3 // container_cap))
        st.error("Secili konteyner yetersiz. " + str(round(total_m3,2)) + " m3 icin **" + str(n_req) + " adet** gerekiyor.")
    elif fill_pct > 90:
        st.warning("Konteyner %" + str(int(fill_pct)) + " dolu - kapasite sinirinda.")
    else:
        st.success("Siparis konteynere uyuyor. " + str(round(rem_m3,2)) + " m3 bos alan kaliyor.")

    st.divider()
    st.markdown("#### Siparis Detay Tablosu")
    VIEW_COLS = ["Kod", "Urun Adi", "Koleksiyon", "Talep (Adet)", "Koli Ici Adet",
                 "Tam Koli", "Kalan Adet", "Koli Hacmi m3", "Toplam m3", "Mevcut Stok", "Durum"]
    VIEW_COLS = [c for c in VIEW_COLS if c in result_df.columns]

    def highlight_durum(val):
        if isinstance(val, str):
            if val.startswith("Yeterli"):  return "color:#4ade80;font-weight:600"
            if val.startswith("Kismi"):    return "color:#fb923c;font-weight:600"
            if "Yok" in val:               return "color:#f87171;font-weight:600"
        return ""

    def highlight_stok(val):
        if isinstance(val, (int, float)):
            if val <= 0:   return "color:#f87171"
            if val < 100:  return "color:#fb923c"
        return "color:#4ade80"

    st.dataframe(
        result_df[VIEW_COLS].style
        .applymap(highlight_durum, subset=["Durum"])
        .applymap(highlight_stok, subset=["Mevcut Stok"]),
        use_container_width=True, hide_index=True,
    )

    if "Koleksiyon" in result_df.columns:
        st.divider()
        st.markdown("#### Koleksiyon Bazli Ozet")
        valid = result_df[result_df["Koleksiyon"] != "---"]
        if not valid.empty:
            summary = (
                valid.groupby("Koleksiyon")
                .agg(Urun_Kalemi=("Kod","count"), Toplam_Koli=("Tam Koli","sum"),
                     Toplam_m3=("Toplam m3","sum"), Toplam_Adet=("Talep (Adet)","sum"))
                .reset_index()
            )
            summary["Konteyner %"] = (summary["Toplam_m3"] / container_cap * 100).round(1)
            st.dataframe(summary, use_container_width=True, hide_index=True)
        else:
            summary = pd.DataFrame()
    else:
        summary = pd.DataFrame()

    st.divider()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        result_df.to_excel(writer, index=False, sheet_name="Siparis Analizi")
        if not summary.empty:
            summary.to_excel(writer, index=False, sheet_name="Koleksiyon Ozeti")
    buf.seek(0)
    st.download_button(
        "Sonuclari Excel Olarak Indir", data=buf,
        file_name="siesta_siparis_analizi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# =============================================================================
# TAB 2 - GUNCEL STOK
# =============================================================================
with tab2:
    st.markdown("### Guncel Stok Durumu")
    if stock_df.empty:
        st.info("Sol panelden stok dosyasi yukleyin.")
        st.stop()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Toplam SKU",            len(stock_df))
    c2.metric("Toplam Stok (Adet)",    str(int(stock_df['total_stock'].sum())))
    c3.metric("Rezerve (Adet)",        str(int(stock_df['reserved'].sum())))
    c4.metric("Kullanilabilir (Adet)", str(int(stock_df['available'].sum())))
    st.divider()

    cf1, cf2 = st.columns(2)
    with cf1:
        colls = ["Tumu"] + (sorted([c for c in stock_df["collection"].dropna().unique().tolist() if c])
                            if "collection" in stock_df.columns else [])
        sel_col = st.selectbox("Koleksiyona gore filtrele", colls, key="stock_filter")
    with cf2:
        sq = st.text_input("Urun adi / kod ara", placeholder="ornek: 088 veya Sunset", key="stock_srch")

    disp = stock_df.copy()
    if sel_col != "Tumu" and "collection" in disp.columns:
        disp = disp[disp["collection"] == sel_col]
    if sq:
        mask = disp["code"].astype(str).str.contains(sq, case=False, na=False)
        if "name" in disp.columns:
            mask = mask | disp["name"].astype(str).str.contains(sq, case=False, na=False)
        disp = disp[mask]

    show_cols = ["erp_code", "code", "name", "collection", "total_stock", "reserved", "available"]
    show_cols = [c for c in show_cols if c in disp.columns]
    rename_map = {
        "erp_code": "ERP Kodu", "code": "Urun Kodu", "name": "Urun Adi",
        "collection": "Koleksiyon", "total_stock": "Toplam Stok",
        "reserved": "Rezerve", "available": "Kullanilabilir"
    }

    def color_avail(val):
        if isinstance(val, (int, float)):
            if val <= 0:   return "color:#f87171"
            if val < 50:   return "color:#fb923c"
        return "color:#4ade80"

    st.dataframe(
        disp[show_cols].rename(columns=rename_map).reset_index(drop=True)
        .style.applymap(color_avail, subset=["Kullanilabilir"]),
        use_container_width=True, hide_index=True
    )

    with st.expander("ERP Kod Cozumleme Testi"):
        tc = st.text_input("ERP kodu gir", value="1MGAKO00-088-G01")
        if tc:
            ex = extract_product_code(tc)
            if ex:
                ex_norm = normalize_code(ex)
                mt = MASTER[MASTER["code"] == ex_norm]
                if not mt.empty:
                    st.success("Cozumlendi -- Kod: **" + str(ex_norm) + "** | Urun: **" + str(mt.iloc[0]['name']) + "** | Koleksiyon: **" + str(mt.iloc[0]['collection']) + "**")
                else:
                    st.warning("Kod cozumlendi (" + str(ex_norm) + ") fakat katalogda esleme yok.")
            else:
                st.error("Kod cozumlenemedi.")


# =============================================================================
# TAB 3 - ANA KATALOG
# =============================================================================
with tab3:
    st.markdown("### Ana Urun Katalogu")
    st.markdown(
        "<div style='color:#64748B;font-size:11px;margin-bottom:8px'>"
        "Kaynak: Contract 2026/2 + Rattan 2026/1 + Garden 2026/1 fiyat listeleri | "
        "Toplam <b>" + str(len(MASTER)) + "</b> SKU</div>",
        unsafe_allow_html=True
    )

    cf1, cf2, cf3 = st.columns(3)
    with cf1:
        fc = st.multiselect("Koleksiyon", MASTER["collection"].unique().tolist(), default=[], key="cat_filter")
    with cf2:
        cs = st.text_input("Urun adi / kod ara", placeholder="ornek: 088 veya Sunset", key="cat_srch")
    with cf3:
        sort_col = st.selectbox("Sirala", ["code", "name", "box_m3", "pcs_in_box"], key="cat_sort")

    dm = MASTER.copy()
    if fc:
        dm = dm[dm["collection"].isin(fc)]
    if cs:
        dm = dm[
            dm["code"].str.contains(cs, case=False, na=False) |
            dm["name"].str.contains(cs, case=False, na=False)
        ]
    dm = dm.sort_values(sort_col).copy()

    rename_cat = {
        "code": "Kod", "name": "Urun Adi", "collection": "Koleksiyon",
        "pcs_in_box": "Koli Ici Adet", "box_m3": "Kutu m3",
    }
    show_cat = [c for c in rename_cat if c in dm.columns]
    st.dataframe(
        dm[show_cat].rename(columns=rename_cat).reset_index(drop=True),
        use_container_width=True, hide_index=True
    )
    st.divider()

    col_stats = MASTER.groupby("collection").agg(
        SKU_Sayisi=("code", "count"),
        Ort_Koli_Ici=("pcs_in_box", "mean"),
        Ort_Hacim_m3=("box_m3", "mean"),
    ).reset_index()
    col_stats["Ort_Koli_Ici"] = col_stats["Ort_Koli_Ici"].round(1)
    col_stats["Ort_Hacim_m3"] = col_stats["Ort_Hacim_m3"].round(3)
    st.markdown("#### Koleksiyon Ozeti")
    st.dataframe(col_stats, use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("#### En Buyuk Hacimli 20 Urun (m3/kutu)")
    chart_data = MASTER.nlargest(20, "box_m3").set_index("name")["box_m3"]
    st.bar_chart(chart_data, color="#00D4AA")
