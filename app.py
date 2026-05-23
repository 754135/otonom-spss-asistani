import streamlit as st
import pandas as pd
import numpy as np
import scipy.stats as stats
import pingouin as pg
import statsmodels.api as sm
from statsmodels.stats.contingency_tables import mcnemar
from statsmodels.multivariate.manova import MANOVA
from sklearn.metrics import cohen_kappa_score
from factor_analyzer.factor_analyzer import calculate_kmo, calculate_bartlett_sphericity
import io
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# ==========================================
# 1. AYARLAR VE APA EXCEL FONKSİYONLARI
# ==========================================
st.set_page_config(page_title="SPSS Katili V9", layout="wide")
st.title("📊 SPSS Katili V9 ")

if "processed_df" not in st.session_state: st.session_state.processed_df = None
if "var_types" not in st.session_state: st.session_state.var_types = {}
if "val_labels" not in st.session_state: st.session_state.val_labels = {} # 1=Kadın etiketlerini tutan hafıza

def format_apa_excel(ws):
    thick = Side(style='medium')
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name='Times New Roman', size=11)
            cell.alignment = Alignment(horizontal='center', vertical='center')
    for cell in ws[1]: cell.border = Border(top=thick, bottom=thick)
    for cell in ws[ws.max_row]: cell.border = Border(bottom=thick)
    for col in ws.columns:
        max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
        ws.column_dimensions[col[0].column_letter].width = max_length + 2

def cramers_v(x, y):
    confusion_matrix = pd.crosstab(x, y)
    chi2 = stats.chi2_contingency(confusion_matrix)[0]
    n = confusion_matrix.sum().sum()
    phi2 = chi2 / n
    r, k = confusion_matrix.shape
    return np.sqrt(phi2 / min((k-1), (r-1)))

# ==========================================
# 2. SEKMELER
# ==========================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📂 1. Veri Yükleme", 
    "🛠️ 2. Değişkenler & Kodlama", 
    "📈 3. Normallik & Frekans", 
    "📊 4. İleri Analiz & Testler"
])

# --- TAB 1: VERİ YÜKLEME ---
with tab1:
    uploaded_file = st.file_uploader("Excel Dosyanızı Yükleyin", type=["xlsx", "xls"])
    if uploaded_file:
        df = pd.read_excel(uploaded_file)
        selected_cols = st.multiselect("Dahil Edilecek Sütunlar:", df.columns, default=df.columns.tolist())
        if st.button("Veriyi Onayla"):
            st.session_state.processed_df = df[selected_cols].copy()
            st.session_state.var_types = {col: "Seçilmedi" for col in selected_cols}
            st.success("Veri onaylandı, 2. Sekmeye geçin.")

# --- TAB 2: DEĞİŞKEN, KODLAMA VE ÖLÇEKLER ---
with tab2:
    if st.session_state.processed_df is not None:
        current_df = st.session_state.processed_df
        st.header("1. Toplu Değişken Türü Atama")
        all_cols = current_df.columns.tolist()
        
        nom_cols = st.multiselect("Nominal (Kategorik):", all_cols)
        ord_cols = st.multiselect("Ordinal (Sıralı):", [c for c in all_cols if c not in nom_cols])
        scale_cols = st.multiselect("Scale (Sürekli/Ölçek):", [c for c in all_cols if c not in nom_cols and c not in ord_cols])
        
        if st.button("Kaydet"):
            for c in nom_cols: st.session_state.var_types[c] = "Nominal"
            for c in ord_cols: st.session_state.var_types[c] = "Ordinal"
            for c in scale_cols: st.session_state.var_types[c] = "Scale"
            st.success("Kaydedildi!")

        st.divider()
        st.header("2. Kategorik Kodlama (Çıktılarda İsmi Korunur!)")
        nom_ord_cols = [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]]
        if nom_ord_cols:
            cat_col = st.selectbox("Sayısal Değere Çevrilecek Sütunu Seçin:", nom_ord_cols)
            unique_vals = current_df[cat_col].dropna().unique()
            
            map_dict = {}; rev_map = {}
            cols_map = st.columns(4)
            for i, val in enumerate(unique_vals):
                with cols_map[i % 4]:
                    new_val = st.text_input(f"'{val}' -> Yeni Değer:", key=f"map_{cat_col}_{val}")
                    if new_val:
                        try: num_val = float(new_val) if '.' in new_val else int(new_val)
                        except ValueError: num_val = new_val
                        map_dict[val] = num_val
                        rev_map[num_val] = val # Tablolarda göstermek için orijinal ismi sakla
            
            if st.button(f"Sisteme İşle") and map_dict:
                st.session_state.val_labels[cat_col] = rev_map
                st.session_state.processed_df[cat_col] = st.session_state.processed_df[cat_col].replace(map_dict)
                st.success(f"'{cat_col}' kodlandı! Çıktılarda orijinal etiketleri (Kadın, Erkek vb.) kullanılacak.")

        st.divider()
        st.header("3. Ölçek Grupları")
        num_scales = st.number_input("Kaç farklı ölçek var? (Yoksa 0)", min_value=0, max_value=10, value=0)
        
        for i in range(num_scales):
            st.subheader(f"📌 {i+1}. Ölçek")
            s_name = st.text_input(f"Ölçeğin Adı:", key=f"s_n_{i}")
            s_items = st.multiselect(f"Maddeleri seçin:", scale_cols, key=f"s_i_{i}")
            
            if s_items:
                rev_items = st.multiselect("Ters maddeleri seçin:", s_items, key=f"s_r_{i}")
                max_val = st.number_input("Likert Maksimum (Örn 5):", min_value=2, value=5, key=f"s_m_{i}")
                if st.button(f"🔄 Ters Çevir", key=f"s_b_{i}") and rev_items:
                    for r in rev_items: current_df[r] = (max_val + 1) - current_df[r]
                    st.success("Ters kodlandı!")
                if len(s_items) > 1 and st.button(f"🧪 Güvenilirlik Testleri (Cronbach, KMO)", key=f"test_{i}"):
                    cln = current_df[s_items].dropna()
                    alpha, _ = pg.cronbach_alpha(data=cln)
                    st.success(f"**Cronbach's Alpha:** {alpha:.3f}")
                    try:
                        _, kmo = calculate_kmo(cln); chi, p = calculate_bartlett_sphericity(cln)
                        st.info(f"**KMO:** {kmo:.3f} | **Bartlett p:** {p:.3f}")
                    except Exception: st.warning("KMO/Bartlett hesaplanamadı.")
                
                score_type = st.radio("Puanlama:", ["Ortalama Al", "Topla"], key=f"rad_{i}")
                if st.button(f"➕ Puanı Veri Setine Ekle", key=f"add_{i}"):
                    if "Ortalama" in score_type: current_df[s_name] = current_df[s_items].mean(axis=1)
                    else: current_df[s_name] = current_df[s_items].sum(axis=1)
                    st.session_state.var_types[s_name] = "Scale"
                    st.success(f"'{s_name}' Eklendi!")

# --- TAB 3: NORMALLİK VE TOPLU FREKANS ---
with tab3:
    if st.session_state.processed_df is not None:
        current_df = st.session_state.processed_df
        
        st.header("1. Toplu Frekans (APA İtalik & Etiketli)")
        cat_cols = [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]]
        freq_cols = st.multiselect("Değişkenleri seçin:", cat_cols)
        
        if freq_cols and st.button("Frekans Tablosu Oluştur"):
            # Orijinal etiketleri geri getiren görsel kopya
            disp_df = current_df.copy()
            for c in freq_cols:
                if c in st.session_state.val_labels: disp_df[c] = disp_df[c].replace(st.session_state.val_labels[c])
            
            freq_data = []
            for col in freq_cols:
                counts = disp_df[col].value_counts().reset_index()
                counts.columns = ['Kategori', 'n']
                counts['%'] = (counts['n'] / len(disp_df) * 100).round(1)
                freq_data.append([col, "", "", ""]) 
                for _, row in counts.iterrows(): freq_data.append(["", row['Kategori'], row['n'], row['%']])
            
            freq_df = pd.DataFrame(freq_data, columns=['Değişken', 'Kategori', 'Frekans (n)', 'Yüzde (%)'])
            st.dataframe(freq_df)
            
            wb = Workbook(); ws = wb.active; ws.title = "Frekans Tablosu"
            ws.append(['Değişken', 'Kategori', 'Frekans (n)', 'Yüzde (%)'])
            for r in dataframe_to_rows(freq_df, index=False, header=False): ws.append(r)
            for i, row in enumerate(freq_data):
                if row[0] != "": ws.cell(row=i+2, column=1).font = Font(name='Times New Roman', size=11, italic=True)
            format_apa_excel(ws)
            buffer = io.BytesIO(); wb.save(buffer)
            st.download_button("📥 İndir", buffer.getvalue(), "Frekans.xlsx")

        st.divider()
        st.header("2. Normallik, Çarpıklık ve Basıklık")
        col_s, col_n = st.columns(2)
        
        with col_s:
            st.subheader("Scale (Ölçek) Değişkenler")
            sc_cols = st.multiselect("Test Edilecekler (Scale):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
            if sc_cols and st.button("Scale Normallik Testi"):
                res = []
                for c in sc_cols:
                    cln = pd.to_numeric(current_df[c], errors='coerce').dropna()
                    stat, p = stats.shapiro(cln)
                    res.append([c, round(p,3), round(stats.skew(cln),3), round(stats.kurtosis(cln),3)])
                st.dataframe(pd.DataFrame(res, columns=["Değişken", "Shapiro p", "Çarpıklık", "Basıklık"]))

        with col_n:
            st.subheader("Nominal (Kategorik) Değişkenler")
            st.info("Sayısal kodlanmış (Örn: 1-2) nominal verilerin çarpıklık ve basıklık kontrolü.")
            nm_cols = st.multiselect("Test Edilecekler (Nominal):", cat_cols)
            if nm_cols and st.button("Nominal Çarpıklık/Basıklık Hesapla"):
                res2 = []
                for c in nm_cols:
                    cln = pd.to_numeric(current_df[c], errors='coerce').dropna()
                    if len(cln) > 2:
                        res2.append([c, round(stats.skew(cln),3), round(stats.kurtosis(cln),3)])
                    else:
                        res2.append([c, "Hata (Kodlanmamış)", "Hata (Kodlanmamış)"])
                st.dataframe(pd.DataFrame(res2, columns=["Değişken", "Çarpıklık", "Basıklık"]))

# --- TAB 4: ANALİZ MERKEZİ ---
with tab4:
    if st.session_state.processed_df is not None:
        current_df = st.session_state.processed_df
        st.header("Test Merkezi")
        
        test_ailesi = st.selectbox("Ne Karşılaştırmak İstiyorsunuz?", [
            "Seçiniz...", "1. Toplu Kategorik APA Tablosu", 
            "2. İki Grup Karşılaştırması (Bağımlı/Bağımsız)", 
            "3. Çoklu Grup Karşılaştırması (ANOVA)", 
            "4. Korelasyon & Regresyon"
        ])
        
        if "Toplu Kategorik" in test_ailesi:
            dep_cat = st.selectbox("Ana Grup Değişkeni (Sütun):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]])
            ind_cats = st.multiselect("Demografik Özellikler (Satırlar):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"] and c != dep_cat])
            
            if st.button("Dev APA Tablosunu Oluştur") and ind_cats:
                # Orijinal etiketleri geri getiren görsel kopya
                disp_df = current_df.dropna(subset=[dep_cat] + ind_cats).copy()
                for c in [dep_cat] + ind_cats:
                    if c in st.session_state.val_labels: disp_df[c] = disp_df[c].replace(st.session_state.val_labels[c])
                
                g_cats = list(disp_df[dep_cat].unique())
                wb = Workbook(); ws = wb.active; ws.title = "Karsilastirma"
                
                headers = ["Değişkenler", "Kategoriler"]
                for gc in g_cats: headers.append(f"{gc} n (%)")
                headers.extend(["Test İstatistiği", "p Değeri", "Etki Büyüklüğü"])
                ws.append(headers)
                
                row_idx = 2
                for icat in ind_cats:
                    ct = pd.crosstab(disp_df[icat], disp_df[dep_cat])
                    ct_pct = pd.crosstab(disp_df[icat], disp_df[dep_cat], normalize='index') * 100
                    
                    # Sayısal veri üzerinden ki-kare hesapla ki hata vermesin
                    num_ct = pd.crosstab(current_df[icat], current_df[dep_cat])
                    chi2, p, _, exp = stats.chi2_contingency(num_ct)
                    cv = cramers_v(current_df[icat], current_df[dep_cat])
                    
                    t_stat = "Fisher" if (exp < 5).any() and num_ct.shape == (2,2) else f"{chi2:.3f}"
                    if t_stat == "Fisher": _, p = stats.fisher_exact(num_ct)
                    
                    for i, cat in enumerate(ct.index):
                        row_data = [icat if i==0 else "", cat]
                        for gc in g_cats:
                            c = ct.loc[cat, gc] if gc in ct.columns else 0
                            pct = ct_pct.loc[cat, gc] if gc in ct_pct.columns else 0
                            row_data.append(f"{c} (%{pct:.1f})")
                        row_data.extend([t_stat, f"{p:.3f}", f"{cv:.3f}"] if i==0 else ["", "", ""])
                        ws.append(row_data)
                        if i == 0: ws.cell(row=row_idx, column=1).font = Font(name='Times New Roman', size=11, italic=True) # DEĞİŞKEN ADI İTALİK
                        row_idx += 1
                
                format_apa_excel(ws)
                buffer = io.BytesIO(); wb.save(buffer)
                st.download_button("📥 APA Tablosunu İndir", buffer.getvalue(), "Tablo_7.xlsx")

        elif "2. İki Grup" in test_ailesi:
            tt = st.radio("Test:", ["Bağımsız Örneklem T-Testi", "Mann-Whitney U", "Bağımlı (Ön Test-Son Test) T-Test", "Wilcoxon (Bağımlı)"])
            if "Bağımlı" in tt or "Wilcoxon" in tt:
                pre = st.selectbox("Ön Test:", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                pos = st.selectbox("Son Test:", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                if st.button("Çalıştır"):
                    cln = current_df[[pre, pos]].dropna()
                    st.write(pg.ttest(cln[pre], cln[pos], paired=True) if "T-Test" in tt else pg.wilcoxon(cln[pre], cln[pos]))
            else:
                ind = st.selectbox("Bağımsız (2 Grup):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]])
                dep = st.selectbox("Bağımlı (Ölçek):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                if st.button("Çalıştır"):
                    cln = current_df[[ind, dep]].dropna()
                    g1, g2 = [g for n, g in cln.groupby(ind)[dep]]
                    st.write(pg.ttest(g1, g2) if "T-Testi" in tt else pg.mwu(g1, g2))
        
        elif "3. Çoklu Grup" in test_ailesi:
            ind = st.selectbox("Bağımsız (3+ Grup):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]])
            dep = st.selectbox("Bağımlı (Ölçek):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
            tt = st.radio("Test:", ["Klasik ANOVA", "Welch ANOVA", "Kruskal-Wallis"])
            if st.button("Çalıştır"):
                cln = current_df[[ind, dep]].dropna()
                if "Klasik" in tt: st.write(pg.anova(data=cln, dv=dep, between=ind))
                elif "Welch" in tt: st.write(pg.welch_anova(data=cln, dv=dep, between=ind))
                else: st.write(pg.kruskal(data=cln, dv=dep, between=ind))
                
        # GERİ GETİRİLEN KORELASYON VE REGRESYON MODÜLÜ
        elif "4. Korelasyon" in test_ailesi:
            tt = st.radio("Test Seçin:", ["Pearson", "Spearman", "Kendall Tau-b", "Basit/Çoklu Regresyon"])
            if "Regresyon" in tt:
                y = st.selectbox("Bağımlı Değişken (Y):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                x = st.multiselect("Bağımsız Değişken(ler) (X):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                if st.button("Regresyon Modelini Kur") and x:
                    cln = current_df[[y] + x].dropna()
                    model = sm.OLS(cln[y], sm.add_constant(cln[x])).fit()
                    st.text(model.summary())
            else:
                v1 = st.selectbox("1. Değişken:", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                v2 = st.selectbox("2. Değişken:", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
                if st.button("Korelasyonu Hesapla"):
                    cln = current_df[[v1, v2]].dropna()
                    method = "pearson" if "Pearson" in tt else "spearman" if "Spearman" in tt else "kendall"
                    st.write(pg.corr(cln[v1], cln[v2], method=method))
