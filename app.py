import streamlit as st
import pandas as pd
import numpy as np
import scipy.stats as stats
import io
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# ==========================================
# 1. SAYFA AYARLARI VE HAFIZA (SESSION STATE)
# ==========================================
st.set_page_config(page_title="Otonom SPSS Asistanı", layout="wide")
st.title("📊 Otonom Veri Analiz ve Ön İşleme Asistanı")

# Verilerin hafızada tutulması
if "raw_df" not in st.session_state:
    st.session_state.raw_df = None
if "processed_df" not in st.session_state:
    st.session_state.processed_df = None
if "var_types" not in st.session_state:
    st.session_state.var_types = {}

# ==========================================
# YARDIMCI FONKSİYONLAR (İSTATİSTİK & EXCEL)
# ==========================================
def calculate_effect_size_t(g1, g2):
    # T-testi için Cohen's d
    n1, n2 = len(g1), len(g2)
    var1, var2 = np.var(g1, ddof=1), np.var(g2, ddof=1)
    pooled_sd = np.sqrt(((n1 - 1) * var1 + (n2 - 1) * var2) / (n1 + n2 - 2))
    return (np.mean(g1) - np.mean(g2)) / pooled_sd if pooled_sd > 0 else 0

def format_apa_excel(ws):
    # Excel tablosunu APA formatına (Görseldeki gibi) dönüştürür
    thin = Side(border_style="thin", color="000000")
    thick = Side(border_style="medium", color="000000")
    
    ws.sheet_view.showGridLines = False # Kılavuz çizgilerini kapat
    
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name='Times New Roman', size=11)
            cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Sütun genişliklerini ayarla
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter 
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(cell.value)
            except:
                pass
        ws.column_dimensions[column].width = max_length + 2

# ==========================================
# 2. SEKMELİ ARAYÜZ (WORKFLOW)
# ==========================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📂 1. Veri Yükleme", 
    "🛠️ 2. Değişken Türleri & Kodlama", 
    "📈 3. Normallik & Homojenlik", 
    "📊 4. Analiz & Çıktı"
])

# --- TAB 1: VERİ YÜKLEME VE FİLTRELEME ---
with tab1:
    st.header("Veri Yükleme ve Sütun Seçimi")
    uploaded_file = st.file_uploader("Ham Excel Dosyanızı Yükleyin", type=["xlsx", "xls"])
    
    if uploaded_file:
        df = pd.read_excel(uploaded_file)
        st.session_state.raw_df = df
        
        all_cols = df.columns.tolist()
        selected_cols = st.multiselect("Analize DAHİL EDİLECEK sütunları seçin (Gereksizleri çıkarın):", all_cols, default=all_cols)
        
        if st.button("Veriyi Onayla ve İlerle"):
            st.session_state.processed_df = df[selected_cols].copy()
            st.success("Veri başarıyla filtrelendi! 2. Sekmeye geçebilirsiniz.")
            
# --- TAB 2: TÜR BELİRLEME & KODLAMA ---
with tab2:
    if st.session_state.processed_df is not None:
        current_df = st.session_state.processed_df
        st.header("Değişken Görünümü (Variable View) & Kodlama")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Değişken Türlerini Belirle")
            for col in current_df.columns:
                val = st.selectbox(f"{col} Türü:", ["Seçiniz", "Nominal", "Ordinal", "Scale"], key=f"type_{col}")
                if val != "Seçiniz":
                    st.session_state.var_types[col] = val
                    
        with col2:
            st.subheader("Kategorik Veri Kodlama (Örn: Kadın=1)")
            nom_ord_cols = [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]]
            if nom_ord_cols:
                cat_col = st.selectbox("Kodlanacak Sütun:", nom_ord_cols)
                unique_vals = current_df[cat_col].dropna().unique()
                
                map_dict = {}
                for uv in unique_vals:
                    new_val = st.text_input(f"'{uv}' için yeni sayısal değer:", key=f"map_{cat_col}_{uv}")
                    if new_val:
                        map_dict[uv] = float(new_val) if '.' in new_val else int(new_val)
                
                if st.button(f"{cat_col} Sütununu Kodla"):
                    st.session_state.processed_df[cat_col] = st.session_state.processed_df[cat_col].replace(map_dict)
                    st.success("Kodlama uygulandı!")
            
            st.divider()
            st.subheader("Ters Madde Çevirici")
            scale_cols = [c for c, t in st.session_state.var_types.items() if t == "Scale"]
            if scale_cols:
                rev_cols = st.multiselect("Ters Çevrilecek Ölçek Maddeleri:", scale_cols)
                max_scale = st.number_input("Ölçek Maksimum Değeri (Örn: 5):", min_value=2, value=5)
                if st.button("Maddeleri Ters Çevir"):
                    for rc in rev_cols:
                        st.session_state.processed_df[rc] = (max_scale + 1) - st.session_state.processed_df[rc]
                    st.success("Ters kodlama başarılı!")

# --- TAB 3: NORMALLİK & HOMOJENLİK ---
with tab3:
    if st.session_state.processed_df is not None:
        st.header("Normallik ve Varyans Homojenliği Ön Testleri")
        current_df = st.session_state.processed_df
        
        st.subheader("Çarpıklık ve Basıklık (Normallik)")
        norm_cols = st.multiselect("Normalliğine bakılacak değişkenleri seçin:", current_df.columns)
        
        if norm_cols:
            norm_data = []
            for c in norm_cols:
                # Sayısal olmayan değerleri temizle
                clean_series = pd.to_numeric(current_df[c], errors='coerce').dropna()
                if len(clean_series) > 3:
                    skew = stats.skew(clean_series)
                    kurt = stats.kurtosis(clean_series)
                    norm_data.append([c, round(skew, 3), round(kurt, 3)])
            
            norm_df = pd.DataFrame(norm_data, columns=["Değişken", "Çarpıklık (Skewness)", "Basıklık (Kurtosis)"])
            st.dataframe(norm_df)
            
        st.subheader("Levene Testi (Homojenlik - ANOVA Öncesi)")
        group_col = st.selectbox("Grup Değişkeni (Nominal):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]], key="levene_group")
        test_col = st.selectbox("Test Edilecek Değişken (Scale):", [c for c, t in st.session_state.var_types.items() if t == "Scale"], key="levene_test")
        
        if st.button("Homojenliği Test Et"):
            groups = [group.dropna() for name, group in current_df.groupby(group_col)[test_col]]
            if len(groups) > 1:
                stat, p = stats.levene(*groups)
                st.write(f"**Levene İstatistiği:** {stat:.3f} | **p değeri:** {p:.3f}")
                if p > 0.05:
                    st.success("Varyanslar homojen (ANOVA yapılabilir).")
                else:
                    st.warning("Varyanslar homojen değil! (Welch ANOVA veya Non-Parametrik önerilir).")

# --- TAB 4: ANALİZ & EXCEL ÇIKTISI ---
with tab4:
    if st.session_state.processed_df is not None:
        st.header("Otonom Analiz ve Makale/Tez Çıktısı")
        current_df = st.session_state.processed_df
        
        st.write("Bu bölüm, seçtiğiniz bağımsız değişkene göre otomatik olarak Independent T-Test veya ANOVA yapar ve APA formatında Excel'e aktarır.")
        
        ind_var = st.selectbox("Bağımsız Değişken (Gruplar - Örn: Cinsiyet, Yaşam Yeri):", [c for c, t in st.session_state.var_types.items() if t in ["Nominal", "Ordinal"]])
        dep_var = st.selectbox("Bağımlı Değişken (Örn: Ölçek Puanı):", [c for c, t in st.session_state.var_types.items() if t == "Scale"])
        
        if st.button("Analizi Gerçekleştir ve Tabloyu Oluştur"):
            # Veri hazırlığı
            clean_df = current_df[[ind_var, dep_var]].dropna()
            clean_df[dep_var] = pd.to_numeric(clean_df[dep_var], errors='coerce')
            clean_df = clean_df.dropna()
            
            groups = [group for name, group in clean_df.groupby(ind_var)[dep_var]]
            group_names = list(clean_df.groupby(ind_var).groups.keys())
            
            wb = Workbook()
            ws = wb.active
            ws.title = "Analiz Çıktısı"
            
            # APA Başlıkları
            headers = ["Değişken / Gruplar", "X̄±SS / Medyan(IQR)", "Test İstatistiği", "p", "Etki Büyüklüğü"]
            ws.append(headers)
            
            # Değişken İtaliği (Görseldeki gibi)
            ws.append([ind_var, "", "", "", ""])
            ws.cell(row=2, column=1).font = Font(name='Times New Roman', size=11, italic=True)
            
            test_stat = ""
            p_val = ""
            effect_size = ""
            
            # 2 Grup Varsa (T-Test)
            if len(groups) == 2:
                t_stat, p = stats.ttest_ind(groups[0], groups[1])
                d = calculate_effect_size_t(groups[0], groups[1])
                test_stat = f"t = {t_stat:.3f}"
                p_val = f"{p:.3f}"
                effect_size = f"{d:.3f}"
                
            # 3 veya Daha Fazla Grup Varsa (ANOVA)
            elif len(groups) > 2:
                f_stat, p = stats.f_oneway(*groups)
                # Basit Eta-Squared hesaplaması
                ss_between = sum(len(g) * (np.mean(g) - np.mean(clean_df[dep_var]))**2 for g in groups)
                ss_total = sum((clean_df[dep_var] - np.mean(clean_df[dep_var]))**2)
                eta = ss_between / ss_total if ss_total > 0 else 0
                test_stat = f"F = {f_stat:.3f}"
                p_val = f"{p:.3f}"
                effect_size = f"{eta:.3f}"
            
            # Grupların satırlarını tabloya ekle
            start_row = ws.max_row + 1
            for i, (name, group_data) in enumerate(zip(group_names, groups)):
                mean = np.mean(group_data)
                std = np.std(group_data, ddof=1)
                desc = f"{mean:.2f} ± {std:.2f}"
                
                # Sadece ilk grubun karşısına test sonuçlarını yaz (Görseldeki format)
                if i == 0:
                    ws.append([f"  {name}", desc, test_stat, p_val, effect_size])
                else:
                    ws.append([f"  {name}", desc, "", "", ""])

            format_apa_excel(ws)
            
            # Kalın çizgiler (APA stili)
            thick_border = Border(top=Side(style='medium'), bottom=Side(style='medium'))
            bottom_border = Border(bottom=Side(style='medium'))
            
            for cell in ws[1]: # Başlık satırı sınırları
                cell.border = thick_border
            for cell in ws[ws.max_row]: # Tablo sonu sınırı
                cell.border = bottom_border

            # Excel dosyasını indirmeye hazır hale getirme
            excel_buffer = io.BytesIO()
            wb.save(excel_buffer)
            excel_data = excel_buffer.getvalue()
            
            st.success("Analiz tamamlandı ve Excel tablosu oluşturuldu!")
            
            st.download_button(
                label="📥 Çıktıyı APA Formatlı Excel Olarak İndir",
                data=excel_data,
                file_name="Tez_Analiz_Tablosu.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )