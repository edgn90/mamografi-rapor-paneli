import io
import re
from datetime import datetime
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Mamografi İşlem Raporlama Paneli",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="expanded",
)

REQUIRED_COLUMNS = [
    "Erişim Numarası",
    "Hasta Adı Soyadı",
    "Hasta Yaşı",
    "Doktor",
    "Kurum",
    "Kayıt Tarihi",
    "İptal Tarihi",
]

TURKISH_DAYS = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}


def normalize_text(series: pd.Series) -> pd.Series:
    return (
        series.fillna("BELİRTİLMEMİŞ")
        .astype(str)
        .apply(lambda x: re.sub(r"\s+", " ", x).strip())
    )


def classify_institution(name: str) -> str:
    upper_name = name.upper()
    if "MOBİL" in upper_name:
        return "Mobil Tarama"
    if "KANSER ERKEN TEŞHİS" in upper_name or "KETEM" in upper_name:
        return "KETEM"
    if "SAĞLIKLI HAYAT" in upper_name or "SHM" in upper_name:
        return "Sağlıklı Hayat Merkezi (SHM)"
    if "HASTANESİ" in upper_name or "HASTANE" in upper_name or "EAH" in upper_name or "EK HİZMET" in upper_name:
        return "Hastane"
    if "İLÇE SAĞLIK" in upper_name:
        return "İlçe Sağlık Müdürlüğü"
    return "Diğer"


@st.cache_data(show_spinner=False)
def load_and_clean_files(uploaded_files_bytes: list[tuple[str, bytes]], drop_duplicates: bool) -> pd.DataFrame:
    frames = []
    for file_name, file_bytes in uploaded_files_bytes:
        excel_buffer = io.BytesIO(file_bytes)
        xls = pd.ExcelFile(excel_buffer)
        for sheet in xls.sheet_names:
            df_sheet = pd.read_excel(xls, sheet_name=sheet)
            missing = [col for col in REQUIRED_COLUMNS if col not in df_sheet.columns]
            if missing:
                raise ValueError(
                    f"'{file_name}' ({sheet}) dosyasında zorunlu sütunlar eksik: {', '.join(missing)}"
                )
            df_sheet["Kaynak Dosya"] = file_name
            frames.append(df_sheet)

    if not frames:
        return pd.DataFrame()

    df = pd.concat(frames, ignore_index=True)

    # Metin temizliği (fazla boşlukların giderilmesi)
    df["Kurum"] = normalize_text(df["Kurum"])
    df["Doktor"] = normalize_text(df["Doktor"])
    df["Erişim Numarası"] = df["Erişim Numarası"].astype(str).str.strip()

    if drop_duplicates:
        df = df.drop_duplicates(subset=["Erişim Numarası"], keep="first").copy()

    # Tarih dönüşümleri
    df["Kayıt Tarihi"] = pd.to_datetime(df["Kayıt Tarihi"], errors="coerce")
    df["İptal Tarihi"] = pd.to_datetime(df["İptal Tarihi"], errors="coerce")
    df = df.dropna(subset=["Kayıt Tarihi"]).copy()

    df["Tarih"] = df["Kayıt Tarihi"].dt.date
    df["Gün Adı"] = df["Kayıt Tarihi"].dt.dayofweek.map(TURKISH_DAYS)
    df["Hafta Sonu"] = df["Kayıt Tarihi"].dt.dayofweek >= 5
    df["Durum"] = df["İptal Tarihi"].isna().map({True: "Aktif", False: "İptal"})
    df["Kurum Tipi"] = df["Kurum"].apply(classify_institution)

    return df


def build_excel_export(
    pivot_df: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    filtered_raw: pd.DataFrame,
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pivot_df.to_excel(writer, sheet_name="Kurum_Gun_Matrisi")
        kurum_summary.to_excel(writer, sheet_name="Kurum_Ozeti", index=False)
        daily_summary.to_excel(writer, sheet_name="Gunluk_Ozet", index=False)

        export_cols = [
            "Erişim Numarası",
            "Durum",
            "Kurum",
            "Kurum Tipi",
            "Doktor",
            "Hasta Adı Soyadı",
            "Hasta Yaşı",
            "Not",
            "Kayıt Tarihi",
            "İptal Tarihi",
        ]
        available_cols = [c for c in export_cols if c in filtered_raw.columns]
        filtered_raw[available_cols].to_excel(writer, sheet_name="Detay_Kayitlar", index=False)

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for col in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 12), 55)

    return output.getvalue()


st.title("🩺 Kurum ve Gün Bazlı Mamografi İşlem Raporlama Sistemi")
st.caption(
    "PACS / HBYS Erişim Listesi (`AccessionList_*.xlsx`) dosyalarınızı yükleyerek kurum ve gün bazında işlem sayılarını analiz edin."
)

uploaded_files = st.file_uploader(
    "Excel Dosyalarını Yükleyin (Birden fazla dosya seçebilirsiniz)",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    help="Erişim Numarası, Kurum, Doktor, Kayıt Tarihi ve İptal Tarihi sütunlarını içeren Excel dosyaları.",
)

if not uploaded_files:
    st.info("👆 Başlamak için yukarıdaki alandan bir veya birden fazla `AccessionList` Excel dosyası yükleyin.")
    st.stop()

files_payload = [(f.name, f.getvalue()) for f in uploaded_files]

with st.sidebar:
    st.header("⚙️ Raporlama Filtreleri")
    drop_dups = st.checkbox(
        "Mükerrer Erişim Numaralarını Temizle",
        value=True,
        help="Birden fazla dosya yüklendiğinde aynı Erişim Numarasına sahip kayıtları tekilleştirir.",
    )

try:
    df_all = load_and_clean_files(files_payload, drop_dups)
except Exception as exc:
    st.error(f"Dosya okunurken hata oluştu: {exc}")
    st.stop()

if df_all.empty:
    st.warning("Yüklenen dosyalarda geçerli kayıt bulunamadı.")
    st.stop()

with st.sidebar:
    status_choice = st.radio(
        "İşlem Durumu",
        options=["Sadece Aktif İşlemler", "Tüm Kayıtlar (Aktif + İptal)", "Sadece İptal Edilenler"],
        index=0,
        help="İptal Tarihi boş olan kayıtlar 'Aktif İşlem' olarak kabul edilir.",
    )

    min_date = df_all["Tarih"].min()
    max_date = df_all["Tarih"].max()
    date_range = st.date_input(
        "Kayıt Tarihi Aralığı",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )

    exclude_weekends = st.checkbox("Hafta Sonlarını (Cmt-Paz) Hariç Tut", value=False)

    all_types = sorted(df_all["Kurum Tipi"].unique().tolist())
    selected_types = st.multiselect("Kurum Türü", options=all_types, default=all_types)

    available_kurums = sorted(
        df_all[df_all["Kurum Tipi"].isin(selected_types)]["Kurum"].unique().tolist()
    )
    selected_kurums = st.multiselect(
        "Kurum Seçimi (Boş bırakılırsa tümü)",
        options=available_kurums,
        default=[],
        placeholder="Tüm kurumlar dahil...",
    )

    all_doctors = sorted(df_all["Doktor"].unique().tolist())
    selected_doctors = st.multiselect(
        "Doktor Seçimi (Boş bırakılırsa tümü)",
        options=all_doctors,
        default=[],
        placeholder="Tüm doktorlar dahil...",
    )

if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = date_range
else:
    start_date = end_date = date_range if not isinstance(date_range, tuple) else date_range[0]

base_filtered = df_all[
    (df_all["Tarih"] >= start_date)
    & (df_all["Tarih"] <= end_date)
    & (df_all["Kurum Tipi"].isin(selected_types))
].copy()

if exclude_weekends:
    base_filtered = base_filtered[~base_filtered["Hafta Sonu"]]

if selected_kurums:
    base_filtered = base_filtered[base_filtered["Kurum"].isin(selected_kurums)]

if selected_doctors:
    base_filtered = base_filtered[base_filtered["Doktor"].isin(selected_doctors)]

if status_choice == "Sadece Aktif İşlemler":
    df_filtered = base_filtered[base_filtered["Durum"] == "Aktif"].copy()
elif status_choice == "Sadece İptal Edilenler":
    df_filtered = base_filtered[base_filtered["Durum"] == "İptal"].copy()
else:
    df_filtered = base_filtered.copy()

if df_filtered.empty:
    st.warning("Seçilen filtrelere uygun kayıt bulunamadı. Lütfen filtreleri genişletin.")
    st.stop()

# KPI Kartları
total_active = int((base_filtered["Durum"] == "Aktif").sum())
total_cancelled = int((base_filtered["Durum"] == "İptal").sum())
total_all = len(base_filtered)
cancel_rate = (total_cancelled / total_all * 100) if total_all > 0 else 0.0

unique_kurum_count = df_filtered["Kurum"].nunique()
unique_day_count = df_filtered["Tarih"].nunique()
daily_counts_series = df_filtered.groupby("Tarih").size()
avg_daily = daily_counts_series.mean() if not daily_counts_series.empty else 0.0
peak_day = daily_counts_series.idxmax() if not daily_counts_series.empty else None
peak_day_val = int(daily_counts_series.max()) if not daily_counts_series.empty else 0

kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)
kpi1.metric("Seçili İşlem Sayısı", f"{len(df_filtered):,}".replace(",", "."))
kpi2.metric("Aktif İşlem (Filtre İçi)", f"{total_active:,}".replace(",", "."))
kpi3.metric(
    "İptal Edilen Kayıt",
    f"{total_cancelled:,}".replace(",", "."),
    delta=f"%{cancel_rate:.2f} iptal oranı",
    delta_color="inverse",
)
kpi4.metric("Aktif Kurum / Gün", f"{unique_kurum_count} Kurum / {unique_day_count} Gün")
kpi5.metric(
    "Günlük Ort. İşlem",
    f"{avg_daily:,.1f}".replace(",", "."),
    delta=f"Zirve: {peak_day.strftime('%d.%m.%Y')} ({peak_day_val})" if peak_day else None,
)

st.divider()

# Kurum x Gün Pivot Matrisi
df_filtered["Tarih_Str"] = pd.to_datetime(df_filtered["Tarih"]).dt.strftime("%d.%m.%Y")
sorted_dates = (
    df_filtered[["Tarih", "Tarih_Str"]]
    .drop_duplicates()
    .sort_values("Tarih")["Tarih_Str"]
    .tolist()
)

pivot_matrix = pd.pivot_table(
    df_filtered,
    index="Kurum",
    columns="Tarih_Str",
    values="Erişim Numarası",
    aggfunc="count",
    fill_value=0,
)
pivot_matrix = pivot_matrix.reindex(columns=sorted_dates, fill_value=0)
pivot_matrix["TOPLAM"] = pivot_matrix.sum(axis=1)
pivot_matrix["GÜNLÜK ORT."] = (pivot_matrix["TOPLAM"] / max(len(sorted_dates), 1)).round(1)
pivot_matrix = pivot_matrix.sort_values("TOPLAM", ascending=False)

total_row = pivot_matrix[sorted_dates + ["TOPLAM"]].sum(axis=0)
total_row["GÜNLÜK ORT."] = round(total_row["TOPLAM"] / max(len(sorted_dates), 1), 1)
pivot_with_totals = pd.concat(
    [pivot_matrix, pd.DataFrame(total_row).T.rename(index={0: "GENEL TOPLAM"})]
)

# Kurum Özeti
kurum_grp = (
    base_filtered.groupby(["Kurum", "Kurum Tipi"])
    .agg(
        Toplam_Kayit=("Erişim Numarası", "count"),
        Aktif_Islem=("Durum", lambda s: (s == "Aktif").sum()),
        Iptal_Sayisi=("Durum", lambda s: (s == "İptal").sum()),
        Calisilan_Gun=("Tarih", "nunique"),
        Doktor_Sayisi=("Doktor", "nunique"),
        Ort_Hasta_Yasi=("Hasta Yaşı", "mean"),
    )
    .reset_index()
)
kurum_grp["Iptal_Orani_%"] = (kurum_grp["Iptal_Sayisi"] / kurum_grp["Toplam_Kayit"] * 100).round(2)
kurum_grp["Gunluk_Aktif_Ort"] = (kurum_grp["Aktif_Islem"] / kurum_grp["Calisilan_Gun"].clip(lower=1)).round(1)
kurum_grp["Pay_%"] = (kurum_grp["Aktif_Islem"] / max(kurum_grp["Aktif_Islem"].sum(), 1) * 100).round(2)
kurum_grp["Ort_Hasta_Yasi"] = kurum_grp["Ort_Hasta_Yasi"].round(1)
kurum_grp = kurum_grp.sort_values("Aktif_Islem", ascending=False)

# Günlük Özet
daily_grp = (
    base_filtered.groupby(["Tarih", "Gün Adı", "Hafta Sonu"])
    .agg(
        Toplam_Kayit=("Erişim Numarası", "count"),
        Aktif_Islem=("Durum", lambda s: (s == "Aktif").sum()),
        Iptal_Sayisi=("Durum", lambda s: (s == "İptal").sum()),
        Aktif_Kurum_Sayisi=("Kurum", "nunique"),
    )
    .reset_index()
    .sort_values("Tarih")
)
daily_grp["Tarih_Str"] = pd.to_datetime(daily_grp["Tarih"]).dt.strftime("%d.%m.%Y")

excel_bytes = build_excel_export(pivot_with_totals, kurum_grp, daily_grp, df_filtered)
st.download_button(
    label="📥 Tüm Raporu Excel Olarak İndir (.xlsx)",
    data=excel_bytes,
    file_name=f"Mamografi_Kurum_Gun_Raporu_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

tab1, tab2, tab3, tab4 = st.tabs(
    [
        "📊 Kurum x Gün Matrisi",
        "🏥 Kurum Bazlı Rapor",
        "📅 Gün Gün Trend & Dağılım",
        "👨‍⚕️ Doktor & İptal Analizi",
    ]
)

with tab1:
    st.subheader("Kurum Bazında Günlük İşlem Sayıları Matrisi")
    col_opt1, col_opt2 = st.columns([1, 3])
    with col_opt1:
        use_heatmap = st.checkbox("Renk Yoğunluğu (Isı Haritası) Göster", value=True)
    with col_opt2:
        kurum_search = st.text_input("Tabloda Kurum Ara", placeholder="Örn: PENDİK, KETEM, DEVLET HASTANESİ...")

    display_pivot = pivot_with_totals.copy()
    if kurum_search.strip():
        mask = display_pivot.index.str.contains(kurum_search.strip(), case=False, na=False)
        mask[-1] = True
        display_pivot = display_pivot[mask]

    if use_heatmap and len(display_pivot) > 1:
        styled_pivot = (
            display_pivot.style.background_gradient(
                cmap="Blues",
                subset=pd.IndexSlice[display_pivot.index[:-1], sorted_dates],
            )
            .format("{:.0f}", subset=sorted_dates + ["TOPLAM"])
            .format("{:.1f}", subset=["GÜNLÜK ORT."])
        )
        st.dataframe(styled_pivot, use_container_width=True, height=620)
    else:
        st.dataframe(display_pivot, use_container_width=True, height=620)

with tab2:
    st.subheader("Kurum Bazlı Performans ve Hacim Özeti")
    top_n = st.slider(
        "Grafikte Gösterilecek Kurum Sayısı",
        min_value=5,
        max_value=min(50, max(5, len(kurum_grp))),
        value=min(20, len(kurum_grp)),
    )
    fig_kurum = px.bar(
        kurum_grp.head(top_n).sort_values("Aktif_Islem", ascending=True),
        x="Aktif_Islem",
        y="Kurum",
        color="Kurum Tipi",
        orientation="h",
        text="Aktif_Islem",
        title=f"En Yüksek Aktif İşlem Hacmine Sahip İlk {top_n} Kurum",
        labels={"Aktif_Islem": "Aktif İşlem Sayısı", "Kurum": ""},
    )
    fig_kurum.update_traces(textposition="outside")
    fig_kurum.update_layout(height=max(420, top_n * 28), yaxis=dict(tickfont=dict(size=11)))
    st.plotly_chart(fig_kurum, use_container_width=True)

    st.dataframe(
        kurum_grp.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Calisilan_Gun": "Aktif Gün",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Doktor_Sayisi": "Doktor Sayısı",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

with tab3:
    st.subheader("Gün Gün İşlem Seyri ve Kurum Karşılaştırması")
    fig_daily = go.Figure()
    fig_daily.add_trace(
        go.Bar(x=daily_grp["Tarih_Str"], y=daily_grp["Aktif_Islem"], name="Aktif İşlem", marker_color="#1f77b4")
    )
    fig_daily.add_trace(
        go.Bar(x=daily_grp["Tarih_Str"], y=daily_grp["Iptal_Sayisi"], name="İptal Edilen", marker_color="#d62728")
    )
    fig_daily.update_layout(
        barmode="stack",
        title="Günlük Aktif ve İptal Edilen İşlem Sayıları",
        xaxis_title="Tarih",
        yaxis_title="İşlem Sayısı",
        hovermode="x unified",
        height=420,
    )
    st.plotly_chart(fig_daily, use_container_width=True)

    default_top5 = kurum_grp["Kurum"].head(5).tolist()
    compare_kurums = st.multiselect(
        "Karşılaştırılacak Kurumları Seçin",
        options=kurum_grp["Kurum"].tolist(),
        default=default_top5,
    )
    if compare_kurums:
        comp_df = (
            df_filtered[df_filtered["Kurum"].isin(compare_kurums)]
            .groupby(["Tarih", "Tarih_Str", "Kurum"])
            .size()
            .reset_index(name="İşlem Sayısı")
            .sort_values("Tarih")
        )
        fig_comp = px.line(
            comp_df,
            x="Tarih_Str",
            y="İşlem Sayısı",
            color="Kurum",
            markers=True,
            title="Seçilen Kurumların Günlük İşlem Değişimi",
            labels={"Tarih_Str": "Tarih"},
        )
        fig_comp.update_layout(height=420, hovermode="x unified")
        st.plotly_chart(fig_comp, use_container_width=True)

    col_d1, col_d2 = st.columns(2)
    with col_d1:
        weekday_order = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
        weekday_df = (
            df_filtered.groupby("Gün Adı")
            .size()
            .reindex(weekday_order, fill_value=0)
            .reset_index(name="Toplam İşlem")
        )
        fig_wd = px.bar(
            weekday_df,
            x="Gün Adı",
            y="Toplam İşlem",
            title="Haftanın Günlerine Göre İşlem Dağılımı",
            text="Toplam İşlem",
        )
        fig_wd.update_traces(textposition="outside")
        st.plotly_chart(fig_wd, use_container_width=True)

    with col_d2:
        st.dataframe(
            daily_grp[["Tarih_Str", "Gün Adı", "Aktif_Islem", "Iptal_Sayisi", "Toplam_Kayit", "Aktif_Kurum_Sayisi"]].rename(
                columns={
                    "Tarih_Str": "Tarih",
                    "Aktif_Islem": "Aktif İşlem",
                    "Iptal_Sayisi": "İptal",
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Kurum_Sayisi": "Kurum Sayısı",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=380,
        )

with tab4:
    st.subheader("Doktor Bazlı İşlem Dağılımı ve İptal Analizi")
    col_doc, col_can = st.columns(2)
    with col_doc:
        doc_df = (
            df_filtered.groupby("Doktor")
            .agg(
                Islem_Sayisi=("Erişim Numarası", "count"),
                Kurum_Sayisi=("Kurum", "nunique"),
                Aktif_Gun=("Tarih", "nunique"),
            )
            .reset_index()
            .sort_values("Islem_Sayisi", ascending=False)
        )
        doc_df["Gunluk_Ort"] = (doc_df["Islem_Sayisi"] / doc_df["Aktif_Gun"].clip(lower=1)).round(1)
        st.dataframe(
            doc_df.rename(
                columns={
                    "Islem_Sayisi": "İşlem Sayısı",
                    "Kurum_Sayisi": "Kurum Sayısı",
                    "Aktif_Gun": "Aktif Gün",
                    "Gunluk_Ort": "Günlük Ort.",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=450,
        )

    with col_can:
        high_cancel = kurum_grp[kurum_grp["Toplam_Kayit"] >= 20].sort_values("Iptal_Orani_%", ascending=False)
        st.dataframe(
            high_cancel[["Kurum", "Toplam_Kayit", "Aktif_Islem", "Iptal_Sayisi", "Iptal_Orani_%"]].rename(
                columns={
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Islem": "Aktif",
                    "Iptal_Sayisi": "İptal",
                    "Iptal_Orani_%": "İptal (%)",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=450,
        )
