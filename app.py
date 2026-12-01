import io
import os
import re
from datetime import datetime

import matplotlib
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
import streamlit as st

st.set_page_config(
    page_title="Mamografi İşlem Raporlama Paneli",
    layout="wide",
    initial_sidebar_state="expanded",
)

REQUIRED_COLUMNS = [
    "Erişim Numarası",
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


def register_pdf_fonts() -> tuple[str, str]:
    """Türkçe karakterleri destekleyen DejaVuSans fontlarını kaydeder."""
    ttf_dir = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
    regular_path = os.path.join(ttf_dir, "DejaVuSans.ttf")
    bold_path = os.path.join(ttf_dir, "DejaVuSans-Bold.ttf")

    if "DejaVuSans" not in pdfmetrics.getRegisteredFontNames() and os.path.exists(regular_path):
        pdfmetrics.registerFont(TTFont("DejaVuSans", regular_path))
    if "DejaVuSans-Bold" not in pdfmetrics.getRegisteredFontNames() and os.path.exists(bold_path):
        pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", bold_path))

    if "DejaVuSans" in pdfmetrics.getRegisteredFontNames():
        return "DejaVuSans", "DejaVuSans-Bold"
    return "Helvetica", "Helvetica-Bold"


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
    if (
        "HASTANESİ" in upper_name
        or "HASTANE" in upper_name
        or "EAH" in upper_name
        or "EK HİZMET" in upper_name
    ):
        return "Hastane"
    if "İLÇE SAĞLIK" in upper_name:
        return "İlçe Sağlık Müdürlüğü"
    return "Diğer"


@st.cache_data(show_spinner=False)
def load_and_clean_files(
    uploaded_files_bytes: list[tuple[str, bytes]], drop_duplicates: bool
) -> pd.DataFrame:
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

    df["Kurum"] = normalize_text(df["Kurum"])
    df["Erişim Numarası"] = df["Erişim Numarası"].astype(str).str.strip()

    if drop_duplicates:
        df = df.drop_duplicates(subset=["Erişim Numarası"], keep="first").copy()

    df["Kayıt Tarihi"] = pd.to_datetime(df["Kayıt Tarihi"], errors="coerce")
    df["İptal Tarihi"] = pd.to_datetime(df["İptal Tarihi"], errors="coerce")
    df = df.dropna(subset=["Kayıt Tarihi"]).copy()

    df["Tarih"] = df["Kayıt Tarihi"].dt.date
    df["Gün Adı"] = df["Kayıt Tarihi"].dt.dayofweek.map(TURKISH_DAYS)
    df["Hafta Sonu"] = df["Kayıt Tarihi"].dt.dayofweek >= 5
    df["Durum"] = df["İptal Tarihi"].isna().map({True: "Aktif", False: "İptal"})
    df["Kurum Tipi"] = df["Kurum"].apply(classify_institution)

    if "Hasta Yaşı" in df.columns:
        df["Hasta Yaşı"] = pd.to_numeric(df["Hasta Yaşı"], errors="coerce")

    return df


def style_worksheet(ws, freeze_cell: str = "B2", bold_last_row: bool = False) -> None:
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    total_fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    total_font = Font(name="Calibri", size=10, bold=True, color="102A43")
    body_font = Font(name="Calibri", size=10, color="1F2933")

    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    max_row = ws.max_row
    max_col = ws.max_column

    for row_idx in range(1, max_row + 1):
        is_header = row_idx == 1
        is_total = bold_last_row and (row_idx == max_row)
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            if is_header:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif is_total:
                cell.fill = total_fill
                cell.font = total_font
                cell.alignment = Alignment(
                    horizontal="left" if col_idx == 1 else "right", vertical="center"
                )
            else:
                cell.font = body_font
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill
                cell.alignment = Alignment(
                    horizontal="left" if col_idx == 1 else "right", vertical="center"
                )

    ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, max_row + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 54)


def build_excel_export(
    pivot_df: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    type_summary: pd.DataFrame,
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pivot_out = pivot_df.reset_index().rename(columns={"index": "Kurum"})
        pivot_out.to_excel(writer, sheet_name="Kurum_Gun_Matrisi", index=False)

        kurum_export = kurum_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Calisilan_Gun": "Aktif Gün",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        kurum_export.to_excel(writer, sheet_name="Kurum_Ozeti", index=False)

        daily_export = daily_summary[
            ["Tarih_Str", "Gün Adı", "Aktif_Islem", "Iptal_Sayisi", "Toplam_Kayit", "Aktif_Kurum_Sayisi"]
        ].rename(
            columns={
                "Tarih_Str": "Tarih",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Kurum_Sayisi": "Aktif Kurum Sayısı",
            }
        )
        daily_export.to_excel(writer, sheet_name="Gunluk_Ozet", index=False)

        type_export = type_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Kurum_Sayisi": "Kurum Sayısı",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        type_export.to_excel(writer, sheet_name="Kurum_Turu_Ozeti", index=False)

        style_worksheet(writer.sheets["Kurum_Gun_Matrisi"], freeze_cell="B2", bold_last_row=True)
        style_worksheet(writer.sheets["Kurum_Ozeti"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Gunluk_Ozet"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Kurum_Turu_Ozeti"], freeze_cell="B2", bold_last_row=False)

    return output.getvalue()


def build_pdf_export(
    pivot_df: pd.DataFrame,
    sorted_dates: list[str],
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    meta_info: dict,
) -> bytes:
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, page_h = landscape(A4)
    margin = 12 * mm
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title="Mamografi İşlem Sayıları Raporu",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=14,
        leading=18,
        textColor=colors.HexColor("#102A43"),
        spaceAfter=4,
    )
    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor("#486581"),
        spaceAfter=8,
    )
    section_style = ParagraphStyle(
        "SectionHeader",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=10.5,
        leading=14,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=6,
        spaceAfter=5,
    )
    cell_left_style = ParagraphStyle(
        "CellLeft",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#1F2933"),
    )
    cell_bold_left_style = ParagraphStyle(
        "CellBoldLeft",
        parent=styles["Normal"],
        fontName=font_bold,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#102A43"),
    )

    elements = []

    elements.append(
        Paragraph("MAMOGRAFİ İŞLEM SAYILARI RAPORU (KURUM VE GÜN BAZLI)", title_style)
    )
    elements.append(
        Paragraph(
            f"Tarih Aralığı: <b>{meta_info['date_range']}</b> &nbsp;|&nbsp; "
            f"İşlem Kapsamı: <b>{meta_info['status_choice']}</b> &nbsp;|&nbsp; "
            f"Rapor Oluşturma: <b>{meta_info['generated_at']}</b>",
            subtitle_style,
        )
    )

    kpi_data = [
        [
            "Seçili İşlem Sayısı",
            "Aktif İşlem",
            "İptal Edilen Kayıt",
            "İptal Oranı",
            "Aktif Kurum / Gün",
            "Günlük Ort. İşlem",
        ],
        [
            meta_info["selected_count"],
            meta_info["active_count"],
            meta_info["cancelled_count"],
            meta_info["cancel_rate"],
            meta_info["kurum_day"],
            meta_info["daily_avg"],
        ],
    ]
    usable_width = page_w - 2 * margin
    kpi_table = Table(kpi_data, colWidths=[usable_width / 6.0] * 6)
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 8),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F0F4F8")),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#102A43")),
                ("FONTNAME", (0, 1), (-1, 1), font_bold),
                ("FONTSIZE", (0, 1), (-1, 1), 10),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BCCCDC")),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    elements.append(kpi_table)
    elements.append(Spacer(1, 6 * mm))

    elements.append(Paragraph("1. Kurum Bazlı İşlem Özeti", section_style))

    kurum_headers = [
        "Sıra",
        "Kurum Adı",
        "Kurum Türü",
        "Aktif",
        "İptal",
        "Toplam",
        "İptal (%)",
        "Aktif Gün",
        "Günlük Ort.",
        "Pay (%)",
    ]
    kurum_rows = [kurum_headers]
    for idx, (_, row) in enumerate(kurum_summary.iterrows(), start=1):
        kurum_rows.append(
            [
                str(idx),
                Paragraph(str(row["Kurum"]), cell_left_style),
                Paragraph(str(row["Kurum Tipi"]), cell_left_style),
                f"{int(row['Aktif_Islem']):,}".replace(",", "."),
                f"{int(row['Iptal_Sayisi']):,}".replace(",", "."),
                f"{int(row['Toplam_Kayit']):,}".replace(",", "."),
                f"%{row['Iptal_Orani_%']:.2f}",
                str(int(row["Calisilan_Gun"])),
                f"{row['Gunluk_Aktif_Ort']:.1f}",
                f"%{row['Pay_%']:.2f}",
            ]
        )

    kurum_col_widths = [
        11 * mm,
        106 * mm,
        42 * mm,
        16 * mm,
        15 * mm,
        17 * mm,
        17 * mm,
        16 * mm,
        17 * mm,
        16 * mm,
    ]
    kurum_table = Table(kurum_rows, colWidths=kurum_col_widths, repeatRows=1)
    kurum_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 7.5),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 7.3),
                ("ALIGN", (0, 0), (0, -1), "CENTER"),
                ("ALIGN", (1, 0), (2, -1), "LEFT"),
                ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.2),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(kurum_table)
    elements.append(PageBreak())

    elements.append(Paragraph("2. Gün Bazlı İşlem Dağılımı", section_style))
    daily_headers = [
        "Tarih",
        "Gün",
        "Aktif İşlem",
        "İptal Edilen",
        "Toplam Kayıt",
        "Aktif Kurum Sayısı",
    ]
    daily_rows = [daily_headers]
    for _, row in daily_summary.iterrows():
        daily_rows.append(
            [
                str(row["Tarih_Str"]),
                str(row["Gün Adı"]),
                f"{int(row['Aktif_Islem']):,}".replace(",", "."),
                f"{int(row['Iptal_Sayisi']):,}".replace(",", "."),
                f"{int(row['Toplam_Kayit']):,}".replace(",", "."),
                str(int(row["Aktif_Kurum_Sayisi"])),
            ]
        )

    daily_table = Table(
        daily_rows,
        colWidths=[35 * mm, 35 * mm, 35 * mm, 35 * mm, 35 * mm, 42 * mm],
        repeatRows=1,
    )
    daily_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 8),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 7.8),
                ("ALIGN", (0, 0), (1, -1), "LEFT"),
                ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ]
        )
    )
    elements.append(daily_table)
    elements.append(PageBreak())

    chunk_size = 13
    date_chunks = [
        sorted_dates[i : i + chunk_size] for i in range(0, len(sorted_dates), chunk_size)
    ]

    for chunk_idx, date_chunk in enumerate(date_chunks, start=1):
        is_last_chunk = chunk_idx == len(date_chunks)
        range_label = f"{date_chunk[0]} – {date_chunk[-1]}"
        elements.append(
            Paragraph(
                f"3. Kurum x Gün İşlem Matrisi ({range_label} | Bölüm {chunk_idx}/{len(date_chunks)})",
                section_style,
            )
        )

        short_headers = [d[:5] for d in date_chunk]
        extra_headers = ["TOPLAM", "G.ORT"] if is_last_chunk else []
        mat_headers = ["Kurum Adı"] + short_headers + extra_headers
        mat_rows = [mat_headers]

        for kurum_name, row in pivot_df.iterrows():
            is_total_row = kurum_name == "GENEL TOPLAM"
            p_style = cell_bold_left_style if is_total_row else cell_left_style
            r_cells = [Paragraph(str(kurum_name), p_style)]
            for d_col in date_chunk:
                val = int(row[d_col])
                r_cells.append(str(val) if val > 0 else "-")
            if is_last_chunk:
                r_cells.append(f"{int(row['TOPLAM']):,}".replace(",", "."))
                r_cells.append(f"{row['GÜNLÜK ORT.']:.1f}")
            mat_rows.append(r_cells)

        num_data_cols = len(date_chunk) + len(extra_headers)
        kurum_col_w = 88 * mm
        rem_w = usable_width - kurum_col_w
        data_col_w = rem_w / max(num_data_cols, 1)
        col_widths = [kurum_col_w] + [data_col_w] * num_data_cols

        mat_table = Table(mat_rows, colWidths=col_widths, repeatRows=1)
        mat_style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), font_bold),
            ("FONTSIZE", (0, 0), (-1, 0), 7),
            ("FONTNAME", (0, 1), (-1, -2), font_regular),
            ("FONTSIZE", (0, 1), (-1, -1), 6.8),
            ("FONTNAME", (0, -1), (-1, -1), font_bold),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
            ("ALIGN", (0, 0), (0, -1), "LEFT"),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]
        if is_last_chunk:
            mat_style_cmds.append(("FONTNAME", (-2, 1), (-1, -1), font_bold))
            mat_style_cmds.append(("BACKGROUND", (-2, 1), (-1, -2), colors.HexColor("#F0F4F8")))

        mat_table.setStyle(TableStyle(mat_style_cmds))
        elements.append(mat_table)

        if not is_last_chunk:
            elements.append(PageBreak())

    def draw_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin,
            8 * mm,
            "Mamografi İşlem Raporlama Sistemi | Kurum ve Gün Bazlı İstatistiksel Çıktı",
        )
        canvas_obj.drawRightString(
            page_w - margin,
            8 * mm,
            f"Sayfa {doc_obj.page}",
        )
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()


# --- BAŞLIK ---
st.title("Kurum ve Gün Bazlı Mamografi İşlem Raporlama Sistemi")
st.caption(
    "PACS / HBYS Erişim Listesi (AccessionList_*.xlsx) dosyalarınızı yükleyerek kurum ve gün bazında işlem sayılarını inceleyin; Excel ve PDF formatında rapor alın."
)

# --- DOSYA YÜKLEME ALANI ---
uploaded_files = st.file_uploader(
    "Excel Dosyalarını Yükleyin (Birden fazla dosya seçebilirsiniz)",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    help="Erişim Numarası, Kurum, Kayıt Tarihi ve İptal Tarihi sütunlarını içeren Excel dosyaları.",
)

if not uploaded_files:
    st.info(
        "Başlamak için yukarıdaki alandan bir veya birden fazla AccessionList Excel dosyası yükleyin."
    )
    st.stop()

files_payload = [(f.name, f.getvalue()) for f in uploaded_files]

with st.sidebar:
    st.header("Raporlama Filtreleri")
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
    selected_types = st.multiselect(
        "Kurum Türü",
        options=all_types,
        default=all_types,
    )

    available_kurums = sorted(
        df_all[df_all["Kurum Tipi"].isin(selected_types)]["Kurum"].unique().tolist()
    )
    selected_kurums = st.multiselect(
        "Kurum Seçimi (Boş bırakılırsa tümü)",
        options=available_kurums,
        default=[],
        placeholder="Tüm kurumlar dahil...",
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

if status_choice == "Sadece Aktif İşlemler":
    df_filtered = base_filtered[base_filtered["Durum"] == "Aktif"].copy()
elif status_choice == "Sadece İptal Edilenler":
    df_filtered = base_filtered[base_filtered["Durum"] == "İptal"].copy()
else:
    df_filtered = base_filtered.copy()

if df_filtered.empty:
    st.warning("Seçilen filtrelere uygun kayıt bulunamadı. Lütfen filtreleri genişletin.")
    st.stop()

# --- KPI ÖZET METRİKLERİ ---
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

# --- VERİ TABLOLARINI HAZIRLA ---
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

agg_dict = {
    "Toplam_Kayit": ("Erişim Numarası", "count"),
    "Aktif_Islem": ("Durum", lambda s: (s == "Aktif").sum()),
    "Iptal_Sayisi": ("Durum", lambda s: (s == "İptal").sum()),
    "Calisilan_Gun": ("Tarih", "nunique"),
}
if "Hasta Yaşı" in base_filtered.columns:
    agg_dict["Ort_Hasta_Yasi"] = ("Hasta Yaşı", "mean")

kurum_grp = (
    base_filtered.groupby(["Kurum", "Kurum Tipi"])
    .agg(**agg_dict)
    .reset_index()
)
kurum_grp["Iptal_Orani_%"] = (
    kurum_grp["Iptal_Sayisi"] / kurum_grp["Toplam_Kayit"] * 100
).round(2)
kurum_grp["Gunluk_Aktif_Ort"] = (
    kurum_grp["Aktif_Islem"] / kurum_grp["Calisilan_Gun"].clip(lower=1)
).round(1)
kurum_grp["Pay_%"] = (
    kurum_grp["Aktif_Islem"] / max(kurum_grp["Aktif_Islem"].sum(), 1) * 100
).round(2)
if "Ort_Hasta_Yasi" in kurum_grp.columns:
    kurum_grp["Ort_Hasta_Yasi"] = kurum_grp["Ort_Hasta_Yasi"].round(1)
kurum_grp = kurum_grp.sort_values("Aktif_Islem", ascending=False)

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

type_grp = (
    base_filtered.groupby("Kurum Tipi")
    .agg(
        Kurum_Sayisi=("Kurum", "nunique"),
        Toplam_Kayit=("Erişim Numarası", "count"),
        Aktif_Islem=("Durum", lambda s: (s == "Aktif").sum()),
        Iptal_Sayisi=("Durum", lambda s: (s == "İptal").sum()),
    )
    .reset_index()
    .sort_values("Aktif_Islem", ascending=False)
)
type_grp["Iptal_Orani_%"] = (type_grp["Iptal_Sayisi"] / type_grp["Toplam_Kayit"] * 100).round(2)
type_grp["Pay_%"] = (
    type_grp["Aktif_Islem"] / max(type_grp["Aktif_Islem"].sum(), 1) * 100
).round(2)

# --- EXCEL VE PDF İNDİRME BUTONLARI ---
timestamp_str = datetime.now().strftime("%Y%m%d_%H%M")
excel_bytes = build_excel_export(pivot_with_totals, kurum_grp, daily_grp, type_grp)

pdf_meta = {
    "date_range": f"{start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}",
    "status_choice": status_choice,
    "generated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
    "selected_count": f"{len(df_filtered):,}".replace(",", "."),
    "active_count": f"{total_active:,}".replace(",", "."),
    "cancelled_count": f"{total_cancelled:,}".replace(",", "."),
    "cancel_rate": f"%{cancel_rate:.2f}",
    "kurum_day": f"{unique_kurum_count} Kurum / {unique_day_count} Gün",
    "daily_avg": f"{avg_daily:,.1f}".replace(",", "."),
}
pdf_bytes = build_pdf_export(pivot_with_totals, sorted_dates, kurum_grp, daily_grp, pdf_meta)

dl_col1, dl_col2, _ = st.columns([1.3, 1.3, 3.4])
with dl_col1:
    st.download_button(
        label="Excel Raporu İndir (.xlsx)",
        data=excel_bytes,
        file_name=f"Mamografi_Kurum_Gun_Raporu_{timestamp_str}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
with dl_col2:
    st.download_button(
        label="PDF Raporu İndir (A4 Yatay .pdf)",
        data=pdf_bytes,
        file_name=f"Mamografi_Kurum_Gun_Raporu_{timestamp_str}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

# --- RAPOR SEKMELERİ ---
tab1, tab2, tab3, tab4 = st.tabs(
    [
        "Kurum x Gün Matrisi",
        "Kurum Bazlı Rapor",
        "Gün Gün Trend & Dağılım",
        "Kurum Türü & İptal Analizi",
    ]
)

with tab1:
    st.subheader("Kurum Bazında Günlük İşlem Sayıları Matrisi")
    col_opt1, col_opt2 = st.columns([1, 3])
    with col_opt1:
        use_heatmap = st.checkbox("Renk Yoğunluğu (Isı Haritası) Göster", value=True)
    with col_opt2:
        kurum_search = st.text_input(
            "Tabloda Kurum Ara", placeholder="Örn: PENDİK, KETEM, DEVLET HASTANESİ..."
        )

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
        labels={"Aktif_Islem": "Aktif İşlem Sayısı", "Kurum": "", "Kurum Tipi": "Kurum Türü"},
    )
    fig_kurum.update_traces(textposition="outside")
    fig_kurum.update_layout(height=max(420, top_n * 28), yaxis=dict(tickfont=dict(size=11)))
    st.plotly_chart(fig_kurum, use_container_width=True)

    st.markdown("#### Tüm Kurumlar Detay Tablosu")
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
        go.Bar(
            x=daily_grp["Tarih_Str"],
            y=daily_grp["Aktif_Islem"],
            name="Aktif İşlem",
            marker_color="#1B365D",
        )
    )
    fig_daily.add_trace(
        go.Bar(
            x=daily_grp["Tarih_Str"],
            y=daily_grp["Iptal_Sayisi"],
            name="İptal Edilen",
            marker_color="#C53030",
        )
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

    st.markdown("#### Seçili Kurumların Günlük Trend Karşılaştırması")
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
        st.markdown("#### Günlük Özet Tablosu")
        st.dataframe(
            daily_grp[
                ["Tarih_Str", "Gün Adı", "Aktif_Islem", "Iptal_Sayisi", "Toplam_Kayit", "Aktif_Kurum_Sayisi"]
            ].rename(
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
    st.subheader("Kurum Türü Dağılımı ve İptal Oranı Analizi")
    col_type, col_can = st.columns(2)

    with col_type:
        st.markdown("#### Kurum Türüne Göre İşlem Dağılımı")
        fig_type = px.pie(
            type_grp,
            names="Kurum Tipi",
            values="Aktif_Islem",
            hole=0.42,
            title="Aktif İşlemlerin Kurum Türüne Göre Payı",
        )
        st.plotly_chart(fig_type, use_container_width=True)

        st.dataframe(
            type_grp.rename(
                columns={
                    "Kurum Tipi": "Kurum Türü",
                    "Kurum_Sayisi": "Kurum Sayısı",
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Islem": "Aktif",
                    "Iptal_Sayisi": "İptal",
                    "Iptal_Orani_%": "İptal (%)",
                    "Pay_%": "Pay (%)",
                }
            ),
            use_container_width=True,
            hide_index=True,
        )

    with col_can:
        st.markdown("#### En Yüksek İptal Oranına Sahip Kurumlar (En az 20 kayıt)")
        high_cancel = kurum_grp[kurum_grp["Toplam_Kayit"] >= 20].sort_values(
            "Iptal_Orani_%", ascending=False
        )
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
            height=520,
        )
