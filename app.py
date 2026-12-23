import base64
import io
import math
import os
import re
import zipfile
from datetime import datetime

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from PIL import Image as PILImage, ImageDraw, ImageFont
import plotly.express as px
import plotly.graph_objects as go
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Image as RLImage,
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

# İsteğe bağlı olarak özel bir Base64 PNG/JPG antet metnini buraya yapıştırabilirsiniz.
# Boş bırakılırsa sırasıyla: (1) Arayüzden yüklenen logo, (2) Klasördeki logo.png/antet.png,
# (3) Yerleşik otomatik kurumsal antet kullanılır.
CUSTOM_HEADER_LOGO_B64 = ""

LOCAL_LOGO_CANDIDATES = [
    "header_logo.png",
    "kurum_logo.png",
    "antet.png",
    "logo.png",
    "header_logo.jpg",
    "logo.jpg",
]

REQUIRED_COLUMNS = [
    "Erişim Numarası",
    "Kurum",
    "Kayıt Tarihi",
    "İptal Tarihi",
]

# KVKK Veri Minimizasyonu: Yalnızca istatistiksel analiz için gerekli sütunlar belleğe alınır.
# "Hasta Adı Soyadı" gibi doğrudan kimlik belirleyici sütunlar okuma aşamasında dışarıda bırakılır.
ALLOWED_READ_COLUMNS = {
    "Erişim Numarası",
    "Kurum",
    "Kayıt Tarihi",
    "İptal Tarihi",
    "Hasta Yaşı",
    "Not",
}

TURKISH_DAYS = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}

TURKISH_MONTHS = {
    1: "Ocak",
    2: "Şubat",
    3: "Mart",
    4: "Nisan",
    5: "Mayıs",
    6: "Haziran",
    7: "Temmuz",
    8: "Ağustos",
    9: "Eylül",
    10: "Ekim",
    11: "Kasım",
    12: "Aralık",
}

SHIFT_IN_HOURS = "Mesai İçi (08:00–12:00 / 13:00–17:00)"
SHIFT_LUNCH_12_13 = "Öğle Arası (12:00–13:00 / Mesai Dışı)"
SHIFT_AFTER_17 = "17:00 Sonrası (Ek Mesai / Mesai Dışı)"
SHIFT_BEFORE_8 = "08:00 Öncesi (Mesai Dışı)"

ISTANBUL_DISTRICTS = [
    "ADALAR",
    "ARNAVUTKÖY",
    "ATAŞEHİR",
    "AVCILAR",
    "BAĞCILAR",
    "BAHÇELİEVLER",
    "BAKIRKÖY",
    "BAŞAKŞEHİR",
    "BAYRAMPAŞA",
    "BEŞİKTAŞ",
    "BEYKOZ",
    "BEYLİKDÜZÜ",
    "BEYOĞLU",
    "BÜYÜKÇEKMECE",
    "ÇATALCA",
    "ÇEKMEKÖY",
    "ESENLER",
    "ESENYURT",
    "EYÜPSULTAN",
    "FATİH",
    "GAZİOSMANPAŞA",
    "GÜNGÖREN",
    "KADIKÖY",
    "KAĞITHANE",
    "KARTAL",
    "KÜÇÜKÇEKMECE",
    "MALTEPE",
    "PENDİK",
    "SANCAKTEPE",
    "SARIYER",
    "SİLİVRİ",
    "SULTANBEYLİ",
    "SULTANGAZİ",
    "ŞİLE",
    "ŞİŞLİ",
    "TUZLA",
    "ÜMRANİYE",
    "ÜSKÜDAR",
    "ZEYTİNBURNU",
]

_SORTED_DISTRICTS = sorted(ISTANBUL_DISTRICTS, key=len, reverse=True)

HOSPITAL_DISTRICT_FALLBACKS = [
    ("CEMİL TAŞCIOĞLU", "Şişli"),
    ("OKMEYDANI", "Şişli"),
    ("SÜLEYMAN YALÇIN", "Kadıköy"),
    ("GÖZTEPE", "Kadıköy"),
    ("ERENKÖY", "Kadıköy"),
    ("HAYDARPAŞA", "Üsküdar"),
    ("SİYAMİ ERSEK", "Üsküdar"),
    ("ZEYNEP KAMİL", "Üsküdar"),
    ("ABDÜLHAMİD HAN", "Üsküdar"),
    ("KANUNİ SULTAN SÜLEYMAN", "Küçükçekmece"),
    ("MEHMET AKİF ERSOY", "Küçükçekmece"),
    ("YEDİKULE", "Zeytinburnu"),
    ("SÜREYYAPAŞA", "Maltepe"),
    ("SAMATYA", "Fatih"),
    ("İSTANBUL EĞİTİM VE ARAŞTIRMA", "Fatih"),
    ("HASEKİ", "Fatih"),
    ("BEZMİALEM", "Fatih"),
    ("CERRAHPAŞA", "Fatih"),
    ("İSTANBUL TIP FAKÜLTESİ", "Fatih"),
    ("BALTALİMANI", "Sarıyer"),
    ("İSTİNYE", "Sarıyer"),
    ("LÜTFİYE NURİ BURAT", "Sultangazi"),
    ("LÜTFİ KIRDAR", "Kartal"),
    ("KOŞUYOLU", "Kartal"),
    ("YAKACIK", "Kartal"),
    ("SADİ KONUK", "Bakırköy"),
    ("MAZHAR OSMAN", "Bakırköy"),
    ("TAKSİM", "Beyoğlu"),
]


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


@st.cache_data(show_spinner=False)
def generate_default_header_banner_bytes() -> bytes:
    """Harici logo yüklenmediğinde kullanılacak T.C. Sağlık Bakanlığı İstanbul İl Sağlık Müdürlüğü üst antetini üretir."""
    w, h = 1387, 237
    img = PILImage.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    ttf_dir = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
    reg_ttf = os.path.join(ttf_dir, "DejaVuSans.ttf")
    bold_ttf = os.path.join(ttf_dir, "DejaVuSans-Bold.ttf")

    try:
        font_title = ImageFont.truetype(bold_ttf, 22)
        font_sub1 = ImageFont.truetype(reg_ttf, 16)
        font_sub2 = ImageFont.truetype(reg_ttf, 15)
        font_band = ImageFont.truetype(bold_ttf, 21)
    except Exception:
        font_title = font_sub1 = font_sub2 = font_band = ImageFont.load_default()

    crimson = (200, 16, 46)
    cx, cy = w // 2, 54

    # Amblem dış halkaları ve 16 yıldız motifi
    draw.ellipse((cx - 42, cy - 42, cx + 42, cy + 42), outline=crimson, width=3)
    draw.ellipse((cx - 32, cy - 32, cx + 32, cy + 32), outline=crimson, width=2)
    for k in range(16):
        ang = (2 * math.pi * k) / 16.0
        sx = cx + int(round(37 * math.cos(ang)))
        sy = cy + int(round(37 * math.sin(ang)))
        draw.ellipse((sx - 2, sy - 2, sx + 2, sy + 2), fill=crimson)

    # Merkez hilal ve tıp sembolü
    draw.ellipse((cx - 12, cy - 15, cx + 12, cy + 9), fill=crimson)
    draw.ellipse((cx - 9, cy - 17, cx + 9, cy + 1), fill=(255, 255, 255))
    draw.line((cx, cy - 18, cx, cy + 22), fill=crimson, width=3)
    draw.arc((cx - 16, cy - 10, cx + 16, cy + 6), start=190, end=350, fill=crimson, width=2)

    def _draw_centered(y_pos: int, text: str, fnt, fill_col):
        bbox = draw.textbbox((0, 0), text, font=fnt)
        tw = bbox[2] - bbox[0]
        draw.text(((w - tw) // 2, y_pos), text, font=fnt, fill=fill_col)

    _draw_centered(105, "T.C. SAĞLIK BAKANLIĞI", font_title, crimson)
    _draw_centered(133, "İSTANBUL", font_sub1, crimson)
    _draw_centered(154, "İL SAĞLIK MÜDÜRLÜĞÜ", font_sub2, crimson)

    # Alt kısımda kenarlara doğru yumuşayan kırmızı BİLGİ NOTU şeridi
    band_top, band_bottom = 192, 231
    for x in range(w):
        dist_ratio = abs(x - cx) / float(cx)
        alpha = max(0.0, 1.0 - (dist_ratio ** 1.65))
        r = int(round(255 - (255 - crimson[0]) * alpha))
        g = int(round(255 - (255 - crimson[1]) * alpha))
        b = int(round(255 - (255 - crimson[2]) * alpha))
        draw.line((x, band_top, x, band_bottom), fill=(r, g, b))

    band_text = "BİLGİ NOTU"
    bbox = draw.textbbox((0, 0), band_text, font=font_band)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.text(
        ((w - tw) // 2, band_top + (band_bottom - band_top - th) // 2 - 2),
        band_text,
        font=font_band,
        fill=(255, 255, 255),
    )

    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def resolve_header_logo_bytes(uploaded_logo_bytes: bytes | None = None) -> tuple[bytes, str]:
    """
    Aktif kurumsal antet/logo görselini öncelik sırasına göre çözer:
    1. Arayüzden yüklenen görsel
    2. CUSTOM_HEADER_LOGO_B64 sabiti (tanımlanmışsa)
    3. Proje klasöründeki yerel logo dosyası (header_logo.png, logo.png vb.)
    4. Yerleşik otomatik kurumsal antet
    """
    if uploaded_logo_bytes:
        return uploaded_logo_bytes, "Yüklenen Özel Logo"

    if CUSTOM_HEADER_LOGO_B64.strip():
        try:
            decoded = base64.b64decode(CUSTOM_HEADER_LOGO_B64.strip())
            return decoded, "Yerleşik Base64 Antet"
        except Exception:
            pass

    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    for fname in LOCAL_LOGO_CANDIDATES:
        candidate_path = os.path.join(base_dir, fname)
        if os.path.exists(candidate_path):
            with open(candidate_path, "rb") as f:
                return f.read(), f"Yerel Dosya ({fname})"

    return generate_default_header_banner_bytes(), "Varsayılan Kurumsal Antet"


def make_reportlab_logo_flowable(
    logo_bytes: bytes | None, max_width: float, max_height: float
) -> RLImage | None:
    """Logo baytlarını en-boy oranını koruyarak ReportLab Image nesnesine dönüştürür."""
    if not logo_bytes:
        return None
    try:
        pil_img = PILImage.open(io.BytesIO(logo_bytes))
        if pil_img.mode not in ("RGB", "RGBA"):
            pil_img = pil_img.convert("RGBA")
        px_w, px_h = pil_img.size
        if px_w <= 0 or px_h <= 0:
            return None

        clean_buf = io.BytesIO()
        pil_img.save(clean_buf, format="PNG")
        clean_buf.seek(0)

        aspect = px_h / float(px_w)
        target_w = max_width
        target_h = target_w * aspect
        if target_h > max_height:
            target_h = max_height
            target_w = target_h / aspect

        rl_img = RLImage(clean_buf, width=target_w, height=target_h)
        rl_img.hAlign = "CENTER"
        return rl_img
    except Exception:
        return None


def make_scorecard_header_template(
    logo_bytes: bytes | None, target_width: float, max_height: float = 55 * mm
) -> tuple[Table | RLImage | None, float]:
    """Kurum Performans Karnesi için sayfa genişliğinde (target_width) üst bilgi şablonu üretir."""
    if not logo_bytes:
        return None, 0.0
    try:
        pil_img = PILImage.open(io.BytesIO(logo_bytes))
        if pil_img.mode not in ("RGB", "RGBA"):
            pil_img = pil_img.convert("RGBA")

        # Görsel çevresindeki gereksiz beyaz/şeffaf dış kenar boşluklarını kırpar
        if pil_img.mode == "RGBA":
            bg = PILImage.new("RGB", pil_img.size, (255, 255, 255))
            bg.paste(pil_img, mask=pil_img.split()[3])
            rgb_for_bbox = bg
        else:
            rgb_for_bbox = pil_img

        gray = rgb_for_bbox.convert("L")
        mask = gray.point(lambda p: 255 if p < 248 else 0)
        bbox = mask.getbbox()
        if bbox:
            pad = 4
            left = max(0, bbox[0] - pad)
            top = max(0, bbox[1] - pad)
            right = min(pil_img.width, bbox[2] + pad)
            bottom = min(pil_img.height, bbox[3] + pad)
            if (right - left) > 20 and (bottom - top) > 10:
                pil_img = pil_img.crop((left, top, right, bottom))

        px_w, px_h = pil_img.size
        if px_w <= 0 or px_h <= 0:
            return None, 0.0

        clean_buf = io.BytesIO()
        pil_img.save(clean_buf, format="PNG")
        clean_buf.seek(0)

        aspect = px_h / float(px_w)
        draw_w = target_width
        draw_h = draw_w * aspect

        # Çok kare/dikey bir görsel yüklendiyse yüksekliği sınırlayıp tam genişlikte antet şeridine oturtur
        if draw_h > max_height:
            draw_h = max_height
            draw_w = draw_h / aspect
            rl_img = RLImage(clean_buf, width=draw_w, height=draw_h)
            rl_img.hAlign = "CENTER"
            header_box = Table([[rl_img]], colWidths=[target_width])
            header_box.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 0),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                        ("TOPPADDING", (0, 0), (-1, -1), 2),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                        ("LINEBELOW", (0, 0), (-1, -1), 1.0, colors.HexColor("#1B365D")),
                    ]
                )
            )
            return header_box, draw_h + 5.0

        rl_img = RLImage(clean_buf, width=draw_w, height=draw_h)
        rl_img.hAlign = "CENTER"
        return rl_img, draw_h
    except Exception:
        return None, 0.0


def normalize_text(series: pd.Series) -> pd.Series:
    return (
        series.fillna("BELİRTİLMEMİŞ")
        .astype(str)
        .apply(lambda x: re.sub(r"\s+", " ", x).strip())
    )


def _to_tr_title_district(text: str) -> str:
    first = text[0].replace("i", "İ").replace("ı", "I").upper()
    rest = text[1:].replace("İ", "i").replace("I", "ı").lower()
    return first + rest


def extract_district(kurum_name: str) -> str:
    """Kurum adından İstanbul ilçesini ayrıştırır."""
    up = str(kurum_name).replace("i", "İ").replace("ı", "I").upper()
    up = re.sub(r"\s+", " ", up).strip()

    m = re.match(r"^(?:T\.C\.\s*SAĞLIK\s+BAKANLIĞI\s+)?İSTANBUL\s+([A-ZÇĞİÖŞÜ]+)\s+İLÇE\s+SAĞLIK\s+MÜDÜRLÜĞÜ", up)
    if m:
        raw_ilce = m.group(1)
        if raw_ilce == "EYÜP":
            return "Eyüpsultan"
        if raw_ilce in ISTANBUL_DISTRICTS:
            return _to_tr_title_district(raw_ilce)

    for dist in _SORTED_DISTRICTS:
        if re.search(rf"(?<![A-ZÇĞİÖŞÜ]){re.escape(dist)}(?![A-ZÇĞİÖŞÜ])", up):
            return _to_tr_title_district(dist)

    if re.search(r"(?<![A-ZÇĞİÖŞÜ])EYÜP(?![A-ZÇĞİÖŞÜ])", up):
        return "Eyüpsultan"

    for kw, dist_label in HOSPITAL_DISTRICT_FALLBACKS:
        if kw in up:
            return dist_label

    return "İl Geneli / Belirtilmemiş"


def classify_institution(name: str) -> str:
    upper_name = name.replace("i", "İ").replace("ı", "I").upper()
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


def classify_shift(hour: int) -> str:
    if hour == 12:
        return SHIFT_LUNCH_12_13
    if (8 <= hour < 12) or (13 <= hour < 17):
        return SHIFT_IN_HOURS
    if hour >= 17:
        return SHIFT_AFTER_17
    return SHIFT_BEFORE_8


def _to_tr_title(text: str) -> str:
    acronyms = {"SHM", "KETEM", "EAH", "DH", "TSM", "ASM", "İSM"}
    lower_words = {"ve", "ile"}
    words = text.split()
    out = []
    for idx, w in enumerate(words):
        up = w.replace("i", "İ").replace("ı", "I").upper()
        if up in acronyms:
            out.append(up)
        elif re.match(r"^\d+\.?$", w):
            out.append(w)
        elif idx > 0 and up.lower() in lower_words:
            out.append(up.lower())
        else:
            parts = w.split("-")
            titled_parts = []
            for p_idx, p in enumerate(parts):
                if not p:
                    continue
                if p_idx > 0 and p in {"İ", "I"}:
                    titled_parts.append("i" if p == "İ" else "ı")
                else:
                    first = p[0].replace("i", "İ").replace("ı", "I").upper()
                    rest = p[1:].replace("İ", "i").replace("I", "ı").lower()
                    titled_parts.append(first + rest)
            out.append("-".join(titled_parts))
    return " ".join(out)


def format_short_kurum_name(raw_name: str) -> str:
    """Uzun resmi kurum adlarını tebrik mesajı için kısa ve anlaşılır biçime dönüştürür."""
    s = re.sub(r"\s+", " ", str(raw_name)).strip()
    up = s.replace("i", "İ").replace("ı", "I").upper()

    m = re.match(r"^(?:T\.C\.\s*SAĞLIK\s+BAKANLIĞI\s+)?İSTANBUL\s+(.+?)\s+İLÇE\s+SAĞLIK\s+MÜDÜRLÜĞÜ[İI]?\s*(.*)$", up)
    if m:
        ilce = m.group(1).strip()
        sub = m.group(2).strip()
        if not sub:
            return _to_tr_title(ilce)

        if "KANSER ERKEN TEŞHİS" in sub or "KETEM" in sub:
            sub_clean = re.sub(
                r"KANSER\s+ERKEN\s+TEŞHİS[\s,]*TARAMA\s+(VE\s+)?EĞİTİM\s*(MERKEZİ\s*)?(BİRİMİ)?",
                "",
                sub,
            )
            sub_clean = re.sub(r"KANSER\s+ERKEN\s+TEŞHİS\s+VE\s+TARAMA\s+BİRİMİ", "", sub_clean)
            sub_clean = re.sub(r"\bKETEM\b", "", sub_clean).strip(" ,-")
            if not sub_clean or sub_clean == ilce:
                return f"{_to_tr_title(ilce)} KETEM"
            return f"{_to_tr_title(ilce)} {_to_tr_title(sub_clean)} KETEM"

        if "SAĞLIKLI HAYAT" in sub or "SHM" in sub:
            sub_clean = re.sub(r"SAĞLIKLI\s+HAYAT\s+(MERKEZİ|BİRİMİ)", "", sub)
            sub_clean = re.sub(r"\bSHM\b", "", sub_clean).strip(" ,-")
            sub_clean = re.sub(r"(\d+)\.([A-ZÇĞİÖŞÜ])", r"\1. \2", sub_clean)
            if not sub_clean or sub_clean == ilce:
                return f"{_to_tr_title(ilce)} SHM"
            return f"{_to_tr_title(ilce)} {_to_tr_title(sub_clean)} SHM"

        return f"{_to_tr_title(ilce)} {_to_tr_title(sub)}"

    s_hosp = re.sub(r"^T\.C\.\s*SAĞLIK\s+BAKANLIĞI\s+", "", up)
    if not s_hosp.startswith("İSTANBUL EĞİTİM"):
        s_hosp = re.sub(r"^İSTANBUL\s+", "", s_hosp)
    s_hosp = re.sub(r"EĞİTİM\s+VE\s+ARAŞTIRMA\s+HASTANESİ", "EAH", s_hosp)
    s_hosp = re.sub(r"DEVLET\s+HASTANESİ", "DH", s_hosp)
    s_hosp = re.sub(r"ŞEHİR\s+HASTANESİ", "Şehir Hastanesi", s_hosp)
    s_hosp = re.sub(r"EK\s+HİZMET\s+B\.?", "Ek Hizmet Binası", s_hosp)
    return _to_tr_title(s_hosp)


def format_tr_date_range_text(start_d, end_d) -> str:
    """Tarih aralığını '30 Kasım – 5 Aralık' biçiminde metne dönüştürür."""
    s_str = f"{start_d.day} {TURKISH_MONTHS[start_d.month]}"
    e_str = f"{end_d.day} {TURKISH_MONTHS[end_d.month]}"
    if start_d == end_d:
        return s_str
    if start_d.year != end_d.year:
        return f"{s_str} {start_d.year} – {e_str} {end_d.year}"
    return f"{s_str} – {e_str}"


def build_congrats_message(
    pivot_df: pd.DataFrame,
    start_d,
    end_d,
    total_threshold: int,
    use_short_names: bool = True,
) -> tuple[str, pd.DataFrame]:
    """Belirlenen toplam/günlük ortalama eşiğini geçen kurumlar için tebrik mesajı üretir."""
    inst_rows = pivot_df[pivot_df.index != "GENEL TOPLAM"].copy()
    qualifying = inst_rows[inst_rows["TOPLAM"] >= total_threshold].sort_values(
        "TOPLAM", ascending=False
    )

    date_text = format_tr_date_range_text(start_d, end_d)
    if start_d == end_d:
        header = (
            f"📌{date_text} tarihinde {total_threshold} ve üzeri mamografi çekimi "
            f"gerçekleştiren kurumlarımızı tebrik ediyoruz."
        )
    else:
        header = (
            f"📌{date_text} tarihleri arasında {total_threshold} ve üzeri mamografi çekimi "
            f"gerçekleştiren kurumlarımızı tebrik ediyoruz."
        )

    medals = ["🥇", "🥈", "🥉"]
    lines = [header, ""]
    records = []

    for idx, (kurum_raw, row) in enumerate(qualifying.iterrows()):
        medal = medals[idx] if idx < 3 else "🎖️"
        display_name = format_short_kurum_name(kurum_raw) if use_short_names else str(kurum_raw)
        count_val = int(row["TOPLAM"])
        count_str = f"{count_val:,}".replace(",", ".")
        lines.append(f"{medal} {display_name} – {count_str}")
        records.append(
            {
                "Sıra": idx + 1,
                "Kurum": display_name,
                "Tam Kurum Adı": str(kurum_raw),
                "Dönem Toplamı": count_val,
            }
        )

    message_text = "\n".join(lines)
    return message_text, pd.DataFrame(records)


def get_kurum_performance_feedback(inst_daily_avg: float) -> tuple[str, bool]:
    """Günlük ortalama 36 çekim eşiğine göre kurumsal teşekkür veya geliştirme geri bildirimi üretir."""
    if round(inst_daily_avg, 1) >= 36.0:
        return (
            "Günlük ortalama 36 çekimin üzerinde sergilediğiniz yüksek performans ve "
            "özverili çalışmalarınızdan dolayı teşekkür eder, başarılarınızın devamını dileriz.",
            True,
        )
    return (
        "Kanser tarama hizmetlerine sunduğunuz katkılar ve özverili çalışmalarınızdan dolayı teşekkür ederiz. "
        "Bununla birlikte, günlük ortalama 36 çekimin altında kalınmış olup; randevu ve davet süreçlerinin "
        "etkinleştirilmesiyle günlük çekim kapasitesinin geliştirilmesine yönelik çalışmaların artırılmasını rica ederiz.",
        False,
    )


def _interpolate_rgb(
    c1: tuple[int, int, int], c2: tuple[int, int, int], t: float
) -> tuple[int, int, int]:
    return (
        int(round(c1[0] + (c2[0] - c1[0]) * t)),
        int(round(c1[1] + (c2[1] - c1[1]) * t)),
        int(round(c1[2] + (c2[2] - c1[2]) * t)),
    )


def _get_daily_heatmap_css(val: float, vmin: float, vmax: float) -> str:
    """Günlük çekim sayısını düşükten yükseğe renk skalasına dönüştürür ve yüksek kontrastlı metin rengi atar."""
    if pd.isna(val) or val <= 0:
        return "background-color: #F8FAFC; color: #94A3B8;"

    if vmax <= vmin:
        ratio = 1.0
    else:
        ratio = min(max((float(val) - vmin) / (vmax - vmin), 0.0), 1.0)

    stops = [
        (0.00, (254, 249, 195)),  # #FEF9C3 - Açık krem-sarı (Düşük)
        (0.35, (167, 243, 208)),  # #A7F3D0 - Açık nane yeşili (Orta-Düşük)
        (0.70, (2, 132, 199)),    # #0284C7 - Canlı mavi (Orta-Yüksek)
        (1.00, (27, 54, 93)),     # #1B365D - Koyu kurumsal lacivert (En Yüksek)
    ]

    rgb = stops[-1][1]
    for i in range(len(stops) - 1):
        t0, c0 = stops[i]
        t1, c1 = stops[i + 1]
        if t0 <= ratio <= t1:
            local_t = (ratio - t0) / (t1 - t0) if t1 > t0 else 0.0
            rgb = _interpolate_rgb(c0, c1, local_t)
            break

    luminance = (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255.0
    text_color = "#FFFFFF" if luminance < 0.52 else "#102A43"
    font_weight = "600" if ratio >= 0.70 else "normal"
    return (
        f"background-color: rgb({rgb[0]}, {rgb[1]}, {rgb[2]}); "
        f"color: {text_color}; font-weight: {font_weight};"
    )


def _parse_tr_datetime(series: pd.Series) -> pd.Series:
    """Türkçe GG.AA.YYYY SS:DD ve standart ISO tarih biçimlerini güvenli biçimde ayrıştırır."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series
    try:
        return pd.to_datetime(series, dayfirst=True, format="mixed", errors="coerce")
    except TypeError:
        return pd.to_datetime(series, dayfirst=True, errors="coerce")


@st.cache_data(show_spinner=False)
def load_and_clean_files(
    uploaded_files_bytes: list[tuple[str, bytes]], drop_duplicates: bool
) -> pd.DataFrame:
    frames = []
    for file_name, file_bytes in uploaded_files_bytes:
        excel_buffer = io.BytesIO(file_bytes)
        xls = pd.ExcelFile(excel_buffer)
        for sheet in xls.sheet_names:
            # Bellek seviyesinde KVKK minimizasyonu: usecols ile yalnızca izin verilen sütunlar okunur
            df_sheet = pd.read_excel(
                xls,
                sheet_name=sheet,
                usecols=lambda col: str(col).strip() in ALLOWED_READ_COLUMNS,
            )
            if df_sheet.empty and len(df_sheet.columns) == 0:
                continue

            df_sheet.columns = [str(c).strip() for c in df_sheet.columns]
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

    df["Kayıt Tarihi"] = _parse_tr_datetime(df["Kayıt Tarihi"])
    df["İptal Tarihi"] = _parse_tr_datetime(df["İptal Tarihi"])
    df = df.dropna(subset=["Kayıt Tarihi"]).copy()

    df["Tarih"] = df["Kayıt Tarihi"].dt.date
    df["Gün Adı"] = df["Kayıt Tarihi"].dt.dayofweek.map(TURKISH_DAYS)
    df["Hafta Sonu"] = df["Kayıt Tarihi"].dt.dayofweek >= 5
    df["Saat"] = df["Kayıt Tarihi"].dt.hour
    df["Mesai Dilimi"] = df["Saat"].apply(classify_shift)
    df["Durum"] = df["İptal Tarihi"].isna().map({True: "Aktif", False: "İptal"})
    df["Kurum Tipi"] = df["Kurum"].apply(classify_institution)
    df["İlçe"] = df["Kurum"].apply(extract_district)

    if "Hasta Yaşı" in df.columns:
        df["Hasta Yaşı"] = pd.to_numeric(df["Hasta Yaşı"], errors="coerce")
    else:
        df["Hasta Yaşı"] = pd.Series(dtype="float64")

    return df


def style_worksheet(
    ws,
    freeze_cell: str = "B2",
    bold_last_row: bool = False,
    header_row: int = 1,
) -> None:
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

    for row_idx in range(header_row, max_row + 1):
        is_header = row_idx == header_row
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
                if (row_idx - header_row) % 2 == 1:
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
        for row_idx in range(header_row, max_row + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 54)


def prepare_ilce_export_df(ilce_summary: pd.DataFrame, total_weekday_days: int | None = None) -> pd.DataFrame:
    df_out = ilce_summary.rename(
        columns={
            "Kurum_Sayisi": "Kurum Sayısı",
            "Toplam_Kayit": "Toplam Kayıt",
            "Aktif_Islem": "Aktif İşlem",
            "Iptal_Sayisi": "İptal Sayısı",
            "Iptal_Orani_%": "İptal Oranı (%)",
            "Calisilan_Gun": "Hafta İçi İş Günü",
            "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
            "Mesai_Disi_Islem": "Mesai Dışı İşlem",
            "Pay_%": "Toplam Pay (%)",
        }
    ).copy()

    tot_kurum = int(df_out["Kurum Sayısı"].sum())
    tot_kayit = int(df_out["Toplam Kayıt"].sum())
    tot_aktif = int(df_out["Aktif İşlem"].sum())
    tot_iptal = int(df_out["İptal Sayısı"].sum())
    tot_iptal_orani = round((tot_iptal / tot_kayit * 100), 2) if tot_kayit > 0 else 0.0
    if total_weekday_days is not None:
        max_gun = int(total_weekday_days)
    else:
        max_gun = int(df_out["Hafta İçi İş Günü"].max()) if not df_out.empty else 0
    tot_gunluk_ort = round((tot_aktif / max(max_gun, 1)), 1) if tot_aktif > 0 else 0.0
    tot_mesai_disi = int(df_out["Mesai Dışı İşlem"].sum())
    tot_pay = round(float(df_out["Toplam Pay (%)"].sum()), 2)

    total_row = pd.DataFrame(
        [
            {
                "İlçe": "GENEL TOPLAM",
                "Kurum Sayısı": tot_kurum,
                "Toplam Kayıt": tot_kayit,
                "Aktif İşlem": tot_aktif,
                "İptal Sayısı": tot_iptal,
                "İptal Oranı (%)": tot_iptal_orani,
                "Hafta İçi İş Günü": max_gun,
                "Günlük Ort. Aktif": tot_gunluk_ort,
                "Mesai Dışı İşlem": tot_mesai_disi,
                "Toplam Pay (%)": tot_pay,
            }
        ]
    )
    return pd.concat([df_out, total_row], ignore_index=True)


def _write_ilce_sheet_with_date_range(
    writer: pd.ExcelWriter,
    sheet_name: str,
    export_df: pd.DataFrame,
    date_range_str: str,
) -> None:
    """İlçe özet sayfasını üstte kapsadığı tarih aralığı başlığıyla Excel'e yazar."""
    export_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=2)
    ws = writer.sheets[sheet_name]
    max_col = len(export_df.columns)
    end_col_letter = get_column_letter(max_col)

    ws.merge_cells(f"A1:{end_col_letter}1")
    ws.merge_cells(f"A2:{end_col_letter}2")

    title_cell = ws["A1"]
    title_cell.value = "MAMOGRAFİ İŞLEM SAYILARI — İLÇE BAZLI ÖZET RAPORU"
    title_cell.font = Font(name="Calibri", size=12, bold=True, color="102A43")
    title_cell.fill = PatternFill(start_color="E6EEF8", end_color="E6EEF8", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22

    date_cell = ws["A2"]
    date_cell.value = f"Kapsadığı Tarih Aralığı: {date_range_str}"
    date_cell.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    date_cell.fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    date_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 19

    style_worksheet(ws, freeze_cell="B4", bold_last_row=True, header_row=3)


@st.cache_data(show_spinner=False)
def build_ilce_excel_export(
    ilce_summary: pd.DataFrame,
    total_weekday_days: int,
    date_range_str: str,
) -> bytes:
    output = io.BytesIO()
    export_df = prepare_ilce_export_df(ilce_summary, total_weekday_days=total_weekday_days)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        _write_ilce_sheet_with_date_range(writer, "Ilce_Bazli_Ozet", export_df, date_range_str)
    return output.getvalue()


@st.cache_data(show_spinner=False)
def build_ilce_pdf_export(
    ilce_summary: pd.DataFrame,
    total_weekday_days: int,
    meta_info: dict,
    logo_bytes: bytes | None = None,
) -> bytes:
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, _ = landscape(A4)
    margin = 12 * mm
    usable_w = page_w - 2 * margin

    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=11 * mm,
        bottomMargin=12 * mm,
        title="İlçe Bazlı Mamografi İşlem Özeti",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "IlceReportTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=13,
        leading=17,
        textColor=colors.HexColor("#102A43"),
        spaceAfter=3,
    )
    subtitle_style = ParagraphStyle(
        "IlceReportSubtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor("#486581"),
        spaceAfter=7,
    )

    elements = []
    logo_img = make_reportlab_logo_flowable(logo_bytes, max_width=usable_w * 0.78, max_height=24 * mm)
    if logo_img is not None:
        elements.append(logo_img)
        elements.append(Spacer(1, 2.5 * mm))

    elements.extend(
        [
            Paragraph("MAMOGRAFİ İŞLEM SAYILARI — İLÇE BAZLI ÖZET RAPORU", title_style),
            Paragraph(
                f"Kapsadığı Tarih Aralığı: <b>{meta_info['date_range']}</b> &nbsp;|&nbsp; "
                f"Aktif İlçe Sayısı: <b>{len(ilce_summary)}</b> &nbsp;|&nbsp; "
                f"Rapor Oluşturma: <b>{meta_info['generated_at']}</b>",
                subtitle_style,
            ),
        ]
    )

    export_df = prepare_ilce_export_df(ilce_summary, total_weekday_days=total_weekday_days)
    headers = [
        "Sıra",
        "İlçe",
        "Kurum Sayısı",
        "Aktif İşlem",
        "İptal Sayısı",
        "Toplam Kayıt",
        "İptal (%)",
        "İş Günü",
        "Günlük Ort.",
        "Mesai Dışı",
        "Pay (%)",
    ]
    rows = [headers]

    for idx, (_, row) in enumerate(export_df.iterrows(), start=1):
        is_total = row["İlçe"] == "GENEL TOPLAM"
        rows.append(
            [
                "-" if is_total else str(idx),
                str(row["İlçe"]),
                str(int(row["Kurum Sayısı"])),
                f"{int(row['Aktif İşlem']):,}".replace(",", "."),
                f"{int(row['İptal Sayısı']):,}".replace(",", "."),
                f"{int(row['Toplam Kayıt']):,}".replace(",", "."),
                f"%{row['İptal Oranı (%)']:.2f}",
                str(int(row["Hafta İçi İş Günü"])),
                f"{row['Günlük Ort. Aktif']:.1f}",
                f"{int(row['Mesai Dışı İşlem']):,}".replace(",", "."),
                f"%{row['Toplam Pay (%)']:.2f}",
            ]
        )

    col_widths = [
        13 * mm,  # Sıra
        44 * mm,  # İlçe
        23 * mm,  # Kurum Sayısı
        26 * mm,  # Aktif İşlem
        23 * mm,  # İptal Sayısı
        26 * mm,  # Toplam Kayıt
        21 * mm,  # İptal (%)
        21 * mm,  # İş Günü
        23 * mm,  # Günlük Ort.
        28 * mm,  # Mesai Dışı
        25 * mm,  # Pay (%)
    ]
    tbl = Table(rows, colWidths=col_widths, repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 7.8),
                ("FONTNAME", (0, 1), (-1, -2), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 7.6),
                ("FONTNAME", (0, -1), (-1, -1), font_bold),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
                ("TEXTCOLOR", (0, -1), (-1, -1), colors.HexColor("#102A43")),
                ("ALIGN", (0, 0), (0, -1), "CENTER"),
                ("ALIGN", (1, 0), (1, -1), "LEFT"),
                ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.6),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(tbl)

    def draw_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin,
            8 * mm,
            f"Mamografi İşlem Raporlama Sistemi | İlçe Bazlı Özet ({meta_info['date_range']})",
        )
        canvas_obj.drawRightString(page_w - margin, 8 * mm, f"Sayfa {doc_obj.page}")
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def build_excel_export(
    pivot_df: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    ilce_summary: pd.DataFrame,
    total_weekday_days: int,
    daily_summary: pd.DataFrame,
    type_summary: pd.DataFrame,
    shift_kurum_summary: pd.DataFrame,
    date_range_str: str,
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
                "Calisilan_Gun": "Hafta İçi İş Günü",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        kurum_export.to_excel(writer, sheet_name="Kurum_Ozeti", index=False)

        ilce_export = prepare_ilce_export_df(ilce_summary, total_weekday_days=total_weekday_days)
        _write_ilce_sheet_with_date_range(writer, "Ilce_Ozeti", ilce_export, date_range_str)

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

        shift_export = shift_kurum_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Mesai_Ici": "Mesai İçi (08:00-12:00 / 13:00-17:00)",
                "Ogle_Arasi_12_13": "Öğle Arası (12:00-13:00)",
                "Ek_Mesai_17_Sonrasi": "17:00 Sonrası",
                "Mesai_Oncesi_08": "08:00 Öncesi",
                "Mesai_Disi_Toplam": "Toplam Mesai Dışı",
                "Toplam": "Toplam Seçili İşlem",
                "Mesai_Disi_Orani_%": "Mesai Dışı Payı (%)",
            }
        )
        shift_export.to_excel(writer, sheet_name="Mesai_Saatlik_Analizi", index=False)

        style_worksheet(writer.sheets["Kurum_Gun_Matrisi"], freeze_cell="B2", bold_last_row=True)
        style_worksheet(writer.sheets["Kurum_Ozeti"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Gunluk_Ozet"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Kurum_Turu_Ozeti"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Mesai_Saatlik_Analizi"], freeze_cell="B2", bold_last_row=False)

    return output.getvalue()


@st.cache_data(show_spinner=False)
def build_pdf_export(
    pivot_df: pd.DataFrame,
    sorted_dates: list[str],
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    meta_info: dict,
    logo_bytes: bytes | None = None,
) -> bytes:
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, _ = landscape(A4)
    margin = 12 * mm
    usable_width = page_w - 2 * margin

    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=11 * mm,
        bottomMargin=12 * mm,
        title="Mamografi İşlem Sayıları Raporu",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=13,
        leading=17,
        textColor=colors.HexColor("#102A43"),
        spaceAfter=3,
    )
    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor("#486581"),
        spaceAfter=7,
    )
    section_style = ParagraphStyle(
        "SectionHeader",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=10.5,
        leading=14,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=5,
        spaceAfter=4,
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

    logo_img = make_reportlab_logo_flowable(
        logo_bytes, max_width=usable_width * 0.78, max_height=24 * mm
    )
    if logo_img is not None:
        elements.append(logo_img)
        elements.append(Spacer(1, 2.5 * mm))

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
            "Aktif Kurum / İş Günü",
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
                ("TOPPADDING", (0, 0), (-1, -1), 4.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
            ]
        )
    )
    elements.append(kpi_table)
    elements.append(Spacer(1, 5 * mm))

    elements.append(Paragraph("1. Kurum Bazlı İşlem Özeti", section_style))

    kurum_headers = [
        "Sıra",
        "Kurum Adı",
        "Kurum Türü",
        "Aktif",
        "İptal",
        "Toplam",
        "İptal (%)",
        "İş Günü",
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


def _create_scorecard_chart(
    inst_daily_df: pd.DataFrame,
    inst_hourly_series: pd.Series,
    inst_daily_avg: float,
) -> io.BytesIO:
    """Kuruma özel tek sayfalık karne için günlük seyir ve saatlik yoğunluk çift grafiği üretir."""
    plt.rcParams["font.family"] = "DejaVu Sans"
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 2.65), dpi=220)
    fig.patch.set_facecolor("white")

    x_labels = [d[:5] for d in inst_daily_df["Tarih_Str"]]
    y_vals = inst_daily_df["Aktif_Islem"].tolist()
    x_pos = list(range(len(x_labels)))

    ax1.bar(x_pos, y_vals, color="#1B365D", width=0.68, label="Günlük Aktif İşlem")
    if len(x_pos) > 0:
        ax1.axhline(
            inst_daily_avg,
            color="#2B6CB0",
            linestyle="--",
            linewidth=1.1,
            label=f"İş Günü Ort. ({inst_daily_avg:.1f})",
        )
    ax1.set_title("Günlük Aktif İşlem Seyri", fontsize=8.5, fontweight="bold", color="#102A43", pad=6)
    ax1.set_ylabel("İşlem Sayısı", fontsize=7.5, color="#334E68")
    step = max(1, len(x_labels) // 10)
    ax1.set_xticks(x_pos[::step])
    ax1.set_xticklabels(x_labels[::step], fontsize=6.5, rotation=30, ha="right")
    ax1.tick_params(axis="y", labelsize=6.8)
    ax1.grid(axis="y", linestyle="--", alpha=0.35, color="#CBD5E1")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper right", fontsize=6.4, frameon=True, facecolor="#F8FAFC", edgecolor="none")

    hours = list(range(8, 22))
    h_vals = [int(inst_hourly_series.get(h, 0)) for h in hours]
    h_labels = [f"{h:02d}:00" for h in hours]
    bar_colors = ["#D97706" if (h == 12 or h >= 17) else "#1B365D" for h in hours]

    ax2.bar(range(len(hours)), h_vals, color=bar_colors, width=0.68)
    ax2.axvline(3.5, color="#9FB3C8", linestyle="--", linewidth=0.8)
    ax2.axvline(4.5, color="#9FB3C8", linestyle="--", linewidth=0.8)
    ax2.axvline(8.5, color="#9FB3C8", linestyle="--", linewidth=0.9)
    ax2.set_title(
        "Saatlik Yoğunluk (Lacivert: Mesai İçi | Turuncu: 12-13 & 17+)",
        fontsize=7.9,
        fontweight="bold",
        color="#102A43",
        pad=6,
    )
    ax2.set_ylabel("İşlem Sayısı", fontsize=7.5, color="#334E68")
    ax2.set_xticks(range(0, len(hours), 2))
    ax2.set_xticklabels([h_labels[i] for i in range(0, len(hours), 2)], fontsize=6.5, rotation=30, ha="right")
    ax2.tick_params(axis="y", labelsize=6.8)
    ax2.grid(axis="y", linestyle="--", alpha=0.35, color="#CBD5E1")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    plt.tight_layout(pad=0.9)
    img_buf = io.BytesIO()
    fig.savefig(img_buf, format="png", dpi=220)
    plt.close(fig)
    img_buf.seek(0)
    return img_buf


@st.cache_data(show_spinner=False)
def build_kurum_scorecard_pdf(
    selected_kurum: str,
    base_filtered: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    sorted_dates: list[str],
    date_range_str: str,
    logo_bytes: bytes | None = None,
) -> bytes:
    """Seçilen tek bir kurumun günlük performansını, aktif/iptal oranını ve il sıralamasını içeren 1 sayfalık A4 PDF karne üretir."""
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, _ = A4  # 210mm x 297mm (Tek sayfa dikey kurumsal karne)
    margin_lr = 12 * mm
    margin_top = 6 * mm
    margin_bottom = 8 * mm
    usable_w = page_w - 2 * margin_lr

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=margin_lr,
        rightMargin=margin_lr,
        topMargin=margin_top,
        bottomMargin=margin_bottom,
        title=f"Kurum Performans Karnesi - {selected_kurum}",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "CardTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=11.5,
        leading=14,
        textColor=colors.white,
        spaceAfter=1.5,
    )
    header_sub_style = ParagraphStyle(
        "CardHeaderSub",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.8,
        leading=10.5,
        textColor=colors.HexColor("#D9E2EC"),
    )
    sec_style = ParagraphStyle(
        "CardSec",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=9.0,
        leading=11.5,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=3.5,
        spaceAfter=3,
    )
    note_style = ParagraphStyle(
        "CardNote",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.5,
        leading=10.3,
        textColor=colors.HexColor("#1F2933"),
    )
    kpi_hdr_style = ParagraphStyle(
        "CardKpiHdr",
        parent=styles["Normal"],
        fontName=font_bold,
        fontSize=6.7,
        leading=8.2,
        textColor=colors.white,
        alignment=TA_CENTER,
    )

    # Kurum Metrik Hesaplamaları:
    # Toplam sayıya hafta sonu ve mesai dışı çekimler dahil edilir;
    # Günlük ortalama yalnızca hafta içi çalışma günü (iş günü) sayısına bölünür.
    inst_all = base_filtered[base_filtered["Kurum"] == selected_kurum].copy()
    inst_active = inst_all[inst_all["Durum"] == "Aktif"]
    inst_cancelled = inst_all[inst_all["Durum"] == "İptal"]

    inst_total_cnt = len(inst_all)
    inst_active_cnt = len(inst_active)
    inst_cancel_cnt = len(inst_cancelled)
    inst_cancel_rate = (inst_cancel_cnt / inst_total_cnt * 100) if inst_total_cnt > 0 else 0.0

    inst_weekday_days = int(inst_active.loc[~inst_active["Hafta Sonu"], "Tarih"].nunique())
    inst_weekend_days = int(inst_active.loc[inst_active["Hafta Sonu"], "Tarih"].nunique())
    inst_denom_days = inst_weekday_days if inst_weekday_days > 0 else max(int(inst_active["Tarih"].nunique()), 1)
    inst_daily_avg = (inst_active_cnt / inst_denom_days) if inst_active_cnt > 0 else 0.0

    inst_in_hours = int(
        ((inst_active["Saat"] >= 8) & (inst_active["Saat"] < 17) & (inst_active["Saat"] != 12)).sum()
    )
    inst_lunch_12_13 = int((inst_active["Saat"] == 12).sum())
    inst_after_17 = int((inst_active["Saat"] >= 17).sum())
    inst_before_8 = int((inst_active["Saat"] < 8).sum())
    inst_off_hours = inst_lunch_12_13 + inst_after_17 + inst_before_8
    inst_off_hours_rate = (inst_off_hours / inst_active_cnt * 100) if inst_active_cnt > 0 else 0.0

    # Kurum Türü ve İl Sıralaması
    kurum_row_match = kurum_summary[kurum_summary["Kurum"] == selected_kurum]
    kurum_type = str(kurum_row_match["Kurum Tipi"].iloc[0]) if not kurum_row_match.empty else "-"
    rank_list = kurum_summary["Kurum"].tolist()
    inst_rank = (rank_list.index(selected_kurum) + 1) if selected_kurum in rank_list else "-"

    elements = []

    # 0. Sayfa Genişliğinde Kurumsal Üst Bilgi Şablonu (Antet)
    header_template, header_h_pts = make_scorecard_header_template(
        logo_bytes, target_width=usable_w, max_height=55 * mm
    )
    has_logo = header_template is not None
    if has_logo:
        elements.append(header_template)
        elements.append(Spacer(1, 2.2 * mm))

    # 1. Üst Kurumsal Başlık Bandı
    banner_table = Table(
        [
            [Paragraph("MAMOGRAFİ TARAMA HİZMETLERİ — KURUM PERFORMANS KARNESİ", title_style)],
            [
                Paragraph(
                    f"<b>Kurum:</b> {selected_kurum}<br/>"
                    f"<b>Kurum Türü:</b> {kurum_type} &nbsp;|&nbsp; "
                    f"<b>Dönem:</b> {date_range_str} &nbsp;|&nbsp; "
                    f"<b>Düzenleme:</b> {datetime.now().strftime('%d.%m.%Y %H:%M')}",
                    header_sub_style,
                )
            ],
        ],
        colWidths=[usable_w],
    )
    banner_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1B365D")),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (0, 0), 5.5),
                ("BOTTOMPADDING", (0, 0), (0, 0), 1.5),
                ("TOPPADDING", (0, 1), (0, 1), 1),
                ("BOTTOMPADDING", (0, 1), (0, 1), 5.5),
            ]
        )
    )
    elements.append(banner_table)
    elements.append(Spacer(1, 2.8 * mm))

    # 2. 6'lı KPI Özeti
    kpi_rows = [
        [
            Paragraph("Toplam Aktif İşlem", kpi_hdr_style),
            Paragraph("İl Sıralaması", kpi_hdr_style),
            Paragraph("Günlük Ort. İşlem", kpi_hdr_style),
            Paragraph("İptal Sayısı / Oranı", kpi_hdr_style),
            Paragraph("Mesai İçi", kpi_hdr_style),
            Paragraph("Mesai Dışı (12-13 & 17+)", kpi_hdr_style),
        ],
        [
            f"{inst_active_cnt:,}".replace(",", "."),
            f"{inst_rank}.",
            f"{inst_daily_avg:.1f}  ({inst_weekday_days} iş günü)",
            f"{inst_cancel_cnt}  (%{inst_cancel_rate:.2f})",
            f"{inst_in_hours:,}".replace(",", "."),
            f"{inst_off_hours}  (%{inst_off_hours_rate:.1f})",
        ],
    ]
    kpi_tbl = Table(kpi_rows, colWidths=[usable_w / 6.0] * 6)
    kpi_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#243B53")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 6.5),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F0F4F8")),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#102A43")),
                ("FONTNAME", (0, 1), (-1, 1), font_bold),
                ("FONTSIZE", (0, 1), (-1, 1), 7.8),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BCCCDC")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.4),
            ]
        )
    )
    elements.append(kpi_tbl)
    elements.append(Spacer(1, 2.2 * mm))

    # 3. Günlük Seyir & Saatlik Yoğunluk Grafiği
    elements.append(Paragraph("1. Günlük Performans Seyri ve Saatlik Çalışma Profili", sec_style))

    inst_daily_map = inst_active.groupby(pd.to_datetime(inst_active["Tarih"]).dt.strftime("%d.%m.%Y")).size()
    inst_cancel_map = inst_cancelled.groupby(pd.to_datetime(inst_cancelled["Tarih"]).dt.strftime("%d.%m.%Y")).size()

    daily_records = []
    for d_str in sorted_dates:
        daily_records.append(
            {
                "Tarih_Str": d_str,
                "Aktif_Islem": int(inst_daily_map.get(d_str, 0)),
                "Iptal_Islem": int(inst_cancel_map.get(d_str, 0)),
            }
        )
    inst_daily_df = pd.DataFrame(daily_records)
    inst_hourly_series = inst_active.groupby("Saat").size()

    chart_buf = _create_scorecard_chart(
        inst_daily_df=inst_daily_df,
        inst_hourly_series=inst_hourly_series,
        inst_daily_avg=inst_daily_avg,
    )
    chart_h = max(35 * mm, min(46 * mm, 76 * mm - header_h_pts * 0.42)) if has_logo else 50 * mm
    chart_img = RLImage(chart_buf, width=usable_w, height=chart_h)
    elements.append(chart_img)
    elements.append(Spacer(1, 2.0 * mm))

    # 4. Günlük İşlem Dökümü (Tek sayfaya sığması için 3 veya 4 yan yana sütun bloğu)
    elements.append(Paragraph("2. Dönem İçi Günlük İşlem Dökümü (Aktif / İptal)", sec_style))

    n_days = len(daily_records)
    num_blocks = 4 if n_days > 45 else 3
    n_rows = max(1, (n_days + num_blocks - 1) // num_blocks)
    grid_headers = ["Tarih", "Aktif", "İptal"] * num_blocks
    grid_rows = [grid_headers]

    for r in range(n_rows):
        row_cells = []
        for c in range(num_blocks):
            idx = c * n_rows + r
            if idx < n_days:
                rec = daily_records[idx]
                row_cells.extend(
                    [
                        rec["Tarih_Str"][:5] if num_blocks == 4 else rec["Tarih_Str"],
                        str(rec["Aktif_Islem"]),
                        str(rec["Iptal_Islem"]) if rec["Iptal_Islem"] > 0 else "-",
                    ]
                )
            else:
                row_cells.extend(["", "", ""])
        grid_rows.append(row_cells)

    block_w = usable_w / float(num_blocks)
    grid_col_widths = [block_w * 0.46, block_w * 0.29, block_w * 0.25] * num_blocks
    grid_font_size = 6.0 if num_blocks == 4 else 6.5
    grid_pad = 1.6 if n_rows > 12 else 2.0

    grid_style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#243B53")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), font_bold),
        ("FONTSIZE", (0, 0), (-1, 0), grid_font_size),
        ("FONTNAME", (0, 1), (-1, -1), font_regular),
        ("FONTSIZE", (0, 1), (-1, -1), grid_font_size),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
        ("TOPPADDING", (0, 0), (-1, -1), grid_pad),
        ("BOTTOMPADDING", (0, 0), (-1, -1), grid_pad),
    ]
    for b_idx in range(num_blocks - 1):
        sep_col = (b_idx + 1) * 3 - 1
        grid_style_cmds.append(("LINEAFTER", (sep_col, 0), (sep_col, -1), 0.9, colors.HexColor("#829AB1")))

    grid_tbl = Table(grid_rows, colWidths=grid_col_widths)
    grid_tbl.setStyle(TableStyle(grid_style_cmds))
    elements.append(grid_tbl)
    elements.append(Spacer(1, 2.5 * mm))

    # 5. Kurumsal Değerlendirme ve Geri Bildirim Özeti
    if inst_off_hours > 0:
        off_parts = []
        if inst_lunch_12_13 > 0:
            off_parts.append(f"{inst_lunch_12_13} çekim 12:00–13:00 öğle arası")
        if inst_after_17 > 0:
            off_parts.append(f"{inst_after_17} çekim 17:00 sonrası")
        if inst_before_8 > 0:
            off_parts.append(f"{inst_before_8} çekim 08:00 öncesi")
        shift_eval = (
            f"Mesai dışı çalışma kapsamında toplam {inst_off_hours} aktif çekim "
            f"(%{inst_off_hours_rate:.1f}; {', '.join(off_parts)}) gerçekleştirilmiştir."
        )
    else:
        shift_eval = "Tüm aktif çekimler 08:00–12:00 ve 13:00–17:00 mesai saatleri içerisinde gerçekleştirilmiştir."

    weekend_note = (
        f" Hafta sonu çalışılan {inst_weekend_days} günün çekimleri toplama dahil edilmiş, "
        f"günlük ortalama yalnızca hafta içi {inst_weekday_days} iş günü üzerinden hesaplanmıştır."
        if inst_weekend_days > 0
        else ""
    )

    perf_msg, is_above_36 = get_kurum_performance_feedback(inst_daily_avg)
    fb_bg_color = colors.HexColor("#ECFDF5") if is_above_36 else colors.HexColor("#FFFBEB")
    fb_border_color = colors.HexColor("#10B981") if is_above_36 else colors.HexColor("#F59E0B")

    feedback_text = (
        f"<b>Kurumsal Değerlendirme Notu:</b> İncelenen dönemde kurumunuz toplam <b>{inst_active_cnt:,}</b> ".replace(",", ".")
        + f"aktif mamografi işlemi ({inst_weekday_days} hafta içi iş günü üzerinden günlük ortalama <b>{inst_daily_avg:.1f}</b> işlem) ile il genelinde "
        + f"<b>{inst_rank}. sırada</b> yer almıştır.{weekend_note} "
        + f"Dönem içi kayıt iptal oranı <b>%{inst_cancel_rate:.2f}</b> ({inst_cancel_cnt} kayıt) olarak gerçekleşmiştir. "
        + f"{shift_eval}<br/><b>Performans Geri Bildirimi:</b> {perf_msg}"
    )

    fb_tbl = Table([[Paragraph(feedback_text, note_style)]], colWidths=[usable_w])
    fb_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), fb_bg_color),
                ("BOX", (0, 0), (-1, -1), 0.75, fb_border_color),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(fb_tbl)

    def draw_scorecard_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin_lr,
            5.5 * mm,
            "Mamografi İşlem Raporlama Sistemi | Kurum Performans Karnesi",
        )
        canvas_obj.drawRightString(page_w - margin_lr, 5.5 * mm, f"Sayfa {doc_obj.page} / 1")
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_scorecard_footer, onLaterPages=draw_scorecard_footer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def build_all_scorecards_zip(
    kurum_list: list[str],
    base_filtered: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    sorted_dates: list[str],
    date_range_str: str,
    file_date_suffix: str,
    logo_bytes: bytes | None = None,
) -> bytes:
    """Listelenen tüm kurumların tek sayfalık PDF karnelerini tek bir ZIP arşivinde toplar."""
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, k_name in enumerate(kurum_list, start=1):
            pdf_data = build_kurum_scorecard_pdf(
                selected_kurum=k_name,
                base_filtered=base_filtered,
                kurum_summary=kurum_summary,
                sorted_dates=sorted_dates,
                date_range_str=date_range_str,
                logo_bytes=logo_bytes,
            )
            slug = re.sub(r"[^A-Za-z0-9ÇĞİÖŞÜçğıöşü_-]+", "_", k_name).strip("_")[:50]
            zf.writestr(f"{idx:02d}_{slug}_{file_date_suffix}.pdf", pdf_data)
    return zip_buf.getvalue()


def main():
    st.title("Kurum ve Gün Bazlı Mamografi İşlem Raporlama Sistemi")
    st.caption(
        "Çoklu Excel raporlarını birleştirerek kurum ve gün bazlı işlem matrisini, "
        "mesai dışı (12:00–13:00 ve 17:00+) çalışma dağılımını, hafta içi iş günü bazlı günlük ortalamaları "
        "ve kuruma özel performans karnelerini üretir."
    )

    with st.sidebar:
        st.header("1. Veri Yükleme")
        uploaded_files = st.file_uploader(
            "Excel Rapor Dosyalarını Seçin (.xlsx / .xls)",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
        )

        drop_duplicates = st.checkbox(
            "Mükerrer Erişim Numaralarını Temizle",
            value=True,
            help="Birden fazla dosyada ortak bulunan aynı Erişim Numarasına sahip kayıtları tekilleştirir.",
        )

        st.info(
            "KVKK Veri Minimizasyonu: Yüklenen dosyalardaki hasta adı-soyadı gibi kimlik "
            "sütunları okuma aşamasında dışarıda bırakılır ve veriler kalıcı olarak depolanmaz."
        )

        st.header("2. Kurumsal Antet / Logo")
        show_pdf_logo = st.checkbox(
            "PDF Çıktılarında Kurumsal Üst Anteti Göster",
            value=True,
            help="Kurum Performans Karnesi ve genel PDF raporlarının üst kısmına kurum antetini ekler.",
        )
        uploaded_logo_file = st.file_uploader(
            "Özel Üst Antet / Logo Yükle (Opsiyonel)",
            type=["png", "jpg", "jpeg"],
            help="Yüklenmezse proje klasöründeki logo dosyası veya yerleşik İstanbul İl Sağlık Müdürlüğü anteti kullanılır.",
        )
        raw_logo_bytes = uploaded_logo_file.getvalue() if uploaded_logo_file is not None else None
        resolved_logo_bytes, logo_source_label = resolve_header_logo_bytes(raw_logo_bytes)
        active_pdf_logo_bytes = resolved_logo_bytes if show_pdf_logo else None

        if show_pdf_logo and resolved_logo_bytes:
            st.image(resolved_logo_bytes, caption=f"Aktif Antet: {logo_source_label}", use_container_width=True)

    if not uploaded_files:
        st.info(
            "Analize başlamak için sol menüden bir veya birden fazla Excel dosyası yükleyin."
        )
        return

    files_payload = [(f.name, f.getvalue()) for f in uploaded_files]

    try:
        raw_df = load_and_clean_files(files_payload, drop_duplicates=drop_duplicates)
    except Exception as exc:
        st.error(f"Dosya okuma sırasında hata oluştu: {exc}")
        return

    if raw_df.empty:
        st.warning("Yüklenen dosyalarda geçerli kayıt bulunamadı.")
        return

    min_date = raw_df["Tarih"].min()
    max_date = raw_df["Tarih"].max()
    kurum_types = sorted(raw_df["Kurum Tipi"].unique().tolist())
    shift_options = [SHIFT_IN_HOURS, SHIFT_LUNCH_12_13, SHIFT_AFTER_17, SHIFT_BEFORE_8]
    all_kurums = sorted(raw_df["Kurum"].unique().tolist())

    with st.sidebar:
        st.header("3. Filtre ve Rapor Ayarları")
        with st.form("report_filter_form"):
            date_range = st.date_input(
                "Tarih Aralığı",
                value=(min_date, max_date),
                min_value=min_date,
                max_value=max_date,
            )

            status_choice = st.radio(
                "İşlem Durumu Kapsamı",
                options=[
                    "Yalnızca Aktif İşlemler (İptaller Hariç)",
                    "Tüm Kayıtlar (Aktif + İptal)",
                    "Yalnızca İptal Edilen Kayıtlar",
                ],
                index=0,
            )

            selected_types = st.multiselect(
                "Kurum Türü",
                options=kurum_types,
                default=kurum_types,
            )

            day_filter = st.selectbox(
                "Gün Türü",
                options=["Tüm Günler", "Yalnızca Hafta İçi", "Yalnızca Hafta Sonu"],
                index=0,
            )

            selected_shifts = st.multiselect(
                "Çalışma Saat Dilimi",
                options=shift_options,
                default=shift_options,
            )

            selected_kurums = st.multiselect(
                "Kurum Filtresi (Boş bırakılırsa tümü)",
                options=all_kurums,
                default=[],
            )

            sort_mode = st.selectbox(
                "Matris Sıralama Ölçütü",
                options=["Toplam İşlem (Azalan)", "Günlük Ortalama (Azalan)", "Kurum Adı (A-Z)"],
                index=0,
            )

            st.form_submit_button(
                "Filtreleri Uygula",
                type="primary",
                use_container_width=True,
            )

    if isinstance(date_range, tuple) and len(date_range) == 2:
        start_date, end_date = date_range
    else:
        start_date = end_date = date_range[0] if isinstance(date_range, tuple) else date_range

    base_mask = (
        (raw_df["Tarih"] >= start_date)
        & (raw_df["Tarih"] <= end_date)
        & (raw_df["Kurum Tipi"].isin(selected_types))
        & (raw_df["Mesai Dilimi"].isin(selected_shifts))
    )
    if day_filter == "Yalnızca Hafta İçi":
        base_mask &= ~raw_df["Hafta Sonu"]
    elif day_filter == "Yalnızca Hafta Sonu":
        base_mask &= raw_df["Hafta Sonu"]

    if selected_kurums:
        base_mask &= raw_df["Kurum"].isin(selected_kurums)

    base_filtered = raw_df[base_mask].copy()

    if base_filtered.empty:
        st.warning("Seçilen filtre kriterlerine uygun kayıt bulunamadı.")
        return

    if status_choice == "Yalnızca Aktif İşlemler (İptaller Hariç)":
        filtered_df = base_filtered[base_filtered["Durum"] == "Aktif"].copy()
    elif status_choice == "Yalnızca İptal Edilen Kayıtlar":
        filtered_df = base_filtered[base_filtered["Durum"] == "İptal"].copy()
    else:
        filtered_df = base_filtered.copy()

    if filtered_df.empty:
        st.warning("Seçilen işlem durumu kapsamında kayıt bulunamadı.")
        return

    # KPI Hesaplamaları:
    # Toplam işlem sayısına hafta sonu ve mesai dışı çekimler dahildir;
    # Günlük ortalama yalnızca hafta içi iş günü sayısına bölünür.
    total_records_in_scope = len(base_filtered)
    active_count = int((base_filtered["Durum"] == "Aktif").sum())
    cancelled_count = int((base_filtered["Durum"] == "İptal").sum())
    cancel_rate = (cancelled_count / total_records_in_scope * 100) if total_records_in_scope > 0 else 0.0

    selected_count = len(filtered_df)
    unique_kurum_count = filtered_df["Kurum"].nunique()
    unique_day_count = filtered_df["Tarih"].nunique()
    weekday_day_count = int(filtered_df.loc[~filtered_df["Hafta Sonu"], "Tarih"].nunique())
    denom_days = weekday_day_count if weekday_day_count > 0 else unique_day_count
    daily_avg_total = selected_count / denom_days if denom_days > 0 else 0.0

    lunch_12_13_count = int((filtered_df["Saat"] == 12).sum())
    after_17_count = int((filtered_df["Saat"] >= 17).sum())
    before_8_count = int((filtered_df["Saat"] < 8).sum())
    off_hours_count = lunch_12_13_count + after_17_count + before_8_count
    off_hours_rate = (off_hours_count / selected_count * 100) if selected_count > 0 else 0.0

    kpi1, kpi2, kpi3, kpi4, kpi5, kpi6 = st.columns(6)
    kpi1.metric("Seçili İşlem Sayısı", f"{selected_count:,}".replace(",", "."))
    kpi2.metric("Aktif İşlem (Net)", f"{active_count:,}".replace(",", "."))
    kpi3.metric("İptal Edilen Kayıt", f"{cancelled_count:,}".replace(",", "."), f"%{cancel_rate:.2f} iptal")
    kpi4.metric("Aktif Kurum / İş Günü", f"{unique_kurum_count} kurum / {weekday_day_count} iş günü")
    kpi5.metric(
        "Günlük Ort. İşlem",
        f"{daily_avg_total:,.1f}".replace(",", "."),
        f"{weekday_day_count} hafta içi iş günü",
    )
    kpi6.metric(
        "Mesai Dışı İşlem",
        f"{off_hours_count:,}".replace(",", "."),
        f"%{off_hours_rate:.1f} (12-13: {lunch_12_13_count} | 17+: {after_17_count})",
    )

    st.divider()

    # Kurum ve Gün Matrisi (Pivot Tablo)
    filtered_df["Tarih_Str"] = pd.to_datetime(filtered_df["Tarih"]).dt.strftime("%d.%m.%Y")
    sorted_dates = [
        d.strftime("%d.%m.%Y") for d in sorted(filtered_df["Tarih"].unique())
    ]
    weekday_sorted_dates = [
        d.strftime("%d.%m.%Y")
        for d in sorted(filtered_df.loc[~filtered_df["Hafta Sonu"], "Tarih"].unique())
    ]

    pivot_df = pd.pivot_table(
        filtered_df,
        index="Kurum",
        columns="Tarih_Str",
        values="Erişim Numarası",
        aggfunc="count",
        fill_value=0,
    )
    pivot_df = pivot_df.reindex(columns=sorted_dates, fill_value=0)
    pivot_df["TOPLAM"] = pivot_df.sum(axis=1)

    if weekday_sorted_dates:
        weekday_days_per_kurum = (pivot_df[weekday_sorted_dates] > 0).sum(axis=1).replace(0, 1)
        pivot_df["GÜNLÜK ORT."] = (pivot_df["TOPLAM"] / weekday_days_per_kurum).round(1)
        total_denom_days = len(weekday_sorted_dates)
    else:
        fallback_days_per_kurum = (pivot_df[sorted_dates] > 0).sum(axis=1).replace(0, 1)
        pivot_df["GÜNLÜK ORT."] = (pivot_df["TOPLAM"] / fallback_days_per_kurum).round(1)
        total_denom_days = max(len(sorted_dates), 1)

    if sort_mode == "Toplam İşlem (Azalan)":
        pivot_df = pivot_df.sort_values(by=["TOPLAM", "Kurum"], ascending=[False, True])
    elif sort_mode == "Günlük Ortalama (Azalan)":
        pivot_df = pivot_df.sort_values(by=["GÜNLÜK ORT.", "TOPLAM"], ascending=[False, False])
    else:
        pivot_df = pivot_df.sort_index(ascending=True)

    total_row = pd.DataFrame(
        [pivot_df[sorted_dates + ["TOPLAM"]].sum(axis=0)],
        index=["GENEL TOPLAM"],
    )
    total_row["GÜNLÜK ORT."] = round(
        total_row["TOPLAM"].iloc[0] / max(total_denom_days, 1), 1
    )
    pivot_with_total = pd.concat([pivot_df, total_row])

    # Hızlı toplulaştırma için yardımcı bayrak sütunları
    base_filtered["_is_aktif"] = (base_filtered["Durum"] == "Aktif").astype(int)
    base_filtered["_is_iptal"] = (base_filtered["Durum"] == "İptal").astype(int)
    base_filtered["_is_mesai_disi_aktif"] = (
        (base_filtered["Durum"] == "Aktif")
        & (
            (base_filtered["Saat"] < 8)
            | (base_filtered["Saat"] == 12)
            | (base_filtered["Saat"] >= 17)
        )
    ).astype(int)

    # Kurum ve İlçe bazlı hafta içi çalışma günü (iş günü) sayıları
    kurum_weekday_map = (
        base_filtered.loc[~base_filtered["Hafta Sonu"]]
        .groupby("Kurum")["Tarih"]
        .nunique()
        .to_dict()
    )
    ilce_weekday_map = (
        base_filtered.loc[~base_filtered["Hafta Sonu"]]
        .groupby("İlçe")["Tarih"]
        .nunique()
        .to_dict()
    )

    # Kurum Özeti Tablosu (Toplama hafta sonu/mesai dışı dahil; günlük ortalama hafta içi iş gününe bölünür)
    kurum_summary = (
        base_filtered.groupby(["Kurum", "Kurum Tipi", "İlçe"], as_index=False)
        .agg(
            Toplam_Kayit=("Erişim Numarası", "count"),
            Aktif_Islem=("_is_aktif", "sum"),
            Iptal_Sayisi=("_is_iptal", "sum"),
            Ort_Hasta_Yasi=("Hasta Yaşı", "mean"),
        )
        .sort_values(by="Aktif_Islem", ascending=False)
    )
    kurum_summary["Calisilan_Gun"] = kurum_summary["Kurum"].map(kurum_weekday_map).fillna(0).astype(int)
    kurum_summary["Iptal_Orani_%"] = (
        kurum_summary["Iptal_Sayisi"] / kurum_summary["Toplam_Kayit"].replace(0, 1) * 100
    ).round(2)
    kurum_summary["Gunluk_Aktif_Ort"] = (
        kurum_summary["Aktif_Islem"] / kurum_summary["Calisilan_Gun"].replace(0, 1)
    ).round(1)
    total_active_all = kurum_summary["Aktif_Islem"].sum()
    kurum_summary["Pay_%"] = (
        (kurum_summary["Aktif_Islem"] / total_active_all * 100).round(2)
        if total_active_all > 0
        else 0.0
    )
    kurum_summary["Ort_Hasta_Yasi"] = pd.to_numeric(
        kurum_summary["Ort_Hasta_Yasi"], errors="coerce"
    ).round(1)

    # İlçe Bazlı Özet Tablosu
    ilce_summary = (
        base_filtered.groupby("İlçe", as_index=False)
        .agg(
            Kurum_Sayisi=("Kurum", "nunique"),
            Toplam_Kayit=("Erişim Numarası", "count"),
            Aktif_Islem=("_is_aktif", "sum"),
            Iptal_Sayisi=("_is_iptal", "sum"),
            Mesai_Disi_Islem=("_is_mesai_disi_aktif", "sum"),
        )
        .sort_values(by=["Aktif_Islem", "Toplam_Kayit"], ascending=[False, False])
    )
    ilce_summary["Calisilan_Gun"] = ilce_summary["İlçe"].map(ilce_weekday_map).fillna(0).astype(int)
    ilce_summary["Iptal_Orani_%"] = (
        ilce_summary["Iptal_Sayisi"] / ilce_summary["Toplam_Kayit"].replace(0, 1) * 100
    ).round(2)
    ilce_summary["Gunluk_Aktif_Ort"] = (
        ilce_summary["Aktif_Islem"] / ilce_summary["Calisilan_Gun"].replace(0, 1)
    ).round(1)
    ilce_summary["Pay_%"] = (
        (ilce_summary["Aktif_Islem"] / total_active_all * 100).round(2)
        if total_active_all > 0
        else 0.0
    )
    total_weekday_days_in_scope = int(base_filtered.loc[~base_filtered["Hafta Sonu"], "Tarih"].nunique())
    if total_weekday_days_in_scope == 0:
        total_weekday_days_in_scope = int(base_filtered["Tarih"].nunique())

    # Gün Bazlı Özet Tablosu
    daily_summary = (
        base_filtered.groupby(["Tarih", "Gün Adı"], as_index=False)
        .agg(
            Toplam_Kayit=("Erişim Numarası", "count"),
            Aktif_Islem=("_is_aktif", "sum"),
            Iptal_Sayisi=("_is_iptal", "sum"),
            Aktif_Kurum_Sayisi=("Kurum", "nunique"),
        )
        .sort_values(by="Tarih")
    )
    daily_summary["Tarih_Str"] = pd.to_datetime(daily_summary["Tarih"]).dt.strftime("%d.%m.%Y")

    # Kurum Türü Özeti
    type_summary = (
        base_filtered.groupby("Kurum Tipi", as_index=False)
        .agg(
            Kurum_Sayisi=("Kurum", "nunique"),
            Toplam_Kayit=("Erişim Numarası", "count"),
            Aktif_Islem=("_is_aktif", "sum"),
            Iptal_Sayisi=("_is_iptal", "sum"),
        )
        .sort_values(by="Aktif_Islem", ascending=False)
    )
    type_summary["Iptal_Orani_%"] = (
        type_summary["Iptal_Sayisi"] / type_summary["Toplam_Kayit"].replace(0, 1) * 100
    ).round(2)
    type_summary["Pay_%"] = (
        (type_summary["Aktif_Islem"] / total_active_all * 100).round(2)
        if total_active_all > 0
        else 0.0
    )

    # Mesai İçi ve Mesai Dışı (12:00-13:00, 17:00+, 08:00 Öncesi) Özeti
    shift_kurum_summary = (
        filtered_df.groupby("Kurum Tipi", as_index=False)
        .agg(
            Mesai_Ici=("Saat", lambda s: ((s >= 8) & (s < 17) & (s != 12)).sum()),
            Ogle_Arasi_12_13=("Saat", lambda s: (s == 12).sum()),
            Ek_Mesai_17_Sonrasi=("Saat", lambda s: (s >= 17).sum()),
            Mesai_Oncesi_08=("Saat", lambda s: (s < 8).sum()),
            Toplam=("Erişim Numarası", "count"),
        )
        .sort_values(by="Toplam", ascending=False)
    )
    shift_kurum_summary["Mesai_Disi_Toplam"] = (
        shift_kurum_summary["Ogle_Arasi_12_13"]
        + shift_kurum_summary["Ek_Mesai_17_Sonrasi"]
        + shift_kurum_summary["Mesai_Oncesi_08"]
    )
    shift_kurum_summary["Mesai_Disi_Orani_%"] = (
        shift_kurum_summary["Mesai_Disi_Toplam"]
        / shift_kurum_summary["Toplam"].replace(0, 1)
        * 100
    ).round(2)

    date_range_str = f"{start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"
    file_date_suffix = f"{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}"

    # Rapor Çıktı İndirme Barı (Önbellekli Excel + Genel PDF)
    excel_bytes = build_excel_export(
        pivot_with_total,
        kurum_summary,
        ilce_summary,
        total_weekday_days_in_scope,
        daily_summary,
        type_summary,
        shift_kurum_summary,
        date_range_str,
    )

    pdf_meta = {
        "date_range": date_range_str,
        "status_choice": status_choice,
        "generated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "selected_count": f"{selected_count:,}".replace(",", "."),
        "active_count": f"{active_count:,}".replace(",", "."),
        "cancelled_count": f"{cancelled_count:,}".replace(",", "."),
        "cancel_rate": f"%{cancel_rate:.2f}",
        "kurum_day": f"{unique_kurum_count} kurum / {weekday_day_count} iş günü",
        "daily_avg": f"{daily_avg_total:,.1f}".replace(",", "."),
    }
    pdf_bytes = build_pdf_export(
        pivot_df=pivot_with_total,
        sorted_dates=sorted_dates,
        kurum_summary=kurum_summary,
        daily_summary=daily_summary,
        meta_info=pdf_meta,
        logo_bytes=active_pdf_logo_bytes,
    )

    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        st.download_button(
            label="Biçimlendirilmiş Excel Raporunu İndir (.xlsx)",
            data=excel_bytes,
            file_name=f"Mamografi_Islem_Raporu_{file_date_suffix}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            label="Yazdırılabilir Genel PDF Raporunu İndir (.pdf)",
            data=pdf_bytes,
            file_name=f"Mamografi_Islem_Raporu_{file_date_suffix}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

    tab1, tab2, tab_ilce, tab3, tab4, tab5, tab6, tab7 = st.tabs(
        [
            "Kurum x Gün Matrisi",
            "Kurum Performans Özeti",
            "İlçe Bazlı Özet",
            "Günlük Trend ve Dağılım",
            "Mesai İçi ve Mesai Dışı Analizi",
            "Kurum Türü Karşılaştırması",
            "Tebrik Mesajı Oluşturucu",
            "Kurum Performans Karnesi (PDF)",
        ]
    )

    with tab1:
        st.subheader("Kurum ve Gün Bazlı İşlem Sayıları Matrisi")
        st.caption(
            f"Tarih Aralığı: {date_range_str} | Kapsam: {status_choice} | "
            f"Günlük Ortalama Hesabı: Toplam çekim / Hafta içi iş günü sayısı"
        )

        display_pivot = pivot_with_total.copy()
        inst_rows = [r for r in display_pivot.index if r != "GENEL TOPLAM"]

        if inst_rows and sorted_dates:
            daily_matrix_vals = display_pivot.loc[inst_rows, sorted_dates].to_numpy()
            positive_vals = daily_matrix_vals[daily_matrix_vals > 0]
            vmin_daily = float(positive_vals.min()) if positive_vals.size > 0 else 1.0
            vmax_daily = float(positive_vals.max()) if positive_vals.size > 0 else 1.0
        else:
            vmin_daily, vmax_daily = 1.0, 1.0

        st.markdown(
            f"""
            <div style="display:flex; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:8px; font-size:13px; color:#334E68;">
                <span><b>Günlük Çekim Renk Skalası:</b></span>
                <span style="background:#F8FAFC; color:#94A3B8; border:1px solid #CBD5E1; padding:2px 8px; border-radius:4px;">0</span>
                <span style="background:rgb(254, 249, 195); color:#102A43; border:1px solid #E2E8F0; padding:2px 8px; border-radius:4px;">Düşük ({int(vmin_daily)})</span>
                <span style="background:rgb(167, 243, 208); color:#102A43; border:1px solid #CBD5E1; padding:2px 8px; border-radius:4px;">Orta-Düşük</span>
                <span style="background:rgb(2, 132, 199); color:#FFFFFF; padding:2px 8px; border-radius:4px;">Orta-Yüksek</span>
                <span style="background:rgb(27, 54, 93); color:#FFFFFF; font-weight:600; padding:2px 8px; border-radius:4px;">En Yüksek ({int(vmax_daily)})</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        def _style_daily_heatmap(df_sub: pd.DataFrame) -> pd.DataFrame:
            return df_sub.apply(
                lambda col: col.map(lambda v: _get_daily_heatmap_css(v, vmin_daily, vmax_daily))
            )

        pivot_styler = display_pivot.style.format(
            {col: "{:,.0f}" for col in sorted_dates + ["TOPLAM"]}
            | {"GÜNLÜK ORT.": "{:.1f}"}
        )

        if inst_rows and sorted_dates:
            pivot_styler = pivot_styler.apply(
                _style_daily_heatmap,
                subset=pd.IndexSlice[inst_rows, sorted_dates],
                axis=None,
            )

        if "GENEL TOPLAM" in display_pivot.index:
            pivot_styler = pivot_styler.set_properties(
                subset=pd.IndexSlice[["GENEL TOPLAM"], :],
                **{
                    "background-color": "#D9E2EC",
                    "color": "#102A43",
                    "font-weight": "bold",
                },
            )

        st.dataframe(
            pivot_styler,
            use_container_width=True,
            height=600,
        )

    with tab2:
        st.subheader("Kurum Bazlı İşlem, İptal Oranı ve Günlük Ortalama Özeti")
        st.caption(
            "Hafta sonu ve mesai dışı çekimler toplam işlem sayısına dahildir; günlük ortalama hafta içi iş günü sayısına bölünerek hesaplanır."
        )
        kurum_display = kurum_summary[
            [
                "Kurum",
                "Kurum Tipi",
                "İlçe",
                "Toplam_Kayit",
                "Aktif_Islem",
                "Iptal_Sayisi",
                "Iptal_Orani_%",
                "Calisilan_Gun",
                "Gunluk_Aktif_Ort",
                "Ort_Hasta_Yasi",
                "Pay_%",
            ]
        ].rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Calisilan_Gun": "Hafta İçi İş Günü",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        st.dataframe(kurum_display, use_container_width=True, height=480, hide_index=True)

        top_n = st.slider("Grafikte Gösterilecek Kurum Sayısı", min_value=5, max_value=40, value=20)
        chart_df = kurum_summary.head(top_n).sort_values(by="Aktif_Islem", ascending=True)
        fig_kurum = px.bar(
            chart_df,
            x="Aktif_Islem",
            y="Kurum",
            color="Kurum Tipi",
            orientation="h",
            text="Aktif_Islem",
            title=f"En Yüksek Aktif İşlem Gerçekleştiren İlk {top_n} Kurum",
            labels={"Aktif_Islem": "Aktif İşlem Sayısı", "Kurum": "", "Kurum Tipi": "Kurum Türü"},
        )
        fig_kurum.update_traces(textposition="outside")
        fig_kurum.update_layout(height=max(420, top_n * 24), margin=dict(l=10, r=40, t=50, b=20))
        st.plotly_chart(fig_kurum, use_container_width=True)

    with tab_ilce:
        st.subheader("İlçe Bazlı Mamografi İşlem Özeti")
        st.info(
            f"**Kapsadığı Tarih Aralığı:** {date_range_str}  |  "
            f"**Aktif İlçe / Bölge:** {len(ilce_summary)}  |  "
            f"**Günlük Ortalama Hesabı:** Toplam aktif çekim / Hafta içi iş günü sayısı"
        )

        ilce_excel_bytes = build_ilce_excel_export(
            ilce_summary, total_weekday_days_in_scope, date_range_str
        )
        ilce_pdf_bytes = build_ilce_pdf_export(
            ilce_summary, total_weekday_days_in_scope, pdf_meta, logo_bytes=active_pdf_logo_bytes
        )

        ilce_dl1, ilce_dl2 = st.columns(2)
        with ilce_dl1:
            st.download_button(
                label="İlçe Bazlı Özeti Excel İndir (.xlsx)",
                data=ilce_excel_bytes,
                file_name=f"Ilce_Bazli_Mamografi_Ozeti_{file_date_suffix}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with ilce_dl2:
            st.download_button(
                label="İlçe Bazlı Özeti PDF İndir (.pdf)",
                data=ilce_pdf_bytes,
                file_name=f"Ilce_Bazli_Mamografi_Ozeti_{file_date_suffix}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        ilce_display = prepare_ilce_export_df(ilce_summary, total_weekday_days=total_weekday_days_in_scope)
        st.dataframe(ilce_display, use_container_width=True, height=540, hide_index=True)

        ilce_chart_df = ilce_summary.sort_values(by="Aktif_Islem", ascending=True)
        fig_ilce = px.bar(
            ilce_chart_df,
            x="Aktif_Islem",
            y="İlçe",
            orientation="h",
            text="Aktif_Islem",
            title=f"İlçelere Göre Toplam Aktif Mamografi İşlem Sayısı ({date_range_str})",
            labels={"Aktif_Islem": "Aktif İşlem Sayısı", "İlçe": ""},
            color_discrete_sequence=["#1B365D"],
        )
        fig_ilce.update_traces(textposition="outside")
        fig_ilce.update_layout(
            height=max(420, len(ilce_chart_df) * 23),
            margin=dict(l=10, r=40, t=50, b=20),
        )
        st.plotly_chart(fig_ilce, use_container_width=True)

    with tab3:
        st.subheader("Gün Bazlı İşlem Trendi ve Haftanın Günlerine Göre Yoğunluk")

        fig_daily = go.Figure()
        fig_daily.add_trace(
            go.Bar(
                x=daily_summary["Tarih_Str"],
                y=daily_summary["Aktif_Islem"],
                name="Aktif İşlem",
                marker_color="#1B365D",
                text=daily_summary["Aktif_Islem"],
                textposition="outside",
            )
        )
        fig_daily.add_trace(
            go.Bar(
                x=daily_summary["Tarih_Str"],
                y=daily_summary["Iptal_Sayisi"],
                name="İptal Edilen",
                marker_color="#D9534F",
            )
        )
        fig_daily.update_layout(
            barmode="stack",
            title="Günlük Aktif ve İptal Edilen Mamografi İşlem Sayıları",
            xaxis_title="Tarih",
            yaxis_title="İşlem Sayısı",
            height=430,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_daily, use_container_width=True)

        col_d1, col_d2 = st.columns([1.2, 1])
        with col_d1:
            daily_disp = daily_summary[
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
            st.dataframe(daily_disp, use_container_width=True, hide_index=True, height=340)

        with col_d2:
            weekday_order = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
            dow_summary = (
                filtered_df.groupby("Gün Adı", as_index=False)
                .agg(Islem_Sayisi=("Erişim Numarası", "count"))
            )
            dow_summary["Gün Adı"] = pd.Categorical(
                dow_summary["Gün Adı"], categories=weekday_order, ordered=True
            )
            dow_summary = dow_summary.sort_values("Gün Adı")
            fig_dow = px.bar(
                dow_summary,
                x="Gün Adı",
                y="Islem_Sayisi",
                text="Islem_Sayisi",
                title="Haftanın Günlerine Göre İşlem Dağılımı",
                labels={"Gün Adı": "", "Islem_Sayisi": "İşlem Sayısı"},
                color_discrete_sequence=["#2B6CB0"],
            )
            fig_dow.update_traces(textposition="outside")
            fig_dow.update_layout(height=340)
            st.plotly_chart(fig_dow, use_container_width=True)

    with tab4:
        st.subheader("Mesai İçi (08:00–12:00 / 13:00–17:00) ve Mesai Dışı (12:00–13:00 & 17:00+) Analizi")
        st.caption(
            "Kayıt saati 12:00–13:00 (öğle arası) ve 17:00 sonrası (ve 08:00 öncesi) olan işlemler mesai dışı çekim kapsamında ayrı değerlendirilir."
        )

        hourly_df = (
            filtered_df.groupby(["Saat", "Mesai Dilimi"], as_index=False)
            .agg(Islem_Sayisi=("Erişim Numarası", "count"))
            .sort_values("Saat")
        )
        hourly_df["Saat_Str"] = hourly_df["Saat"].apply(lambda h: f"{int(h):02d}:00")

        fig_hour = px.bar(
            hourly_df,
            x="Saat_Str",
            y="Islem_Sayisi",
            color="Mesai Dilimi",
            text="Islem_Sayisi",
            title="Saatlik İşlem Yoğunluğu ve Mesai Dışı (12:00–13:00 & 17:00+) Dağılımı",
            labels={
                "Saat_Str": "Saat Dilimi",
                "Islem_Sayisi": "İşlem Sayısı",
                "Mesai Dilimi": "Çalışma Dilimi",
            },
            color_discrete_map={
                SHIFT_IN_HOURS: "#1B365D",
                SHIFT_LUNCH_12_13: "#EA580C",
                SHIFT_AFTER_17: "#D97706",
                SHIFT_BEFORE_8: "#64748B",
            },
        )
        fig_hour.update_traces(textposition="outside")
        fig_hour.update_layout(
            height=410,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_hour, use_container_width=True)

        col_s1, col_s2 = st.columns([1.15, 1.35])
        with col_s1:
            st.markdown("**Kurum Türüne Göre Mesai İçi / Mesai Dışı Özeti**")
            shift_type_disp = shift_kurum_summary.rename(
                columns={
                    "Kurum Tipi": "Kurum Türü",
                    "Mesai_Ici": "Mesai İçi",
                    "Ogle_Arasi_12_13": "12:00–13:00",
                    "Ek_Mesai_17_Sonrasi": "17:00+",
                    "Mesai_Oncesi_08": "08:00 Öncesi",
                    "Mesai_Disi_Toplam": "Toplam Mesai Dışı",
                    "Toplam": "Toplam",
                    "Mesai_Disi_Orani_%": "Mesai Dışı Payı (%)",
                }
            )
            st.dataframe(shift_type_disp, use_container_width=True, hide_index=True, height=360)

        with col_s2:
            st.markdown("**Mesai Dışı (12:00–13:00 ve 17:00+) Çekim Yapan Kurumlar**")
            kurum_shift_detail = (
                filtered_df.groupby(["Kurum", "Kurum Tipi"], as_index=False)
                .agg(
                    Mesai_Ici=("Saat", lambda s: ((s >= 8) & (s < 17) & (s != 12)).sum()),
                    Ogle_Arasi_12_13=("Saat", lambda s: (s == 12).sum()),
                    Ek_Mesai_17_Sonrasi=("Saat", lambda s: (s >= 17).sum()),
                    Mesai_Oncesi_08=("Saat", lambda s: (s < 8).sum()),
                    Toplam=("Erişim Numarası", "count"),
                )
            )
            kurum_shift_detail["Toplam Mesai Dışı"] = (
                kurum_shift_detail["Ogle_Arasi_12_13"]
                + kurum_shift_detail["Ek_Mesai_17_Sonrasi"]
                + kurum_shift_detail["Mesai_Oncesi_08"]
            )
            kurum_shift_detail["Mesai Dışı Payı (%)"] = (
                kurum_shift_detail["Toplam Mesai Dışı"]
                / kurum_shift_detail["Toplam"].replace(0, 1)
                * 100
            ).round(1)
            kurum_shift_detail = kurum_shift_detail[
                kurum_shift_detail["Toplam Mesai Dışı"] > 0
            ].sort_values(by=["Toplam Mesai Dışı", "Toplam"], ascending=[False, False])

            if kurum_shift_detail.empty:
                st.info("Seçilen kriterlerde mesai dışı (12:00–13:00 veya 17:00+) kayıt bulunmamaktadır.")
            else:
                st.dataframe(
                    kurum_shift_detail[
                        [
                            "Kurum",
                            "Kurum Tipi",
                            "Mesai_Ici",
                            "Ogle_Arasi_12_13",
                            "Ek_Mesai_17_Sonrasi",
                            "Toplam Mesai Dışı",
                            "Toplam",
                            "Mesai Dışı Payı (%)",
                        ]
                    ].rename(
                        columns={
                            "Kurum Tipi": "Kurum Türü",
                            "Mesai_Ici": "Mesai İçi",
                            "Ogle_Arasi_12_13": "12:00–13:00",
                            "Ek_Mesai_17_Sonrasi": "17:00+",
                        }
                    ),
                    use_container_width=True,
                    hide_index=True,
                    height=360,
                )

    with tab5:
        st.subheader("Kurum Türüne Göre Hizmet Dağılımı")
        col_t1, col_t2 = st.columns([1.2, 1])

        with col_t1:
            type_disp = type_summary.rename(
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
            st.dataframe(type_disp, use_container_width=True, hide_index=True)

        with col_t2:
            fig_pie = px.pie(
                type_summary,
                names="Kurum Tipi",
                values="Aktif_Islem",
                title="Aktif İşlemlerin Kurum Türlerine Göre Payı",
                hole=0.4,
            )
            fig_pie.update_traces(textposition="inside", textinfo="percent+label")
            st.plotly_chart(fig_pie, use_container_width=True)

    with tab6:
        st.subheader("WhatsApp / Duyuru Tebrik Mesajı Oluşturucu")
        st.caption(
            "Seçili tarih aralığındaki performans kriterini aşan kurumları sıralayarak "
            "paylaşıma hazır duyuru metni oluşturur."
        )

        col_c1, col_c2, col_c3 = st.columns([1.1, 1.1, 1.2])
        with col_c1:
            threshold_mode = st.selectbox(
                "Eşik Hesaplama Yöntemi",
                options=[
                    "Günlük Ortalama Hedef × İş Günü Sayısı",
                    "Doğrudan Dönem Toplam İşlem Sayısı",
                ],
                index=0,
            )
        with col_c2:
            if threshold_mode == "Günlük Ortalama Hedef × İş Günü Sayısı":
                daily_target = st.number_input(
                    "Günlük Hedef Çekim Sayısı",
                    min_value=1,
                    max_value=500,
                    value=36,
                    step=1,
                )
                active_day_span = max(len(weekday_sorted_dates) if weekday_sorted_dates else len(sorted_dates), 1)
                computed_threshold = int(daily_target * active_day_span)
            else:
                computed_threshold = st.number_input(
                    "Dönem Toplam İşlem Eşiği",
                    min_value=1,
                    max_value=10000,
                    value=180,
                    step=10,
                )
        with col_c3:
            use_short_names = st.checkbox(
                "Kurum Adlarını Kısa Formatta Göster (Örn: Pendik SHM)",
                value=True,
            )
            st.metric(
                "Uygulanan Dönem Eşiği",
                f"{computed_threshold:,} çekim".replace(",", "."),
                f"{len(weekday_sorted_dates) if weekday_sorted_dates else len(sorted_dates)} hafta içi iş günü baz alındı",
            )

        congrats_text, congrats_df = build_congrats_message(
            pivot_df=pivot_df,
            start_d=start_date,
            end_d=end_date,
            total_threshold=computed_threshold,
            use_short_names=use_short_names,
        )

        if congrats_df.empty:
            st.warning(
                f"Seçilen tarih aralığında {computed_threshold} ve üzeri çekim gerçekleştiren kurum bulunamadı."
            )
        else:
            st.success(f"Eşiği geçen toplam {len(congrats_df)} kurum listelendi.")
            col_m1, col_m2 = st.columns([1.15, 1])
            with col_m1:
                st.markdown("**Kopyalanabilir Tebrik Mesajı**")
                st.text_area(
                    "Duyuru Metni",
                    value=congrats_text,
                    height=380,
                    label_visibility="collapsed",
                )
            with col_m2:
                st.markdown("**Eşiği Geçen Kurumlar Kontrol Tablosu**")
                st.dataframe(congrats_df, use_container_width=True, hide_index=True, height=380)

    with tab7:
        st.subheader("Kuruma Özel Tek Sayfalık Performans Karnesi (PDF)")
        st.caption(
            "Seçilen kurumun günlük çekim seyrini, aktif/iptal oranını, mesai dışı (12:00–13:00 ve 17:00+) çalışma profilini "
            "ve il genelindeki sıralamasını tek sayfalık A4 kurumsal geri bildirim karnesi olarak üretir. "
            "(Hafta sonu ve mesai dışı çekimler toplama dahil edilir; günlük ortalama hafta içi iş günü sayısına bölünür.)"
        )

        available_scorecard_kurums = kurum_summary["Kurum"].tolist()
        col_sc1, col_sc2, col_sc3 = st.columns([2.0, 1.1, 1.1])
        with col_sc1:
            selected_scorecard_kurum = st.selectbox(
                "Karne Oluşturulacak Kurumu Seçin",
                options=available_scorecard_kurums,
                index=0,
            )
        with col_sc2:
            st.write("")
            st.write("")
            scorecard_pdf_bytes = build_kurum_scorecard_pdf(
                selected_kurum=selected_scorecard_kurum,
                base_filtered=base_filtered,
                kurum_summary=kurum_summary,
                sorted_dates=sorted_dates,
                date_range_str=date_range_str,
                logo_bytes=active_pdf_logo_bytes,
            )
            safe_kurum_slug = re.sub(r"[^A-Za-z0-9ÇĞİÖŞÜçğıöşü_-]+", "_", selected_scorecard_kurum)[:45]
            st.download_button(
                label="Seçili Kurum Karnesi (.pdf)",
                data=scorecard_pdf_bytes,
                file_name=f"Kurum_Karnesi_{safe_kurum_slug}_{file_date_suffix}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True,
            )
        with col_sc3:
            st.write("")
            st.write("")
            if st.button(
                f"Tüm Karneleri Hazırla ({len(available_scorecard_kurums)} Kurum)",
                use_container_width=True,
            ):
                with st.spinner("Tüm kurumların PDF karneleri paketleniyor..."):
                    st.session_state["batch_zip_bytes"] = build_all_scorecards_zip(
                        kurum_list=available_scorecard_kurums,
                        base_filtered=base_filtered,
                        kurum_summary=kurum_summary,
                        sorted_dates=sorted_dates,
                        date_range_str=date_range_str,
                        file_date_suffix=file_date_suffix,
                        logo_bytes=active_pdf_logo_bytes,
                    )
                    st.session_state["batch_zip_key"] = (
                        len(available_scorecard_kurums),
                        date_range_str,
                        show_pdf_logo,
                    )

            if (
                "batch_zip_bytes" in st.session_state
                and st.session_state.get("batch_zip_key")
                == (len(available_scorecard_kurums), date_range_str, show_pdf_logo)
            ):
                st.download_button(
                    label="Toplu Karneleri İndir (.zip)",
                    data=st.session_state["batch_zip_bytes"],
                    file_name=f"Tum_Kurum_Karneleri_{file_date_suffix}.zip",
                    mime="application/zip",
                    use_container_width=True,
                )

        # Ekranda Önizleme Özeti
        sc_all = base_filtered[base_filtered["Kurum"] == selected_scorecard_kurum]
        sc_active = sc_all[sc_all["Durum"] == "Aktif"]
        sc_cancel = sc_all[sc_all["Durum"] == "İptal"]
        sc_weekday_days = int(sc_active.loc[~sc_active["Hafta Sonu"], "Tarih"].nunique())
        sc_denom_days = sc_weekday_days if sc_weekday_days > 0 else max(int(sc_active["Tarih"].nunique()), 1)
        sc_avg = (len(sc_active) / sc_denom_days) if len(sc_active) > 0 else 0.0
        sc_lunch12 = int((sc_active["Saat"] == 12).sum())
        sc_after17 = int((sc_active["Saat"] >= 17).sum())
        sc_before8 = int((sc_active["Saat"] < 8).sum())
        sc_off_hours = sc_lunch12 + sc_after17 + sc_before8
        sc_rank = available_scorecard_kurums.index(selected_scorecard_kurum) + 1

        p1, p2, p3, p4, p5 = st.columns(5)
        p1.metric("Kurum Aktif İşlem", f"{len(sc_active):,}".replace(",", "."))
        p2.metric("İl Sıralaması", f"{sc_rank}.")
        p3.metric("Günlük Ort. İşlem", f"{sc_avg:.1f} ({sc_weekday_days} iş günü)")
        p4.metric(
            "İptal Kaydı",
            f"{len(sc_cancel)}",
            f"%{(len(sc_cancel) / max(len(sc_all), 1) * 100):.2f}",
        )
        p5.metric(
            "Mesai Dışı Çekim",
            f"{sc_off_hours} çekim",
            f"12-13: {sc_lunch12} | 17+: {sc_after17}",
        )

        sc_perf_msg, sc_is_above_36 = get_kurum_performance_feedback(sc_avg)
        if sc_is_above_36:
            st.success(f"**Karne Geri Bildirim Notu (Günlük Ort. ≥ 36):** {sc_perf_msg}")
        else:
            st.warning(f"**Karne Geri Bildirim Notu (Günlük Ort. < 36):** {sc_perf_msg}")


if __name__ == "__main__":
    main()
