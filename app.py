import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import fitz  # PyMuPDF
from rapidocr_onnxruntime import RapidOCR
from pptx import Presentation

# PDF'deki gösterge numaralarının sunumdaki slayt numaraları (0-tabanlı indeks: slayt_no - 1)
GOSTERGE_SLAYT_MAP = {
    "1": 6,   # Slayt 7: Aile Hekimliğinden Memnuniyet Oranı
    "2": 8,   # Slayt 9: Çalışan Memnuniyet Oranı
    "3": 10,  # Slayt 11: 6 lı Karma 3.Doz Aşılama Hızı
    "4": 12,  # Slayt 13: KKK 2.Doz Aşılama Hızı
    "8": 14,  # Slayt 15: HYP Takip Oranı
    "10": 16, # Slayt 17: Meme Kanseri Tarama Yüzdesi
    "11": 18, # Slayt 19: Rahim Ağzı Kanseri Tarama Yüzdesi
    "12": 20, # Slayt 21: En Az Üç Kez İzlenen Lohusa Oranı
    "13": 22, # Slayt 23: Birinci Basamak Müracaat Oranı
    "14": 24, # Slayt 25: Tütün İhbarlarına 2 Saat İçerisindeki Müdahale ve Usulsüzlük Belirleme Yüzdesi
    "15": 26, # Slayt 27: Aile Hekimlerinin Hastaneden Randevu Alma Oranı
    "16": 28, # Slayt 29: Aile Hekimliği Başvuru Başına Antibiyotik İçeren Reçete Sayısı
    "17": 30, # Slayt 31: Aile Hekimliği Toplam İlaç İçindeki Antibiyotik Oranı
}

ILCELER = [
    "ODUNPAZARI", "TEPEBAŞI", "ALPU", "BEYLİKOVA", "ÇİFTELER",
    "GÜNYÜZÜ", "HAN", "İNÖNÜ", "MAHMUDİYE", "MİHALGAZİ",
    "MİHALIÇÇIK", "SARICAKAYA", "SEYİTGAZİ", "SİVRİHİSAR"
]


def normalize_tr(text):
    if not text:
        return ""
    tr_map = str.maketrans("ıİğĞüÜşŞöÖçÇ", "IIGGUUSSOOCC")
    temiz = str(text).translate(tr_map).upper()
    return re.sub(r"\s+", " ", temiz).strip()


def sayi_cevir(metin):
    """Metni sayıya (float) çevirir; boş veya geçersizse None döner."""
    if not metin:
        return None
    temiz = str(metin).strip().replace("%", "").replace("+", "")
    if not temiz or temiz == "-":
        return None
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")
    try:
        return float(temiz)
    except ValueError:
        return None


def fark_formatla_standart(fark_val):
    if fark_val is None:
        return ""
    if abs(fark_val) < 1e-6:
        return "0"
    if abs(fark_val - round(fark_val)) < 1e-6:
        return str(int(round(fark_val)))
    return f"{fark_val:.2f}".replace(".", ",")


def hucre_guncelle(cell, yeni_metin):
    """Hücrenin mevcut yazı tipini, boyutunu ve hizalamasını koruyarak metni günceller."""
    metin_str = "" if yeni_metin is None else str(yeni_metin)
    if not cell.text_frame.paragraphs:
        cell.text = metin_str
        return
    p = cell.text_frame.paragraphs[0]
    if p.runs:
        p.runs[0].text = metin_str
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = metin_str


def pdf_ocr_kutulari_getir(pdf_path, ocr_engine):
    """PDF sayfalarını yüksek çözünürlükle okur ve her metin kutusunu X/Y koordinatlarıyla döner."""
    doc = fitz.open(pdf_path)
    sayfalar_kutular = []
    for page_num in range(len(doc)):
        page = doc[page_num]
        pix = page.get_pixmap(dpi=250)
        img_bytes = pix.tobytes("png")
        result, _ = ocr_engine(img_bytes)
        kutular = []
        if result:
            for box, text, conf in result:
                x_left = min(pt[0] for pt in box)
                x_right = max(pt[0] for pt in box)
                y_top = min(pt[1] for pt in box)
                y_bottom = max(pt[1] for pt in box)
                kutular.append({
                    "x": (x_left + x_right) / 2.0,
                    "y": (y_top + y_bottom) / 2.0,
                    "x_left": x_left,
                    "x_right": x_right,
                    "text": text.strip()
                })
        sayfalar_kutular.append(kutular)
    return sayfalar_kutular


def satirlara_bol(kutular, y_tolerans=15):
    sirali = sorted(kutular, key=lambda k: k["y"])
    satirlar = []
    for k in sirali:
        eklendi = False
        for s in satirlar:
            if abs(s["y"] - k["y"]) <= y_tolerans:
                s["ogeler"].append(k)
                s["y"] = sum(o["y"] for o in s["ogeler"]) / len(s["ogeler"])
                eklendi = True
                break
        if not eklendi:
            satirlar.append({"y": k["y"], "ogeler": [k]})
    for s in satirlar:
        s["ogeler"].sort(key=lambda o: o["x"])
    return satirlar


def ust_kart_degeri_bul(ilk_sayfa, baslik_kutu, ust_sinir_y):
    """Üst kartlardaki başlık kutusunun hemen altındaki değeri X/Y yakınlığına göre bulur."""
    if not baslik_kutu:
        return ""
    adaylar = [
        k for k in ilk_sayfa
        if baslik_kutu["y"] < k["y"] < ust_sinir_y
        and re.match(r"^[+-]?\s*\d+(?:[.,]\d+)?$", k["text"].strip())
    ]
    if not adaylar:
        return ""
    en_yakin = min(adaylar, key=lambda c: abs(c["x"] - baslik_kutu["x"]) + (c["y"] - baslik_kutu["y"]) * 0.4)
    if abs(en_yakin["x"] - baslik_kutu["x"]) < 200:
        return en_yakin["text"].strip()
    return ""


def pdf_verilerini_ayikla(pdf_path, ocr_engine, log_fn):
    sayfalar_kutular = pdf_ocr_kutulari_getir(pdf_path, ocr_engine)
    dosya_adi = normalize_tr(os.path.basename(pdf_path))

    # 1. İlçe Adını Bul
    bulunan_ilce = None
    for ilce in ILCELER:
        if normalize_tr(ilce) in dosya_adi:
            bulunan_ilce = ilce
            break

    if not bulunan_ilce:
        for kutular in sayfalar_kutular:
            for s in satirlara_bol(kutular):
                satir_metni = normalize_tr(" ".join(o["text"] for o in s["ogeler"]))
                for ilce in ILCELER:
                    if normalize_tr(ilce) in satir_metni:
                        bulunan_ilce = ilce
                        break
                if bulunan_ilce:
                    break
            if bulunan_ilce:
                break

    if not bulunan_ilce:
        log_fn(f"[UYARI] {os.path.basename(pdf_path)} içinde ilçe adı tespit edilemedi, atlandı.")
        return None

    ilk_sayfa = sayfalar_kutular[0] if sayfalar_kutular else []
    satirlar = satirlara_bol(ilk_sayfa)

    # 2. Tablo Başlık Satırını Bul (Sütun X koordinatları ve üst kart
