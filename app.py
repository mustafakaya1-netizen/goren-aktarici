import os
import sys
import re
import traceback
import threading

def acilis_hatasi_yaz(mesaj):
    try:
        hedef = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "hata_log.txt")
        with open(hedef, "w", encoding="utf-8") as f:
            f.write(mesaj)
    except Exception:
        pass

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext
    import fitz  # PyMuPDF
    from rapidocr_onnxruntime import RapidOCR
    from pptx import Presentation
except Exception as e:
    acilis_hatasi_yaz(f"Kutuphane yukleme hatasi:\n{traceback.format_exc()}")
    sys.exit(1)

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

    # 2. Tablo Başlık Satırını Bul
    sira_kutu = None
    for k in ilk_sayfa:
        t = normalize_tr(k["text"])
        if t == "SIRA" or (t.startswith("SIRA") and len(t) <= 6):
            sira_kutu = k
            break

    header_y = sira_kutu["y"] if sira_kutu else 350

    # 3. Üst Kartlar: ÖNCEKİ DÖNEM İLÇE PUANI, DÖNEM İÇİ İLÇE PUANI ve FARK
    onceki_kart_kutu = None
    donem_ici_kart_kutu = None
    fark_kart_kutu = None

    for k in ilk_sayfa:
        if k["y"] >= header_y - 25:
            continue
        t = normalize_tr(k["text"])
        if "ONCEKI" in t and "PUANI" in t:
            onceki_kart_kutu = k
        elif "DONEM" in t and "ICI" in t and "PUANI" in t:
            donem_ici_kart_kutu = k
        elif t == "FARK":
            fark_kart_kutu = k

    kurum_onceki = ust_kart_degeri_bul(ilk_sayfa, onceki_kart_kutu, header_y - 10)
    kurum_donem_ici = ust_kart_degeri_bul(ilk_sayfa, donem_ici_kart_kutu, header_y - 10)
    kurum_fark = ust_kart_degeri_bul(ilk_sayfa, fark_kart_kutu, header_y - 10)

    # 4. Tablo Sütun Başlıklarının X Koordinatlarını Grupla
    sutun_x = {}
    header_kutular = [k for k in ilk_sayfa if abs(k["y"] - header_y) <= 45]
    x_gruplar = []
    for hk in sorted(header_kutular, key=lambda item: item["x"]):
        eklendi = False
        for g in x_gruplar:
            if abs(g["x"] - hk["x"]) < 38:
                g["kutular"].append(hk)
                g["x"] = sum(item["x"] for item in g["kutular"]) / len(g["kutular"])
                eklendi = True
                break
        if not eklendi:
            x_gruplar.append({"x": hk["x"], "kutular": [hk]})

    for g in x_gruplar:
        g["kutular"].sort(key=lambda item: item["y"])
        birlesik = normalize_tr(" ".join(item["text"] for item in g["kutular"]))
        if "SIRA" in birlesik:
            sutun_x["SIRA"] = g["x"]
        elif "ONCEKI" in birlesik and "DONEM" in birlesik:
            sutun_x["ONCEKI_DONEM"] = g["x"]
        elif birlesik == "A":
            sutun_x["A"] = g["x"]
        elif birlesik == "B":
            sutun_x["B"] = g["x"]
        elif "DONEM ICI" in birlesik and "PUAN" not in birlesik:
            sutun_x["DONEM_ICI"] = g["x"]
        elif "DEGISIM" in birlesik or "YUZDESI" in birlesik:
            sutun_x["DEGISIM"] = g["x"]
        elif "ORTALAMASI" in birlesik:
            sutun_x["IL_ORT"] = g["x"]
        elif "ONCEKI" in birlesik and "PUAN" in birlesik:
            sutun_x["ONCEKI_PUAN"] = g["x"]
        elif "DONEM ICI" in birlesik and "PUAN" in birlesik:
            sutun_x["DONEM_ICI_PUAN"] = g["x"]
        elif "FARK" in birlesik:
            sutun_x["FARK_PDF"] = g["x"]
        elif "MUAF" in birlesik:
            sutun_x["MUAF"] = g["x"]

    # 5. Gösterge Satırlarını Ayıkla
    gostergeler = {}
    sira_x = sutun_x.get("SIRA", sira_kutu["x"] if sira_kutu else 60)

    for s in satirlar:
        if s["y"] <= header_y + 18:
            continue
        if not s["ogeler"]:
            continue

        sira_aday = min(s["ogeler"], key=lambda o: abs(o["x"] - sira_x))
        if abs(sira_aday["x"] - sira_x) > 55:
            continue

        sira_temiz = re.sub(r"[^\d]", "", sira_aday["text"])
        if sira_temiz not in GOSTERGE_SLAYT_MAP:
            continue

        satir_verisi = {
            "onceki_donem": "",
            "A": "",
            "B": "",
            "donem_ici": "",
            "onceki_puan": "",
            "donem_ici_puan": "",
            "fark": "",
        }

        if "ONCEKI_PUAN" in sutun_x and "DONEM_ICI_PUAN" in sutun_x:
            sutun_anahtar_map = {
                "ONCEKI_DONEM": "onceki_donem",
                "A": "A",
                "B": "B",
                "DONEM_ICI": "donem_ici",
                "ONCEKI_PUAN": "onceki_puan",
                "DONEM_ICI_PUAN": "donem_ici_puan",
            }
            for oge in s["ogeler"]:
                if oge is sira_aday:
                    continue
                metin = oge["text"].replace("|", "").strip()
                if not re.match(r"^[+-]?\s*\d+(?:[.,]\d+)?$", metin):
                    continue

                en_yakin_sutun = min(sutun_x.keys(), key=lambda col: abs(sutun_x[col] - oge["x"]))
                if abs(sutun_x[en_yakin_sutun] - oge["x"]) < 65 and en_yakin_sutun in sutun_anahtar_map:
                    hedef_alan = sutun_anahtar_map[en_yakin_sutun]
                    satir_verisi[hedef_alan] = metin
        else:
            sayilar = []
            for parca in s["ogeler"]:
                if parca is sira_aday:
                    continue
                temiz = parca["text"].replace("|", "").replace("%", "").replace("+", "").strip()
                if re.match(r"^-?\d+(?:[.,]\d+)?$", temiz):
                    sayilar.append(temiz)
            if len(sayilar) >= 1:
                satir_verisi["
