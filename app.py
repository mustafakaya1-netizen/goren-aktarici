import os
import sys
import re
import traceback
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import fitz
from rapidocr_onnxruntime import RapidOCR
from openpyxl import Workbook, load_workbook
from pptx import Presentation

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
    return re.sub(r"\s+", " ", str(text).translate(tr_map).upper()).strip()


def sayi_cevir(metin):
    if metin is None:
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


def fark_formatla(fark_val):
    if fark_val is None:
        return ""
    if abs(fark_val) < 1e-6:
        return "0"
    if abs(fark_val - round(fark_val)) < 1e-6:
        return str(int(round(fark_val)))
    return f"{fark_val:.2f}".replace(".", ",")


def hucre_guncelle(cell, yeni_metin):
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
    doc = fitz.open(pdf_path)
    sayfalar = []
    for page_num in range(len(doc)):
        pix = doc[page_num].get_pixmap(dpi=250)
        w, h = float(pix.width), float(pix.height)
        result, _ = ocr_engine(pix.tobytes("png"))
        kutular = []
        if result:
            for box, text, _ in result:
                xs = [pt[0] for pt in box]
                ys = [pt[1] for pt in box]
                kutular.append({
                    "x": (sum(xs) / 4.0) / w * 1000.0,
                    "y": (sum(ys) / 4.0) / h * 1000.0,
                    "x_left": min(xs) / w * 1000.0,
                    "x_right": max(xs) / w * 1000.0,
                    "text": text.strip()
                })
        sayfalar.append(kutular)
    return sayfalar


def satirlara_bol(kutular, y_tolerans=11.0):
    satirlar = []
    for k in sorted(kutular, key=lambda item: item["y"]):
        for s in satirlar:
            if abs(s["y"] - k["y"]) <= y_tolerans:
                s["ogeler"].append(k)
                s["y"] = sum(o["y"] for o in s["ogeler"]) / len(s["ogeler"])
                break
        else:
            satirlar.append({"y": k["y"], "ogeler": [k]})
    for s in satirlar:
        s["ogeler"].sort(key=lambda o: o["x"])
    return satirlar


def ust_kart_degeri_bul(ilk_sayfa, baslik_kutu, ust_sinir_y):
    if not baslik_kutu:
        return ""
    adaylar = [
        k for k in ilk_sayfa
        if baslik_kutu["y"] < k["y"] < ust_sinir_y
        and re.match(r"^[+-]?\s*\d+(?:[.,]\d+)?$", k["text"].strip())
    ]
    if not adaylar:
        return ""
    en_yakin = min(
        adaylar,
        key=lambda c: abs(c["x"] - baslik_kutu["x"]) + (c["y"] - baslik_kutu["y"]) * 0.4
    )
    return en_yakin["text"].strip() if abs(en_yakin["x"] - baslik_kutu["x"]) < 140 else ""


def sutun_baslik_konumlari_bul(ilk_sayfa, header_y):
    sutun_x = {}
    header_kutular = [k for k in ilk_sayfa if abs(k["y"] - header_y) <= 32.0]

    x_gruplar = []
    for hk in sorted(header_kutular, key=lambda item: item["x"]):
        for g in x_gruplar:
            if abs(g["x"] - hk["x"]) < 18.0:
                g["kutular"].append(hk)
                g["x"] = sum(item["x"] for item in g["kutular"]) / len(g["kutular"])
                break
        else:
            x_gruplar.append({"x": hk["x"], "kutular": [hk]})

    x_gruplar.sort(key=lambda g: g["x"])

    puan_gruplari = []
    for g in x_gruplar:
        g["kutular"].sort(key=lambda item: item["y"])
        birlesik = normalize_tr(" ".join(item["text"] for item in g["kutular"]))
        temiz_b = re.sub(r"[^A-Z0-9 %]", "", birlesik).strip()

        if any(w in temiz_b for w in ("SIRA", "SLRA", "5IRA")):
            sutun_x["SIRA"] = g["x"]
        elif temiz_b == "A":
            sutun_x["A"] = g["x"]
        elif temiz_b == "B":
            sutun_x["B"] = g["x"]
        elif "DEGISIM" in temiz_b or "YUZDESI" in temiz_b:
            sutun_x["DEGISIM"] = g["x"]
        elif "ORTALAMASI" in temiz_b:
            sutun_x["IL_ORT"] = g["x"]
        elif "MUAF" in temiz_b:
            sutun_x["MUAF"] = g["x"]
        elif "FARK" in temiz_b or "%" in temiz_b:
            sutun_x["FARK_PDF"] = g["x"]
        elif "ONCEKI" in temiz_b and "DONEM" in temiz_b:
            sutun_x["ONCEKI_DONEM"] = g["x"]
        elif "DONEM" in temiz_b and "ICI" in temiz_b and "PUAN" not in temiz_b:
            sutun_x["DONEM_ICI"] = g["x"]
        elif "PUAN" in temiz_b:
            puan_gruplari.append((g["x"], temiz_b))

    puan_gruplari.sort(key=lambda item: item[0])
    for px, p_metin in puan_gruplari:
        if "ONCEKI" in p_metin:
            sutun_x["ONCEKI_PUAN"] = px
        elif "DONEM" in p_metin or "ICI" in p_metin:
            sutun_x["DONEM_ICI_PUAN"] = px

    if len(puan_gruplari) >= 2:
        if "ONCEKI_PUAN" not in sutun_x:
            sutun_x["ONCEKI_PUAN"] = puan_gruplari[0][0]
        if "DONEM_ICI_PUAN" not in sutun_x:
            sutun_x["DONEM_ICI_PUAN"] = puan_gruplari[1][0]

    if "ONCEKI_PUAN" not in sutun_x or "DONEM_ICI_PUAN" not in sutun_x:
        for hk in header_kutular:
            t = normalize_tr(hk["text"])
            if "ONCEKI" in t and "PUAN" in t and "DONEM" in t:
                genislik = hk["x_right"] - hk["x_left"]
                sutun_x["ONCEKI_PUAN"] = hk["x_left"] + genislik * 0.25
                sutun_x["DONEM_ICI_PUAN"] = hk["x_left"] + genislik * 0.75

    return sutun_x


def pdf_oku_tek(pdf_path, ocr_engine, log_fn):
    sayfalar = pdf_ocr_kutulari_getir(pdf_path, ocr_engine)
    dosya_adi = normalize_tr(os.path.basename(pdf_path))

    bulunan_ilce = next((ilce for ilce in ILCELER if normalize_tr(ilce) in dosya_adi), None)
    if not bulunan_ilce:
        for kutular in sayfalar:
            for s in satirlara_bol(kutular):
                metin = normalize_tr(" ".join(o["text"] for o in s["ogeler"]))
                bulunan_ilce = next((ilce for ilce in ILCELER if normalize_tr(ilce) in metin), None)
                if bulunan_ilce:
                    break
            if bulunan_ilce:
                break

    if not bulunan_ilce:
        log_fn(f"[UYARI] {os.path.basename(pdf_path)} içinde ilçe adı tespit edilemedi, atlandı.")
        return None

    ilk_sayfa = sayfalar[0] if sayfalar else []
    satirlar = satirlara_bol(ilk_sayfa, y_tolerans=11.0)

    sira_kutu = None
    for k in ilk_sayfa:
        t = re.sub(r"[^A-Z0-9]", "", normalize_tr(k["text"]))
        if t in ("SIRA", "SLRA", "5IRA"):
            sira_kutu = k
            break

    if not sira_kutu:
        ref_kutu = next(
            (k for k in ilk_sayfa if "DEGISIM" in normalize_tr(k["text"]) or "ORTALAMASI" in normalize_tr(k["text"])),
            None
        )
        header_y = ref_kutu["y"] if ref_kutu else 180.0
    else:
        header_y = sira_kutu["y"]

    # 1. Üst kartlar (Slayt 4 için: Önceki Dönem İlçe Puanı, Dönem İçi İlçe Puanı ve Fark)
    onceki_kart, donem_ici_kart, fark_kart = None, None, None
    for k in ilk_sayfa:
        if k["y"] >= header_y - 12:
            continue
        t = normalize_tr(k["text"])
        if "ONCEKI" in t and "PUANI" in t:
            onceki_kart = k
        elif "DONEM" in t and "ICI" in t and "PUANI" in t:
            donem_ici_kart = k
        elif "FARK" in t and "%" not in t:
            fark_kart = k

    kurum_onceki = ust_kart_degeri_bul(ilk_sayfa, onceki_kart, header_y - 4)
    kurum_donem_ici = ust_kart_degeri_bul(ilk_sayfa, donem_ici_kart, header_y - 4)
    kurum_fark = ust_kart_degeri_bul(ilk_sayfa, fark_kart, header_y - 4)

    # Eğer PDF üstündeki Fark kutusu OCR'da okunamadıysa ama Önceki ve Dönem İçi puanlar varsa farkı hesapla
    if not kurum_fark and kurum_onceki and kurum_donem_ici:
        k1 = sayi_cevir(kurum_onceki)
        k2 = sayi_cevir(kurum_donem_ici)
        if k1 is not None and k2 is not None:
            kurum_fark = str(int(round(k2 - k1)))

    sutun_x = sutun_baslik_konumlari_bul(ilk_sayfa, header_y)

    # Gösterge tablosunun alt sınırını bul
    alt_sinir_y = 950.0
    for k in ilk_sayfa:
        if k["y"] > header_y + 30:
            t = normalize_tr(k["text"])
            if "TUTUN IHBARLARINA" in t or "SON GUNCELLEME" in t or "A PARAMETRESI" in t:
                alt_sinir_y = min(alt_sinir_y, k["y"] - 8.0)

    if "SIRA" in sutun_x:
        sira_x = sutun_x["SIRA"]
    elif sira_kutu:
        sira_x = sira_kutu["x"]
    else:
        sol_rakamlar = [
            k["x"] for k in ilk_sayfa
            if header_y + 10 < k["y"] < alt_sinir_y and k["x"] < 150
            and re.sub(r"[^\d]", "", k["text"]) in GOSTERGE_SLAYT_MAP
        ]
        sira_x = (sum(sol_rakamlar) / len(sol_rakamlar)) if sol_rakamlar else 50.0

    # Önceki Puan ve Dönem İçi Puan arasındaki eşik sınırını sıkı tut
    if "ONCEKI_PUAN" in sutun_x and "DONEM_ICI_PUAN" in sutun_x:
        puan_sutun_mesafe = abs(sutun_x["DONEM_ICI_PUAN"] - sutun_x["ONCEKI_PUAN"])
        max_puan_tolerans = max(22.0, puan_sutun_mesafe * 0.55)
    else:
        max_puan_tolerans = 32.0

    fark_pdf_x = sutun_x.get("FARK_PDF", None)
    il_ort_x = sutun_x.get("IL_ORT", None)

    # 2. Tablo satırlarını ve Sıra sütunundaki rakamları ayrıştır
    # Not: Bazı ilçelerde (Günyüzü, Han, Mihalgazi, Mihalıççık, Sarıcakaya)
    # 1, 2, 3, 4, 8 sıra numaraları OCR tarafından ayrı bir dikey blok olarak
    # satır Y'sinden hafif kayık okunabiliyor. Bu yüzden önce veri satırlarını çıkarıp
    # Sıra rakamı kendi satırında yoksa Y-sırasına göre eşleştiriyoruz.
    veri_satirlari = []
    bagimsiz_sira_rakamlari = []

    for s in satirlar:
        if s["y"] <= header_y + 10 or s["y"] >= alt_sinir_y or not s["ogeler"]:
            continue

        # Satır sadece tek bir Sıra rakamından oluşuyorsa (dikey blok kayması)
        if len(s["ogeler"]) == 1:
            tek = s["ogeler"][0]
            temiz_tek = re.sub(r"[^\d]", "", tek["text"])
            if temiz_tek in GOSTERGE_SLAYT_MAP and abs(tek["x"] - sira_x) <= 75.0:
                bagimsiz_sira_rakamlari.append({"y": s["y"], "no": temiz_tek})
                continue

        # Satır içinde Sıra sütunu hizasında rakam var mı kontrol et
        sira_aday = None
        for o in s["ogeler"]:
            if abs(o["x"] - sira_x) <= 55.0:
                temiz_no = re.sub(r"[^\d]", "", o["text"])
                if temiz_no in GOSTERGE_SLAYT_MAP:
                    sira_aday = o
                    break

        sira_no = re.sub(r"[^\d]", "", sira_aday["text"]) if sira_aday else None

        # Satırdaki diğer veri öğelerini (Önceki Dönem, A, B, Dönem İçi, Önceki Puan, Dönem İçi Puan) topla
        sv = {
            "onceki_donem": "", "A": "", "B": "", "donem_ici": "",
            "onceki_puan": "", "donem_ici_puan": "", "fark": ""
        }
        alan_map = {
            "ONCEKI_DONEM": "onceki_donem",
            "A": "A",
            "B": "B",
            "DONEM_ICI": "donem_ici",
            "ONCEKI_PUAN": "onceki_puan",
            "DONEM_ICI_PUAN": "donem_ici_puan"
        }

        dolu_alan_sayisi = 0
        for oge in s["ogeler"]:
            if oge is sira_aday:
                continue
            ham_metin = oge["text"].replace("|", "").strip()

            if "%" in ham_metin or ham_metin.endswith("+") or ham_metin.endswith("-"):
                continue
            if not re.match(r"^[+-]?\s*\d+(?:[.,]\d+)?$", ham_metin):
                continue
            if not sutun_x:
                continue

            en_yakin = min(sutun_x.keys(), key=lambda col: abs(sutun_x[col] - oge["x"]))
            mesafe = abs(sutun_x[en_yakin] - oge["x"])

            if en_yakin in ("ONCEKI_PUAN", "DONEM_ICI_PUAN"):
                if fark_pdf_x is not None and abs(fark_pdf_x - oge["x"]) < mesafe:
                    continue
                if il_ort_x is not None and abs(il_ort_x - oge["x"]) < mesafe:
                    continue
                if mesafe <= max_puan_tolerans:
                    sv[alan_map[en_yakin]] = ham_metin
                    dolu_alan_sayisi += 1
            elif en_yakin in alan_map and mesafe <= 45.0:
                sv[alan_map[en_yakin]] = ham_metin
                dolu_alan_sayisi += 1

        if sira_no or dolu_alan_sayisi >= 2:
            veri_satirlari.append({"y": s["y"], "sira_no": sira_no, "sv": sv})

    # Sıra numarası kendi satırında bulunamayan satırlara (örn. Günyüzü 1. satır),
    # bağımsız okunan sıra rakamlarını veya eksik kalan ilk gösterge numarasını (1) ata
    kullanilan_nolar = {vs["sira_no"] for vs in veri_satirlari if vs["sira_no"]}
    eksik_satirlar = [vs for vs in veri_satirlari if not vs["sira_no"]]

    if eksik_satirlar:
        # Önce bağımsız sıra rakamlarıyla Y sırasına göre eşleştir
        uygun_bagimsiz = [b for b in bagimsiz_sira_rakamlari if b["no"] not in kullanilan_nolar]
        uygun_bagimsiz.sort(key=lambda x: x["y"])
        eksik_satirlar.sort(key=lambda x: x["y"])

        for vs, b in zip(eksik_satirlar, uygun_bagimsiz):
            vs["sira_no"] = b["no"]
            kullanilan_nolar.add(b["no"])

        # Hala numarasız kalan en üstteki satır varsa ve "1" henüz kullanılmadıysa "1" olarak ata
        kalan_eksikler = [vs for vs in veri_satirlari if not vs["sira_no"]]
        tum_sirali_nolar = ["1", "2", "3", "4", "8", "10", "11", "12", "13", "14", "15", "16", "17"]
        kullanilmayan_nolar = [n for n in tum_sirali_nolar if n not in kullanilan_nolar]
        for vs, aday_no in zip(kalan_eksikler, kullanilmayan_nolar):
            vs["sira_no"] = aday_no
            kullanilan_nolar.add(aday_no)

    gostergeler = {}
    for vs in veri_satirlari:
        sira_temiz = vs["sira_no"]
        if not sira_temiz or sira_temiz not in GOSTERGE_SLAYT_MAP:
            continue
        sv = vs["sv"]
        p1 = sayi_cevir(sv["onceki_puan"])
        p2 = sayi_cevir(sv["donem_ici_puan"])
        if sv["onceki_puan"] and sv["donem_ici_puan"] and p1 is not None and p2 is not None:
            sv["fark"] = fark_formatla(p2 - p1)
        else:
            sv["fark"] = ""
        gostergeler[sira_temiz] = sv

    return {
        "ilce": bulunan_ilce,
        "kurum_onceki": kurum_onceki,
        "kurum_donem_ici": kurum_donem_ici,
        "kurum_fark": kurum_fark,
        "gostergeler": gostergeler
    }


def adim1_pdflerden_excele(klasor, log_fn):
    pdf_ler = [f for f in os.listdir(klasor) if f.lower().endswith(".pdf")]
    if not pdf_ler:
        raise FileNotFoundError("Seçilen klasörde hiç PDF dosyası bulunamadı!")

    log_fn("OCR motoru başlatılıyor...")
    ocr_engine = RapidOCR()

    wb = Workbook()
    ws_ozet = wb.active
    ws_ozet.title = "Ilce_Ozet_Slayt4"
    ws_ozet.append(["ILCE", "ONCEKI_DONEM_ILCE_PUANI", "DONEM_ICI_ILCE_PUANI", "FARK"])

    ws_detay = wb.create_sheet(title="Gosterge_Detay")
    ws_detay.append([
        "ILCE", "GOSTERGE_NO", "ONCEKI_DONEM", "A", "B",
        "DONEM_ICI", "ONCEKI_PUAN", "DONEM_ICI_PUAN", "FARK"
    ])

    for pdf_adi in sorted(pdf_ler):
        log_fn(f"[1/2] PDF Okunuyor: {pdf_adi} ...")
        veri = pdf_oku_tek(os.path.join(klasor, pdf_adi), ocr_engine, log_fn)
        if not veri:
            continue

        ws_ozet.append([
            veri["ilce"],
            veri["kurum_onceki"],
            veri["kurum_donem_ici"],
            veri["kurum_fark"]
        ])

        for sira_no in sorted(veri["gostergeler"].keys(), key=lambda x: int(x)):
            gv = veri["gostergeler"][sira_no]
            ws_detay.append([
                veri["ilce"],
                sira_no,
                gv["onceki_donem"],
                gv["A"],
                gv["B"],
                gv["donem_ici"],
                gv["onceki_puan"],
                gv["donem_ici_puan"],
                gv["fark"]
            ])

        log_fn(f"  -> {veri['ilce']} Excel'e yazıldı ({len(veri['gostergeler'])} gösterge | Fark: {veri['kurum_fark'] or '-'}).")

    excel_yolu = os.path.join(klasor, "GOREN_VERILER.xlsx")
    wb.save(excel_yolu)
    log_fn("Excel ara dosyası oluşturuldu: GOREN_VERILER.xlsx")
    log_fn("")
    return excel_yolu


def slayt_tablosu_bul(slide):
    return next((shape.table for shape in slide.shapes if shape.has_table), None)


def adim2_excelden_sunuma(klasor, log_fn):
    excel_yolu = os.path.join(klasor, "GOREN_VERILER.xlsx")
    if not os.path.exists(excel_yolu):
        raise FileNotFoundError("Klasörde GOREN_VERILER.xlsx bulunamadı! Önce Adım 1'i çalıştırın.")

    pptx_ler = [
        f for f in os.listdir(klasor)
        if f.lower().endswith(".pptx") and not f.startswith(("~$", "GOREN_GUNCEL"))
    ]
    if not pptx_ler:
        raise FileNotFoundError("Klasörde şablon PowerPoint (.pptx) dosyası bulunamadı!")

    sablon_yolu = os.path.join(klasor, pptx_ler[0])
    log_fn(f"[2/2] Excel verileri sunuma aktarılıyor: {pptx_ler[0]} ...")

    wb = load_workbook(excel_yolu, data_only=True)
    ws_ozet = wb["Ilce_Ozet_Slayt4"]
    ws_detay = wb["Gosterge_Detay"]

    prs = Presentation(sablon_yolu)

    # Slayt 4 (indeks 3) güncelleme
    ozet_tablo = slayt_tablosu_bul(prs.slides[3])
    if ozet_tablo:
        for row_vals in ws_ozet.iter_rows(min_row=2, values_only=True):
            if not row_vals or not row_vals[0]:
                continue
            ilce_norm = normalize_tr(row_vals[0])
            val_onceki = "" if row_vals[1] is None else str(row_vals[1]).strip()
            val_donem = "" if row_vals[2] is None else str(row_vals[2]).strip()
            val_fark = "" if row_vals[3] is None else str(row_vals[3]).strip()

            for row in ozet_tablo.rows:
                if normalize_tr(row.cells[0].text) == ilce_norm:
                    hucre_guncelle(row.cells[1], val_onceki)
                    hucre_guncelle(row.cells[2], val_donem)
                    hucre_guncelle(row.cells[3], val_fark)
                    break

    # Gösterge Slaytları (7, 9, 11, ..., 31) güncelleme
    for row_vals in ws_detay.iter_rows(min_row=2, values_only=True):
        if not row_vals or not row_vals[0] or not row_vals[1]:
            continue
        ilce_norm = normalize_tr(row_vals[0])
        sira_no = str(row_vals[1]).strip()
        s_idx = GOSTERGE_SLAYT_MAP.get(sira_no)
        if s_idx is None or s_idx >= len(prs.slides):
            continue

        tablo = slayt_tablosu_bul(prs.slides[s_idx])
        if not tablo:
            continue

        v_onceki_donem = "" if row_vals[2] is None else str(row_vals[2]).strip()
        v_a = "" if row_vals[3] is None else str(row_vals[3]).strip()
        v_b = "" if row_vals[4] is None else str(row_vals[4]).strip()
        v_donem_ici = "" if row_vals[5] is None else str(row_vals[5]).strip()
        v_onceki_puan = "" if row_vals[6] is None else str(row_vals[6]).strip()
        v_donem_puan = "" if row_vals[7] is None else str(row_vals[7]).strip()

        p1 = sayi_cevir(v_onceki_puan)
        p2 = sayi_cevir(v_donem_puan)
        if v_onceki_puan and v_donem_puan and p1 is not None and p2 is not None:
            v_fark = fark_formatla(p2 - p1)
        else:
            v_fark = ""

        for row in tablo.rows:
            if normalize_tr(row.cells[0].text) == ilce_norm:
                hucre_guncelle(row.cells[1], v_onceki_donem)
                hucre_guncelle(row.cells[2], v_a)
                hucre_guncelle(row.cells[3], v_b)
                hucre_guncelle(row.cells[4], v_donem_ici)
                hucre_guncelle(row.cells[5], v_onceki_puan)
                hucre_guncelle(row.cells[6], v_donem_puan)
                hucre_guncelle(row.cells[7], v_fark)
                break

    cikti_pptx = os.path.join(klasor, "GOREN_GUNCEL.pptx")
    prs.save(cikti_pptx)
    log_fn("TAMAMLANDI! Yeni sunum kaydedildi: GOREN_GUNCEL.pptx")
    return cikti_pptx


def arayuz_olustur():
    pencere = tk.Tk()
    pencere.title("GÖREN Otomatik Veri Aktarıcı (PDF -> Excel -> Sunum)")
    pencere.geometry("680x480")
    pencere.resizable(False, False)

    tk.Label(
        pencere,
        text="GÖREN PDF -> Excel -> PowerPoint Veri Aktarıcı",
        font=("Segoe UI", 12, "bold"),
        fg="#b71c1c"
    ).pack(pady=(15, 4))

    tk.Label(
        pencere,
        text="Önce PDF verileri GOREN_VERILER.xlsx dosyasına aktarılır, ardından sunuma işlenir.",
        font=("Segoe UI", 9)
    ).pack(pady=(0, 10))

    cerceve = tk.Frame(pencere)
    cerceve.pack(fill=tk.X, padx=20)
    klasor_var = tk.StringVar()
    tk.Entry(cerceve, textvariable=klasor_var, font=("Segoe UI", 9), state="readonly").pack(
        side=tk.LEFT, fill=tk.X, expand=True, ipady=4
    )
    tk.Button(
        cerceve,
        text="Klasör Seç...",
        font=("Segoe UI", 9),
        command=lambda: klasor_var.set(filedialog.askdirectory() or klasor_var.get())
    ).pack(side=tk.RIGHT, padx=(8, 0))

    log_kutusu = scrolledtext.ScrolledText(pencere, height=16, font=("Consolas", 9), state=tk.DISABLED)
    log_kutusu.pack(fill=tk.BOTH, expand=True, padx=20, pady=12)

    def log_yaz(mesaj):
        log_kutusu.config(state=tk.NORMAL)
        log_kutusu.insert(tk.END, mesaj + "\n")
        log_kutusu.see(tk.END)
        log_kutusu.config(state=tk.DISABLED)

    def butonlari_ayarla(durum):
        btn_tam.config(state=durum)
        btn_adim1.config(state=durum)
        btn_adim2.config(state=durum)

    def calistir(mod):
        klasor = klasor_var.get()
        if not klasor:
            messagebox.showwarning("Uyarı", "Lütfen önce klasörü seçin.")
            return
        butonlari_ayarla(tk.DISABLED)
        log_kutusu.config(state=tk.NORMAL)
        log_kutusu.delete(1.0, tk.END)
        log_kutusu.config(state=tk.DISABLED)

        def islem():
            try:
                if mod == "tam":
                    adim1_pdflerden_excele(klasor, log_yaz)
                    adim2_excelden_sunuma(klasor, log_yaz)
                    messagebox.showinfo("Tamamlandı", "1. GOREN_VERILER.xlsx oluşturuldu.\n2. GOREN_GUNCEL.pptx güncellendi.")
                elif mod == "adim1":
                    adim1_pdflerden_excele(klasor, log_yaz)
                    messagebox.showinfo("Adım 1 Tamam", "PDF verileri GOREN_VERILER.xlsx dosyasına aktarıldı.\nKontrol edip Adım 2 ile sunuma aktarabilirsiniz.")
                elif mod == "adim2":
                    adim2_excelden_sunuma(klasor, log_yaz)
                    messagebox.showinfo("Adım 2 Tamam", "Excel verileri GOREN_GUNCEL.pptx sunumuna aktarıldı.")
            except Exception as e:
                log_yaz("")
                log_yaz(f"[HATA] {str(e)}")
                messagebox.showerror("Hata", str(e))
            finally:
                butonlari_ayarla(tk.NORMAL)

        threading.Thread(target=islem, daemon=True).start()

    btn_cerceve = tk.Frame(pencere)
    btn_cerceve.pack(pady=(0, 15))

    btn_adim1 = tk.Button(
        btn_cerceve, text="1. PDF -> Excel", font=("Segoe UI", 9, "bold"),
        bg="#1565c0", fg="white", command=lambda: calistir("adim1")
    )
    btn_adim1.pack(side=tk.LEFT, padx=5, ipadx=10, ipady=5)

    btn_adim2 = tk.Button(
        btn_cerceve, text="2. Excel -> Sunum", font=("Segoe UI", 9, "bold"),
        bg="#2e7d32", fg="white", command=lambda: calistir("adim2")
    )
    btn_adim2.pack(side=tk.LEFT, padx=5, ipadx=10, ipady=5)

    btn_tam = tk.Button(
        btn_cerceve, text="Tek Tuşla İkisini de Yap", font=("Segoe UI", 9, "bold"),
        bg="#b71c1c", fg="white", command=lambda: calistir("tam")
    )
    btn_tam.pack(side=tk.LEFT, padx=5, ipadx=12, ipady=5)

    pencere.mainloop()


if __name__ == "__main__":
    try:
        arayuz_olustur()
    except Exception:
        hedef = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "hata_log.txt")
        with open(hedef, "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
