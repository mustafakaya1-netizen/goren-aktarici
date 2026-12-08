import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import fitz  # PyMuPDF
from rapidocr_onnxruntime import RapidOCR
from pptx import Presentation

ILCELER = [
    "ODUNPAZARI", "TEPEBAŞI", "ALPU", "BEYLİKOVA", "ÇİFTELER",
    "GÜNYÜZÜ", "HAN", "İNÖNÜ", "MAHMUDİYE", "MİHALGAZİ",
    "MİHALIÇÇIK", "SARICAKAYA", "SEYİTGAZİ", "SİVRİHİSAR"
]


def normalize_tr(text):
    if not text:
        return ""
    tr_map = str.maketrans("ıİğĞüÜşŞöÖçÇ", "IIGGUUSSOOCC")
    return text.translate(tr_map).upper().strip()


def sayi_cevir(metin):
    """Türkçe virgüllü veya noktalı sayıyı float'a çevirir; geçersizse None döner."""
    if not metin:
        return None
    temiz = re.sub(r"[^\d,.-]", "", str(metin)).strip()
    if not temiz or temiz in ("-", ".", ","):
        return None
    # Binlik nokta ve ondalık virgül ayrımı (örn: 20.475 -> 20475, 94,88 -> 94.88)
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")
    elif temiz.count(".") == 1:
        parcalar = temiz.split(".")
        # 20.475 gibi binlik ayırıcı kontrolü (virgülden sonra 3 hane varsa ve tam sayıysa)
        if len(parcalar[1]) == 3 and len(parcalar[0]) >= 1:
            temiz = temiz.replace(".", "")
    try:
        return float(temiz)
    except ValueError:
        return None


def fark_formatla(val):
    """Fark değerini Türkçe ondalık formatında string'e çevirir."""
    if val is None:
        return ""
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".replace(".", ",")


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
    """Her sayfadaki OCR kutularını (x_center, y_center, x_left, x_right, text) olarak döner."""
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
                    "y_top": y_top,
                    "y_bottom": y_bottom,
                    "text": text.strip()
                })
        sayfalar_kutular.append(kutular)
    return sayfalar_kutular


def satirlara_bol(kutular, y_tolerans=14):
    """Kutuları Y koordinatına göre satırlara ayırır ve her satırı X'e göre sıralar."""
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


def pdf_verilerini_ayikla(pdf_path, ocr_engine, log_fn):
    sayfalar_kutular = pdf_ocr_kutulari_getir(pdf_path, ocr_engine)
    dosya_adi = normalize_tr(os.path.basename(pdf_path))

    # 1. İlçe Adını Tespit Et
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
        log_fn(f"[UYARI] {os.path.basename(pdf_path)} içinde ilçe adı bulunamadı, atlandı.")
        return None

    # İlk sayfadaki kutular üzerinden üst puanları ve ana gösterge tablosunu çöz
    ilk_sayfa = sayfalar_kutular[0] if sayfalar_kutular else []
    satirlar = satirlara_bol(ilk_sayfa)

    # 2. Üst Kartlar: ÖNCEKİ DÖNEM İLÇE PUANI ve DÖNEM İÇİ İLÇE PUANI (X koordinatı eşleştirmeli)
    kurum_onceki_str = ""
    kurum_donem_ici_str = ""
    kurum_fark_str = ""

    onceki_baslik_x = None
    donem_ici_baslik_x = None
    baslik_y = None

    for k in ilk_sayfa:
        t_norm = normalize_tr(k["text"])
        if "ONCEKI DONEM ILCE PUANI" in t_norm:
            onceki_baslik_x = k["x"]
            baslik_y = k["y"]
        elif "DONEM ICI ILCE PUANI" in t_norm:
            donem_ici_baslik_x = k["x"]
            if baslik_y is None:
                baslik_y = k["y"]

    if baslik_y is not None:
        aday_sayilar = []
        for k in ilk_sayfa:
            # Başlıkların hemen altındaki (15 ile 110 piksel arası) sayısal kutuları al
            if 10 < (k["y"] - baslik_y) < 110:
                if re.match(r"^\d+(?:[.,]\d+)?$", k["text"].strip()):
                    aday_sayilar.append(k)

        if onceki_baslik_x is not None and aday_sayilar:
            en_yakin_onceki = min(aday_sayilar, key=lambda c: abs(c["x"] - onceki_baslik_x))
            if abs(en_yakin_onceki["x"] - onceki_baslik_x) < 180:
                kurum_onceki_str = en_yakin_onceki["text"].strip()

        if donem_ici_baslik_x is not None and aday_sayilar:
            en_yakin_donem = min(aday_sayilar, key=lambda c: abs(c["x"] - donem_ici_baslik_x))
            if abs(en_yakin_donem["x"] - donem_ici_baslik_x) < 180:
                kurum_donem_ici_str = en_yakin_donem["text"].strip()

    s1 = sayi_cevir(kurum_onceki_str)
    s2 = sayi_cevir(kurum_donem_ici_str)
    if s1 is not None and s2 is not None:
        kurum_fark_str = fark_formatla(s2 - s1)

    # 3. Tablo Sütun Başlıklarının X Koordinatlarını Tespit Et
    # PDF başlıkları: Sıra | Önceki Dönem | A | B | Dönem İçi | Değişim Yüzdesi | İl Ortalaması | Önceki Puan | Dönem İçi Puan | Fark % | Muaf
    sutun_x = {}
    header_y_min = None
    header_y_max = None

    for k in ilk_sayfa:
        t = normalize_tr(k["text"])
        # Tablo başlık bandı genelde sayfanın üst-orta kısmındadır (y: 150 - 450 arası)
        if k["y"] < 120 or k["y"] > 500:
            continue

        eslesen_anahtar = None
        if t in ("SIRA",):
            eslesen_anahtar = "SIRA"
        elif t in ("A",):
            eslesen_anahtar = "A"
        elif t in ("B",):
            eslesen_anahtar = "B"
        elif "DEGISIM" in t or "YUZDESI" in t:
            eslesen_anahtar = "DEGISIM"
        elif "ORTALAMASI" in t:
            eslesen_anahtar = "IL_ORT"
        elif "FARK" in t:
            eslesen_anahtar = "FARK_PDF"
        elif "MUAF" in t:
            eslesen_anahtar = "MUAF"
        elif t == "ONCEKI" or ("ONCEKI" in t and "DONEM" in t and "ILCE" not in t):
            eslesen_anahtar = "ONCEKI DONEM"
        elif "ONCEKI PUAN" in t or (t == "PUAN" and "ONCEKI PUAN" not in sutun_x):
            # "Önceki Puan" iki satıra bölünmüş olabilir; x konumuna göre ayırt edeceğiz
            pass
        elif "DONEM ICI" in t and "ILCE" not in t and "PUAN" not in t:
            eslesen_anahtar = "DONEM ICI"

        if eslesen_anahtar and eslesen_anahtar not in sutun_x:
            sutun_x[eslesen_anahtar] = k["x"]
            header_y_min = k["y"] if header_y_min is None else min(header_y_min, k["y"])
            header_y_max = k["y"] if header_y_max is None else max(header_y_max, k["y"])

    # İki satıra bölünebilen "Önceki Dönem", "Önceki Puan" ve "Dönem İçi Puan" başlıklarını netleştir
    if header_y_min is not None:
        header_kutular = [k for k in ilk_sayfa if (header_y_min - 35) <= k["y"] <= (header_y_max + 35)]
        # X'e göre grupla (aynı sütun başlığının üst ve alt satırı aynı X merkezine yakındır)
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
            birlesik_baslik = normalize_tr(" ".join(item["text"] for item in g["kutular"]))
            if "SIRA" in birlesik_baslik:
                sutun_x["SIRA"] = g["x"]
            elif "ONCEKI" in birlesik_baslik and "DONEM" in birlesik_baslik:
                sutun_x["ONCEKI DONEM"] = g["x"]
            elif birlesik_baslik == "A":
                sutun_x["A"] = g["x"]
            elif birlesik_baslik == "B":
                sutun_x["B"] = g["x"]
            elif "DONEM ICI" in birlesik_baslik and "PUAN" not in birlesik_baslik:
                sutun_x["DONEM ICI"] = g["x"]
            elif "DEGISIM" in birlesik_baslik or "YUZDESI" in birlesik_baslik:
                sutun_x["DEGISIM"] = g["x"]
            elif "ORTALAMASI" in birlesik_baslik:
                sutun_x["IL_ORT"] = g["x"]
            elif "ONCEKI" in birlesik_baslik and "PUAN" in birlesik_baslik:
                sutun_x["ONCEKI PUAN"] = g["x"]
            elif "DONEM ICI" in birlesik_baslik and "PUAN" in birlesik_baslik:
                sutun_x["DONEM ICI PUAN"] = g["x"]
            elif "FARK" in birlesik_baslik:
                sutun_x["FARK_PDF"] = g["x"]
            elif "MUAF" in birlesik_baslik:
                sutun_x["MUAF"] = g["x"]

    # 4. Gösterge Satırlarını Sütun Başlıklarının X Koordinatlarına Göre Ayıkla
    gostergeler = {}
    sira_x = sutun_x.get("SIRA", 60)

    for s in satirlar:
        if header_y_max is not None and s["y"] <= header_y_max + 15:
            continue
        if not s["ogeler"]:
            continue

        # İlk sütundaki (Sıra) rakamı bul
        sira_oge = min(s["ogeler"], key=lambda o: abs(o["x"] - sira_x))
        if abs(sira_oge["x"] - sira_x) > 55:
            continue
        sira_no = sira_oge["text"].strip()
        if not re.match(r"^\d{1,2}$", sira_no):
            continue

        satir_verisi = {
            "ONCEKI DONEM": "",
            "A": "",
            "B": "",
            "DONEM ICI": "",
            "ONCEKI PUAN": "",
            "DONEM ICI PUAN": "",
        }

        for oge in s["ogeler"]:
            if oge is sira_oge:
                continue
            metin = oge["text"].strip()
            # Sadece sayısal/yüzdelik hücreleri sütun başlığına ata
            if not re.match(r"^[%+-]?\s*\d+(?:[.,]\d+)?\s*[%+-]?$", metin):
                continue

            if sutun_x:
                # En yakın sütun başlığını bul
                en_yakin_sutun = min(sutun_x.keys(), key=lambda col: abs(sutun_x[col] - oge["x"]))
                mesafe = abs(sutun_x[en_yakin_sutun] - oge["x"])
                if mesafe < 65 and en_yakin_sutun in satir_verisi:
                    satir_verisi[en_yakin_sutun] = metin

        gostergeler[sira_no] = satir_verisi

    return {
        "ilce": bulunan_ilce,
        "kurum_onceki": kurum_onceki_str,
        "kurum_donem_ici": kurum_donem_ici_str,
        "kurum_fark": kurum_fark_str,
        "gostergeler": gostergeler,
    }


def slayt_konu_kodu_bul(slide):
    """Slayttaki 'SYPG-İLÇESM-17' gibi başlıktan sondaki konu kodu rakamını ('17') döner."""
    for shape in slide.shapes:
        if shape.has_text_frame:
            metin = normalize_tr(shape.text_frame.text)
            m = re.search(r"SYPG\s*-\s*ILCESM\s*-\s*(\d+)", metin)
            if m:
                return m.group(1)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    metin = normalize_tr(cell.text)
                    m = re.search(r"SYPG\s*-\s*ILCESM\s*-\s*(\d+)", metin)
                    if m:
                        return m.group(1)
    return None


def slayt_tablosu_bul(slide):
    for shape in slide.shapes:
        if shape.has_table:
            return shape.table
    return None


def ppt_sutun_indeksleri_bul(tablo):
    """PPT tablosunun ilk satırındaki sütun başlıklarını okuyarak indeks haritası çıkarır."""
    harita = {}
    if len(tablo.rows) == 0:
        return harita
    baslik_satiri = tablo.rows[0]
    for idx, cell in enumerate(baslik_satiri.cells):
        b = normalize_tr(cell.text)
        b_tek_satir = re.sub(r"\s+", " ", b).strip()
        if "ILCE" in b_tek_satir and idx == 0:
            harita["ILCE"] = idx
        elif "ONCEKI DONEM" in b_tek_satir:
            harita["ONCEKI DONEM"] = idx
        elif b_tek_satir == "A":
            harita["A"] = idx
        elif b_tek_satir == "B":
            harita["B"] = idx
        elif "DONEM ICI" in b_tek_satir and "PUAN" not in b_tek_satir:
            harita["DONEM ICI"] = idx
        elif "ONCEKI PUAN" in b_tek_satir:
            harita["ONCEKI PUAN"] = idx
        elif "DONEM ICI PUAN" in b_tek_satir:
            harita["DONEM ICI PUAN"] = idx
        elif "FARK" in b_tek_satir:
            harita["FARK"] = idx
    return harita


def sunumu_guncelle(klasor, log_fn, btn_baslat):
    try:
        pptx_dosyalari = [
            f for f in os.listdir(klasor)
            if f.lower().endswith(".pptx") and not f.startswith("~$") and not f.startswith("GOREN_GUNCEL")
        ]
        pdf_dosyalari = [f for f in os.listdir(klasor) if f.lower().endswith(".pdf")]

        if not pptx_dosyalari:
            messagebox.showerror("Hata", "Seçilen klasörde şablon PowerPoint (.pptx) dosyası bulunamadı!")
            return
        if not pdf_dosyalari:
            messagebox.showerror("Hata", "Seçilen klasörde hiç PDF dosyası bulunamadı!")
            return

        sablon_yolu = os.path.join(klasor, pptx_dosyalari[0])
        log_fn(f"Şablon sunum yüklendi: {pptx_dosyalari[0]}")
        log_fn("OCR motoru başlatılıyor...")

        ocr_engine = RapidOCR()
        prs = Presentation(sablon_yolu)

        # Konu kodu -> Slayt eşleştirmesi oluştur (Slayt 7, 10, 12, 14, 16, 18, 20, 22, 24, 26, 28, 30 vb.)
        konu_slayt_map = {}
        for s_idx, slide in enumerate(prs.slides):
            kod_no = slayt_konu_kodu_bul(slide)
            tablo = slayt_tablosu_bul(slide)
            if kod_no and tablo:
                # Tabloda ilçe satırları varsa bu veri tablosu slaytıdır
                ilk_sutun_metinleri = [normalize_tr(r.cells[0].text) for r in tablo.rows]
                if any("ODUNPAZARI" in m for m in ilk_sutun_metinleri):
                    konu_slayt_map[kod_no] = (s_idx + 1, tablo)

        log_fn(f"Sunumda {len(konu_slayt_map)} adet gösterge tablosu tespit edildi.")

        for pdf_adi in sorted(pdf_dosyalari):
            pdf_yolu = os.path.join(klasor, pdf_adi)
            log_fn(f"Okunuyor: {pdf_adi} ...")
            veri = pdf_verilerini_ayikla(pdf_yolu, ocr_engine, log_fn)
            if not veri:
                continue

            ilce_norm = normalize_tr(veri["ilce"])
            log_fn(f"  -> {veri['ilce']} | Kurum Önceki: {veri['kurum_onceki'] or '-'} | Dönem İçi: {veri['kurum_donem_ici'] or '-'} | Fark: {veri['kurum_fark'] or '-'}")

            # 1. SLAYT 4 (indeks 3): "2026 YILI GÖREN VERİLERİ" tablosu
            if len(prs.slides) >= 4:
                ozet_tablo = slayt_tablosu_bul(prs.slides[3])
                if ozet_tablo:
                    for row in ozet_tablo.rows:
                        if normalize_tr(row.cells[0].text) == ilce_norm:
                            # Sütun 1: Önceki ay puanı, Sütun 2: Dönem içi puanı, Sütun 3: Fark (2. sütun - 1. sütun)
                            if veri["kurum_onceki"]:
                                hucre_guncelle(row.cells[1], veri["kurum_onceki"])
                            if veri["kurum_donem_ici"]:
                                hucre_guncelle(row.cells[2], veri["kurum_donem_ici"])

                            v1 = sayi_cevir(row.cells[1].text)
                            v2 = sayi_cevir(row.cells[2].text)
                            if v1 is not None and v2 is not None:
                                hucre_guncelle(row.cells[3], fark_formatla(v2 - v1))
                            else:
                                hucre_guncelle(row.cells[3], "")
                            break

            # 2. GÖSTERGE SLAYTLARI (Konu kodundaki rakam <-> PDF ilk sütundaki Sıra numarası)
            for sira_no, g_veri in veri["gostergeler"].items():
                if sira_no not in konu_slayt_map:
                    continue
                slayt_no, tablo = konu_slayt_map[sira_no]
                sutun_idx = ppt_sutun_indeksleri_bul(tablo)

                for row in tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        # PDF sütun başlığı <-> PPT sütun başlığı birebir eşleştirme
                        for baslik_adi in ["ONCEKI DONEM", "A", "B", "DONEM ICI", "ONCEKI PUAN", "DONEM ICI PUAN"]:
                            if baslik_adi in sutun_idx:
                                c_idx = sutun_idx[baslik_adi]
                                deger = g_veri.get(baslik_adi, "")
                                hucre_guncelle(row.cells[c_idx], deger)

                        # FARK sütunu: PDF'ten alınmaz; Dönem İçi Puan - Önceki Puan hesaplanır.
                        # Önceki Puan boşsa FARK hücresi boş bırakılır (varsa eski rakam silinir).
                        if "FARK" in sutun_idx:
                            fark_idx = sutun_idx["FARK"]
                            onceki_puan_metin = g_veri.get("ONCEKI PUAN", "").strip()
                            donem_ici_puan_metin = g_veri.get("DONEM ICI PUAN", "").strip()

                            p_onceki = sayi_cevir(onceki_puan_metin)
                            p_donem = sayi_cevir(donem_ici_puan_metin)

                            if onceki_puan_metin == "" or p_onceki is None or p_donem is None:
                                hucre_guncelle(row.cells[fark_idx], "")
                            else:
                                hucre_guncelle(row.cells[fark_idx], fark_formatla(p_donem - p_onceki))
                        break

        cikti_yolu = os.path.join(klasor, "GOREN_GUNCEL.pptx")
        prs.save(cikti_yolu)
        log_fn(f"\nTAMAMLANDI! Yeni sunum kaydedildi:\n{cikti_yolu}")
        messagebox.showinfo("İşlem Tamam", "Tüm PDF verileri kurallara uygun şekilde sunuma aktarıldı!\n\nKaydedilen dosya:\nGOREN_GUNCEL.pptx")

    except Exception as e:
        log_fn(f"\n[HATA] Beklenmeyen bir sorun oluştu: {str(e)}")
        messagebox.showerror("Hata", f"İşlem sırasında hata oluştu:\n{str(e)}")
    finally:
        btn_baslat.config(state=tk.NORMAL)


def arayuz_olustur():
    pencere = tk.Tk()
    pencere.title("GÖREN Otomatik Sunum Aktarıcı")
    pencere.geometry("650x460")
    pencere.resizable(False, False)

    baslik = tk.Label(pencere, text="GÖREN PDF -> PowerPoint Otomatik Veri Aktarıcı", font=("Segoe UI", 12, "bold"), fg="#b71c1c")
    baslik.pack(pady=(15, 5))

    aciklama = tk.Label(
        pencere,
        text="Şablon sunum (.pptx) ve ilçe PDF dosyalarının bulunduğu klasörü seçip aktarımı başlatın.",
        font=("Segoe UI", 9)
    )
    aciklama.pack(pady=(0, 10))

    cerceve = tk.Frame(pencere)
    cerceve.pack(fill=tk.X, padx=20)

    klasor_var = tk.StringVar()
    giris = tk.Entry(cerceve, textvariable=klasor_var, font=("Segoe UI", 9), state="readonly")
    giris.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)

    def klasor_sec():
        secilen = filedialog.askdirectory(title="PDF ve Sunum Klasörünü Seçin")
        if secilen:
            klasor_var.set(secilen)

    btn_sec = tk.Button(cerceve, text="Klasör Seç...", font=("Segoe UI", 9), command=klasor_sec)
    btn_sec.pack(side=tk.RIGHT, padx=(8, 0))

    log_kutusu = scrolledtext.ScrolledText(pencere, height=16, font=("Consolas", 9), state=tk.DISABLED)
    log_kutusu.pack(fill=tk.BOTH, expand=True, padx=20, pady=12)

    def log_yaz(mesaj):
        log_kutusu.config(state=tk.NORMAL)
        log_kutusu.insert(tk.END, mesaj + "\n")
        log_kutusu.see(tk.END)
        log_kutusu.config(state=tk.DISABLED)

    def baslat():
        klasor = klasor_var.get()
        if not klasor:
            messagebox.showwarning("Uyarı", "Lütfen önce PDF ve sunumun bulunduğu klasörü seçin.")
            return
        btn_baslat.config(state=tk.DISABLED)
        log_kutusu.config(state=tk.NORMAL)
        log_kutusu.delete(1.0, tk.END)
        log_kutusu.config(state=tk.DISABLED)
        threading.Thread(target=sunumu_guncelle, args=(klasor, log_yaz, btn_baslat), daemon=True).start()

    btn_baslat = tk.Button(
        pencere,
        text="PDF'leri Oku ve Sunuma Aktar",
        font=("Segoe UI", 10, "bold"),
        bg="#b71c1c",
        fg="white",
        command=baslat
    )
    btn_baslat.pack(pady=(0, 15), ipadx=15, ipady=5)

    pencere.mainloop()


if __name__ == "__main__":
    arayuz_olustur()
