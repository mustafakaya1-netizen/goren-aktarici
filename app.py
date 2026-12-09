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
except Exception:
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
                satir_verisi["onceki_donem"] = sayilar[0]
            if len(sayilar) >= 2:
                satir_verisi["A"] = sayilar[1]
            if len(sayilar) >= 3:
                satir_verisi["B"] = sayilar[2]
            if len(sayilar) >= 4:
                satir_verisi["donem_ici"] = sayilar[3]
            if len(sayilar) >= 6:
                satir_verisi["onceki_puan"] = sayilar[-2]
                satir_verisi["donem_ici_puan"] = sayilar[-1]

        p1 = sayi_cevir(satir_verisi["onceki_puan"])
        p2 = sayi_cevir(satir_verisi["donem_ici_puan"])
        if satir_verisi["onceki_puan"] and satir_verisi["donem_ici_puan"] and p1 is not None and p2 is not None:
            satir_verisi["fark"] = fark_formatla_standart(p2 - p1)
        else:
            satir_verisi["fark"] = ""

        gostergeler[sira_temiz] = satir_verisi

    return {
        "ilce": bulunan_ilce,
        "kurum_onceki": kurum_onceki,
        "kurum_donem_ici": kurum_donem_ici,
        "kurum_fark": kurum_fark,
        "gostergeler": gostergeler,
    }


def slayt_tablosu_bul(slide):
    for shape in slide.shapes:
        if shape.has_table:
            return shape.table
    return None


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
        log_fn("OCR motoru başlatılıyor (ilk çalıştırmada birkaç saniye sürebilir)...")

        ocr_engine = RapidOCR()
        prs = Presentation(sablon_yolu)

        for pdf_adi in sorted(pdf_dosyalari):
            pdf_yolu = os.path.join(klasor, pdf_adi)
            log_fn(f"Okunuyor: {pdf_adi} ...")
            veri = pdf_verilerini_ayikla(pdf_yolu, ocr_engine, log_fn)
            if not veri:
                continue

            ilce_norm = normalize_tr(veri["ilce"])
            log_fn(f"  -> {veri['ilce']} tespit edildi ({len(veri['gostergeler'])} gösterge okundu | Fark: {veri['kurum_fark'] or '-'}).")

            # 1. Slayt 4 (indeks 3): İlçe Kurum Puanları Tablosu
            ozet_tablo = slayt_tablosu_bul(prs.slides[3])
            if ozet_tablo:
                for row in ozet_tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        hucre_guncelle(row.cells[1], veri["kurum_onceki"])
                        hucre_guncelle(row.cells[2], veri["kurum_donem_ici"])
                        hucre_guncelle(row.cells[3], veri["kurum_fark"])
                        break

            # 2. Gösterge Slaytları (7, 9, 11, 13, 15, 17, 19, 21, 23, 25, 27, 29, 31)
            for sira_no, g_veri in veri["gostergeler"].items():
                slayt_idx = GOSTERGE_SLAYT_MAP.get(sira_no)
                if slayt_idx is None or slayt_idx >= len(prs.slides):
                    continue
                tablo = slayt_tablosu_bul(prs.slides[slayt_idx])
                if not tablo:
                    continue

                for row in tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        hucre_guncelle(row.cells[1], g_veri["onceki_donem"])
                        hucre_guncelle(row.cells[2], g_veri["A"])
                        hucre_guncelle(row.cells[3], g_veri["B"])
                        hucre_guncelle(row.cells[4], g_veri["donem_ici"])
                        hucre_guncelle(row.cells[5], g_veri["onceki_puan"])
                        hucre_guncelle(row.cells[6], g_veri["donem_ici_puan"])
                        hucre_guncelle(row.cells[7], g_veri["fark"])
                        break

        cikti_yolu = os.path.join(klasor, "GOREN_GUNCEL.pptx")
        prs.save(cikti_yolu)
        log_fn(f"\nTAMAMLANDI! Yeni sunum kaydedildi:\n{cikti_yolu}")
        messagebox.showinfo("İşlem Tamam", "Tüm PDF verileri sunuma aktarıldı!\n\nKaydedilen dosya:\nGOREN_GUNCEL.pptx")

    except Exception as e:
        log_fn(f"\n[HATA] Beklenmeyen bir sorun oluştu: {str(e)}")
        messagebox.showerror("Hata", f"İşlem sırasında hata oluştu:\n{str(e)}")
    finally:
        btn_baslat.config(state=tk.NORMAL)


def arayuz_olustur():
    pencere = tk.Tk()
    pencere.title("GÖREN Otomatik Sunum Aktarıcı")
    pencere.geometry("620x440")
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

    log_kutusu = scrolledtext.ScrolledText(pencere, height=15, font=("Consolas", 9), state=tk.DISABLED)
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
    try:
        arayuz_olustur()
    except Exception:
        acilis_hatasi_yaz(f"Arayuz acilis hatasi:\n{traceback.format_exc()}")
