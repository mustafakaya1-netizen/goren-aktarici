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
    """Tüm Türkçe karakterleri büyük İngilizce karşılıklarına çevirir, satır sonu ve fazla boşlukları tek boşluğa indirir."""
    if not text:
        return ""
    tr_map = str.maketrans("ıİğĞüÜşŞöÖçÇ", "IIGGUUSSOOCC")
    temiz = str(text).translate(tr_map).upper()
    temiz = re.sub(r"\s+", " ", temiz).strip()
    return temiz


def sayi_cevir(metin):
    """Türkçe virgüllü veya noktalı sayıyı float'a çevirir; geçersizse None döner."""
    if not metin:
        return None
    temiz = re.sub(r"[^\d,.-]", "", str(metin)).strip()
    if not temiz or temiz in ("-", ".", ","):
        return None
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")
    elif temiz.count(".") == 1:
        parcalar = temiz.split(".")
        if len(parcalar[1]) == 3 and len(parcalar[0]) >= 1:
            temiz = temiz.replace(".", "")
    try:
        return float(temiz)
    except ValueError:
        return None


def fark_formatla(val):
    if val is None:
        return ""
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".replace(".", ",")


def hucre_guncelle(cell, yeni_metin):
    """Hücrenin mevcut yazı tipini ve boyutunu koruyarak metni günceller."""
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
    """Her sayfadaki OCR kutularını koordinatlarıyla döner."""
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


def tablo_disi_ust_puanlari_bul(ilk_sayfa):
    """
    PDF'deki tablonun üstünde ayrı bir alanda duran
    'ÖNCEKİ DÖNEM İLÇE PUANI' ve 'DÖNEM İÇİ İLÇE PUANI' kutularını bulur.
    """
    onceki_kutu = None
    donem_ici_kutu = None
    tablo_baslangic_y = None

    for k in ilk_sayfa:
        t = normalize_tr(k["text"])
        if "SIRA" == t or "DEGISIM" in t or "ORTALAMASI" in t:
            if tablo_baslangic_y is None or k["y"] < tablo_baslangic_y:
                tablo_baslangic_y = k["y"]
        if "ONCEKI" in t and "ILCE" in t and "PUANI" in t:
            onceki_kutu = k
        elif "DONEM" in t and "ILCE" in t and "PUANI" in t:
            donem_ici_kutu = k

    # Tablonun üst sınırı bilinmiyorsa üst %25'lik alanı tara
    ust_sinir_y = tablo_baslangic_y if tablo_baslangic_y is not None else 420

    sayisal_adaylar = [
        k for k in ilk_sayfa
        if k["y"] < ust_sinir_y and re.match(r"^\d+(?:[.,]\d+)?$", k["text"].strip())
    ]

    kurum_onceki = ""
    kurum_donem_ici = ""

    if onceki_kutu and sayisal_adaylar:
        # Başlığın altında (y > baslik_y) ve yatayda en yakın sayıyı seç
        altindakiler = [c for c in sayisal_adaylar if c["y"] > onceki_kutu["y"]]
        havuz = altindakiler if altindakiler else sayisal_adaylar
        en_yakin = min(havuz, key=lambda c: abs(c["x"] - onceki_kutu["x"]) + abs(c["y"] - onceki_kutu["y"]) * 0.5)
        if abs(en_yakin["x"] - onceki_kutu["x"]) < 220:
            kurum_onceki = en_yakin["text"].strip()

    if donem_ici_kutu and sayisal_adaylar:
        altindakiler = [c for c in sayisal_adaylar if c["y"] > donem_ici_kutu["y"]]
        havuz = altindakiler if altindakiler else sayisal_adaylar
        en_yakin = min(havuz, key=lambda c: abs(c["x"] - donem_ici_kutu["x"]) + abs(c["y"] - donem_ici_kutu["y"]) * 0.5)
        if abs(en_yakin["x"] - donem_ici_kutu["x"]) < 220:
            kurum_donem_ici = en_yakin["text"].strip()

    return kurum_onceki, kurum_donem_ici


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

    ilk_sayfa = sayfalar_kutular[0] if sayfalar_kutular else []
    satirlar = satirlara_bol(ilk_sayfa)

    # 2. Tablo Dışı Üst Kartlar (Slayt 4 için)
    kurum_onceki_str, kurum_donem_ici_str = tablo_disi_ust_puanlari_bul(ilk_sayfa)

    # 3. Tablo Sütun Başlıklarını Bul (Büyük/küçük harf duyarsız, çok satırlı başlık destekli)
    sira_kutusu = None
    for k in ilk_sayfa:
        if normalize_tr(k["text"]) == "SIRA":
            sira_kutusu = k
            break

    sutun_x = {}
    header_y = sira_kutusu["y"] if sira_kutusu else None

    if header_y is not None:
        # Sıra başlığının hizasındaki tüm üst/alt başlık parçalarını topla
        header_kutular = [k for k in ilk_sayfa if abs(k["y"] - header_y) <= 45]
        x_gruplar = []
        for hk in sorted(header_kutular, key=lambda item: item["x"]):
            eklendi = False
            for g in x_gruplar:
                if abs(g["x"] - hk["x"]) < 42:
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
                sutun_x["ONCEKI DONEM"] = g["x"]
            elif birlesik == "A":
                sutun_x["A"] = g["x"]
            elif birlesik == "B":
                sutun_x["B"] = g["x"]
            elif "DONEM ICI" in birlesik and "PUAN" not in birlesik:
                sutun_x["DONEM ICI"] = g["x"]
            elif "DEGISIM" in birlesik or "YUZDESI" in birlesik:
                sutun_x["DEGISIM"] = g["x"]
            elif "ORTALAMASI" in birlesik:
                sutun_x["IL_ORT"] = g["x"]
            elif "ONCEKI" in birlesik and "PUAN" in birlesik:
                sutun_x["ONCEKI PUAN"] = g["x"]
            elif "DONEM ICI" in birlesik and "PUAN" in birlesik:
                sutun_x["DONEM ICI PUAN"] = g["x"]
            elif "FARK" in birlesik:
                sutun_x["FARK_PDF"] = g["x"]
            elif "MUAF" in birlesik:
                sutun_x["MUAF"] = g["x"]

    # 4. Gösterge Satırlarını Ayıkla
    gostergeler = {}
    sira_x = sutun_x.get("SIRA", sira_kutusu["x"] if sira_kutusu else 60)

    for s in satirlar:
        if header_y is not None and s["y"] <= header_y + 20:
            continue
        if not s["ogeler"]:
            continue

        sira_oge = min(s["ogeler"], key=lambda o: abs(o["x"] - sira_x))
        if abs(sira_oge["x"] - sira_x) > 60:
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

        if len(sutun_x) >= 5:
            # Başlık koordinatları bulunduysa her sayıyı en yakın sütun başlığına ata
            for oge in s["ogeler"]:
                if oge is sira_oge:
                    continue
                metin = oge["text"].strip()
                if not re.match(r"^[%+-]?\s*\d+(?:[.,]\d+)?\s*[%+-]?$", metin):
                    continue
                en_yakin_sutun = min(sutun_x.keys(), key=lambda col: abs(sutun_x[col] - oge["x"]))
                if abs(sutun_x[en_yakin_sutun] - oge["x"]) < 70 and en_yakin_sutun in satir_verisi:
                    satir_verisi[en_yakin_sutun] = metin
        else:
            # Yedek mekanizma: Başlık OCR'da okunamadıysa satırdaki sayı sırasını kullan
            sayilar = [
                o["text"].strip() for o in s["ogeler"]
                if o is not sira_oge and re.match(r"^[%+-]?\s*\d+(?:[.,]\d+)?\s*[%+-]?$", o["text"].strip())
            ]
            if len(sayilar) >= 7:
                satir_verisi["ONCEKI DONEM"] = sayilar[0]
                satir_verisi["A"] = sayilar[1]
                satir_verisi["B"] = sayilar[2]
                satir_verisi["DONEM ICI"] = sayilar[3]
                satir_verisi["ONCEKI PUAN"] = sayilar[-2]
                satir_verisi["DONEM ICI PUAN"] = sayilar[-1]

        gostergeler[sira_no] = satir_verisi

    return {
        "ilce": bulunan_ilce,
        "kurum_onceki": kurum_onceki_str,
        "kurum_donem_ici": kurum_donem_ici_str,
        "gostergeler": gostergeler,
    }


def slayttaki_konu_kodunu_bul(slide):
    """Slayt içindeki metin veya tablolarda 'SYPG-İLÇESM-XX' kodunu arar ve 'XX' rakamını döner."""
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
    """PPT tablosunun başlık satırını büyük/küçük harf ve boşluk duyarsız olarak eşleştirir."""
    harita = {}
    if len(tablo.rows) == 0:
        return harita
    baslik_satiri = tablo.rows[0]
    for idx, cell in enumerate(baslik_satiri.cells):
        b = normalize_tr(cell.text)
        if "ILCE" in b and idx == 0:
            harita["ILCE"] = idx
        elif "ONCEKI" in b and "DONEM" in b:
            harita["ONCEKI DONEM"] = idx
        elif b == "A":
            harita["A"] = idx
        elif b == "B":
            harita["B"] = idx
        elif "DONEM" in b and "ICI" in b and "PUAN" not in b:
            harita["DONEM ICI"] = idx
        elif "ONCEKI" in b and "PUAN" in b:
            harita["ONCEKI PUAN"] = idx
        elif "DONEM" in b and "ICI" in b and "PUAN" in b:
            harita["DONEM ICI PUAN"] = idx
        elif "FARK" in b:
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

        # Konu kodu -> İlçe Tablosu eşleştirmesi
        # Konu kodu (SYPG-İLÇESM-XX) tablo slaydında veya hemen bir önceki açıklama slaydında olabilir!
        konu_slayt_map = {}
        son_gorulen_kod = None

        for s_idx, slide in enumerate(prs.slides):
            bulunan_kod = slayttaki_konu_kodunu_bul(slide)
            if bulunan_kod:
                son_gorulen_kod = bulunan_kod

            tablo = slayt_tablosu_bul(slide)
            if tablo and son_gorulen_kod:
                ilk_sutun = [normalize_tr(r.cells[0].text) for r in tablo.rows]
                if any("ODUNPAZARI" in m for m in ilk_sutun):
                    konu_slayt_map[son_gorulen_kod] = (s_idx + 1, tablo)
                    son_gorulen_kod = None  # Eşleşti, sıfırla

        log_fn(f"Sunumda eşleşen gösterge tabloları (Kod -> Slayt): { {k: v[0] for k, v in konu_slayt_map.items()} }")

        for pdf_adi in sorted(pdf_dosyalari):
            pdf_yolu = os.path.join(klasor, pdf_adi)
            log_fn(f"\nOkunuyor: {pdf_adi} ...")
            veri = pdf_verilerini_ayikla(pdf_yolu, ocr_engine, log_fn)
            if not veri:
                continue

            ilce_norm = normalize_tr(veri["ilce"])
            log_fn(f"  -> İlçe: {veri['ilce']} | Tablo Dışı Önceki: '{veri['kurum_onceki']}' | Dönem İçi: '{veri['kurum_donem_ici']}' | Gösterge Sayısı: {len(veri['gostergeler'])}")

            # 1. SLAYT 4 (indeks 3): "2026 YILI GÖREN VERİLERİ" tablosu
            if len(prs.slides) >= 4:
                ozet_tablo = slayt_tablosu_bul(prs.slides[3])
                if ozet_tablo:
                    for row in ozet_tablo.rows:
                        if normalize_tr(row.cells[0].text) == ilce_norm:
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

            # 2. GÖSTERGE SLAYTLARI
            aktarilan_sayac = 0
            for sira_no, g_veri in veri["gostergeler"].items():
                if sira_no not in konu_slayt_map:
                    continue
                slayt_no, tablo = konu_slayt_map[sira_no]
                sutun_idx = ppt_sutun_indeksleri_bul(tablo)

                for row in tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        for baslik_adi in ["ONCEKI DONEM", "A", "B", "DONEM ICI", "ONCEKI PUAN", "DONEM ICI PUAN"]:
                            if baslik_adi in sutun_idx:
                                hucre_guncelle(row.cells[sutun_idx[baslik_adi]], g_veri.get(baslik_adi, ""))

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
                        aktarilan_sayac += 1
                        break

            log_fn(f"  -> {veri['ilce']} için {aktarilan_sayac} gösterge tablosu güncellendi.")

        cikti_yolu = os.path.join(klasor, "GOREN_GUNCEL.pptx")
        prs.save(cikti_yolu)
        log_fn(f"\nTAMAMLANDI! Yeni sunum kaydedildi:\n{cikti_yolu}")
        messagebox.showinfo("İşlem Tamam", "Veriler sunuma aktarıldı!\n\nKaydedilen dosya:\nGOREN_GUNCEL.pptx")

    except Exception as e:
        log_fn(f"\n[HATA] Beklenmeyen bir sorun oluştu: {str(e)}")
        messagebox.showerror("Hata", f"İşlem sırasında hata oluştu:\n{str(e)}")
    finally:
        btn_baslat.config(state=tk.NORMAL)


def arayuz_olustur():
    pencere = tk.Tk()
    pencere.title("GÖREN Otomatik Sunum Aktarıcı")
    pencere.geometry("680x480")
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

    log_kutusu = scrolledtext.ScrolledText(pencere, height=17, font=("Consolas", 9), state=tk.DISABLED)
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
