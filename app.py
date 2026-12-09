import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import fitz  # PyMuPDF
from rapidocr_onnxruntime import RapidOCR
from pptx import Presentation

# PDF'deki gösterge numaralarının sunumdaki slayt numaraları (0-tabanlı indeks: slayt_no - 1)
# 1: Aile Hekimliğinden Memnuniyet Oranı -> Slayt 7 (indeks 6)
# 2: Çalışan Memnuniyet Oranı -> Slayt 9 (indeks 8)
# 3: 6 lı Karma 3.Doz Aşılama Hızı -> Slayt 11 (indeks 10)
# 4: KKK 2.Doz Aşılama Hızı -> Slayt 13 (indeks 12)
# 8: HYP Takip Oranı -> Slayt 15 (indeks 14)
# 10: Meme Kanseri Tarama Yüzdesi -> Slayt 17 (indeks 16)
# 11: Rahim Ağzı Kanseri Tarama Yüzdesi -> Slayt 19 (indeks 18)
# 12: En Az Üç Kez İzlenen Lohusa Oranı -> Slayt 21 (indeks 20)
# 13: Birinci Basamak Müracaat Oranı -> Slayt 23 (indeks 22)
# 14: Tütün İhbarlarına 2 Saat İçerisindeki Müdahale ve Usulsüzlük Belirleme Yüzdesi -> Slayt 25 (indeks 24)
# 15: Aile Hekimlerinin Hastaneden Randevu Alma Oranı -> Slayt 27 (indeks 26)
# 16: Aile Hekimliği Başvuru Başına Antibiyotik İçeren Reçete Sayısı -> Slayt 29 (indeks 28)
# 17: Aile Hekimliği Toplam İlaç İçindeki Antibiyotik Oranı -> Slayt 31 (indeks 30)
GOSTERGE_SLAYT_MAP = {
    "1": 6,
    "2": 8,
    "3": 10,
    "4": 12,
    "8": 14,
    "10": 16,
    "11": 18,
    "12": 20,
    "13": 22,
    "14": 24,
    "15": 26,
    "16": 28,
    "17": 30,
}

GOSTERGE_ADLARI = {
    "1": "Aile Hekimliğinden Memnuniyet Oranı",
    "2": "Çalışan Memnuniyet Oranı",
    "3": "6 lı Karma 3.Doz Aşılama Hızı",
    "4": "KKK 2.Doz Aşılama Hızı",
    "8": "HYP Takip Oranı",
    "10": "Meme Kanseri Tarama Yüzdesi",
    "11": "Rahim Ağzı Kanseri Tarama Yüzdesi",
    "12": "En Az Üç Kez İzlenen Lohusa Oranı",
    "13": "Birinci Basamak Müracaat Oranı",
    "14": "Tütün İhbarlarına 2 Saat İçerisindeki Müdahale ve Usulsüzlük Belirleme Yüzdesi",
    "15": "Aile Hekimlerinin Hastaneden Randevu Alma Oranı",
    "16": "Aile Hekimliği Başvuru Başına Antibiyotik İçeren Reçete Sayısı",
    "17": "Aile Hekimliği Toplam İlaç İçindeki Antibiyotik Oranı",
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
    return text.translate(tr_map).upper().strip()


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


def fark_formatla_isaretli(fark_val):
    """Sonuç < 0 ise '-', 0 ise '0', > 0 ise '+' koyarak formatlar."""
    if fark_val is None:
        return ""
    if abs(fark_val) < 1e-6:
        return "0"
    if abs(fark_val - round(fark_val)) < 1e-6:
        sayi_str = str(int(round(fark_val)))
    else:
        sayi_str = f"{fark_val:.2f}".replace(".", ",")
    if fark_val > 0 and not sayi_str.startswith("+"):
        return f"+{sayi_str}"
    return sayi_str


def fark_formatla_standart(fark_val):
    """Gösterge tabloları için standart fark formatı."""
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


def pdf_ocr_oku(pdf_path, ocr_engine):
    """Resim modundaki PDF'in sayfalarını yüksek çözünürlükle okur ve satır bazlı gruplar."""
    doc = fitz.open(pdf_path)
    tum_satirlar = []
    for page_num in range(len(doc)):
        page = doc[page_num]
        pix = page.get_pixmap(dpi=250)
        img_bytes = pix.tobytes("png")
        result, _ = ocr_engine(img_bytes)
        if not result:
            continue

        items = []
        for box, text, conf in result:
            y_center = sum(pt[1] for pt in box) / 4.0
            x_left = min(pt[0] for pt in box)
            items.append((y_center, x_left, text.strip()))

        items.sort(key=lambda x: x[0])
        satirlar = []
        for y, x, txt in items:
            eklendi = False
            for satir in satirlar:
                if abs(satir["y"] - y) < 14:
                    satir["ogeler"].append((x, txt))
                    eklendi = True
                    break
            if not eklendi:
                satirlar.append({"y": y, "ogeler": [(x, txt)]})

        for s in satirlar:
            s["ogeler"].sort(key=lambda k: k[0])
            tum_satirlar.append([t for _, t in s["ogeler"]])
    return tum_satirlar


def pdf_verilerini_ayikla(pdf_path, ocr_engine, log_fn):
    satirlar = pdf_ocr_oku(pdf_path, ocr_engine)
    dosya_adi = normalize_tr(os.path.basename(pdf_path))

    # 1. İlçe Adını Bul
    bulunan_ilce = None
    for ilce in ILCELER:
        if normalize_tr(ilce) in dosya_adi:
            bulunan_ilce = ilce
            break

    if not bulunan_ilce:
        for s in satirlar:
            satir_metni = normalize_tr(" ".join(s))
            for ilce in ILCELER:
                if normalize_tr(ilce) in satir_metni:
                    bulunan_ilce = ilce
                    break
            if bulunan_ilce:
                break

    if not bulunan_ilce:
        log_fn(f"[UYARI] {os.path.basename(pdf_path)} içinde ilçe adı tespit edilemedi, atlandı.")
        return None

    # 2. Üst Kurum Puanlarını Bul (Önceki Dönem İlçe Puanı ve Dönem İçi İlçe Puanı)
    kurum_onceki = ""
    kurum_donem_ici = ""

    for idx, s in enumerate(satirlar):
        birlesik = normalize_tr(" ".join(s))
        if "ONCEKI DONEM ILCE PUANI" in birlesik or "DONEM ICI ILCE PUANI" in birlesik:
            sayilar = re.findall(r"\d+[.,]\d+", " ".join(s))
            if len(sayilar) >= 2:
                kurum_onceki = sayilar[0]
                kurum_donem_ici = sayilar[1]
            elif idx + 1 < len(satirlar):
                alt_sayilar = re.findall(r"\d+[.,]\d+", " ".join(satirlar[idx + 1]))
                if len(alt_sayilar) >= 2:
                    kurum_onceki = alt_sayilar[0]
                    kurum_donem_ici = alt_sayilar[1]

    # 3. Gösterge Satırlarını Ayıkla (Sıra 1..17)
    gostergeler = {}
    for s in satirlar:
        if not s:
            continue
        ilk_hucre = s[0].strip()
        if ilk_hucre in GOSTERGE_SLAYT_MAP:
            sayilar = []
            for parca in s[1:]:
                temiz = parca.replace("%", "").replace("+", "").strip()
                if re.match(r"^-?\d+(?:[.,]\d+)?$", temiz):
                    sayilar.append(temiz)

            if len(sayilar) >= 7:
                onceki_donem = sayilar[0]
                param_a = sayilar[1]
                param_b = sayilar[2]
                donem_ici = sayilar[3]
                onceki_puan = sayilar[-2]
                donem_ici_puan = sayilar[-1]

                p1 = sayi_cevir(onceki_puan)
                p2 = sayi_cevir(donem_ici_puan)
                if p1 is not None and p2 is not None:
                    fark_str = fark_formatla_standart(p2 - p1)
                else:
                    fark_str = ""

                gostergeler[ilk_hucre] = {
                    "onceki_donem": onceki_donem,
                    "A": param_a,
                    "B": param_b,
                    "donem_ici": donem_ici,
                    "onceki_puan": onceki_puan,
                    "donem_ici_puan": donem_ici_puan,
                    "fark": fark_str,
                }

    return {
        "ilce": bulunan_ilce,
        "kurum_onceki": kurum_onceki,
        "kurum_donem_ici": kurum_donem_ici,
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
            log_fn(f"  -> {veri['ilce']} tespit edildi ({len(veri['gostergeler'])} gösterge okundu).")

            # 1. Slayt 4 (indeks 3): İlçe Kurum Puanları Tablosu
            # 1. veri sütunu (cells[1]): Önceki Dönem Puanı
            # 2. veri sütunu (cells[2]): Dönem İçi Puanı
            # 3. veri sütunu (cells[3]): Fark (2. sütun - 1. sütun; <0 '-', 0 '0', >0 '+')
            ozet_tablo = slayt_tablosu_bul(prs.slides[3])
            if ozet_tablo:
                for row in ozet_tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        if veri["kurum_onceki"]:
                            hucre_guncelle(row.cells[1], veri["kurum_onceki"])
                        if veri["kurum_donem_ici"]:
                            hucre_guncelle(row.cells[2], veri["kurum_donem_ici"])

                        sutun1_val = sayi_cevir(row.cells[1].text)
                        sutun2_val = sayi_cevir(row.cells[2].text)
                        if sutun1_val is not None and sutun2_val is not None:
                            fark_sonuc = sutun2_val - sutun1_val
                            hucre_guncelle(row.cells[3], fark_formatla_isaretli(fark_sonuc))
                        else:
                            hucre_guncelle(row.cells[3], "")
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
                        # Sütunlar: 0:İLÇE, 1:ÖNCEKİ DÖNEM, 2:A, 3:B, 4:DÖNEM İÇİ, 5:ÖNCEKİ PUAN, 6:DÖNEM İÇİ PUAN, 7:FARK
                        hucre_guncelle(row.cells[1], g_veri["onceki_donem"])
                        hucre_guncelle(row.cells[2], g_veri["A"])
                        hucre_guncelle(row.cells[3], g_veri["B"])
                        hucre_guncelle(row.cells[4], g_veri["donem_ici"])
                        hucre_guncelle(row.cells[5], g_veri["onceki_puan"])
                        hucre_guncelle(row.cells[6], g_veri["donem_ici_puan"])

                        if not g_veri["onceki_puan"].strip():
                            hucre_guncelle(row.cells[7], "")
                        else:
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
    arayuz_olustur()
