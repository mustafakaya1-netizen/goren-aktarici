import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import fitz  # PyMuPDF
from rapidocr_onnxruntime import RapidOCR
from pptx import Presentation

# Gösterge sıra numaralarının sunumdaki tablo slayt numaraları (0-tabanlı indeks)
# Slayt 4 (indeks 3): İlçe Kurum Puanları Özeti
# Slayt 7, 9, 11, 13, 15, 17, 19, 21, 23, 25, 27, 29, 31 -> indeksler: 6, 8, 10, ...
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


def hucre_guncelle(cell, yeni_metin):
    """Hücrenin mevcut yazı tipini, boyutunu ve hizalamasını koruyarak metni günceller."""
    if not cell.text_frame.paragraphs:
        cell.text = str(yeni_metin)
        return
    p = cell.text_frame.paragraphs[0]
    if p.runs:
        p.runs[0].text = str(yeni_metin)
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = str(yeni_metin)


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

        # Y koordinatına göre aynı satırdaki kutuları grupla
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

    # 2. Üst Kurum Puanlarını Bul (Önceki Dönem, Dönem İçi, Fark)
    kurum_onceki = ""
    kurum_donem_ici = ""
    kurum_fark = ""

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

        if "FARK" in birlesik and "YUZDESI" not in birlesik and "%" not in birlesik:
            fark_sayilar = re.findall(r"-?\d+(?:[.,]\d+)?", " ".join(s))
            if fark_sayilar:
                kurum_fark = fark_sayilar[-1]
            elif idx + 1 < len(satirlar):
                alt_fark = re.findall(r"-?\d+(?:[.,]\d+)?", " ".join(satirlar[idx + 1]))
                if alt_fark:
                    kurum_fark = alt_fark[-1]

    # 3. Gösterge Satırlarını Ayıkla (Sıra 1..17)
    gostergeler = {}
    for s in satirlar:
        if not s:
            continue
        ilk_hucre = s[0].strip()
        if ilk_hucre in GOSTERGE_SLAYT_MAP:
            # Sayısal değerleri sırayla topla (Önceki Dönem, A, B, Dönem İçi, Değişim %, İl Ort, Önceki Puan, Dönem İçi Puan)
            # Not: Bazı satırlarda İl Ortalaması boş olabiliyor, sondan ve baştan konumlara göre alıyoruz
            sayilar = []
            for parca in s[1:]:
                temiz = parca.replace("%", "").replace("+", "").strip()
                if re.match(r"^-?\d+(?:[.,]\d+)?$", temiz):
                    sayilar.append(temiz)

            # Beklenen yapı:
            # sayilar[0]: Önceki Dönem
            # sayilar[1]: A
            # sayilar[2]: B
            # sayilar[3]: Dönem İçi
            # sayilar[4]: Değişim Yüzdesi
            # (Varsa) İl Ortalaması, ardından Önceki Puan ve Dönem İçi Puan
            if len(sayilar) >= 7:
                onceki_donem = sayilar[0]
                param_a = sayilar[1]
                param_b = sayilar[2]
                donem_ici = sayilar[3]
                onceki_puan = sayilar[-2]
                donem_ici_puan = sayilar[-1]

                try:
                    p1 = float(onceki_puan.replace(",", "."))
                    p2 = float(donem_ici_puan.replace(",", "."))
                    fark_val = p2 - p1
                    fark_str = str(int(fark_val)) if fark_val.is_integer() else f"{fark_val:.2f}".replace(".", ",")
                except ValueError:
                    fark_str = "0"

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
        pptx_dosyalari = [f for f in os.listdir(klasor) if f.lower().endswith(".pptx") and not f.startswith("~$") and not f.startswith("GOREN_GUNCEL")]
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

            # Slayt 4 (indeks 3): İlçe Kurum Puanları Tablosu
            ozet_tablo = slayt_tablosu_bul(prs.slides[3])
            if ozet_tablo and (veri["kurum_onceki"] or veri["kurum_donem_ici"]):
                for row in ozet_tablo.rows:
                    if normalize_tr(row.cells[0].text) == ilce_norm:
                        if veri["kurum_onceki"]:
                            hucre_guncelle(row.cells[1], veri["kurum_onceki"])
                        if veri["kurum_donem_ici"]:
                            hucre_guncelle(row.cells[2], veri["kurum_donem_ici"])
                        if veri["kurum_fark"]:
                            hucre_guncelle(row.cells[3], veri["kurum_fark"])
                        break

            # Gösterge Slaytları (Slayt 7..31)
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
                        hucre_guncelle(row.cells[7], g_veri["fark"])
                        break

        cikti_yolu = os.path.join(klasor, "GOREN_GUNCEL.pptx")
        prs.save(cikti_yolu)
        log_fn(f"\nTAMAMLANDI! Yeni sunum kaydedildi:\n{cikti_yolu}")
        messagebox.showinfo("İşlem Tamam", f"Tüm PDF verileri sunuma aktarıldı!\n\nKaydedilen dosya:\nGOREN_GUNCEL.pptx")

    except Exception as e:
        log_fn(f"\n[HATA] Beklenmeyen bir sorun oluştu: {str(e)}")
        messagebox.showerror("Hata", f"İşlem sırasında hata oluştu:\n{str(e)}")
    finally:
        btn_baslat.config(state=tk.NORMAL)


# --- Masaüstü Arayüzü ---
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
