from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def recete_olustur(
    urun_adi,
    gorsel_yolu,
    malzemeler,
    hazirlanis,
    kaynak_url,
    ogrenci_ad_soyad,
    ogrenci_no,
    dosya_adi="recete.docx"
):
    doc = Document()

    #Sayfa ayarları (A4 + dar kenar boşlukları)
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    #TABLO YAPISI
    # satır sayısı = 1 başlık + 1 görsel + 1 başlık satırı + malzeme satırları + 1 hazırlanış satırı
    toplam_satir = 3 + len(malzemeler) + 1
    tablo = doc.add_table(rows=toplam_satir, cols=2)
    tablo.style = "Table Grid"

    #1. Satır: Başlık
    hucre = tablo.cell(0, 0)
    hucre.merge(tablo.cell(0, 1))
    p = hucre.paragraphs[0]
    run = p.add_run(urun_adi.upper())
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.color.rgb = RGBColor(255, 0, 0)
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    #2. Satır: Görsel
    hucre = tablo.cell(1, 0)
    hucre.merge(tablo.cell(1, 1))
    p = hucre.paragraphs[0]
    try:
        pic = p.add_run()
        pic.add_picture(gorsel_yolu, width=Inches(4.8))  # biraz daha geniş görsel
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    except Exception as e:
        p.add_run(f"[Görsel yüklenemedi: {e}]")

    #3. Satır: Malzeme sütun başlıkları
    tablo.cell(2, 0).text = "Malzemeler"
    tablo.cell(2, 1).text = "Miktar"
    for j in range(2):
        p = tablo.cell(2, j).paragraphs[0]
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        for r in p.runs:
            r.font.bold = True
            r.font.size = Pt(11)
        tablo.cell(2, j).paragraphs[0].runs[0].bold = True

    #4...n Satırlar: Malzeme listesi
    i = 3
    for malzeme, miktar in malzemeler.items():
        tablo.cell(i, 0).text = malzeme
        tablo.cell(i, 1).text = miktar
        i += 1

    #Son Satır: Hazırlanışı
    hucre = tablo.cell(i, 0)
    hucre.merge(tablo.cell(i, 1))
    p = hucre.paragraphs[0]
    baslik_run = p.add_run("Hazırlanışı:\n")
    baslik_run.bold = True
    p.add_run(hazirlanis)
    p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    #Tablo kenarlıkları (belirgin)
    for row in tablo.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcPr.append(parse_xml(
                r'<w:tcBorders %s>'
                r'<w:top w:val="single" w:sz="8"/>'
                r'<w:left w:val="single" w:sz="8"/>'
                r'<w:bottom w:val="single" w:sz="8"/>'
                r'<w:right w:val="single" w:sz="8"/>'
                r'</w:tcBorders>' % nsdecls('w')
            ))

    #Satır yüksekliği ve tablo düzeni – sayfayı dengeli doldurmak için
    for row in tablo.rows:
        row.height = Cm(1)  # varsayılan satır yüksekliği
    tablo.rows[0].height = Cm(1.5)  # başlık biraz daha geniş
    tablo.rows[1].height = Cm(4.5)  # görsel için geniş satır
    tablo.rows[-1].height = Cm(5)   # hazırlanış geniş alan

    #Tablo altına boşluk
    doc.add_paragraph()

    #Kaynak
    kaynak_paragraph = doc.add_paragraph()
    kaynak_run = kaynak_paragraph.add_run(f"Kaynak: {kaynak_url}")
    kaynak_run.font.italic = True
    kaynak_run.font.size = Pt(10)

    #Öğrenci Bilgileri
    ogr_paragraph = doc.add_paragraph()
    ogr_paragraph.add_run(f"Ad Soyad: {ogrenci_ad_soyad}\n").bold = True
    ogr_paragraph.add_run(f"Öğrenci Numarası: {ogrenci_no}").bold = True

    #Genel font küçültme (tek sayfaya sığması için)
    for p in doc.paragraphs:
        for run in p.runs:
            if not run.font.size or run.font.size.pt > 12:
                run.font.size = Pt(10.5)

    #Kaydet
    doc.save(dosya_adi)
    print(f"'{dosya_adi}' başarıyla oluşturuldu.")

#Örnek kullanım
malzemeler = {
    "Yeşil Mercimek": "1 su bardağı",
    "Bulgur": "1 su bardağı",
    "Soğan": "1 adet",
    "Salça": "1.5 yemek kaşığı",
    "Sıvı yağ": "3 yemek kaşığı",
    "Tereyağı": "1 yemek kaşığı",
    "Karabiber": "1 tatlı kaşığı",
    "Tuz": "1 tatlı kaşığı"
}

hazirlanis = ""

recete_olustur(
    urun_adi="",
    gorsel_yolu="",
    malzemeler=malzemeler,
    hazirlanis=hazirlanis,
    kaynak_url="",
    ogrenci_ad_soyad="",
    ogrenci_no=""
)
