import requests
import pandas as pd
from transformers import pipeline
from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment

# --- 1. YAPILANDIRMA ---
API_KEY = 'YOUR_API_KEY_HERE'  # NewsAPI anahtarınızı buraya ekleyin. (https://newsapi.org/)

# --- 2. HABER ÇEKME ---
def haberleri_getir(sorgu="Türkiye ekonomisi"):
    url = f'https://newsapi.org/v2/everything?q={sorgu}&language=tr&sortBy=publishedAt&apiKey={API_KEY}'
    response = requests.get(url)
    data = response.json()
    
    if data.get('status') == 'error' or not data.get('articles'):
        # Yedek plan: Global kaynaklar
        url = f'https://newsapi.org/v2/everything?q=Turkey+economy&language=en&apiKey={API_KEY}'
        response = requests.get(url)
        data = response.json()

    return [article['title'] for article in data.get('articles', [])[:5]]

# --- 3. EXCEL RAPORLAMA ---
def excele_kaydet(tablo):
    zaman = datetime.now().strftime("%Y-%m-%d_%H-%M")
    dosya_adi = f"TR_Risk_Raporu_{zaman}.xlsx"
    writer = pd.ExcelWriter(dosya_adi, engine='openpyxl')
    tablo.to_excel(writer, index=False, sheet_name='Analiz')
    
    workbook  = writer.book
    worksheet = writer.sheets['Analiz']
    
    # Başlık Stili
    header_fill = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True)
    
    for col in range(1, len(tablo.columns) + 1):
        cell = worksheet.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')

    # Sütun Genişlikleri
    worksheet.column_dimensions['B'].width = 75
    worksheet.column_dimensions['C'].width = 30
    
    writer.close()
    print(f"✅ RİSK RAPORU HAZIR: '{dosya_adi}'")

# --- 4. ANALİZ VE HASSAS FİLTRELEME ---
print("--- Yapay Zeka Hazırlanıyor... ---")
nlp_model = pipeline("sentiment-analysis", model="savasy/bert-base-turkish-sentiment-cased")

def analizi_calistir():
    haberler = haberleri_getir()
    if not haberler: return

    sonuclar = nlp_model(haberler)
    
    # GÜNCELLENMİŞ NEGATİF SÖZLÜK
    # Buraya 'endişe', 'belirsizlik' ve 'gerileme' gibi duygu yüklü kelimeleri ekledik.
    negatif_sozluk = ["savaş", "kriz", "alarm", "sıkıntı", "düşüş", "risk", "enflasyon", "endişe", "belirsizlik", "gerileme"]
    
    final_etiketler = []
    for i, res in enumerate(sonuclar):
        etiket = res['label']
        skor   = res['score']
        haber_metni = haberler[i].lower()
        
        # 1. Kural: Kritik kelime var mı? (Hassas Müdahale)
        if any(kelime in haber_metni for kelime in negatif_sozluk):
            final_etiketler.append("Negatif (Kritik Kelime Filtresi)")
            
        # 2. Kural: AI emin değilse (Güven Eşiği)
        elif skor < 0.75:
            final_etiketler.append(f"İnceleme Gerekiyor (%{int(skor*100)} Güven)")
            
        # 3. Kural: AI'nın Kararı
        else:
            yeni_etiket = etiket.replace('positive', 'Pozitif').replace('negative', 'Negatif').replace('neutral', 'Nötr')
            final_etiketler.append(yeni_etiket)

    tablo = pd.DataFrame({
        'Analiz Tarihi': datetime.now().strftime("%Y-%m-%d %H:%M"),
        'Haber Başlığı': haberler,
        'Duygu Durumu': final_etiketler,
        'Güven Skoru': [round(res['score'], 3) for res in sonuclar]
    })
    
    # RİSK ENDEKSİ HESABI
    riskli_sayisi = tablo['Duygu Durumu'].str.contains('Negatif|İnceleme').sum()
    risk_endeksi = (riskli_sayisi / len(haberler)) * 100
    
    print("\n" + "="*65)
    print("      TÜRKİYE EKONOMİSİ RİSK RAPORU")
    print("="*65)
    print(tablo[['Haber Başlığı', 'Duygu Durumu', 'Güven Skoru']])
    print("-" * 65)
    print(f"📊 TOPLAM RİSK ENDEKSİ: %{risk_endeksi}")
    print("="*65)

    excele_kaydet(tablo)

if __name__ == "__main__":
    analizi_calistir()