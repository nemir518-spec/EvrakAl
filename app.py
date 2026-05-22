import streamlit as st
import io
import re
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT

# ==========================================
# GÖRSEL VE GENEL AYARLAR
# ==========================================

st.set_page_config(page_title="EvrakAI | Öğretmen Asistanı", page_icon="📝", layout="wide")

st.markdown("""
    <style>
    .stButton>button {
        width: 100%;
        border-radius: 8px;
        background-color: #f0f2f6;
        border: 1px solid #dcdcdc;
        color: #31333F;
    }
    .stButton>button:hover {
        border-color: #ff4b4b;
        color: #ff4b4b;
    }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# AKILLI METİN VE TABLO İŞLEYİCİ (UZMAN SÜRÜM)
# ==========================================

def word_metnini_isle(doc, ai_metni):
    table = None
    
    for satir in ai_metni.split('\n'):
        satir = satir.strip()
        if not satir:
            continue
            
        if satir.startswith('|') and satir.endswith('|'):
            if re.match(r'^\|[\s\-\|]+\|$', satir):
                continue
                
            cells = [c.strip() for c in satir.strip('|').split('|')]
            
            if table is None:
                table = doc.add_table(rows=1, cols=len(cells))
                table.style = 'Table Grid'
                row_cells = table.rows[0].cells
                for i, cell_text in enumerate(cells):
                    if i < len(row_cells):
                        p = row_cells[i].paragraphs[0]
                        run = p.add_run(cell_text.replace('**', ''))
                        run.bold = True
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(10)
            else:
                row_cells = table.add_row().cells
                for i, cell_text in enumerate(cells):
                    if i < len(row_cells):
                        p = row_cells[i].paragraphs[0]
                        run = p.add_run(cell_text.replace('**', ''))
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(10)
        
        else:
            table = None 
            satir = re.sub(r'#+\s*', '', satir)
            satir = re.sub(r'-{3,}', '', satir)
            satir = satir.replace('<br>', '\n')
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.5
            
            parcalar = satir.split('**')
            for i, parca in enumerate(parcalar):
                run = p.add_run(parca)
                if i % 2 == 1:
                    run.bold = True
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

# ==========================================
# ZÜMRE MODÜLÜ
# ==========================================

def meb_formatinda_zumre_yaz(api_key, ders_adi, katilan_siniflar, toplanti_donemi, ekstra_gundem):
    client = genai.Client(api_key=api_key)
    siniflar_metni = ", ".join(katilan_siniflar)
    
    system_instruction = """Sen T.C. Milli Eğitim Bakanlığı mevzuatına tam hakim bir Uzman Öğretmen ve zümre başkanısın. 
    Yazacağın zümre tutanakları DERS BAZLIDIR. Üreteceğin metin KESİNLİKLE şu 3 ana başlıktan oluşmalıdır:
    1. GÜNDEM MADDELERİ
    2. GÜNDEM MADDELERİNİN GÖRÜŞÜLMESİ
    3. ALINAN KARARLAR
    
    ÇOK ÖNEMLİ KURAL: Metinde KESİNLİKLE ( \ ), ( <br> ), ( # ) veya ( --- ) gibi işaretler KULLANMA. Vurgulamak istediğin başlıklar için sadece **kalın** işaretini kullan."""
    
    prompt_metni = f"Ders: {ders_adi}\nSınıflar: {siniflar_metni}\nDönem: {toplanti_donemi}\nÖzel İstek: {ekstra_gundem}\n\nLütfen şablona uygun zümre tutanağını hazırla."
    
    response = client.models.generate_content(
        model='gemini-3.5-flash',
        contents=prompt_metni,
        config=types.GenerateContentConfig(system_instruction=system_instruction, temperature=0.7)
    )
    return response.text

def word_belgesi_olustur_zumre(ders_adi, donem, ai_metni):
    doc = Document()
    
    baslik = doc.add_paragraph()
    baslik.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = baslik.add_run(f"OĞUZELİ ATATÜRK ORTAOKULU\n{ders_adi.upper()} DERSİ\n{donem.upper()} ZÜMRE ÖĞRETMENLER KURULU TOPLANTI TUTANAĞI")
    run.bold = True
    run.font.name = 'Times New Roman'
    run.font.size = Pt(14)
    
    doc.add_paragraph("\n")
    word_metnini_isle(doc, ai_metni)
    
    doc.add_paragraph("\n\n")
    imza_tablosu = doc.add_table(rows=1, cols=3)
    imza_tablosu.autofit = True
    imza_tablosu.cell(0, 0).text = "Zümre Başkanı\n(İmza)"
    imza_tablosu.cell(0, 1).text = f"{ders_adi} Öğretmeni\n(İmza)"
    imza_tablosu.cell(0, 2).text = "Okul Müdürü\n(İmza)\nTasdik Olunur"
    
    for row in imza_tablosu.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Times New Roman'
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# SINAV MODÜLÜ (ÖDSGM ENTEGRASYONLU)
# ==========================================

def meb_formatinda_sinav_yaz(api_key, ders_adi, sinif_seviyesi, sinav_donemi, soru_sayisi, soru_tipi, senaryo_bilgisi, odsgm_referansi):
    client = genai.Client(api_key=api_key)
    
    system_instruction = """Sen MEB ÖDSGM (odsgm.meb.gov.tr) kriterlerine ve güncel (2025-2026) konu soru dağılım tablolarına tam hakim uzman bir ölçme değerlendirme öğretmenisin. 
    Senden istenen sınav sorularını, KESİNLİKLE öğretmenin seçtiği senaryoya ve verdiği ÖDSGM referansına/kazanımlara tam uyumlu olarak hazırlamalısın.
    
    - Soruların bilişsel düzeyleri (basit, karmaşık kenetlenme vb.) seçilen senaryonun ruhuna ve yeni MEB formatına (özellikle açık uçlu ise) uygun olmalıdır.
    - Soru sayılarını, belirtilen kazanım dağılımına tam olarak uydur.
    - Klasik isteniyorsa öğrencilerin yazabilmesi için aralarında dörder satırlık boşluklar (Enter ile) bırak. En sona kesinlikle detaylı bir 'Cevap Anahtarı ve Puanlama Rubriği' ekle.
    
    ÇOK ÖNEMLİ KURAL: KESİNLİKLE HTML etiketleri (<br>), ters bölü (\), diyez (#) veya tire (---) gibi işaretler KULLANMA. Başlıkları ve soru numaralarını vurgulamak için SADECE **kalın** işaretini kullan."""
    
    prompt_metni = f"""
    Ders: {ders_adi}
    Sınıf Seviyesi: {sinif_seviyesi}
    Sınav Dönemi: {sinav_donemi}
    Toplam Soru Sayısı Hedefi: {soru_sayisi}
    Soru Tipi: {soru_tipi}
    Seçilen MEB Senaryosu: {senaryo_bilgisi}
    ÖDSGM Referansı / Kazanım Detayları: {odsgm_referansi}
    
    Lütfen yukarıdaki ÖDSGM senaryo ve kazanım dengesini birebir gözeterek, kusursuz bir sınav kağıdı ve cevap anahtarı inşa et.
    """
    
    response = client.models.generate_content(
        model='gemini-3.5-flash',
        contents=prompt_metni,
        config=types.GenerateContentConfig(system_instruction=system_instruction, temperature=0.3) 
    )
    return response.text

def word_belgesi_olustur_sinav(ders_adi, sinif_seviyesi, sinav_donemi, ai_metni):
    doc = Document()
    
    baslik = doc.add_paragraph()
    baslik.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = baslik.add_run(f"OĞUZELİ ATATÜRK ORTAOKULU\n2025-2026 EĞİTİM ÖĞRETİM YILI\n{sinif_seviyesi} {ders_adi.upper()} DERSİ {sinav_donemi.upper()} SINAVI")
    run.bold = True
    run.font.name = 'Times New Roman'
    run.font.size = Pt(14)
    
    bilgi_alani = doc.add_paragraph()
    run_bilgi = bilgi_alani.add_run("\nAdı Soyadı: .......................................\nSınıfı / No: .......................................\nAldığı Not: .......................................\n\n")
    run_bilgi.font.name = 'Times New Roman'
    run_bilgi.font.size = Pt(12)
    
    word_metnini_isle(doc, ai_metni)
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# YILLIK PLAN MODÜLÜ (TYMM VE YATAY TABLO)
# ==========================================

def meb_formatinda_plan_yaz(api_key, ders_adi, sinif_seviyesi, egitim_yili, ekstra_istek):
    client = genai.Client(api_key=api_key)
    
    system_instruction = """Sen T.C. Milli Eğitim Bakanlığı'nın Türkiye Yüzyılı Maarif Modeli (TYMM) müfredatına tam hakim uzman bir öğretmensin.
    
    ÇOK ÖNEMLİ KURAL: Üreteceğin Yıllık Planı KESİNLİKLE VE SADECE bir Markdown TABLOSU olarak sunmalısın. Düz yazı yazma. Tablon şu 5 sütundan oluşmalıdır:
    | Ay / Hafta | Ders Saati | Tema / Öğrenme Alanı | Öğrenme Çıktıları (Kazanımlar) | Beceriler, Değerler ve Yöntemler |
    
    Tabloyu Eylül ayından başlayarak ay ay, hafta hafta mantıklı bir dağılımla doldur. İçeriğe 'Erdem-Değer-Eylem Modeli' ve 'Okuryazarlık' bileşenlerini yedir."""
    
    prompt_metni = f"""
    Ders: {ders_adi}
    Sınıf Seviyesi: {sinif_seviyesi}
    Eğitim-Öğretim Yılı: {egitim_yili}
    Öğretmenin İlave İstekleri: {ekstra_istek}
    
    Lütfen bu bilgiler ışığında, TYMM Çerçeve Plan formatına birebir uygun TABLO formatında bir yıllık plan hazırla.
    """
    
    response = client.models.generate_content(
        model='gemini-3.5-flash',
        contents=prompt_metni,
        config=types.GenerateContentConfig(system_instruction=system_instruction, temperature=0.5) 
    )
    return response.text

def word_belgesi_olustur_plan(ders_adi, sinif_seviyesi, egitim_yili, ai_metni):
    doc = Document()
    
    # SAYFAYI YATAY (LANDSCAPE) YAPMA İŞLEMİ
    section = doc.sections[-1]
    new_width, new_height = section.page_height, section.page_width
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = new_width
    section.page_height = new_height
    
    baslik = doc.add_paragraph()
    baslik.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = baslik.add_run(f"OĞUZELİ ATATÜRK ORTAOKULU\n{egitim_yili} EĞİTİM ÖĞRETİM YILI\n{sinif_seviyesi} {ders_adi.upper()} DERSİ ÜNİTELENDİRİLMİŞ YILLIK PLANI\n(TÜRKİYE YÜZYILI MAARİF MODELİ)")
    run.bold = True
    run.font.name = 'Times New Roman'
    run.font.size = Pt(14)
    
    doc.add_paragraph("\n")
    word_metnini_isle(doc, ai_metni)
    
    doc.add_paragraph("\n\n")
    imza_tablosu = doc.add_table(rows=1, cols=2)
    imza_tablosu.autofit = True
    imza_tablosu.cell(0, 0).text = f"{ders_adi} Öğretmeni\n(İmza)\n"
    imza_tablosu.cell(0, 1).text = "Okul Müdürü\n(İmza)\nTasdik Olunur"
    
    for row in imza_tablosu.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Times New Roman'
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# YAN MENÜ VE YÖNLENDİRME
# ==========================================

with st.sidebar:
    st.header("⚙️ Ayarlar")
    kullanici_api_key = st.text_input("Gemini API Anahtarı:", type="password", help="Google AI Studio'dan aldığınız API anahtarı.")
    if not kullanici_api_key:
        st.warning("Uygulamayı kullanmak için lütfen bir API anahtarı girin.")

if 'aktif_sayfa' not in st.session_state:
    st.session_state.aktif_sayfa = "ana_sayfa"

def sayfaya_git(sayfa_adi):
    st.session_state.aktif_sayfa = sayfa_adi

# ==========================================
# ANA SAYFA
# ==========================================

if st.session_state.aktif_sayfa == "ana_sayfa":
    st.title("📝 EvrakAI")
    st.markdown("### Uzman Öğretmen Asistanı")
    st.info("İşlem yapmak istediğiniz evrak türünü seçin.")
    st.write("---")
    
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        with st.container(border=True):
            st.subheader("📋 Tutanak")
            st.caption("Olay ve disiplin tutanakları.")
            st.button("Seç", key="btn_tutanak", on_click=sayfaya_git, args=("tutanak",))
    with col2:
        with st.container(border=True):
            st.subheader("📝 Sınav")
            st.caption("ÖDSGM konu dağılım senaryolarına uygun sınavlar.")
            st.button("Seç", key="btn_sinav", on_click=sayfaya_git, args=("sinav",))
    with col3:
        with st.container(border=True):
            st.subheader("👥 Zümre")
            st.caption("MEB mevzuatına ve resmi şablonlara uygun zümreler.")
            st.button("Seç", key="btn_zumre", on_click=sayfaya_git, args=("zumre",))
    with col4:
        with st.container(border=True):
            st.subheader("📅 Yıllık Plan")
            st.caption("TYMM müfredatına uygun ders planları oluşturun.")
            st.button("Seç", key="btn_plan", on_click=sayfaya_git, args=("plan",))

# ==========================================
# ZÜMRE ARAYÜZÜ
# ==========================================

elif st.session_state.aktif_sayfa == "zumre":
    st.button("← Ana Sayfaya Dön", on_click=sayfaya_git, args=("ana_sayfa",))
    st.title("👥 Zümre Öğretmenler Kurulu Toplantı Tutanağı")
    
    with st.form("zumre_form"):
        ders_adi = st.text_input("Ders Adı", value="Bilişim Teknolojileri ve Yazılım")
        katilan_siniflar = st.multiselect("Sınıf Seviyeleri", ["5. Sınıf", "6. Sınıf", "7. Sınıf", "8. Sınıf"], default=["5. Sınıf", "6. Sınıf"])
        toplanti_donemi = st.selectbox("Toplantı Dönemi", ["1. Dönem Başı", "1. Dönem Sonu", "2. Dönem Başı", "Sene Sonu"])
        ekstra_gundem = st.text_area("Özel Gündem Maddeleri:", placeholder="Örn: Ortak sınav sonuçlarının analizi...")
        olustur_btn = st.form_submit_button("Tutanağı Hazırla", type="primary")
        
    if olustur_btn and kullanici_api_key:
        with st.spinner("Zümre tutanağı hazırlanıyor..."):
            uretilen_metin = meb_formatinda_zumre_yaz(kullanici_api_key, ders_adi, katilan_siniflar, toplanti_donemi, ekstra_gundem)
            docx_dosyasi = word_belgesi_olustur_zumre(ders_adi, toplanti_donemi, uretilen_metin)
            st.download_button("📥 Word Dosyasını İndir", data=docx_dosyasi, file_name=f"{ders_adi}_Zumre.docx")

# ==========================================
# SINAV ARAYÜZÜ (ÖDSGM GÜNCELLEMESİ)
# ==========================================

elif st.session_state.aktif_sayfa == "sinav":
    st.button("← Ana Sayfaya Dön", on_click=sayfaya_git, args=("ana_sayfa",))
    st.title("📝 Sınav Kağıdı Hazırlama (ÖDSGM Entegrasyonlu)")
    st.write("MEB ÖDSGM tarafından yayımlanan güncel konu soru dağılım tablolarına göre ölçme araçları oluşturun.")
    
    with st.form("sinav_form"):
        ders_adi = st.text_input("Ders Adı", value="Bilişim Teknolojileri ve Yazılım")
        sinif_seviyesi = st.selectbox("Sınıf Seviyesi", ["5. Sınıf", "6. Sınıf", "7. Sınıf", "8. Sınıf"])
        sinav_donemi = st.selectbox("Sınav Dönemi", ["1. Dönem 1. Yazılı", "1. Dönem 2. Yazılı", "2. Dönem 1. Yazılı", "2. Dönem 2. Yazılı"])
        senaryo_bilgisi = st.selectbox("ÖDSGM Sınav Senaryosu", ["Senaryo 1", "Senaryo 2", "Senaryo 3", "Senaryo 4", "İl/İlçe Ortak Sınav Senaryosu"])
        
        col1, col2 = st.columns(2)
        with col1:
            soru_sayisi = st.number_input("Soru Sayısı", min_value=1, max_value=50, value=6)
        with col2:
            soru_tipi = st.selectbox("Soru Tipi", ["Açık Uçlu (Yeni MEB Formatı)", "Çoktan Seçmeli (Test)", "Karma"])
            
        odsgm_referansi = st.text_area("ÖDSGM Kazanımları (Link veya Tablo Kopyası):", 
                                     placeholder="Örn: https://odsgm.meb.gov.tr/... adresindeki 6. Sınıf Senaryo 1'e göre hazırla. VEYA ilgili PDF tablosundaki metni doğrudan buraya yapıştırın.")
        
        sinav_olustur_btn = st.form_submit_button("ÖDSGM'ye Uygun Sınav Hazırla", type="primary")
        
    if sinav_olustur_btn and kullanici_api_key:
        with st.spinner(f"ÖDSGM {senaryo_bilgisi} verileri analiz ediliyor, sınav aracı hazırlanıyor..."):
            uretilen_metin = meb_formatinda_sinav_yaz(kullanici_api_key, ders_adi, sinif_seviyesi, sinav_donemi, soru_sayisi, soru_tipi, senaryo_bilgisi, odsgm_referansi)
            docx_dosyasi = word_belgesi_olustur_sinav(ders_adi, sinif_seviyesi, sinav_donemi, uretilen_metin)
            st.download_button(f"📥 {senaryo_bilgisi} Sınavını İndir (.docx)", data=docx_dosyasi, file_name=f"{sinif_seviyesi}_{ders_adi}_ODSGM_{senaryo_bilgisi.replace(' ', '_')}_Sinav.docx")

# ==========================================
# YILLIK PLAN ARAYÜZÜ
# ==========================================

elif st.session_state.aktif_sayfa == "plan":
    st.button("← Ana Sayfaya Dön", on_click=sayfaya_git, args=("ana_sayfa",))
    st.title("📅 Yıllık Plan Hazırlama (Türkiye Yüzyılı Maarif Modeli)")
    
    with st.form("plan_form"):
        ders_adi = st.text_input("Ders Adı", value="Bilişim Teknolojileri ve Yazılım")
        sinif_seviyesi = st.selectbox("Sınıf Seviyesi", ["5. Sınıf", "6. Sınıf", "7. Sınıf", "8. Sınıf", "9. Sınıf", "10. Sınıf", "Hazırlık"])
        egitim_yili = st.selectbox("Eğitim Öğretim Yılı", ["2025-2026", "2026-2027"])
        
        ekstra_istek = st.text_area("İlave Edilmesini İstediğiniz Modüller (İsteğe Bağlı):", 
                                     placeholder="Örn: Siber güvenlik okuryazarlığına ağırlık verilsin...")
        
        plan_olustur_btn = st.form_submit_button("Yıllık Plan Tablosunu Oluştur", type="primary")
        
    if plan_olustur_btn and kullanici_api_key:
        with st.spinner("TYMM verileri yatay tablo formatında örülüyor..."):
            uretilen_metin = meb_formatinda_plan_yaz(kullanici_api_key, ders_adi, sinif_seviyesi, egitim_yili, ekstra_istek)
            docx_dosyasi = word_belgesi_olustur_plan(ders_adi, sinif_seviyesi, egitim_yili, uretilen_metin)
            st.download_button("📥 Tablolu Yıllık Planı İndir (.docx)", data=docx_dosyasi, file_name=f"{sinif_seviyesi}_{ders_adi}_Yillik_Plan.docx")