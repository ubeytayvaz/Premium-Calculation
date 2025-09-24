# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import requests
import xml.etree.ElementTree as ET
import math

# -----------------------------------------------------------------------------
# DAHİLİ VERİLER VE FONKSİYONLAR
# -----------------------------------------------------------------------------
def calculate_bedel_primi_permille_rate(toplam_bedel_try):
    """Verilen Excel formülüne göre Bedel Primi ORANINI (BİNDE FİYATINI) hesaplar."""
    if toplam_bedel_try <= 0:
        return 0
    try:
        if toplam_bedel_try <= 1_000_000_000:
            rate = 0.0005 * math.log(1 + toplam_bedel_try) / math.log(1 + 1_000_000_000)
        elif toplam_bedel_try <= 3_000_000_000:
            rate = 0.005 * math.log(1 + (toplam_bedel_try - 1_000_000_000)) / math.log(1 + 2_000_000_000)
        elif toplam_bedel_try <= 5_000_000_000:
            rate = 0.05 * math.log(1 + (toplam_bedel_try - 3_000_000_000)) / math.log(1 + 2_000_000_000)
        elif toplam_bedel_try <= 10_000_000_000:
            rate = 0.1 * math.log(1 + (toplam_bedel_try - 5_000_000_000)) / math.log(1 + 5_000_000_000)
        else:
            rate = 0.5 * math.log(1 + (toplam_bedel_try - 10_000_000_000)) / math.log(1 + 10_000_000_000)
        return rate # Bu değer binde cinsinden orandır (permille)
    except ValueError:
        return 0

RISK_CLASSIFICATION = {
    "Ticari Faaliyetler (Alım-Satım)": {"Düşük Riskli Ticari": ["Ofis ve bürolar", "Giyim mağazası", "Kitapçı", "Emlakçı"],"Orta Riskli Ticari": ["Süpermarket / Market", "Elektronik eşya mağazası", "Yedek parçacı"],"Yüksek Riskli Ticari": ["Mobilya mağazası (Showroom)", "Yapı market", "AVM (Alışveriş Merkezi)", "Boya satıcısı"]},
    "Sınai Faaliyetler (Üretim/İmalat)": {"Düşük Riskli Sınai (Hafif Sanayi)": ["Tehlikesiz parça montajı", "Gıda paketleme (pişirmesiz)", "Dikiş atölyesi"],"Orta Riskli Sınai": ["Metal işleme atölyesi", "Matbaacılık", "Gıda üretimi (pişirmeli)"],"Yüksek Riskli Sınai (Ağır/Tehlikeli)": ["Ahşap ve mobilya imalatı", "Kimya sanayi (Boya, plastik, kauçuk vb.)", "Tekstil imalatı (Dokuma, iplik)"]},
    "Hizmet ve Diğer Faaliyetler": {"Düşük Riskli Hizmet": ["Okul / Eğitim Kurumu", "İbadethane", "Dernek / STK"],"Orta / Yüksek Riskli Hizmet": ["Otel / Konaklama Tesisi", "Restoran / Lokanta", "Hastane / Sağlık Kuruluşu", "Tamirhane"]},
    "Depolama Faaliyetleri (Lojistik)": {"Düşük Riskli Depolama": ["Yanıcı olmayan ürün depolama (Metal, cam, taş vb.)"],"Yüksek Riskli Depolama": ["Yanıcı/Parlayıcı madde depolama (Kimyasal, pamuk, kağıt vb.)"]},
    "Enerji Santralleri": {"Düşük Riskli Enerji": ["Güneş Enerji Santrali (GES)", "Hidroelektrik Santrali (HES - Nehir Tipi)"],"Orta Riskli Enerji": ["Rüzgar Enerji Santrali (RES)", "Jeotermal Enerji Santrali (JES)", "Hidroelektrik Santrali (HES - Barajlı)"],"Yüksek Riskli Enerji": ["Doğalgaz Çevrim Santrali", "Kömürlü Termik Santral", "Biyokütle Enerji Santrali"]}
}

@st.cache_data(ttl=3600)
def get_tcmb_rates():
    """TCMB'den güncel USD ve EUR kurlarını çeker."""
    try:
        url = "https://www.tcmb.gov.tr/kurlar/today.xml"; response = requests.get(url, timeout=10); response.raise_for_status()
        root = ET.fromstring(response.content)
        rates = {'TRY': 1.0, 'USD': float(root.find("./Currency[@CurrencyCode='USD']/ForexBuying").text), 'EUR': float(root.find("./Currency[@CurrencyCode='EUR']/ForexBuying").text)}
        return rates
    except Exception as e:
        return None

# -----------------------------------------------------------------------------
# VERİ TABLOLARI
# -----------------------------------------------------------------------------
TARIFE_TABLOSU_2_TICARI = {"Betonarme": {"I": 3.13, "II": 2.63, "III": 2.38, "IV": 1.94, "V": 1.38, "VI": 1.06, "VII": 0.75}, "Diğer": {"I": 6.13, "II": 5.56, "III": 3.75, "IV": 2.00, "V": 1.56, "VI": 1.24, "VII": 1.06}}
TARIFE_TABLOSU_3_MUHENDISLIK = {"A": {"I": 1.56, "II": 1.31, "III": 1.19, "IV": 0.98, "V": 0.69, "VI": 0.54, "VII": 0.38}, "B": {"I": 3.06, "II": 2.79, "III": 1.88, "IV": 1.00, "V": 0.79, "VI": 0.63, "VII": 0.54}}
MUSTERAK_SIGORTA_TABLOSU_1 = {20: 0, 25: 6.25, 30: 12.50, 35: 18.75, 40: 25.00, 45: 31.25, 50: 37.50, 55: 43.75, 60: 50.00}
MUSTERAK_SIGORTA_TABLOSU_2 = {10: 12.50, 0: 25.00}
MUAFIYET_TABLOSU_2 = {2: 0, 3: 6, 4: 13, 5: 19, 10: 35}
MUAFIYET_TABLOSU_3 = {1.5: 3, 1: 6, 0.5: 9, 0.1: 12}
TAZMINAT_LIMITI_INDIRIMLERI = {2: 70, 3: 65, 4: 60, 5: 55, 6: 50, 7: 45, 8: 40, 9: 35, 10: 30, 11: 27.5, 12: 25, 13: 22.5, 14: 20, 15: 17.5, 16: 15, 17: 12.5, 18: 10, 19: 7.5, 20: 5}
INSAAT_RISK_SINIFLARI = {"A": "Her türlü bina inşaatı...", "B": "Kara/demiryolları, tünel, köprü..."}

# -----------------------------------------------------------------------------
# HESAPLAMA SINIFI
# -----------------------------------------------------------------------------
class DepremPrimiHesaplayici:
    def __init__(self):
        self.TICARI_ESIK, self.TICARI_TAZMINAT_ESIGI = 3_500_000_000, 420_000_000
        self.ELEKTRONIK_ESIK, self.ELEKTRONIK_TAZMINAT_ESIGI = 840_000_000, 280_000_000
        self.INSAAT_MONTAJ_ESIK, self.INSAAT_TAZMINAT_ESIGI = 840_000_000, 420_000_000
    def _get_base_rate(self, table, key, deprem_grubu):
        try: return table[key][deprem_grubu] / 1000
        except KeyError: raise ValueError("Geçersiz yapı tarzı/risk sınıfı veya deprem risk grubu.")
    def _hesapla_motoru(self, taban_oran, sigorta_bedeli, musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, esik1, tazminat_esigi):
        net_oran, esik2 = taban_oran, esik1 * 2
        if tazminat_limiti_orani:
            if sigorta_bedeli < tazminat_esigi: return {"hata": f"Tazminat limiti için bedel {tazminat_esigi:,.0f} TL'yi aşmalıdır."}
            net_oran = taban_oran * 1.30 * (1 - (TAZMINAT_LIMITI_INDIRIMLERI.get(tazminat_limiti_orani, 0) / 100 if tazminat_limiti_orani <= 20 else 0))
        else:
            net_oran *= (1 + MUSTERAK_SIGORTA_TABLOSU_2.get(musterek_sigorta_orani, 0) / 100) if esik1 < sigorta_bedeli <= esik2 and musterek_sigorta_orani < 20 else (1 - MUSTERAK_SIGORTA_TABLOSU_1.get(musterek_sigorta_orani, 0) / 100)
            net_oran *= (1 + MUAFIYET_TABLOSU_3.get(muafiyet_orani, 0) / 100) if esik1 < sigorta_bedeli <= esik2 and muafiyet_orani < 2 else (1 - MUAFIYET_TABLOSU_2.get(muafiyet_orani, 0) / 100)
        prim = sigorta_bedeli * net_oran
        yontem = "Tazminat Limitli" if tazminat_limiti_orani else "Müşterek Sigorta ve Muafiyetli"
        return {"hesaplama_yontemi": yontem, "hesaplanan_prim": round(prim, 2), "net_oran": net_oran}
    def _apply_threshold_logic(self, func, *args):
        taban_oran, sigorta_bedeli, _, _, _, esik1, _ = args
        tavan_prim_hesabi = func(taban_oran, esik1, *args[2:])
        if "hata" in tavan_prim_hesabi: return tavan_prim_hesabi
        tavan_prim = tavan_prim_hesabi["hesaplanan_prim"]
        if sigorta_bedeli > esik1:
            son_prim, net_oran_yeni = tavan_prim, (tavan_prim / sigorta_bedeli if sigorta_bedeli > 0 else 0)
            sonuc = func(*args); sonuc["son_prim_try"], sonuc["net_oran"] = son_prim, net_oran_yeni
            sonuc["not"] = f"Bedel, {esik1:,.0f} TL eşiğini aştığı için prim {son_prim:,.2f} TL'ye sabitlendi."
            return sonuc
        else:
            sonuc = func(*args)
            if "hata" in sonuc: return sonuc
            sonuc["son_prim_try"] = sonuc["hesaplanan_prim"]
            return sonuc
    def ticari_prim_hesapla(self, yapi_tarzi, deprem_grubu, bedeller_try, musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, enflasyon_orani=0):
        gruplar = {'pd': {'isim': 'PD', 'anahtarlar': ['bina', 'dekorasyon', 'emtea', 'demirbas', 'makine', 'kasa'], 'bedel': 0, 'sonuc': {}}, 'sabit_ec': {'isim': 'Sabit Elektronik Cihaz', 'anahtarlar': ['sabit_ec'], 'bedel': 0, 'sonuc': {}}, 'hareketli_ec': {'isim': 'Hareketli Elektronik Cihaz', 'anahtarlar': ['hareketli_ec'], 'bedel': 0, 'sonuc': {}}, 'hareketli_makine': {'isim': 'Hareketli Makine', 'anahtarlar': ['hareketli_makine'], 'bedel': 0, 'sonuc': {}}, 'kar_kaybi': {'isim': 'Kar Kaybı', 'anahtarlar': ['kar_kaybi'], 'bedel': 0, 'sonuc': {}}}
        for grup_key, grup_data in gruplar.items(): grup_data['bedel'] = sum(bedeller_try.get(k, 0) for k in grup_data['anahtarlar'])
        if gruplar['pd']['bedel'] > 0:
            taban_oran = self._get_base_rate(TARIFE_TABLOSU_2_TICARI, yapi_tarzi, deprem_grubu)
            ayarlanmis_oran = taban_oran * (1 + (enflasyon_orani / 100 / 2)) if enflasyon_orani > 0 else taban_oran
            gruplar['pd']['sonuc'] = self._apply_threshold_logic(self._hesapla_motoru, ayarlanmis_oran, gruplar['pd']['bedel'], musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, self.TICARI_ESIK, self.TICARI_TAZMINAT_ESIGI)
        if gruplar['sabit_ec']['bedel'] > 0:
            taban_oran = self._get_base_rate(TARIFE_TABLOSU_2_TICARI, yapi_tarzi, deprem_grubu)
            gruplar['sabit_ec']['sonuc'] = self._apply_threshold_logic(self._hesapla_motoru, taban_oran, gruplar['sabit_ec']['bedel'], musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, self.ELEKTRONIK_ESIK, self.ELEKTRONIK_TAZMINAT_ESIGI)
        if gruplar['hareketli_ec']['bedel'] > 0: gruplar['hareketli_ec']['sonuc'] = self._apply_threshold_logic(self._hesapla_motoru, 0.002, gruplar['hareketli_ec']['bedel'], musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, self.ELEKTRONIK_ESIK, self.ELEKTRONIK_TAZMINAT_ESIGI)
        if gruplar['hareketli_makine']['bedel'] > 0: gruplar['hareketli_makine']['sonuc'] = self._apply_threshold_logic(self._hesapla_motoru, 0.002, gruplar['hareketli_makine']['bedel'], musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, self.ELEKTRONIK_ESIK, self.ELEKTRONIK_TAZMINAT_ESIGI)
        if gruplar['kar_kaybi']['bedel'] > 0:
            taban_oran = self._get_base_rate(TARIFE_TABLOSU_2_TICARI, yapi_tarzi, deprem_grubu)
            gruplar['kar_kaybi']['sonuc'] = self._apply_threshold_logic(self._hesapla_motoru, taban_oran, gruplar['kar_kaybi']['bedel'], 20, 2, None, self.TICARI_ESIK, self.TICARI_TAZMINAT_ESIGI)
        toplam_prim = sum(g['sonuc'].get('son_prim_try', 0) for g in gruplar.values() if 'sonuc' in g)
        return {"toplam_prim_try": toplam_prim, "detaylar": gruplar}
    def muhendislik_prim_hesapla(self, sigorta_tipi, anahtar, deprem_grubu, toplam_bedel_try, musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani):
        esik, tazminat_esigi, tablo = (self.INSAAT_MONTAJ_ESIK, self.INSAAT_TAZMINAT_ESIGI, TARIFE_TABLOSU_3_MUHENDISLIK) if sigorta_tipi == "İnşaat/Montaj" else (self.ELEKTRONIK_ESIK, self.ELEKTRONIK_TAZMINAT_ESIGI, TARIFE_TABLOSU_2_TICARI)
        taban_oran = self._get_base_rate(tablo, anahtar, deprem_grubu)
        sonuc = self._apply_threshold_logic(self._hesapla_motoru, taban_oran, toplam_bedel_try, musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, esik, tazminat_esigi)
        sonuc["bedel_try"] = toplam_bedel_try
        return sonuc

# -----------------------------------------------------------------------------
# SAYFA 1: DEPREM PRİMİ HESAPLAMA
# -----------------------------------------------------------------------------
def render_deprem_hesaplama_page():
    st.header("Aşama 1: Deprem Primi Hesaplama")
    hesaplayici = DepremPrimiHesaplayici()
    
    st.sidebar.title("Genel Ayarlar")
    otomatik_kur = st.sidebar.toggle("Kurları TCMB'den Otomatik Al", value=True)
    rates = None
    if otomatik_kur:
        rates = get_tcmb_rates()
    
    if rates and otomatik_kur:
        currency_options = list(rates.keys())
        default_index = currency_options.index(st.session_state.get('para_birimi', 'TRY'))
        selected_currency = st.sidebar.selectbox("Para Birimi Seçin", options=currency_options, index=default_index)
        exchange_rate = rates[selected_currency]
        if selected_currency != 'TRY': st.sidebar.info(f"1 {selected_currency} = {exchange_rate:.4f} TRY (TCMB Efektif Alış)")
    else:
        if otomatik_kur and not rates:
            st.sidebar.warning("Otomatik kur alınamadı. Manuel giriş yapılıyor.")
        selected_currency = st.sidebar.text_input("Para Birimi Kodu (örn: USD)", value=st.session_state.get('para_birimi', 'USD'), max_chars=3)
        exchange_rate = st.sidebar.number_input(f"1 {selected_currency} = ? TRY", min_value=0.0001, value=st.session_state.get('kur', 33.0), step=0.01, format="%.4f")
    
    tab1, tab2 = st.tabs(["Ticari ve Sınai Rizikolar", "Mühendislik Sigortaları"])
    with tab1:
        col1, col2, col3 = st.columns([2, 2, 3])
        with col1:
            st.subheader("Riziko Bilgileri")
            yapi_tarzi = st.selectbox("Yapı Tarzı", ["Betonarme", "Diğer"], key="ticari_yt")
            deprem_grubu = st.selectbox("Deprem Risk Grubu", ["I", "II", "III", "IV", "V", "VI", "VII"], key="ticari_dg")
            st.subheader(f"Teminat Bedelleri ({selected_currency})")
            bedeller = {"bina": st.number_input("Bina", min_value=0, value=0), "dekorasyon": st.number_input("Dekorasyon", min_value=0, value=0), "emtea": st.number_input("Emtea", min_value=0, value=0), "demirbas": st.number_input("Demirbaş", min_value=0, value=0), "makine": st.number_input("Sabit Makine ve Tesisat", min_value=0, value=0), "kasa": st.number_input("Kasa", min_value=0, value=0), "sabit_ec": st.number_input("Sabit Elektronik Cihaz", min_value=0, value=0), "hareketli_makine": st.number_input("Hareketli Makine", min_value=0, value=0), "hareketli_ec": st.number_input("Hareketli Elektronik Cihaz", min_value=0, value=0), "kar_kaybi": st.number_input("Kar Kaybı", min_value=0, value=0)}
        with col2:
            st.subheader("Hesaplama Seçenekleri")
            hesaplama_yontemi = st.radio("Hesaplama Yöntemi", ("Müşterek Sigorta ve Muafiyet", "Tazminat Limiti"), key="ticari_hy")
            tazminat_limiti_orani, musterek_sigorta_orani, muafiyet_orani, enflasyon_orani = None, 20, 2, 0
            if hesaplama_yontemi == "Müşterek Sigorta ve Muafiyet":
                musterek_sigorta_orani = st.selectbox("Müşterek Sigorta Oranı (%)", options=list(MUSTERAK_SIGORTA_TABLOSU_1.keys()) + list(MUSTERAK_SIGORTA_TABLOSU_2.keys()), index=0, key="ticari_ms")
                muafiyet_orani = st.selectbox("Muafiyet Oranı (%)", options=list(MUAFIYET_TABLOSU_2.keys()) + list(MUAFIYET_TABLOSU_3.keys()), index=0, key="ticari_m")
            else:
                st.info(f"Limit, grubun bedelinin kendi tazminat eşiğini aşması durumunda uygulanır.")
                tazminat_limiti_orani = st.selectbox("Tazminat Limiti (%)", options=list(TAZMINAT_LIMITI_INDIRIMLERI.keys()), key="ticari_tl")
            st.markdown("---")
            enflasyon_korumasi = st.checkbox("Enflasyon Koruması Ekle", key="tic_enflasyon_cb")
            if enflasyon_korumasi:
                enflasyon_orani = st.number_input("Enflasyon Artış Oranı (%)", min_value=0.0, value=60.0, step=1.0, key="tic_enflasyon_rate")
                st.caption("Not: Enflasyon koruması sadece PD kalemlerine uygulanır.")
        with col3:
            st.subheader("Prim Sonuçları")
            if st.button("Deprem Primini Hesapla", use_container_width=True, key="ticari_hesapla"):
                bedeller_try = {k: v * exchange_rate for k, v in bedeller.items()}
                sonuc = hesaplayici.ticari_prim_hesapla(yapi_tarzi, deprem_grubu, bedeller_try, musterek_sigorta_orani, muafiyet_orani, tazminat_limiti_orani, enflasyon_orani)
                if "hata" in sonuc: st.error(sonuc["hata"])
                else:
                    st.session_state.sonuc_verileri = sonuc; st.session_state.para_birimi = selected_currency; st.session_state.kur = exchange_rate; st.session_state.enflasyon_orani = enflasyon_orani if enflasyon_korumasi else 0; st.session_state.limit_orani = tazminat_limiti_orani
                    st.session_state.sabit_makine_bedeli_try = bedeller_try.get('makine', 0)
    if 'sonuc_verileri' in st.session_state and st.session_state.sonuc_verileri:
        sonuc = st.session_state.sonuc_verileri
        total_prim_try, total_prim_foreign = sonuc['toplam_prim_try'], (sonuc['toplam_prim_try'] / exchange_rate if exchange_rate > 0 else 0)
        st.metric(f"TOPLAM NET PRİM ({selected_currency})", f"{total_prim_foreign:,.2f}", f"{total_prim_try:,.2f} TRY")
        st.markdown("---")
        table_data = []
        for grup_key, grup_data in sonuc['detaylar'].items():
            if grup_data['bedel'] > 0 and 'sonuc' in grup_data and grup_data['sonuc']:
                table_data.append({"Kalem": grup_data['isim'], "Bedel (TRY)": grup_data['bedel'], "Nihai Fiyat (‰)": grup_data['sonuc'].get('net_oran', 0) * 1000, "Prim (TRY)": grup_data['sonuc'].get('son_prim_try', 0)})
        if table_data:
            df = pd.DataFrame(table_data)
            st.session_state.sonuc_tablosu_df = df
            column_order = ["Kalem", "Bedel (TRY)", "Nihai Fiyat (‰)", "Prim (TRY)"]
            if selected_currency != 'TRY':
                df[f'Bedel ({selected_currency})'], df[f'Prim ({selected_currency})'] = df['Bedel (TRY)'] / exchange_rate, df['Prim (TRY)'] / exchange_rate
                column_order = ["Kalem", f"Bedel ({selected_currency})", "Bedel (TRY)", "Nihai Fiyat (‰)", f"Prim ({selected_currency})", "Prim (TRY)"]
            st.dataframe(df, use_container_width=True, hide_index=True, column_order=column_order,
                         column_config={f"Bedel ({selected_currency})": st.column_config.NumberColumn(format="%,.2f"), "Bedel (TRY)": st.column_config.NumberColumn(format="%,.2f"),"Nihai Fiyat (‰)": st.column_config.NumberColumn(format="%.4f"), f"Prim ({selected_currency})": st.column_config.NumberColumn(format="%,.2f"), "Prim (TRY)": st.column_config.NumberColumn(format="%,.2f")})
            for grup_key, grup_data in sonuc['detaylar'].items():
                if grup_data.get('sonuc', {}).get('not'): st.warning(f"**{grup_data['isim']} Notu:** {grup_data['sonuc']['not']}")
            st.markdown("---")
            if st.button("Poliçe Primi Hesapla", use_container_width=True):
                st.session_state.page = 'police_hesaplama'
                st.rerun()
    with tab2:
        st.warning("Mühendislik Sigortaları için poliçe detayı hesaplama özelliği henüz eklenmemiştir.")

# -----------------------------------------------------------------------------
# SAYFA 2: POLİÇE DETAYLARI HESAPLAMA
# -----------------------------------------------------------------------------
def render_police_hesaplama_page():
    st.header("Aşama 2: Poliçe Detayları ve Brüt Prim")
    if st.button("⬅️ Geri Dön ve Değiştir", key="back_button_top"): st.session_state.page = 'deprem_hesaplama'; st.rerun()
    
    sonuc_tablosu = st.session_state.get('sonuc_tablosu_df', pd.DataFrame())
    para_birimi, kur = st.session_state.get('para_birimi', 'TRY'), st.session_state.get('kur', 1.0)
    enflasyon, limit = st.session_state.get('enflasyon_orani', 0), st.session_state.get('limit_orani', None)
    deprem_net_prim_try = sonuc_tablosu['Prim (TRY)'].sum()
    toplam_sigorta_bedeli_try = sonuc_tablosu['Bedel (TRY)'].sum()
    sabit_makine_bedeli_try = st.session_state.get('sabit_makine_bedeli_try', 0)
    sabit_makine_bedeli_doviz = sabit_makine_bedeli_try / kur if kur > 0 else 0

    st.markdown("---");
    with st.container(border=True):
        st.subheader("Deprem Primi Hesaplama Özeti")
        col1, col2 = st.columns(2)
        with col1:
            st.markdown(f"**Para Birimi:** `{para_birimi}` | **Güncel Kur:** `{kur:.4f}`")
            st.markdown(f"**Enflasyon Oranı (PD):** `%{enflasyon}`" if enflasyon > 0 else "**Enflasyon Oranı:** `Yok`")
            if limit: st.markdown(f"**Tazminat Limiti:** `%{limit}`")
        with col2:
            deprem_net_prim_doviz = deprem_net_prim_try / kur if kur > 0 else 0
            st.metric(label=f"Hesaplanan Deprem Net Primi ({para_birimi})", value=f"{deprem_net_prim_doviz:,.2f}")
        df_display = pd.DataFrame()
        df_display['Kalem'] = sonuc_tablosu['Kalem']
        df_display[f'Bedel ({para_birimi})'] = sonuc_tablosu['Bedel (TRY)'] / kur if kur > 0 else 0
        df_display['Nihai Fiyat (‰)'] = sonuc_tablosu['Nihai Fiyat (‰)']
        df_display[f'Prim ({para_birimi})'] = sonuc_tablosu['Prim (TRY)'] / kur if kur > 0 else 0
        st.dataframe(df_display, use_container_width=True, hide_index=True,
                         column_config={
                              f"Bedel ({para_birimi})": st.column_config.NumberColumn(format="%,.2f"),
                              "Nihai Fiyat (‰)": st.column_config.NumberColumn(format="%.4f"),
                              f"Prim ({para_birimi})": st.column_config.NumberColumn(format="%,.2f"),
                         })

    st.markdown("---"); st.subheader("Firma Risk Sınıflandırması")
    risk_primi_rate = 0.0
    with st.container(border=True):
        main_activity = st.selectbox("1. Ana Faaliyet Grubunu Seçin:", options=list(RISK_CLASSIFICATION.keys()), index=None, placeholder="Seçim yapınız...")
        if main_activity:
            faaliyet_df = pd.DataFrame([(ex, sg) for sg, ex_list in RISK_CLASSIFICATION[main_activity].items() for ex in ex_list], columns=['Faaliyet', 'AltGrup'])
            final_activity = st.selectbox("2. Faaliyet Alanını Seçin:", options=faaliyet_df['Faaliyet'].tolist(), index=None, placeholder="Faaliyet alanını seçiniz...")
            if final_activity:
                selected_subgroup = faaliyet_df[faaliyet_df['Faaliyet'] == final_activity]['AltGrup'].iloc[0]
                st.success(f"**Seçilen Risk Sınıfı:** {selected_subgroup} -> {final_activity}")
                
                if selected_subgroup.startswith("Düşük Riskli"):
                    st.session_state.makine_kirilmasi_orani = 0.5
                elif selected_subgroup.startswith("Orta Riskli"):
                    st.session_state.makine_kirilmasi_orani = 0.9
                elif selected_subgroup.startswith("Yüksek Riskli"):
                    st.session_state.makine_kirilmasi_orani = 1.5
                else: 
                    st.session_state.makine_kirilmasi_orani = 0.5

                RISK_PREMIUM_RATES = {
                    "Düşük Riskli Sınai (Hafif Sanayi)": 0.02, "Orta Riskli Sınai": 0.05, "Yüksek Riskli Sınai (Ağır/Tehlikeli)": 0.5,
                    "Düşük Riskli Depolama": 0.02, "Yüksek Riskli Depolama": 0.5,
                    "Düşük Riskli Enerji": 0.02, "Orta Riskli Enerji": 0.05, "Yüksek Riskli Enerji": 0.5
                }
                if main_activity in ["Sınai Faaliyetler (Üretim/İmalat)", "Depolama Faaliyetleri (Lojistik)", "Enerji Santralleri"]:
                    risk_primi_rate = RISK_PREMIUM_RATES.get(selected_subgroup, 0)

    st.markdown("---"); st.subheader("Hasar Geçmişi")
    hasar_primi_rate = 0.0
    bedel_primi_permille_rate = calculate_bedel_primi_permille_rate(toplam_sigorta_bedeli_try)
    with st.container(border=True):
        hp_option = st.selectbox("Son 5 Yıllık Hasar/Net Poliçe Primi Oranı", options=["Bilinmiyor", "< 50%", "50% - 100%", "> 100%"])
        if hp_option == "50% - 100%":
            hasar_primi_rate = bedel_primi_permille_rate / 2
        elif hp_option == "> 100%":
            hasar_primi_rate = bedel_primi_permille_rate

    st.markdown("---"); st.subheader("Otomatik Hesaplanan Fiyatlar")
    with st.container(border=True):
        rate_col1, rate_col2, rate_col3 = st.columns(3)
        rate_col1.metric("Faaliyet Kolu Risk Fiyatı (‰)", f"{risk_primi_rate:.4f}")
        rate_col2.metric("Bedel Primi Fiyatı (‰)", f"{bedel_primi_permille_rate:.4f}")
        rate_col3.metric("Hasar Primi Fiyatı (‰)", f"{hasar_primi_rate:.4f}")

    bedel_primi_try = toplam_sigorta_bedeli_try * (bedel_primi_permille_rate / 1000)
    risk_primi_try = toplam_sigorta_bedeli_try * (risk_primi_rate / 1000)
    hasar_primi_try = toplam_sigorta_bedeli_try * (hasar_primi_rate / 1000)

    st.markdown("---"); st.subheader("İsteğe Bağlı Ek Teminatlar")
    makine_kirilmasi_orani = st.session_state.get('makine_kirilmasi_orani', 0.0)
    EK_TEMINATLAR = {
        "Sel ve Su Baskını": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Dahili Su": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Fırtına": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Dolu": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Yer Kayması": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Kar Ağırlığı": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Duman": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Kara/Hava/Deniz Taşıtları Çarpması": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Hırsızlık": {"oran": 0.0001, "limit_kurali": lambda pd: pd, "baz": "limit"},
        "Enkaz Kaldırma Masrafları": {"oran": 0.0001, "limit_kurali": lambda pd: pd * 0.04, "baz": "limit"},
        "Cam Kırılması": {"oran": 0.1, "limit_kurali": lambda pd: pd * 0.01, "baz": "limit"},
        "Alternatif İş Yeri Masrafları": {"oran": 0.001, "limit_kurali": lambda pd: pd * 0.0001, "baz": "limit"},
        "İş Durması (Diğer Rizikolar)": {"oran": 0.001, "limit_kurali": lambda pd: pd * 0.0001, "baz": "prim"},
        "Yangın Mali Mesuliyet": {"oran": 0.01, "limit_kurali": lambda pd: pd * 0.10, "baz": "limit"},
        "Sabit Makine Kırılması": {"oran": makine_kirilmasi_orani, "limit_kurali": lambda pd: sabit_makine_bedeli_doviz, "baz": "limit"}
    }
    secilen_teminatlar_ve_limitleri, toplam_pd_bedeli_try = {}, sonuc_tablosu[~sonuc_tablosu['Kalem'].str.contains("Kar Kaybı")]['Bedel (TRY)'].sum()
    toplam_pd_bedeli_doviz = toplam_pd_bedeli_try / kur if kur > 0 else 0
    with st.container(border=True):
        for teminat, detay in EK_TEMINATLAR.items():
            col1, col2, col3 = st.columns([0.5, 3, 1.5])
            is_selected = col1.checkbox("", key=f"cb_{teminat}", label_visibility="collapsed")
            label_style = "color: black;" if is_selected else "color: grey;"
            col2.markdown(f"<p style='{label_style}'>{teminat}</p>", unsafe_allow_html=True)
            default_limit = detay["limit_kurali"](toplam_pd_bedeli_doviz)
            limit_bedeli = col3.number_input(f"Limit ({para_birimi})", disabled=not is_selected, key=f"limit_{teminat}", value=int(default_limit), format="%d")
            secilen_teminatlar_ve_limitleri[teminat] = {"secili": is_selected, "limit_try": limit_bedeli * kur}
        st.caption("Not: Başlangıçta gösterilen limitler öneri niteliğindedir ve değiştirilebilir.")

    st.markdown("---"); st.subheader("Nihai Poliçe Tutarı")
    ek_prim_detaylari = []
    
    # Adım 1: Limite dayalı teminatların primlerini hesapla
    limit_based_premiums = []
    for teminat, durum in secilen_teminatlar_ve_limitleri.items():
        if durum["secili"]:
            teminat_detay = EK_TEMINATLAR[teminat]
            if teminat_detay.get("baz") == "limit":
                prim_val = durum["limit_try"] * (teminat_detay["oran"] / 1000)
                limit_based_premiums.append({"Teminat": teminat, "Prim (TRY)": prim_val})

    ek_prim_detaylari.extend(limit_based_premiums)
    
    # Adım 2: Yukarıdakilere dayalı olan prime dayalı teminatları hesapla
    diger_teminatlarin_primi_toplami = sum(item['Prim (TRY)'] for item in limit_based_premiums)
    
    if secilen_teminatlar_ve_limitleri.get("İş Durması (Diğer Rizikolar)", {}).get("secili"):
        teminat_detay_is_durmasi = EK_TEMINATLAR["İş Durması (Diğer Rizikolar)"]
        # 'oran'ın bu teminat için bir yüzde olduğunu varsayıyoruz
        prim_is_durmasi = diger_teminatlarin_primi_toplami * (teminat_detay_is_durmasi["oran"] / 100)
        ek_prim_detaylari.append({"Teminat": "İş Durması (Diğer Rizikolar)", "Prim (TRY)": prim_is_durmasi})

    # Adım 3: Nihai ek teminatlar toplam primini hesapla
    toplam_ek_teminat_primi_try = sum(item['Prim (TRY)'] for item in ek_prim_detaylari)

    with st.container(border=True):
        col1, col2 = st.columns(2)
        with col1:
            st.write("**Poliçe Kalemleri**")
            acente_komisyon_orani = st.number_input("Acente Komisyon Oranı (%)", min_value=0.0, max_value=100.0, value=17.0, step=0.5)
            BSMV_ORANI = 5.0
            net_prim_tabani_try = deprem_net_prim_try + toplam_ek_teminat_primi_try + risk_primi_try + bedel_primi_try + hasar_primi_try
            ysv_primi_try = net_prim_tabani_try / 9999 # YSV, Toplam Net Prim'in 1/10000'i ise bu hesaplama doğrudur.
            toplam_net_prim_try = net_prim_tabani_try + ysv_primi_try
            acente_komisyon_tutari = toplam_net_prim_try * (acente_komisyon_orani / 100)
            bsmv_tutari = toplam_net_prim_try * (BSMV_ORANI / 100)
            odenecek_toplam_try = toplam_net_prim_try + bsmv_tutari
            odenecek_toplam_doviz = odenecek_toplam_try / kur if kur > 0 else 0
        with col2:
            st.write(f"**Tutar ({para_birimi})**")
            left, right = st.columns([3,2])
            left.write("**Toplam Net Prim:**"); right.markdown(f"<p style='text-align: right;'><strong>{toplam_net_prim_try / kur:,.2f}</strong></p>", unsafe_allow_html=True)
            left.write(f"Acente Komisyonu (%{acente_komisyon_orani:.1f}):"); right.markdown(f"<p style='text-align: right;'>{acente_komisyon_tutari / kur:,.2f}</p>", unsafe_allow_html=True)
            left.write("YSV Primi:"); right.markdown(f"<p style='text-align: right;'>{ysv_primi_try / kur:,.2f}</p>", unsafe_allow_html=True)
            left.write(f"BSMV (%{BSMV_ORANI:.1f}):"); right.markdown(f"<p style='text-align: right;'>{bsmv_tutari / kur:,.2f}</p>", unsafe_allow_html=True)
            left.markdown("---"); right.markdown("---")
            left.write("**Toplam Brüt Prim:**"); right.markdown(f"<p style='text-align: right;'><strong>{odenecek_toplam_doviz:,.2f}</strong></p>", unsafe_allow_html=True)

    if ek_prim_detaylari:
        with st.expander("Seçilen Ek Teminatların Prim Dağılımını Gör"): st.dataframe(pd.DataFrame(ek_prim_detaylari), use_container_width=True, hide_index=True)
    st.markdown("---")
    if st.button("Yeni Hesaplama Yap", use_container_width=True, key="new_calculation_button_bottom"):
        keys_to_clear = ['sonuc_verileri', 'sonuc_tablosu_df', 'para_birimi', 'kur', 'enflasyon_orani', 'limit_orani', 'sabit_makine_bedeli_try', 'makine_kirilmasi_orani']
        for key in keys_to_clear:
            if key in st.session_state: del st.session_state[key]
        st.session_state.page = 'deprem_hesaplama'; st.rerun()

# -----------------------------------------------------------------------------
# ANA UYGULAMA VE SAYFA YÖNLENDİRME
# -----------------------------------------------------------------------------
if 'page' not in st.session_state:
    st.session_state.page = 'deprem_hesaplama'
if st.session_state.page == 'deprem_hesaplama':
    render_deprem_hesaplama_page()
elif st.session_state.page == 'police_hesaplama':
    render_police_hesaplama_page()

