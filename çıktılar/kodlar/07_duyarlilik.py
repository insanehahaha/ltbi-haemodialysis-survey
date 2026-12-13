# 07_duyarlilik.py
# python 3.11.18, paket sürümleri requirements.txt dosyasında
#
# bu dosya regresyon modellerinin duyarlılık analizlerini kurar
# birincil modeller 03_modeller.py dosyasında, burada değişmiyor
# buradaki her model birincil modelin tek bir yerini değiştiriyor, hepsi raporlanıyor
# sonuçlar ek tablo S2'de (puanlama kuralının duyarlılık analizi 03'te, ek tablo S1'de)
#
#   D1: tarama modeli, ünitede aktif TB olgusu sorusuna "bilmiyorum" diyenler dışlanarak
#       (birincil modelde "bilmiyorum" hayır ile birlikte 0 kodlanmıştı)
#   D2: tarama modeli, aktif TB olgusu üç kategori olarak (hayır referans, evet, bilmiyorum)
#   D3: bilgi skoru modelleri (A ve B), yazılı protokol üç kategori olarak (hayır referans, evet, bilmiyorum)
#   D4: tarama modeli, bariyer skoru olmadan (bariyer ölçeğinin iç tutarlılığı düşük olduğu için)
#       birincil modeldeki aynı hekimlerde kuruluyor, böylece fark sadece değişkenin çıkmasından geliyor
#   D5: tarama modeli + ünite büyüklüğü (100'den fazla hasta: evet / hayır)
#   D6: tarama modeli + ünitede transplant adaylarının rutin değerlendirilmesi (evet / hayır)
#
# D5 ve D6'da değişkenler tek tek ekleniyor, çünkü olay sayısı (30) hepsini birlikte taşımaz
#
# sonuçlar:
#   çıktılar/veri/duyarlilik_sonuclari.xlsx
#   çıktılar/veri/sayilar_07.json

import json
from pathlib import Path

import numpy as np
import pandas as pd
import statsmodels.formula.api as smf
from firthmodels import FirthLogisticRegression

kod_klasoru = Path(__file__).resolve().parent
veri_klasoru = kod_klasoru.parent / "veri"

veri = pd.read_csv(veri_klasoru / "kodlanmis_veri.csv")

sayilar = {}
tablolar = {}


# ---------------------------------------------------------------
# ek değişkenler
# ---------------------------------------------------------------

# aktif TB olgusu üç kategori için iki gösterge değişken, hayır referans
veri["tb_evet"] = (veri["tb_olgusu"] == "Evet").astype(int)
veri["tb_bilmiyorum"] = (veri["tb_olgusu"] == "Bilmiyorum").astype(int)

# ünite büyüklüğü: 100'den fazla hasta 1, 100 ve altı 0, yanıt yoksa eksik
veri["buyuk_unite"] = veri["hasta_sayisi"].map({"<50": 0, "50-100": 0, "101-200": 1, ">200": 1})

birincil_aciklayicilar = ["tb_olgusu_var", "nefrolog", "bilgi_skoru", "bariyer"]

# birincil tarama modeline giren hekimler (03_modeller.py ile aynı seçim)
birincil_veri = veri.dropna(subset=["tarama_istemis"] + birincil_aciklayicilar).copy()


# ---------------------------------------------------------------
# Firth lojistik regresyon (03_modeller.py ile aynı paket ve aynı ayarlar)
# ---------------------------------------------------------------

def firth_kur(ad, model_verisi, aciklayicilar):
    model_verisi = model_verisi.dropna(subset=["tarama_istemis"] + aciklayicilar)
    X = model_verisi[aciklayicilar].values.astype(float)
    y = model_verisi["tarama_istemis"].values.astype(int)

    model = FirthLogisticRegression(max_iter=500, gtol=1e-7, xtol=1e-7)
    model.fit(X, y)
    model.lrt()
    # güven aralıklarında sabit terim en sonda
    guven = np.asarray(model.conf_int(method="pl"))

    tablo = pd.DataFrame({
        "beta": model.coef_,
        "OR": np.exp(model.coef_),
        "ga_alt": np.exp(guven[:len(aciklayicilar), 0]),
        "ga_ust": np.exp(guven[:len(aciklayicilar), 1]),
        "p": model.lrt_pvalues_[:len(aciklayicilar)],
    }, index=aciklayicilar)

    tablolar[ad] = tablo.round(6)
    sayilar[f"{ad}|n"] = int(len(y))
    sayilar[f"{ad}|olay"] = int(y.sum())
    for isim, satir in tablo.iterrows():
        sayilar[f"{ad}|{isim}|OR"] = round(satir["OR"], 2)
        sayilar[f"{ad}|{isim}|ga_alt"] = round(satir["ga_alt"], 2)
        sayilar[f"{ad}|{isim}|ga_ust"] = round(satir["ga_ust"], 2)
        sayilar[f"{ad}|{isim}|p"] = round(satir["p"], 4)
    return model


# karşılaştırma için birincil model burada da kuruluyor (03 ile aynı sonucu vermeli)
firth_kur("birincil", birincil_veri, birincil_aciklayicilar)

# D1: aktif TB olgusu için "bilmiyorum" diyenler dışlanıyor
bilmiyorum_haric = birincil_veri[birincil_veri["tb_olgusu"] != "Bilmiyorum"]
firth_kur("D1_tb_bilmiyorum_haric", bilmiyorum_haric, birincil_aciklayicilar)

# D2: aktif TB olgusu üç kategori
firth_kur("D2_tb_uc_kategori", birincil_veri, ["tb_evet", "tb_bilmiyorum", "nefrolog", "bilgi_skoru", "bariyer"])

# D4: bariyer skoru olmadan, aynı hekimlerde
firth_kur("D4_bariyersiz", birincil_veri, ["tb_olgusu_var", "nefrolog", "bilgi_skoru"])

# D5: ünite büyüklüğü eklenerek
firth_kur("D5_unite_buyuklugu", birincil_veri, birincil_aciklayicilar + ["buyuk_unite"])

# D6: rutin transplant değerlendirmesi eklenerek
firth_kur("D6_transplant", birincil_veri, birincil_aciklayicilar + ["transplant_rutin"])

# birincil modele giren hekimlerde hücre sayıları (TB olgusu x tarama)
capraz = pd.crosstab(birincil_veri["tb_olgusu"], birincil_veri["tarama_istemis"])
tablolar["tb_olgusu_x_tarama"] = capraz
for kategori in capraz.index:
    sayilar[f"capraz|tb_olgusu|{kategori}|istememis"] = int(capraz.loc[kategori, 0.0])
    sayilar[f"capraz|tb_olgusu|{kategori}|istemis"] = int(capraz.loc[kategori, 1.0])


# ---------------------------------------------------------------
# D3: bilgi skoru modelleri, yazılı protokol üç kategori
# ---------------------------------------------------------------
# 03_modeller.py ile aynı hekimler, aynı düzeltme değişkenleri, aynı HC3 standart hata
# tek fark: protokol_var (evet 1, diğer 0) yerine üç kategorili yazili_protokol

brans = 'C(brans, Treatment("Nefroloji"))'
merkez = 'C(merkez_3grup, Treatment("Akademik"))'
hd = 'C(hd_deneyimi_3grup, Treatment(">10"))'
protokol = 'C(yazili_protokol, Treatment("Hayır"))'

model_degiskenleri = ["bilgi_skoru", "bilgi_skoru_esnek", "brans", "merkez_3grup",
                      "hd_deneyimi_3grup", "egitim_var", "protokol_var", "transplant_rutin"]
tam_veri = veri.dropna(subset=model_degiskenleri).copy()


def sade_ad(ad):
    if "[T." in ad:
        on_ek = "protokol: " if ad.startswith("C(yazili_protokol") else ""
        return on_ek + ad.split("[T.")[1].rstrip("]")
    return ad


def ols_kur(ad, ana_degisken):
    formul = f"bilgi_skoru ~ {ana_degisken} + {hd} + egitim_var + {protokol} + transplant_rutin"
    model = smf.ols(formul, data=tam_veri).fit(cov_type="HC3", use_t=True)
    guven = model.conf_int()
    tablo = pd.DataFrame({
        "beta": model.params,
        "ga_alt": guven[0],
        "ga_ust": guven[1],
        "p": model.pvalues,
    })
    tablo.index = [sade_ad(i) for i in tablo.index]
    tablolar[ad] = tablo.round(6)
    sayilar[f"{ad}|n"] = int(model.nobs)
    sayilar[f"{ad}|r2"] = round(model.rsquared, 3)
    for isim, satir in tablo.iterrows():
        sayilar[f"{ad}|{isim}|beta"] = round(satir["beta"], 2)
        sayilar[f"{ad}|{isim}|ga_alt"] = round(satir["ga_alt"], 2)
        sayilar[f"{ad}|{isim}|ga_ust"] = round(satir["ga_ust"], 2)
        sayilar[f"{ad}|{isim}|p"] = round(satir["p"], 4)
    return model


ols_kur("D3_model_A_protokol_uc_kategori", brans)
ols_kur("D3_model_B_protokol_uc_kategori", merkez)


# ---------------------------------------------------------------
# kaydetme
# ---------------------------------------------------------------
with pd.ExcelWriter(veri_klasoru / "duyarlilik_sonuclari.xlsx") as yazici:
    for ad, tablo in tablolar.items():
        tablo.to_excel(yazici, sheet_name=ad[:31])

with open(veri_klasoru / "sayilar_07.json", "w", encoding="utf-8") as dosya:
    json.dump(sayilar, dosya, ensure_ascii=False, indent=1)

print("duyarlılık analizleri tamamlandı")
for ad, tablo in tablolar.items():
    print("\n", ad, "| n:", sayilar.get(f"{ad}|n", ""), "| olay:", sayilar.get(f"{ad}|olay", ""))
    print(tablo.round(3).to_string())
