# 03_modeller.py
# python 3.11.18, paket sürümleri requirements.txt dosyasında
#
# bu dosya çok değişkenli modelleri kurar
#
#   bilgi skoru için doğrusal regresyon (OLS), hata terimleri HC3 ile sağlamlaştırıldı
#     model A: branş
#     model B: merkez tipi (akademik / devlet / özel)
#     iki modelde de aynı düzeltme değişkenleri var:
#       HD deneyimi, son iki yılda TB/LTBI eğitimi, yazılı protokol, rutin transplant değerlendirmesi
#     branş ve merkez aynı modele konmuyor
#
#   son 12 ayda en az bir LTBI taraması istemiş olmak için Firth lojistik regresyon
#     firthmodels paketi ile
#     güven aralıkları profil cezalı olabilirlik, p değerleri cezalı olabilirlik oranı testi ile hesaplanıyor
#
#   duyarlılık analizi: aynı modeller esnek puanlanmış bilgi skoru ile
#   (diğer duyarlılık analizleri 07_duyarlilik.py dosyasında)
#
# sonuçlar:
#   çıktılar/veri/model_sonuclari.xlsx
#   çıktılar/veri/sayilar_03.json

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
# referans kategoriler
# ---------------------------------------------------------------
# branşta nefroloji, merkezde akademik, HD deneyiminde 10 yıldan uzun çalışanlar referans

brans = 'C(brans, Treatment("Nefroloji"))'
merkez = 'C(merkez_3grup, Treatment("Akademik"))'
hd = 'C(hd_deneyimi_3grup, Treatment(">10"))'

duzeltme = f" + {hd} + egitim_var + protokol_var + transplant_rutin"

# iki model de bütün model değişkenleri tam olan aynı hekimlerde kuruluyor
model_degiskenleri = ["bilgi_skoru", "bilgi_skoru_esnek", "brans", "merkez_3grup",
                      "hd_deneyimi_3grup", "egitim_var", "protokol_var", "transplant_rutin"]
tam_veri = veri.dropna(subset=model_degiskenleri).copy()


# katsayı adlarını kısaltan fonksiyon
def sade_ad(ad):
    if "[T." in ad:
        return ad.split("[T.")[1].rstrip("]")
    return ad


# ---------------------------------------------------------------
# doğrusal regresyon modelleri
# ---------------------------------------------------------------
# güven aralıkları ve p değerleri t dağılımından hesaplanıyor

def ols_kur(ad, sonuc, ana_degisken):
    formul = f"{sonuc} ~ {ana_degisken}{duzeltme}"
    model = smf.ols(formul, data=tam_veri).fit(cov_type="HC3", use_t=True)
    guven = model.conf_int()

    tablo = pd.DataFrame({
        "beta": model.params,
        "ga_alt": guven[0],
        "ga_ust": guven[1],
        "p": model.pvalues,
    })
    tablo.index = [sade_ad(i) for i in tablo.index]

    # ana değişkenin bütün kategorilerini birlikte test eden genel wald testi
    ana_satirlar = [i for i, isim in enumerate(model.params.index) if isim.startswith(ana_degisken)]
    kisit = np.zeros((len(ana_satirlar), len(model.params)))
    for satir, sutun in enumerate(ana_satirlar):
        kisit[satir, sutun] = 1
    wald = model.wald_test(kisit, scalar=True)

    tablolar[ad] = tablo.round(6)
    sayilar[f"{ad}|n"] = int(model.nobs)
    sayilar[f"{ad}|r2"] = round(model.rsquared, 3)
    sayilar[f"{ad}|duzeltilmis_r2"] = round(model.rsquared_adj, 3)
    sayilar[f"{ad}|genel_wald_p"] = round(float(wald.pvalue), 4)
    for isim, satir in tablo.iterrows():
        sayilar[f"{ad}|{isim}|beta"] = round(satir["beta"], 2)
        sayilar[f"{ad}|{isim}|ga_alt"] = round(satir["ga_alt"], 2)
        sayilar[f"{ad}|{isim}|ga_ust"] = round(satir["ga_ust"], 2)
        sayilar[f"{ad}|{isim}|p"] = round(satir["p"], 4)
    return model


ols_kur("model_A", "bilgi_skoru", brans)
ols_kur("model_B", "bilgi_skoru", merkez)

# duyarlılık: aynı iki model esnek puanlama ile
ols_kur("model_A_esnek", "bilgi_skoru_esnek", brans)
ols_kur("model_B_esnek", "bilgi_skoru_esnek", merkez)


# ---------------------------------------------------------------
# Firth lojistik regresyon
# ---------------------------------------------------------------
# sonuç: son 12 ayda en az bir LTBI taraması istemiş olmak (1 / 0)
# "hatırlamıyorum" diyenler modele girmiyor
# açıklayıcılar: ünitede son 12 ayda aktif TB olgusu, nefrolog olmak, bilgi skoru, bariyer skoru

def firth_kur(ad, aciklayicilar):
    model_verisi = veri.dropna(subset=["tarama_istemis"] + aciklayicilar)
    X = model_verisi[aciklayicilar].values.astype(float)
    y = model_verisi["tarama_istemis"].values.astype(int)

    # yakınsama ölçütleri paketin varsayılanından sıkı tutuluyor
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


firth_kur("firth", ["tb_olgusu_var", "nefrolog", "bilgi_skoru", "bariyer"])

# duyarlılık: esnek bilgi skoru ile
firth_kur("firth_esnek", ["tb_olgusu_var", "nefrolog", "bilgi_skoru_esnek", "bariyer"])

# modele giren hekimlerde TB olgusu ile tarama arasındaki çapraz tablo
firth_verisi = veri.dropna(subset=["tarama_istemis", "tb_olgusu_var", "nefrolog", "bilgi_skoru", "bariyer"])
capraz = pd.crosstab(firth_verisi["tb_olgusu_var"], firth_verisi["tarama_istemis"])
tablolar["firth_capraz_tablo"] = capraz
sayilar["firth|en_kucuk_hucre"] = int(capraz.values.min())

# tarama yanıtı olup modele giremeyenler: bilgi skoru ya da bariyer skoru eksik
tarama_yaniti_olan = veri.dropna(subset=["tarama_istemis"])
sayilar["firth|eksik_bilgi_skoru_n"] = int(tarama_yaniti_olan["bilgi_skoru"].isna().sum())
sayilar["firth|eksik_bariyer_n"] = int(tarama_yaniti_olan["bariyer"].isna().sum())


# ---------------------------------------------------------------
# kaydetme
# ---------------------------------------------------------------
with pd.ExcelWriter(veri_klasoru / "model_sonuclari.xlsx") as yazici:
    for ad, tablo in tablolar.items():
        tablo.to_excel(yazici, sheet_name=ad[:31])

with open(veri_klasoru / "sayilar_03.json", "w", encoding="utf-8") as dosya:
    json.dump(sayilar, dosya, ensure_ascii=False, indent=1)

print("modeller tamamlandı, model hekim sayısı:", len(tam_veri))
for ad in ["model_A", "model_B", "firth"]:
    print("\n", ad)
    print(tablolar[ad].round(3).to_string())
