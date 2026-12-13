# 06_kontrol.py
# python 3.11.18, paket sürümleri requirements.txt dosyasında
#
# bu dosya 02, 03 ve 07'nin ürettiği sayıları bağımsız tekrarın sonuçlarıyla karşılaştırır
#   bağımsız tekrar: bagimsiz_tekrar.R (R 4.3.3, yalnızca temel R)
#     ham anket verisinden başlar, python kodlarından hiçbir şey okumaz
#     puanlama, skorlar, karşılaştırmalar, doğrusal modeller (HC3 elle) ve
#     Firth modelleri (cezalı olabilirlik elle yazıldı) ayrı bir kodla yeniden hesaplanır
#   çıktısı çıktılar/veri/bagimsiz_tekrar_R.tsv dosyasıdır; bu dosya onu okur, R'ı çalıştırmaz
#
# iki tür kontrol yapılır
#   1. sayı defteri: python sayı defterlerindeki her sayının R'daki karşılığı varsa karşılaştırılır
#      python defterleri yuvarlanmış değer tutar; R değeri yuvarlama payı içinde olmalıdır
#   2. tablo hücreleri: Word tablolarındaki hücreler okunur,
#      R değerlerinden bu dosyada ayrıca biçimlendirilen metinle karşılaştırılır
#
# bağımsız tekrar aynı ham veriyle ve aynı analiz kararlarıyla yapılır;
# kodlama ve hesap hatalarını yakalar, analiz kararının doğruluğunu sınamaz
#
# çıktı: çıktılar/veri/sayi_defteri.xlsx
#   sayilar sayfası: anahtar, python değeri, R değeri, yuvarlama hanesi, fark, durum
#   tablo_hucreleri sayfası: tablo, satır, tablodaki metin, beklenen metin, durum

import csv
import json
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document

kod_klasoru = Path(__file__).resolve().parent
veri_klasoru = kod_klasoru.parent / "veri"
tablo_klasoru = kod_klasoru.parent / "tablolar"

sayilar = {}
for dosya in ["sayilar_02.json", "sayilar_03.json", "sayilar_07.json"]:
    sayilar.update(json.load(open(veri_klasoru / dosya, encoding="utf-8")))

R = {}
with open(veri_klasoru / "bagimsiz_tekrar_R.tsv", encoding="utf-8") as f:
    for i, satir in enumerate(csv.reader(f, delimiter="\t")):
        if i > 0:
            R[satir[0]] = float(satir[1])


# ---------------------------------------------------------------
# 1. sayı defteri
# ---------------------------------------------------------------
# python defterindeki değerin kaç haneye yuvarlandığı anahtarın sonundan belli

def yuvarlama_hanesi(anahtar):
    son = anahtar.split("|")[-1]
    if son in ("p", "q") or son.endswith("_p"):
        return 4
    if son.endswith("yuzde") or "_yuzde" in anahtar:
        return 1
    if son in ("n", "payda", "olay") or son.endswith("_n") or anahtar == "toplam_katilimci":
        return 0
    if anahtar.startswith("skor_n|"):
        return 0
    if son == "r2" or anahtar.startswith("alfa|") or anahtar.startswith("cramer"):
        return 3
    return 2


satirlar = []
for anahtar, r_degeri in R.items():
    if anahtar not in sayilar:
        continue
    bizim = float(sayilar[anahtar])
    hane = yuvarlama_hanesi(anahtar)
    fark = abs(bizim - r_degeri)
    uyuyor = fark <= 0.5 * 10 ** (-hane) + 1e-9
    satirlar.append({"anahtar": anahtar, "python_degeri": bizim, "R_degeri": r_degeri,
                     "yuvarlama_hanesi": hane, "fark": fark, "durum": "uyuyor" if uyuyor else "UYMUYOR"})
defter = pd.DataFrame(satirlar)
karsiligi_olmayan = sorted(k for k in sayilar if k not in R)


# ---------------------------------------------------------------
# 2. tablo hücreleri
# ---------------------------------------------------------------
# beklenen metin R değerlerinden burada biçimlendiriliyor (04_tablolar.py'deki işlevler kullanılmıyor)

def eksi(metin):
    metin = re.sub(r"-(0(?:\.0+)?)(?![\d.])", r"\1", metin)
    return metin.replace("-", "−")


def s2(x):
    return eksi(f"{x:.2f}")


def p3(p):
    return "<0.001" if p < 0.001 else f"{p:.3f}"


def n_yuzde(n, yuzde):
    return f"{int(round(n))} ({yuzde:.1f})"


def ort_ss(ort, ss):
    return f"{ort:.2f} ± {ss:.2f}"


def tablo_oku(ad):
    return Document(tablo_klasoru / f"{ad}.docx").tables[0]


def satirlar_oku(tablo):
    return [[c.text.strip() for c in r.cells] for r in tablo.rows]


tablo_satirlari = []


def karsilastir(tablo_adi, satir_adi, tablodaki, beklenen):
    tablo_satirlari.append({"tablo": tablo_adi, "satir": satir_adi, "tablodaki": tablodaki, "beklenen": beklenen,
                            "durum": "uyuyor" if tablodaki == beklenen else "UYMUYOR"})


brans = ["Nefroloji", "İç hastalıkları", "Pratisyen hekim"]

# Table 2: madde satırları ve skor satırları
t2 = satirlar_oku(tablo_oku("Table2"))
for q in [f"D{i}" for i in range(1, 11)] + ["E1", "E2"]:
    satir = [s for s in t2 if s[0].startswith(q + ".")][0]
    us = "ᵃ" if R[f"T2|{q}|fisher_kullanildi"] == 1 else ""
    beklenen = [n_yuzde(R[f"T2|{q}|dogru_n"], R[f"T2|{q}|dogru_yuzde"]),
                n_yuzde(R[f"T2|{q}|bilmiyorum_n"], R[f"T2|{q}|bilmiyorum_yuzde"])]
    beklenen += [n_yuzde(R[f"T2|{q}|dogru_n|{b}"], R[f"T2|{q}|dogru_yuzde|{b}"]) for b in brans]
    beklenen += [p3(R[f"T2|{q}|brans_p"]) + us]
    karsilastir("Table 2", q, " | ".join(satir[1:]), " | ".join(beklenen))
satir = [s for s in t2 if s[0].startswith("Knowledge score")][0]
beklenen = [ort_ss(R["skor|bilgi_skoru|ortalama"], R["skor|bilgi_skoru|ss"]), ""]
beklenen += [ort_ss(R[f"bilgi|brans|{b}|ortalama"], R[f"bilgi|brans|{b}|ss"]) for b in brans]
beklenen += [p3(R["bilgi|brans|kruskal_p"]) + "ᵇ"]
karsilastir("Table 2", "bilgi skoru", " | ".join(satir[1:]), " | ".join(beklenen))
satir = [s for s in t2 if s[0].startswith("Scenario score")][0]
beklenen = [ort_ss(R["skor|senaryo_skoru|ortalama"], R["skor|senaryo_skoru|ss"]), ""]
beklenen += [ort_ss(R[f"senaryo|brans|{b}|ortalama"], R[f"senaryo|brans|{b}|ss"]) for b in brans]
beklenen += [p3(R["senaryo|brans|kruskal_p"]) + "ᵇ"]
karsilastir("Table 2", "senaryo skoru", " | ".join(satir[1:]), " | ".join(beklenen))
dipnot = " ".join(p.text for p in Document(tablo_klasoru / "Table2.docx").paragraphs)
karsilastir("Table 2", "dipnot KR-20", str(f"KR-20 = {R['kr20']:.2f}." in dipnot), "True")
beklenen_cumle = (f"(n = {int(R['skor|bilgi_skoru|n'])}; {int(R['skor_n|bilgi_skoru|Nefroloji'])} nephrologists, "
                  f"{int(R['skor_n|bilgi_skoru|İç hastalıkları'])} internists and "
                  f"{int(R['skor_n|bilgi_skoru|Pratisyen hekim'])} general practitioners)")
karsilastir("Table 2", "dipnot bilgi skoru n", str(beklenen_cumle in dipnot), "True")
beklenen_cumle = (f"(n = {int(R['skor|senaryo_skoru|n'])}; {int(R['skor_n|senaryo_skoru|Nefroloji'])}, "
                  f"{int(R['skor_n|senaryo_skoru|İç hastalıkları'])} and {int(R['skor_n|senaryo_skoru|Pratisyen hekim'])})")
karsilastir("Table 2", "dipnot senaryo skoru n", str(beklenen_cumle in dipnot), "True")

# tarama değişkeninin dışında kalanlar (Table 3 ve Table S3 dipnotları), Table 1 dipnotu
haric_cumlesi = (f"did not remember the number of screenings (n = {int(R['tarama|haric_hatirlamiyor_n'])}) or who left "
                 f"this question blank or marked two categories (n = {int(R['tarama|haric_tek_yanit_yok_n'])})")
for tablo_adi, dosya in [("Table 3", "Table3"), ("Table S3", "Supplementary_Table_S3")]:
    dipnot = " ".join(p.text for p in Document(tablo_klasoru / f"{dosya}.docx").paragraphs)
    karsilastir(tablo_adi, "dipnot tarama dışında kalanlar", str(haric_cumlesi in dipnot), "True")
dipnot = " ".join(p.text for p in Document(tablo_klasoru / "Table3.docx").paragraphs)
karsilastir("Table 3", "dipnot bilgi skoru eksik",
            str(f"a further {int(R['firth|eksik_bilgi_skoru_n'])} participants without a knowledge score" in dipnot), "True")
karsilastir("Table 3", "tarama n = model n + eksikler",
            str(int(R["tarama_istemis|payda"]) == int(R["firth|n"]) + int(R["firth|eksik_bilgi_skoru_n"])
                + int(R["firth|eksik_bariyer_n"])), "True")
dipnot = " ".join(p.text for p in Document(tablo_klasoru / "Table1.docx").paragraphs)
karsilastir("Table 1", "dipnot hasta sayısı bilmiyorum",
            str(f"{int(R['T1|hasta_sayisi|bilmiyorum_n'])} participants who answered “don't know”" in dipnot), "True")

# tablo satır etiketi -> R'daki katsayı adı
ols_A = [("Internist (ref. nephrologist)", "İç hastalıkları"), ("General practitioner (ref. nephrologist)", "Pratisyen hekim")]
ols_B = [("State hospital (ref. academic)", "Devlet"), ("Private (ref. academic)", "Özel")]
ols_ortak = [("HD experience ≤3 years (ref. >10 years)", "≤3"), ("HD experience 4–10 years (ref. >10 years)", "4-10"),
             ("TB/LTBI training in the past 2 years", "egitim_var"), ("Written TB/LTBI protocol in the unit", "protokol_var"),
             ("Routine evaluation of transplant candidates in the unit", "transplant_rutin")]
ols_ortak3 = [("HD experience ≤3 years (ref. >10 years)", "≤3"), ("HD experience 4–10 years (ref. >10 years)", "4-10"),
              ("TB/LTBI training in the past 2 years", "egitim_var"), ("Written protocol: yes (ref. no)", "protokol: Evet"),
              ("Written protocol: don't know (ref. no)", "protokol: Bilmiyorum"),
              ("Routine evaluation of transplant candidates in the unit", "transplant_rutin")]
firth_etiket = {"tb_olgusu_var": "Active TB case in the unit, past 12 months",
                "nefrolog": "Nephrologist (ref. internist or general practitioner)",
                "bilgi_skoru": "Knowledge score, per 1 point", "bilgi_skoru_esnek": "Knowledge score, per 1 point",
                "bariyer": "Barrier score, per 1 point",
                "tb_evet": "Active TB case in the unit: yes (ref. no)",
                "tb_bilmiyorum": "Active TB case in the unit: don't know (ref. no)",
                "buyuk_unite": "More than 100 patients in the unit",
                "transplant_rutin": "Routine evaluation of transplant candidates in the unit"}
firth_bir = ["tb_olgusu_var", "nefrolog", "bilgi_skoru", "bariyer"]


def uc_hucre(model, katsayi, tahmin):
    return [s2(R[f"{model}|{katsayi}|{tahmin}"]),
            f"{s2(R[f'{model}|{katsayi}|ga_alt'])} to {s2(R[f'{model}|{katsayi}|ga_ust'])}",
            p3(R[f"{model}|{katsayi}|p"])]


def iki_hucre(model, katsayi, tahmin):
    a = uc_hucre(model, katsayi, tahmin)
    return [f"{a[0]} ({a[1]})", a[2]]


def blok_bul(satirlar, baslik_baslangici):
    # başlık satırından sonraki satırları, bir sonraki birleşik başlık satırına kadar verir
    i = [k for k, s in enumerate(satirlar) if s[0].startswith(baslik_baslangici)][0]
    blok = []
    for s in satirlar[i + 1:]:
        if len(set(s)) == 1 and s[0] != "":
            break
        blok.append(s)
    return satirlar[i][0], blok


def blok_karsilastir(tablo_adi, satirlar, baslik, model, degiskenler, tahmin, bicim=uc_hucre, sutunlar=slice(1, 4), baslikta=None):
    baslik_metni, blok = blok_bul(satirlar, baslik)
    if baslikta is not None:
        karsilastir(tablo_adi, f"{baslik} [başlık]", str(baslikta in baslik_metni), "True")
    for etiket, katsayi in degiskenler:
        satir = [s for s in blok if s[0] == etiket]
        tablodaki = " | ".join(satir[0][sutunlar]) if satir else "SATIR YOK"
        karsilastir(tablo_adi, f"{baslik} / {etiket}", tablodaki, " | ".join(bicim(model, katsayi, tahmin)))


def n_olay(model):
    return f"n = {int(R[f'{model}|n'])}; {int(R[f'{model}|olay'])} events"


# Table 3
t3 = satirlar_oku(tablo_oku("Table3"))
blok_karsilastir("Table 3", t3, "Knowledge score, linear regression — Model A", "model_A", ols_A + ols_ortak, "beta",
                 baslikta=f"n = {int(R['model_A|n'])}; R² = {R['model_A|r2']:.3f}")
blok_karsilastir("Table 3", t3, "Knowledge score, linear regression — Model B", "model_B", ols_B + ols_ortak, "beta",
                 baslikta=f"n = {int(R['model_B|n'])}; R² = {R['model_B|r2']:.3f}")
blok_karsilastir("Table 3", t3, "Requested LTBI screening", "firth", [(firth_etiket[k], k) for k in firth_bir], "OR",
                 baslikta=n_olay("firth"))

# Supplementary Table S1: birincil ve alternatif puanlama yan yana
e1 = satirlar_oku(tablo_oku("Supplementary_Table_S1"))
satir = [s for s in e1 if s[0] == "Mean ± SD"][0]
karsilastir("Table S1", "bilgi skoru", f"{satir[1]} | {satir[3]}",
            f"{ort_ss(R['skor|bilgi_skoru|ortalama'], R['skor|bilgi_skoru|ss'])} | "
            f"{ort_ss(R['skor|bilgi_skoru_esnek|ortalama'], R['skor|bilgi_skoru_esnek|ss'])}")
for baslik, m, deg, tahmin in [("Knowledge score — Model A", "model_A", ols_A + ols_ortak, "beta"),
                               ("Knowledge score — Model B", "model_B", ols_B + ols_ortak, "beta")]:
    blok_karsilastir("Table S1 (birincil)", e1, baslik, m, deg, tahmin, bicim=iki_hucre, sutunlar=slice(1, 3))
    blok_karsilastir("Table S1 (alternatif)", e1, baslik, m + "_esnek", deg, tahmin, bicim=iki_hucre, sutunlar=slice(3, 5))
blok_karsilastir("Table S1 (birincil)", e1, "Requested LTBI screening", "firth",
                 [(firth_etiket[k], k) for k in firth_bir], "OR", bicim=iki_hucre, sutunlar=slice(1, 3))
blok_karsilastir("Table S1 (alternatif)", e1, "Requested LTBI screening", "firth_esnek",
                 [(firth_etiket[k], k) for k in ["tb_olgusu_var", "nefrolog", "bilgi_skoru_esnek", "bariyer"]], "OR",
                 bicim=iki_hucre, sutunlar=slice(3, 5))
dipnot = " ".join(p.text for p in Document(tablo_klasoru / "Supplementary_Table_S1.docx").paragraphs)
beklenen_cumle = (f"{int(R['coklu|hepsi_n'])} of {int(R['coklu|yanitlanan_madde_n']):,} item responses "
                  f"({R['coklu|hepsi_yuzde']:.1f}%)")
karsilastir("Table S1", "dipnot çoklu işaretleme, hepsi", str(beklenen_cumle in dipnot), "True")
karsilastir("Table S1", "dipnot D1 TST ve IGRA birlikte",
            str(f"In {int(R['coklu|d1_tst_igra_n'])} of these, TST and IGRA were marked together" in dipnot), "True")
beklenen_cumle = (f"remaining {int(R['coklu|madde_yaniti_n'])} responses "
                  f"({100 * R['coklu|madde_yaniti_n'] / R['coklu|yanitlanan_madde_n']:.1f}%)")
karsilastir("Table S1", "dipnot kalan çoklu işaretleme", str(beklenen_cumle in dipnot), "True")
karsilastir("Table S1", "çoklu işaretleme toplamı",
            str(int(R["coklu|hepsi_n"]) == int(R["coklu|madde_yaniti_n"]) + int(R["coklu|d1_tst_igra_n"])), "True")
beklenen_cumle = f"{int(R['esnek|bilgi_skoru_degisen_n'])} of {int(R['esnek|bilgi_skoru_payda'])} participants"
karsilastir("Table S1", "dipnot skoru değişen", str(beklenen_cumle in dipnot), "True")

# Supplementary Table S2: duyarlılık analizleri
e2 = satirlar_oku(tablo_oku("Supplementary_Table_S2"))
dipnot = " ".join(p.text for p in Document(tablo_klasoru / "Supplementary_Table_S2.docx").paragraphs)
karsilastir("Table S2", "dipnot ünite büyüklüğünü bilmeyenler",
            str(f"{int(R['firth|n'] - R['D5_unite_buyuklugu|n'])} participants who did not know the number of patients"
                in dipnot), "True")
firth_bloklari = [
    ("Primary model", "firth", firth_bir),
    ("A. ", "D1_tb_bilmiyorum_haric", firth_bir),
    ("B. ", "D2_tb_uc_kategori", ["tb_evet", "tb_bilmiyorum", "nefrolog", "bilgi_skoru", "bariyer"]),
    ("C. ", "D4_bariyersiz", ["tb_olgusu_var", "nefrolog", "bilgi_skoru"]),
    ("D. ", "D5_unite_buyuklugu", firth_bir + ["buyuk_unite"]),
    ("E. ", "D6_transplant", firth_bir + ["transplant_rutin"]),
]
for baslik, m, deg in firth_bloklari:
    blok_karsilastir("Table S2", e2, baslik, m, [(firth_etiket[k], k) for k in deg], "OR", baslikta=n_olay(m))
blok_karsilastir("Table S2", e2, "F. ", "D3_model_A_protokol_uc_kategori", ols_A + ols_ortak3, "beta",
                 baslikta=f"n = {int(R['D3_model_A_protokol_uc_kategori|n'])}")
blok_karsilastir("Table S2", e2, "G. ", "D3_model_B_protokol_uc_kategori", ols_B + ols_ortak3, "beta",
                 baslikta=f"n = {int(R['D3_model_B_protokol_uc_kategori|n'])}")

# Supplementary Table S3: bariyer maddeleri
e3 = satirlar_oku(tablo_oku("Supplementary_Table_S3"))
for m in ["G1", "G2", "G3a", "G3b", "G4", "G5", "G7"]:
    satir = [s for s in e3 if s[0].startswith(m + ".")][0]
    beklenen = [ort_ss(R[f"bariyer_madde|{m}|isteyen"], R[f"bariyer_madde|{m}|isteyen_ss"]),
                ort_ss(R[f"bariyer_madde|{m}|istemeyen"], R[f"bariyer_madde|{m}|istemeyen_ss"]),
                p3(R[f"bariyer_madde|{m}|p"]), p3(R[f"bariyer_madde|{m}|q"])]
    karsilastir("Table S3", m, " | ".join(satir[1:]), " | ".join(beklenen))
istemeyen_n = int(R["tarama_istemis|payda"] - R["tarama_istemis|n"])
karsilastir("Table S3", "başlık n", " | ".join(e3[0][1:3]).replace("\n", " "),
            f"Requested (n = {int(R['tarama_istemis|n'])}) | Did not request (n = {istemeyen_n})")

tablo_defteri = pd.DataFrame(tablo_satirlari)


# ---------------------------------------------------------------
# kaydetme ve özet
# ---------------------------------------------------------------
with pd.ExcelWriter(veri_klasoru / "sayi_defteri.xlsx") as yazici:
    defter.to_excel(yazici, sheet_name="sayilar", index=False)
    tablo_defteri.to_excel(yazici, sheet_name="tablo_hucreleri", index=False)
    pd.DataFrame({"R_karsiligi_olmayan_anahtar": karsiligi_olmayan}).to_excel(yazici, sheet_name="karsilastirilmayanlar", index=False)

print("sayılar:", (defter["durum"] == "uyuyor").sum(), "/", len(defter), "uyuyor")
print("tablo hücreleri:", (tablo_defteri["durum"] == "uyuyor").sum(), "/", len(tablo_defteri), "uyuyor")
print("python defterinde olup R tekrarında karşılığı olmayan sayı:", len(karsiligi_olmayan),
      "(liste: sayi_defteri.xlsx, karsilastirilmayanlar sayfası)")
sorunlu_sayi = defter[defter["durum"] != "uyuyor"]
sorunlu_tablo = tablo_defteri[tablo_defteri["durum"] != "uyuyor"]
if len(sorunlu_sayi) + len(sorunlu_tablo) > 0:
    print("\nUYMAYANLAR:")
    if len(sorunlu_sayi):
        print(sorunlu_sayi.to_string())
    if len(sorunlu_tablo):
        print(sorunlu_tablo.to_string())
    sys.exit(1)
