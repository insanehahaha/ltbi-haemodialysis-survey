# bagimsiz_tekrar.R
# R 4.3.3, ek paket kullanılmıyor (yalnızca temel R)
#
# bu dosya analizin bağımsız tekrarıdır: ham anket verisinden başlar, python kodlarından hiçbir şey okumaz
# puanlama, skorlar, karşılaştırmalar ve modeller burada ayrı bir kodla yeniden hesaplanır
# 06_kontrol.py python sonuçlarını bu dosyanın çıktısındaki değerlerle karşılaştırır
#
#   doğrusal modeller: lm ile, HC3 standart hata elle hesaplanıyor
#   Firth lojistik regresyon: paket kullanılmadan, cezalı olabilirlik elle yazıldı
#     katsayılar düzeltilmiş skor denkleminin Newton adımlarıyla çözümü
#     güven aralıkları profil cezalı olabilirlik, p değerleri cezalı olabilirlik oranı testi
#
# kullanım (depo kök klasöründen):
#   Rscript çıktılar/kodlar/bagimsiz_tekrar.R
#   Linux'ta yerel ayar UTF-8 olmalı:  LC_ALL=C.UTF-8 Rscript çıktılar/kodlar/bagimsiz_tekrar.R
# çıktı: çıktılar/veri/bagimsiz_tekrar_R.tsv  (anahtar, değer)

if (!isTRUE(l10n_info()[["UTF-8"]])) stop("UTF-8 yerel ayar gerekli (Linux: LC_ALL=C.UTF-8 Rscript ...)")
args <- commandArgs(trailingOnly = FALSE)
dosya <- sub("--file=", "", args[grep("--file=", args)])
kok <- normalizePath(file.path(dirname(dosya), "..", ".."))
ham_yol <- file.path(kok, "Hemodiyaliz Ünitelerinde TB_LTBI Yönetimi_ Farkındalık–Bilgi–Uygulama Anketi.csv",
                     "Hemodiyaliz Ünitelerinde TB", "LTBI Yönetimi_ Farkındalık–Bilgi–Uygulama Anketi.csv")
ham <- read.csv(ham_yol, check.names = FALSE, encoding = "UTF-8", stringsAsFactors = FALSE, na.strings = c("", "NA"))
ham <- ham[, names(ham) != "Timestamp"]
names(ham) <- trimws(sub("\\..*$", "", names(ham)))
N <- nrow(ham)

sonuc <- list()
yaz <- function(anahtar, deger) sonuc[[anahtar]] <<- as.numeric(deger)

# ---------------------------------------------------------------
# yardımcılar
# ---------------------------------------------------------------
ayir <- function(x) if (is.na(x)) NULL else trimws(strsplit(x, ";(?! )", perl = TRUE)[[1]])
tek <- function(x, coklu = NA) { s <- ayir(x); if (is.null(s)) NA else if (length(s) == 1) s else coklu }

anahtar <- c(D1 = "Her ikisi", D2 = "Her ikisi de LTBI lehine destek", D3 = "Doğru", D4 = "Transplant adayları",
             D5 = "Kısa süreli rifamisin", D6 = "Rifamisinlerin ilaç etkileşimleri", D7 = "Yanlış",
             D8 = "Yanlış tanı/direnç", D9 = "Maske/izolasyon", D10 = "Doğru",
             E1 = "Aktif TB açısından", E2 = "LTBI tedavisi seçenekleri")

puanla <- function(soru, x, esnek = FALSE) {
  s <- ayir(x)
  if (is.null(s)) return(NA)
  dogru <- any(startsWith(s, anahtar[[soru]]))
  if (soru == "D1" && all(c("TST", "IGRA") %in% s) && !any(c("Bilmiyorum", "Hiçbiri") %in% s)) return(1)
  if (length(s) == 1) return(as.numeric(dogru))
  if (esnek && length(s) == 2) return(as.numeric(dogru))
  0
}
bilgi <- paste0("D", 1:10); senaryo <- c("E1", "E2")
K <- sapply(c(bilgi, senaryo), function(q) sapply(ham[[q]], function(x) puanla(q, x)))          # katı (birincil)
E <- sapply(c(bilgi, senaryo), function(q) sapply(ham[[q]], function(x) puanla(q, x, TRUE)))    # esnek
BLM <- sapply(c(bilgi, senaryo), function(q) sapply(ham[[q]], function(x) { s <- ayir(x); if (is.null(s)) NA else as.numeric(identical(s, "Bilmiyorum")) }))
COK <- sapply(c(bilgi, senaryo), function(q) sapply(ham[[q]], function(x) {
  s <- ayir(x); if (is.null(s)) return(NA)
  if (q == "D1" && all(c("TST", "IGRA") %in% s) && !any(c("Bilmiyorum", "Hiçbiri") %in% s)) return(0)
  as.numeric(length(s) > 1) }))

toplam <- function(M, sutunlar) { t <- rowSums(M[, sutunlar, drop = FALSE]); t }   # eksik varsa NA kalır
d <- data.frame(bilgi_skoru = toplam(K, bilgi), bilgi_skoru_esnek = toplam(E, bilgi),
                senaryo_skoru = toplam(K, senaryo), senaryo_skoru_esnek = toplam(E, senaryo))

d$brans <- sapply(ham$A1, tek)
d$hd <- sapply(ham$A3, tek)
d$hd3 <- ifelse(d$hd %in% c("<1", "1-3"), "≤3", d$hd)
mt <- sapply(ham$A4, function(x) tek(x, "Özel Hastane"))
d$merkez4 <- c("Üniversite Hastanesi" = "Üniversite", "Eğitim-araştırma Hastanesi" = "Eğitim-Araştırma",
               "Devlet Hastanesi" = "Devlet", "Özel Hastane" = "Özel", "Özel Diyaliz Merkezi" = "Özel")[mt]
d$merkez3 <- ifelse(d$merkez4 %in% c("Üniversite", "Eğitim-Araştırma"), "Akademik", d$merkez4)
hs <- sapply(ham$A5, tek); hs[hs == "Bilmiyorum"] <- NA; d$hasta <- hs
d$egitim <- sapply(ham$A7, tek)
d$tb <- sapply(ham$B1, tek)
d$transplant <- sapply(ham$B3, tek)
d$protokol <- sapply(ham$B5, tek)
f1 <- sapply(ham$F1, tek)
d$tarama <- c("0" = 0, "1-5" = 1, "6-19" = 1, "20-50" = 1, ">50" = 1)[f1]

lik <- c("C1", "C2", "C3", "C4", "C5", "C6", "G1", "G2", "G3a", "G3b", "G4", "G5", "G6", "G7", "G8")
L <- sapply(lik, function(m) suppressWarnings(as.numeric(ham[[m]])))
ort_tam <- function(M, enaz) { r <- rowMeans(M, na.rm = TRUE); r[rowSums(!is.na(M)) < enaz] <- NA; r }
d$farkindalik <- ort_tam(L[, c("C1", "C2", "C3")], 3)
d$ozyeterlik <- ort_tam(L[, c("C4", "C5", "C6")], 3)
BM <- cbind(6 - L[, "G1"], L[, "G2"], L[, "G3a"], L[, "G3b"], L[, "G4"], 6 - L[, "G5"], L[, "G7"])
d$bariyer <- ort_tam(BM, 6)

d$nefrolog <- as.numeric(d$brans == "Nefroloji")
d$egitim_var <- as.numeric(!is.na(d$egitim) & d$egitim == "Evet")
d$tb_var <- as.numeric(!is.na(d$tb) & d$tb == "Evet")
d$transplant_rutin <- as.numeric(!is.na(d$transplant) & d$transplant == "Evet, rutin")
d$protokol_var <- ifelse(is.na(d$protokol), NA, as.numeric(d$protokol == "Evet"))
d$buyuk_unite <- c("<50" = 0, "50-100" = 0, "101-200" = 1, ">200" = 1)[d$hasta]

# ---------------------------------------------------------------
# katılımcılar, maddeler, skorlar
# ---------------------------------------------------------------
yaz("toplam_katilimci", N)
for (b in c("Nefroloji", "İç hastalıkları", "Pratisyen hekim")) yaz(paste0("T1|brans|", b, "|n"), sum(d$brans == b))
for (m in c("Üniversite", "Eğitim-Araştırma", "Devlet", "Özel")) yaz(paste0("T1|merkez_4grup|", m, "|n"), sum(d$merkez4 == m, na.rm = TRUE))
yaz("T1|tb_olgusu|Evet|n", sum(d$tb == "Evet", na.rm = TRUE))
yaz("T1|tb_olgusu|Bilmiyorum|n", sum(d$tb == "Bilmiyorum", na.rm = TRUE))
yaz("T1|yazili_protokol|Evet|n", sum(d$protokol == "Evet", na.rm = TRUE))
yaz("T1|yazili_protokol|Bilmiyorum|n", sum(d$protokol == "Bilmiyorum", na.rm = TRUE))
yaz("T1|egitim|Evet|n", sum(d$egitim == "Evet", na.rm = TRUE))
yaz("T1|hd_deneyimi|>10|n", sum(d$hd == ">10", na.rm = TRUE))
yaz("T1|transplant_degerlendirme|Evet, rutin|n", sum(d$transplant == "Evet, rutin", na.rm = TRUE))
ct <- table(d$brans, d$merkez3)
yaz("cramer_v_brans_merkez", sqrt(suppressWarnings(chisq.test(ct, correct = FALSE))$statistic / (sum(ct) * (min(dim(ct)) - 1))))

brans_sira <- c("Nefroloji", "İç hastalıkları", "Pratisyen hekim")
for (q in c(bilgi, senaryo)) {
  v <- K[, q]
  yaz(paste0("T2|", q, "|dogru_yuzde"), 100 * mean(v, na.rm = TRUE))
  yaz(paste0("T2|", q, "|bilmiyorum_yuzde"), 100 * sum(BLM[, q], na.rm = TRUE) / sum(!is.na(v)))
  yaz(paste0("T2|", q, "|dogru_n"), sum(v, na.rm = TRUE)); yaz(paste0("T2|", q, "|bilmiyorum_n"), sum(BLM[, q], na.rm = TRUE))
  for (b in brans_sira) { yaz(paste0("T2|", q, "|dogru_yuzde|", b), 100 * mean(v[d$brans == b], na.rm = TRUE))
    yaz(paste0("T2|", q, "|dogru_n|", b), sum(v[d$brans == b], na.rm = TRUE)) }
  tb2 <- table(factor(d$brans, brans_sira), factor(v, c(0, 1)))
  bek <- suppressWarnings(chisq.test(tb2, correct = FALSE))$expected
  yaz(paste0("T2|", q, "|fisher_kullanildi"), any(bek < 5))
  p <- if (any(bek < 5)) fisher.test(tb2)$p.value else chisq.test(tb2, correct = FALSE)$p.value
  yaz(paste0("T2|", q, "|brans_p"), p)
}

ozet <- function(ad, x) {
  x <- x[!is.na(x)]
  yaz(paste0("skor|", ad, "|n"), length(x)); yaz(paste0("skor|", ad, "|ortalama"), mean(x)); yaz(paste0("skor|", ad, "|ss"), sd(x))
  yaz(paste0("skor|", ad, "|ortanca"), median(x)); yaz(paste0("skor|", ad, "|q1"), quantile(x, 0.25, type = 7)); yaz(paste0("skor|", ad, "|q3"), quantile(x, 0.75, type = 7))
}
ozet("bilgi_skoru", d$bilgi_skoru); ozet("bilgi_skoru_esnek", d$bilgi_skoru_esnek)
ozet("senaryo_skoru", d$senaryo_skoru); ozet("senaryo_skoru_esnek", d$senaryo_skoru_esnek)
ozet("farkindalik", d$farkindalik); ozet("ozyeterlik", d$ozyeterlik); ozet("bariyer", d$bariyer)
ozet("bilmiyorum_sayisi", rowSums(BLM[, bilgi]))

tam <- K[complete.cases(K[, bilgi]), bilgi]
pm <- colMeans(tam); tp <- rowSums(tam); k <- 10
yaz("kr20", k / (k - 1) * (1 - sum(pm * (1 - pm)) / (var(tp) * (length(tp) - 1) / length(tp))))
alfa <- function(M) { M <- M[complete.cases(M), ]; k <- ncol(M); k / (k - 1) * (1 - sum(apply(M, 2, var)) / var(rowSums(M))) }
yaz("alfa|farkindalik", alfa(L[, c("C1", "C2", "C3")])); yaz("alfa|ozyeterlik", alfa(L[, c("C4", "C5", "C6")])); yaz("alfa|bariyer", alfa(BM))

yaz("coklu|katilimci_n", sum(rowSums(COK == 1, na.rm = TRUE) > 0))
yaz("coklu|madde_yaniti_n", sum(COK == 1, na.rm = TRUE)); yaz("coklu|yanitlanan_madde_n", sum(!is.na(COK)))
secenek_sayisi <- sapply(c(bilgi, senaryo), function(q) sapply(ham[[q]], function(x) length(ayir(x))))
yaz("coklu|hepsi_n", sum(secenek_sayisi > 1))
yaz("coklu|hepsi_yuzde", 100 * sum(secenek_sayisi > 1) / sum(secenek_sayisi > 0))
yaz("coklu|d1_tst_igra_n", sum(secenek_sayisi[, "D1"] > 1 & COK[, "D1"] == 0, na.rm = TRUE))
fark <- d$bilgi_skoru_esnek - d$bilgi_skoru
yaz("esnek|bilgi_skoru_degisen_n", sum(fark != 0, na.rm = TRUE)); yaz("esnek|bilgi_skoru_payda", sum(!is.na(fark)))
tam_i <- complete.cases(K[, bilgi])
yaz("yanlislarin_bilmiyorum_yuzdesi", 100 * sum(BLM[tam_i, bilgi]) / sum(1 - K[tam_i, bilgi]))
tekyanit <- function(q) sapply(ham[[q]], function(x) { s <- ayir(x); if (is.null(s)) NA else if (length(s) == 1) s else "Multiple" })
d5 <- tekyanit("D5"); d6 <- tekyanit("D6")
yaz("D5_18ay_inh_yuzde", 100 * mean(d5 == "Sadece 18 ay izoniazid standarttır", na.rm = TRUE))
yaz("D5_tedavi_verilmez_yuzde", 100 * mean(d5 == "Hiç tedavi verilmez", na.rm = TRUE))
yaz("D6_bobrek_tek_basina_yuzde", 100 * mean(d6 == "İlacın böbrekten atılmaması", na.rm = TRUE))

# ---------------------------------------------------------------
# grup karşılaştırmaları
# ---------------------------------------------------------------
mw <- function(x, y) suppressWarnings(wilcox.test(x, y, exact = FALSE, correct = TRUE))$p.value
for (g in list(list("brans", d$brans, brans_sira), list("merkez_4grup", d$merkez4, c("Üniversite", "Eğitim-Araştırma", "Devlet", "Özel")))) {
  ad <- g[[1]]; gr <- g[[2]]; sira <- g[[3]]
  for (s in sira) { x <- d$bilgi_skoru[gr == s]; x <- x[!is.na(x)]
    yaz(paste0("bilgi|", ad, "|", s, "|ortalama"), mean(x)); yaz(paste0("bilgi|", ad, "|", s, "|ss"), sd(x)) }
  yaz(paste0("bilgi|", ad, "|kruskal_p"), kruskal.test(d$bilgi_skoru ~ factor(gr))$p.value)
  cf <- combn(sira, 2)
  for (i in seq_len(ncol(cf))) {
    p <- mw(na.omit(d$bilgi_skoru[gr == cf[1, i]]), na.omit(d$bilgi_skoru[gr == cf[2, i]]))
    yaz(paste0("bilgi|", ad, "|", cf[1, i], " vs ", cf[2, i], "|bonferroni_p"), min(1, p * ncol(cf)))
  }
}
yaz("senaryo|brans|kruskal_p", kruskal.test(d$senaryo_skoru ~ factor(d$brans))$p.value)
for (s in brans_sira) { x <- na.omit(d$senaryo_skoru[d$brans == s])
  yaz(paste0("senaryo|brans|", s, "|ortalama"), mean(x)); yaz(paste0("senaryo|brans|", s, "|ss"), sd(x)) }
yaz("tb_olgusu|bilgi_skoru|p", mw(na.omit(d$bilgi_skoru[d$tb == "Evet"]), na.omit(d$bilgi_skoru[d$tb == "Hayır"])))

yaz("tarama_istemis|n", sum(d$tarama, na.rm = TRUE)); yaz("tarama_istemis|payda", sum(!is.na(d$tarama)))
yaz("tarama|haric_hatirlamiyor_n", sum(f1 == "Hatırlamıyorum", na.rm = TRUE)); yaz("tarama|haric_tek_yanit_yok_n", sum(is.na(f1)))
yaz("firth|eksik_bilgi_skoru_n", sum(!is.na(d$tarama) & is.na(d$bilgi_skoru))); yaz("firth|eksik_bariyer_n", sum(!is.na(d$tarama) & is.na(d$bariyer)))
yaz("T1|hasta_sayisi|bilmiyorum_n", sum(sapply(ham$A5, tek) == "Bilmiyorum", na.rm = TRUE))
for (s in brans_sira) { yaz(paste0("skor_n|bilgi_skoru|", s), sum(!is.na(d$bilgi_skoru[d$brans == s]))); yaz(paste0("skor_n|senaryo_skoru|", s), sum(!is.na(d$senaryo_skoru[d$brans == s]))) }
yaz("T3|tarama_sayisi|0|yuzde", 100 * mean(f1 == "0", na.rm = TRUE))
f2 <- lapply(ham$F2, ayir)
f2y <- function(sec) 100 * mean(sapply(f2[!sapply(f2, is.null)], function(l) sec %in% l))
yaz("T3|F2_transplant|yuzde", f2y("Transplant adayı / immünsüpresyon planı")); yaz("T3|F2_rutin|yuzde", f2y("Rutin olarak tüm hastalar"))
yaz("T3|F2_unitede_olgu|yuzde", f2y("Ünitede aktif TB olgusu görülmesi")); yaz("T3|F2_temas|yuzde", f2y("TB temas öyküsü"))
for (g in list(list("tb_olgusu", d$tb), list("yazili_protokol", d$protokol))) {
  for (s in c("Evet", "Hayır", "Bilmiyorum")) { a <- d$tarama[g[[2]] == s]; a <- a[!is.na(a)]
    yaz(paste0("tarama|", g[[1]], "|", s, "|n"), sum(a)); yaz(paste0("tarama|", g[[1]], "|", s, "|payda"), length(a)); yaz(paste0("tarama|", g[[1]], "|", s, "|yuzde"), 100 * mean(a)) }
  tb3 <- table(factor(g[[2]], c("Evet", "Hayır", "Bilmiyorum")), factor(d$tarama, c(0, 1)))
  bek <- suppressWarnings(chisq.test(tb3, correct = FALSE))$expected
  yaz(paste0("tarama|", g[[1]], "|uc_grup_p"), if (any(bek < 5)) fisher.test(tb3)$p.value else chisq.test(tb3, correct = FALSE)$p.value)
  yaz(paste0("tarama|", g[[1]], "|evet_hayir_fisher_p"), fisher.test(tb3[1:2, ])$p.value)
}
for (m in c("C1", "C3", "C5", "G1", "G5", "G6", "G7", "G8")) {
  yaz(paste0("likert|", m, "|katiliyor_yuzde"), 100 * mean(L[, m] >= 4, na.rm = TRUE)); yaz(paste0("likert|", m, "|katilmiyor_yuzde"), 100 * mean(L[, m] <= 2, na.rm = TRUE)) }
bp <- sapply(c("G1", "G2", "G3a", "G3b", "G4", "G5", "G7"), function(m) mw(na.omit(L[d$tarama == 1, m]), na.omit(L[d$tarama == 0, m])))
bq <- p.adjust(bp, "BH")
for (m in names(bp)) { yaz(paste0("bariyer_madde|", m, "|p"), bp[[m]]); yaz(paste0("bariyer_madde|", m, "|q"), bq[[m]])
  yaz(paste0("bariyer_madde|", m, "|isteyen"), mean(L[d$tarama == 1, m], na.rm = TRUE)); yaz(paste0("bariyer_madde|", m, "|istemeyen"), mean(L[d$tarama == 0, m], na.rm = TRUE))
  yaz(paste0("bariyer_madde|", m, "|isteyen_ss"), sd(L[d$tarama == 1, m], na.rm = TRUE)); yaz(paste0("bariyer_madde|", m, "|istemeyen_ss"), sd(L[d$tarama == 0, m], na.rm = TRUE)) }

# ---------------------------------------------------------------
# doğrusal modeller, HC3 elle
# ---------------------------------------------------------------
d$brans_f <- relevel(factor(d$brans), "Nefroloji"); d$merkez_f <- relevel(factor(d$merkez3), "Akademik")
d$hd_f <- relevel(factor(d$hd3), ">10"); d$protokol_f <- relevel(factor(d$protokol), "Hayır")
tamv <- d[complete.cases(d[, c("bilgi_skoru", "bilgi_skoru_esnek", "brans", "merkez3", "hd3", "egitim_var", "protokol_var", "transplant_rutin")]), ]
ols <- function(ad, formul, adlar) {
  m <- lm(formul, data = tamv); X <- model.matrix(m); e <- resid(m)
  XtXi <- solve(crossprod(X)); h <- rowSums((X %*% XtXi) * X)
  V <- XtXi %*% crossprod(X * (e / (1 - h))) %*% XtXi
  se <- sqrt(diag(V)); b <- coef(m); sd_ <- m$df.residual; t <- b / se
  yaz(paste0(ad, "|n"), nrow(X)); yaz(paste0(ad, "|r2"), summary(m)$r.squared)
  for (i in seq_along(adlar)) { j <- which(names(b) == names(adlar)[i]); a <- adlar[[i]]
    yaz(paste0(ad, "|", a, "|beta"), b[j]); yaz(paste0(ad, "|", a, "|ga_alt"), b[j] - qt(0.975, sd_) * se[j])
    yaz(paste0(ad, "|", a, "|ga_ust"), b[j] + qt(0.975, sd_) * se[j]); yaz(paste0(ad, "|", a, "|p"), 2 * pt(-abs(t[j]), sd_)) }
}
ortak <- c("hd_f≤3" = "≤3", "hd_f4-10" = "4-10", egitim_var = "egitim_var", protokol_var = "protokol_var", transplant_rutin = "transplant_rutin")
A <- c("brans_fİç hastalıkları" = "İç hastalıkları", "brans_fPratisyen hekim" = "Pratisyen hekim")
B <- c("merkez_fDevlet" = "Devlet", "merkez_fÖzel" = "Özel")
ols("model_A", bilgi_skoru ~ brans_f + hd_f + egitim_var + protokol_var + transplant_rutin, c(A, ortak))
ols("model_B", bilgi_skoru ~ merkez_f + hd_f + egitim_var + protokol_var + transplant_rutin, c(B, ortak))
ols("model_A_esnek", bilgi_skoru_esnek ~ brans_f + hd_f + egitim_var + protokol_var + transplant_rutin, c(A, ortak))
ols("model_B_esnek", bilgi_skoru_esnek ~ merkez_f + hd_f + egitim_var + protokol_var + transplant_rutin, c(B, ortak))
ortak3 <- c("hd_f≤3" = "≤3", "hd_f4-10" = "4-10", egitim_var = "egitim_var", "protokol_fEvet" = "protokol: Evet",
            "protokol_fBilmiyorum" = "protokol: Bilmiyorum", transplant_rutin = "transplant_rutin")
ols("D3_model_A_protokol_uc_kategori", bilgi_skoru ~ brans_f + hd_f + egitim_var + protokol_f + transplant_rutin, c(A, ortak3))
ols("D3_model_B_protokol_uc_kategori", bilgi_skoru ~ merkez_f + hd_f + egitim_var + protokol_f + transplant_rutin, c(B, ortak3))

# ---------------------------------------------------------------
# Firth lojistik regresyon, elle
# ---------------------------------------------------------------
pll <- function(b, X, y) { eta <- drop(X %*% b); p <- plogis(eta); W <- p * (1 - p)
  sum(y * eta - log1p(exp(eta))) + 0.5 * as.numeric(determinant(crossprod(X * sqrt(W)), logarithm = TRUE)$modulus) }
enb <- function(X, y, sabit = NULL) {
  k <- ncol(X); b <- rep(0, k); serbest <- if (is.null(sabit)) 1:k else setdiff(1:k, sabit[1])
  if (!is.null(sabit)) b[sabit[1]] <- sabit[2]
  for (it in 1:1000) {
    p <- plogis(drop(X %*% b)); W <- p * (1 - p); I <- crossprod(X * sqrt(W)); Ii <- solve(I)
    h <- W * rowSums((X %*% Ii) * X); U <- crossprod(X, y - p + h * (0.5 - p))
    adim <- solve(I[serbest, serbest, drop = FALSE], U[serbest]); eski <- pll(b, X, y); c_ <- 1
    repeat { yeni <- b; yeni[serbest] <- yeni[serbest] + c_ * adim
      if (pll(yeni, X, y) >= eski - 1e-12 || c_ < 1e-6) break; c_ <- c_ / 2 }
    b <- yeni; if (max(abs(c_ * adim)) < 1e-10) break
  }
  list(b = b, ll = pll(b, X, y))
}
firth <- function(ad, veri, sutunlar, adlar = sutunlar) {
  v <- veri[complete.cases(veri[, c("tarama", sutunlar)]), ]
  X <- cbind(as.matrix(v[, sutunlar]), 1); y <- v$tarama; tamm <- enb(X, y); kritik <- qchisq(0.95, 1) / 2
  yaz(paste0(ad, "|n"), length(y)); yaz(paste0(ad, "|olay"), sum(y))
  for (j in seq_along(sutunlar)) {
    p <- pchisq(2 * (tamm$ll - enb(X, y, c(j, 0))$ll), 1, lower.tail = FALSE)
    g <- function(deger) enb(X, y, c(j, deger))$ll - (tamm$ll - kritik)
    sinir <- function(yon) { a <- 0.05; while (g(tamm$b[j] + yon * a) > 0) a <- a * 1.5
      uniroot(g, sort(c(tamm$b[j], tamm$b[j] + yon * a)), tol = 1e-10)$root }
    yaz(paste0(ad, "|", adlar[j], "|OR"), exp(tamm$b[j])); yaz(paste0(ad, "|", adlar[j], "|ga_alt"), exp(sinir(-1)))
    yaz(paste0(ad, "|", adlar[j], "|ga_ust"), exp(sinir(1))); yaz(paste0(ad, "|", adlar[j], "|p"), p)
  }
}
d$tb_evet <- as.numeric(!is.na(d$tb) & d$tb == "Evet"); d$tb_bilmiyorum <- as.numeric(!is.na(d$tb) & d$tb == "Bilmiyorum")
bir <- c("tb_var", "nefrolog", "bilgi_skoru", "bariyer"); bir_ad <- c("tb_olgusu_var", "nefrolog", "bilgi_skoru", "bariyer")
bv <- d[complete.cases(d[, c("tarama", bir)]), ]
firth("firth", d, bir, bir_ad)
firth("firth_esnek", d, c("tb_var", "nefrolog", "bilgi_skoru_esnek", "bariyer"), c("tb_olgusu_var", "nefrolog", "bilgi_skoru_esnek", "bariyer"))
firth("D1_tb_bilmiyorum_haric", bv[bv$tb != "Bilmiyorum", ], bir, bir_ad)
firth("D2_tb_uc_kategori", bv, c("tb_evet", "tb_bilmiyorum", "nefrolog", "bilgi_skoru", "bariyer"))
firth("D4_bariyersiz", bv, c("tb_var", "nefrolog", "bilgi_skoru"), c("tb_olgusu_var", "nefrolog", "bilgi_skoru"))
firth("D5_unite_buyuklugu", bv, c(bir, "buyuk_unite"), c(bir_ad, "buyuk_unite"))
firth("D6_transplant", bv, c(bir, "transplant_rutin"), c(bir_ad, "transplant_rutin"))

# ---------------------------------------------------------------
# kaydetme
# ---------------------------------------------------------------
cikti <- data.frame(anahtar = names(sonuc), deger = sprintf("%.10g", unlist(sonuc)))
write.table(cikti, file.path(kok, "çıktılar", "veri", "bagimsiz_tekrar_R.tsv"), sep = "\t", quote = FALSE, row.names = FALSE, fileEncoding = "UTF-8")
cat("bağımsız tekrar tamamlandı,", nrow(cikti), "değer yazıldı\n")
