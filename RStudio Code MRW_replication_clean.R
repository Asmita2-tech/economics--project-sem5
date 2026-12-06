# Replication of Mankiw, Romer and Weil (1992) - Group 2
# Part A: original 1960-85 data. Part B: new 1980-2019 data (PWT 10.01 + WDI).
# Put the two Excel files in the Downloads folder, then click Source.

# Settings: change DATA_DIR if your files are somewhere else
DATA_DIR <- Sys.getenv("MRW_DATA_DIR", "C:/Users/anuja/Downloads")
OUT_DIR  <- file.path(DATA_DIR, "MRW_output")

PWT_FILE <- file.path(DATA_DIR, "pwt1001.xlsx")
WDI_FILE <- file.path(DATA_DIR, "P_Data_Extract_From_World_Development_Indicators.xlsx")

# Years and the g+delta assumption
START_YEAR <- 1980
END_GDP    <- 2019
G_PLUS_DELTA <- 0.05 # g + delta, assumed 0.05 exactly as in MRW

# TRUE = n and SCHOOL also use 1980-2019 (same years as GDP)
ALIGN_TO_PWT <- TRUE
END_WDI <- if (ALIGN_TO_PWT) END_GDP else 2020

# TRUE puts country codes on Figure I
LABEL_POINTS <- FALSE

# Load packages
for (p in c("readxl", "openxlsx")) {
  if (!requireNamespace(p, quietly = TRUE)) install.packages(p)
}
library(readxl)
library(openxlsx)

if (!dir.exists(OUT_DIR)) dir.create(OUT_DIR, recursive = TRUE)
options(stringsAsFactors = FALSE, width = 140)

# Original 1960-85 data (paper appendix)
master_csv <- '
number,country,countrycode,N,I,O,gdp60,gdp85,gdpgrowth,popgrowth,iy,school
1,Algeria,DZA,1,1,0,2485.0,4371.0,4.8,2.6,24.1,4.5
2,Angola,AGO,1,0,0,1588.0,1171.0,0.8,2.1,5.8,1.8
3,Benin,BEN,1,0,0,1116.0,1071.0,2.2,2.4,10.8,1.8
4,Botswana,BWA,1,1,0,959.0,3671.0,8.6,3.2,28.3,2.9
5,Burkina Faso,BFA,1,0,0,529.0,857.0,2.9,0.9,12.7,0.4
6,Burundi,BDI,1,0,0,755.0,663.0,1.2,1.7,5.1,0.4
7,Cameroon,CMR,1,1,0,889.0,2190.0,5.7,2.1,12.8,3.4
8,Central Afr. Rep.,CAF,1,0,0,838.0,789.0,1.5,1.7,10.5,1.4
9,Chad,TCD,1,0,0,908.0,462.0,-0.9,1.9,6.9,0.4
10,"Congo, Peop. Rep.",COG,1,0,0,1009.0,2624.0,6.2,2.4,28.8,3.8
11,Egypt,EGY,1,0,0,907.0,2160.0,6.0,2.5,16.3,7.0
12,Ethiopia,ETH,1,1,0,533.0,608.0,2.8,2.3,5.4,1.1
13,Gabon,GAB,0,0,0,1307.0,5350.0,7.0,1.4,22.1,2.6
14,"Gambia, The",GMB,0,0,0,799.0,,3.6,,18.1,1.5
15,Ghana,GHA,1,0,0,1009.0,727.0,1.0,2.3,9.1,4.7
16,Guinea,GIN,0,0,0,746.0,869.0,2.2,1.6,10.9,
17,Ivory Coast,CIV,1,1,0,1386.0,1704.0,5.1,4.3,12.4,2.3
18,Kenya,KEN,1,1,0,944.0,1329.0,4.8,3.4,17.4,2.4
19,Lesotho,LSO,0,0,0,431.0,1483.0,6.8,1.9,12.6,2.0
20,Liberia,LBR,1,0,0,863.0,944.0,3.3,3.0,21.5,2.5
21,Madagascar,MDG,1,1,0,1194.0,975.0,1.4,2.2,7.1,2.6
22,Malawi,MWI,1,1,0,455.0,823.0,4.8,2.4,13.2,0.6
23,Mali,MLI,1,1,0,737.0,710.0,2.1,2.2,7.3,1.0
24,Mauritania,MRT,1,0,0,777.0,1038.0,3.3,2.2,25.6,1.0
25,Mauritius,MUS,1,0,0,1973.0,2967.0,4.2,2.6,17.1,7.3
26,Morocco,MAR,1,1,0,1030.0,2348.0,5.8,2.5,8.3,3.6
27,Mozambique,MOZ,1,0,0,1420.0,1035.0,1.4,2.7,6.1,0.7
28,Niger,NER,1,0,0,539.0,841.0,4.4,2.6,10.3,0.5
29,Nigeria,NGA,1,1,0,1055.0,1186.0,2.8,2.4,12.0,2.3
30,Rwanda,RWA,1,0,0,460.0,696.0,4.5,2.8,7.9,0.4
31,Senegal,SEN,1,1,0,1392.0,1450.0,2.5,2.3,9.6,1.7
32,Sierra Leone,SLE,1,0,0,511.0,805.0,3.4,1.6,10.9,1.7
33,Somalia,SOM,1,0,0,901.0,657.0,1.8,3.1,13.8,1.1
34,S. Africa,ZAF,1,1,0,4768.0,7064.0,3.9,2.3,21.6,3.0
35,Sudan,SDN,1,0,0,1254.0,1038.0,1.8,2.6,13.2,2.0
36,Swaziland,SWZ,0,0,0,817.0,,7.2,,17.7,3.7
37,Tanzania,TZA,1,1,0,383.0,710.0,5.3,2.9,18.0,0.5
38,Togo,TGO,1,0,0,777.0,978.0,3.4,2.5,15.5,2.9
39,Tunisia,TUN,1,1,0,1623.0,3661.0,5.6,2.4,13.8,4.3
40,Uganda,UGA,1,0,0,601.0,667.0,3.5,3.1,4.1,1.1
41,Zaire,COD,1,0,0,594.0,412.0,0.9,2.4,6.5,3.6
42,Zambia,ZMB,1,1,0,1410.0,1217.0,2.1,2.7,31.7,2.4
43,Zimbabwe,ZWE,1,1,0,1187.0,2107.0,5.1,2.8,21.1,4.4
44,Afghanistan,AFG,0,0,0,1224.0,,1.6,,6.9,0.9
45,Bahrain,BHR,0,0,0,,,,,30.0,12.1
46,Bangladesh,BGD,1,1,0,846.0,1221.0,4.0,2.6,6.8,3.2
47,Burma,MMR,1,1,0,517.0,1031.0,4.5,1.7,11.4,3.5
48,Hong Kong,HKG,1,1,0,3085.0,13372.0,8.9,3.0,19.9,7.2
49,India,IND,1,1,0,978.0,1339.0,3.6,2.4,16.8,5.1
50,Iran,IRN,0,0,0,3606.0,7400.0,6.3,3.4,18.4,6.5
51,Iraq,IRQ,0,0,0,4916.0,5626.0,3.8,3.2,16.2,7.4
52,Israel,ISR,1,1,0,4802.0,10450.0,5.9,2.8,28.5,9.5
53,Japan,JPN,1,1,1,3493.0,13893.0,6.8,1.2,36.0,10.9
54,Jordan,JOR,1,1,0,2183.0,4312.0,5.4,2.7,17.6,10.8
55,"Korea, Rep. of",KOR,1,1,0,1285.0,4775.0,7.9,2.7,22.3,10.2
56,Kuwait,KWT,0,0,0,77881.0,25635.0,2.4,6.8,9.5,9.6
57,Malaysia,MYS,1,1,0,2154.0,5788.0,7.1,3.2,23.2,7.3
58,Nepal,NPL,1,0,0,833.0,974.0,2.6,2.0,5.9,2.3
59,Oman,OMN,0,0,0,,15584.0,,3.3,15.6,2.7
60,Pakistan,PAK,1,1,0,1077.0,2175.0,5.8,3.0,12.2,3.0
61,Philippines,PHL,1,1,0,1668.0,2430.0,4.5,3.0,14.9,10.6
62,Saudi Arabia,SAU,0,0,0,6731.0,11057.0,6.1,4.1,12.8,3.1
63,Singapore,SGP,1,1,0,2793.0,14678.0,9.2,2.6,32.2,9.0
64,Sri Lanka,LKA,1,1,0,1794.0,2482.0,3.7,2.4,14.8,8.3
65,Syrian Arab Rep.,SYR,1,1,0,2382.0,6042.0,6.7,3.0,15.9,8.8
66,Taiwan,TWN,0,0,0,,,8.0,,20.7,
67,Thailand,THA,1,1,0,1308.0,3220.0,6.7,3.1,18.0,4.4
68,U. Arab Emirates,ARE,0,0,0,,18513.0,,,26.5,
69,Yemen,YEM,0,0,0,,1918.0,,2.5,17.2,0.6
70,Austria,AUT,1,1,1,5939.0,13327.0,3.6,0.4,23.4,8.0
71,Belgium,BEL,1,1,1,6789.0,14290.0,3.5,0.5,23.4,9.3
72,Cyprus,CYP,0,0,0,2948.0,,5.2,,31.2,8.2
73,Denmark,DNK,1,1,1,8551.0,16491.0,3.2,0.6,26.6,10.7
74,Finland,FIN,1,1,1,6527.0,13779.0,3.7,0.7,36.9,11.5
75,France,FRA,1,1,1,7215.0,15027.0,3.9,1.0,26.2,8.9
76,"Germany, Fed. Rep.",DEU,1,1,1,7695.0,15297.0,3.3,0.5,28.5,8.4
77,Greece,GRC,1,1,1,2257.0,6868.0,5.1,0.7,29.3,7.9
78,Iceland,ISL,0,0,0,8091.0,,3.9,,29.0,10.2
79,Ireland,IRL,1,1,1,4411.0,8675.0,3.8,1.1,25.9,11.4
80,Italy,ITA,1,1,1,4913.0,11082.0,3.8,0.6,24.9,7.1
81,Luxembourg,LUX,0,0,0,9015.0,,2.8,,26.9,5.0
82,Malta,MLT,0,0,0,2293.0,,6.0,,30.9,7.1
83,Netherlands,NLD,1,1,1,7689.0,13177.0,3.6,1.4,25.8,10.7
84,Norway,NOR,1,1,1,7938.0,19723.0,4.3,0.7,29.1,10.0
85,Portugal,PRT,1,1,1,2272.0,5827.0,4.4,0.6,22.5,5.8
86,Spain,ESP,1,1,1,3766.0,9903.0,4.9,1.0,17.7,8.0
87,Sweden,SWE,1,1,1,7802.0,15237.0,3.1,0.4,24.5,7.9
88,Switzerland,CHE,1,1,1,10308.0,15881.0,2.5,0.8,29.7,4.8
89,Turkey,TUR,1,1,1,2274.0,4444.0,5.2,2.5,20.2,5.5
90,United Kingdom,GBR,1,1,1,7634.0,13331.0,2.5,0.3,18.4,8.9
91,Barbados,BRB,0,0,0,3165.0,,4.8,,19.5,12.1
92,Canada,CAN,1,1,1,10286.0,17935.0,4.2,2.0,23.3,10.6
93,Costa Rica,CRI,1,1,0,3360.0,4492.0,4.7,3.5,14.7,7.0
94,Dominican Rep.,DOM,1,1,0,1939.0,3308.0,5.1,2.9,17.1,5.8
95,El Salvador,SLV,1,1,0,2042.0,1997.0,3.3,3.3,8.0,3.9
96,Guatemala,GTM,1,1,0,2481.0,3034.0,3.9,3.1,8.8,2.4
97,Haiti,HTI,1,1,0,1096.0,1237.0,1.8,1.3,7.1,1.9
98,Honduras,HND,1,1,0,1430.0,1822.0,4.0,3.1,13.8,3.7
99,Jamaica,JAM,1,1,0,2726.0,3080.0,2.1,1.6,20.6,11.2
100,Mexico,MEX,1,1,0,4229.0,7380.0,5.5,3.3,19.5,6.6
101,Nicaragua,NIC,1,1,0,3195.0,3978.0,4.1,3.3,14.5,5.8
102,Panama,PAN,1,1,0,2423.0,5021.0,5.9,3.0,26.1,11.6
103,Trinidad & Tobago,TTO,1,1,0,9253.0,11285.0,2.7,1.9,20.4,8.8
104,United States,USA,1,1,1,12362.0,18988.0,3.2,1.5,21.1,11.9
105,Argentina,ARG,1,1,0,4852.0,5533.0,2.1,1.5,25.3,5.0
106,Bolivia,BOL,1,1,0,1618.0,2055.0,3.3,2.4,13.3,4.9
107,Brazil,BRA,1,1,0,1842.0,5563.0,7.3,2.9,23.2,4.7
108,Chile,CHL,1,1,0,5189.0,5533.0,2.6,2.3,29.7,7.7
109,Colombia,COL,1,1,0,2672.0,4405.0,5.0,3.0,18.0,6.1
110,Ecuador,ECU,1,1,0,2198.0,4504.0,5.7,2.8,24.4,7.2
111,Guyana,GUY,0,0,0,2761.0,,1.1,,32.4,11.7
112,Paraguay,PRY,1,1,0,1951.0,3914.0,5.5,2.7,11.7,4.4
113,Peru,PER,1,1,0,3310.0,3775.0,3.5,2.9,12.0,8.0
114,Surinam,SUR,0,0,0,3226.0,,4.5,,19.4,8.1
115,Uruguay,URY,1,1,0,5119.0,5495.0,0.9,0.6,11.8,7.0
116,Venezuela,VEN,1,1,0,10367.0,6336.0,1.9,3.8,11.4,7.0
117,Australia,AUS,1,1,1,8440.0,13409.0,3.8,2.0,31.5,9.8
118,Fiji,FJI,0,0,0,3634.0,,4.2,,20.6,8.1
119,Indonesia,IDN,1,1,0,879.0,2159.0,5.5,1.9,13.9,4.1
120,New Zealand,NZL,1,1,1,9523.0,12308.0,2.7,1.7,22.5,11.9
121,Papua New Guinea,PNG,1,0,0,1781.0,2544.0,3.5,2.1,16.2,1.5
'
master <- read.csv(text = master_csv, na.strings = c("", "NA"), strip.white = TRUE)
stopifnot(nrow(master) == 121,
          sum(master$N) == 98, sum(master$I) == 75, sum(master$O) == 22)
cat("Master list loaded: ", nrow(master), "countries |",
    "Non-oil =", sum(master$N), "| Intermediate =", sum(master$I),
    "| OECD =", sum(master$O), "\n")

# 1960-85 dataset
T_A <- 25

dataA <- data.frame(
  countrycode = master$countrycode, country = master$country,
  N = master$N, I = master$I, O = master$O,
  y0 = master$gdp60, y1 = master$gdp85,
  n = master$popgrowth / 100,
  s = master$iy / 100,
  school = master$school / 100
)

# 1980-2020 dataset: read PWT and WDI
cat("\nReading PWT (this takes a few seconds) ...\n")
pwt <- as.data.frame(read_excel(PWT_FILE, sheet = "Data"))
pwt <- pwt[, c("countrycode", "year", "rgdpna", "csh_i")]
pwt <- pwt[pwt$year >= START_YEAR & pwt$year <= 2020, ]

cat("Reading WDI ...\n")
wdi <- as.data.frame(read_excel(WDI_FILE, sheet = "Data", na = c("..", "")))
wdi <- wdi[!is.na(wdi[["Series Code"]]) & !is.na(wdi[["Country Code"]]), ]

# WDI wide to long
year_cols <- grep("^[0-9]{4} \\[YR[0-9]{4}\\]$", names(wdi), value = TRUE)
wdi_long <- do.call(rbind, lapply(year_cols, function(cn) {
  data.frame(countrycode = wdi[["Country Code"]],
             series      = wdi[["Series Code"]],
             year        = as.integer(substr(cn, 1, 4)),
             value       = suppressWarnings(as.numeric(wdi[[cn]])))
}))

# Rename the WDI series
wdi_series <- c("SP.POP.1564.TO"    = "pop_wa",
                "SP.POP.TOTL"       = "pop_total",
                "SP.POP.1564.TO.ZS" = "share_1564",
                "SP.POP.1519.FE.5Y" = "fe_1519",
                "SP.POP.1519.MA.5Y" = "ma_1519",
                "SE.SEC.ENRR"       = "enrr_sec")

# Merge everything into one country-year panel
panel <- merge(master[, c("countrycode", "country", "N", "I", "O")],
               data.frame(year = START_YEAR:2020), by = NULL)
panel <- merge(panel, pwt, by = c("countrycode", "year"), all.x = TRUE)
for (sc in names(wdi_series)) {
  sub <- wdi_long[wdi_long$series == sc, c("countrycode", "year", "value")]
  names(sub)[3] <- wdi_series[[sc]]
  panel <- merge(panel, sub, by = c("countrycode", "year"), all.x = TRUE)
}
panel$ord <- match(panel$countrycode, master$countrycode)
panel <- panel[order(panel$ord, panel$year), ]
panel$ord <- NULL

# GDP per working-age person and SCHOOL for each year
panel$gdp_per_wa <- panel$rgdpna * 1e6 / panel$pop_wa

panel$school_t <- (panel$enrr_sec / 100) *
                  (((panel$fe_1519 + panel$ma_1519) / 2) / panel$share_1564)

# One row per country: start/end GDP, n, investment share, SCHOOL
T_B <- END_GDP - START_YEAR
T_n <- END_WDI - START_YEAR

avg_or_na <- function(x) if (all(is.na(x))) NA_real_ else mean(x, na.rm = TRUE)

cs_rows <- lapply(master$countrycode, function(cc) {
  g  <- panel[panel$countrycode == cc, ]
  at <- function(v, yr) { z <- g[[v]][g$year == yr]; if (length(z) == 0) NA_real_ else z }
  L0 <- at("pop_wa", START_YEAR); L1 <- at("pop_wa", END_GDP); L1n <- at("pop_wa", END_WDI)
  win_gdp <- g$year >= START_YEAR & g$year <= END_GDP
  win_wdi <- g$year >= START_YEAR & g$year <= END_WDI
  data.frame(
    countrycode = cc,
    rgdpna_start = at("rgdpna", START_YEAR), rgdpna_end = at("rgdpna", END_GDP),
    L_start = L0, L_end = L1,
    y0 = at("gdp_per_wa", START_YEAR),  y1 = at("gdp_per_wa", END_GDP),
    n  = (log(L1n) - log(L0)) / T_n,
    s  = avg_or_na(g$csh_i[win_gdp]),
    school = avg_or_na(g$school_t[win_wdi]),
    n_years_s = sum(!is.na(g$csh_i[win_gdp])),
    n_years_school = sum(!is.na(g$school_t[win_wdi]))
  )
})
dataB <- merge(master[, c("countrycode", "country", "N", "I", "O")],
               do.call(rbind, cs_rows), by = "countrycode", sort = FALSE)
dataB <- dataB[match(master$countrycode, dataB$countrycode), ]

# Keep only countries with complete data
need <- c("y0", "y1", "n", "s", "school")
dataB$complete <- complete.cases(dataB[, need]) & dataB$s > 0 & dataB$school > 0 &
                  (dataB$n + G_PLUS_DELTA) > 0
dataB$missing_vars <- apply(dataB[, need], 1, function(r) paste(need[is.na(r)], collapse = ", "))

cat("\n1980-", END_GDP, " dataset: ", sum(dataB$complete), " of ", nrow(dataB),
    " master countries have complete data.\n", sep = "")
cat("Samples after dropping countries with missing data:  Non-oil =",
    sum(dataB$complete & dataB$N == 1), "| Intermediate =", sum(dataB$complete & dataB$I == 1),
    "| OECD =", sum(dataB$complete & dataB$O == 1), "\n")
if (any(!dataB$complete & dataB$N == 1)) {
  d <- dataB[!dataB$complete & dataB$N == 1, ]
  cat("Dropped from the Non-oil sample (missing data):",
      paste0(d$country, " [", d$missing_vars, "]", collapse = "; "), "\n")
}

# Logs used in the regressions
make_logs <- function(d, keep_complete = FALSE) {
  d$ly0 <- log(d$y0)
  d$ly1 <- log(d$y1)
  d$dy  <- d$ly1 - d$ly0
  d$ls  <- log(d$s)
  d$ln  <- log(d$n + G_PLUS_DELTA)
  d$lh  <- log(d$school)
  d$ls_ln <- d$ls - d$ln
  d$lh_ln <- d$lh - d$ln
  d
}
dA <- make_logs(dataA)
dB <- make_logs(dataB[dataB$complete, ])

# Helper functions (delta method, F-test p-value)
delta <- function(f, b, V) {
  grad <- numeric(length(b))
  for (i in seq_along(b)) {
    h <- 1e-6 * max(1, abs(b[i])); bp <- b; bm <- b
    bp[i] <- b[i] + h; bm[i] <- b[i] - h
    grad[i] <- (f(bp) - f(bm)) / (2 * h)
  }
  c(est = unname(f(b)), se = sqrt(as.numeric(t(grad) %*% V %*% grad)))
}
ftest_p <- function(restricted, unrestricted) anova(restricted, unrestricted)[2, "Pr(>F)"]

grab <- function(fit, prefix, names_map) {
  cf <- coef(fit); se <- sqrt(diag(vcov(fit))); out <- list()
  for (nm in names(names_map)) {
    out[[paste0(prefix, names_map[[nm]])]]         <- unname(cf[nm])
    out[[paste0(prefix, names_map[[nm]], "_se")]]  <- unname(se[nm])
  }
  out[[paste0(prefix, "adj")]] <- summary(fit)$adj.r.squared
  out[[paste0(prefix, "see")]] <- summary(fit)$sigma
  out
}
lambda_fun <- function(Tyrs, nm = "ly0") function(b) -log(1 + b[nm]) / Tyrs

# Regressions for Tables I to VI (one sample at a time)
tab1_run <- function(d) {
  u <- lm(ly1 ~ ls + ln, data = d)
  r <- lm(ly1 ~ ls_ln,   data = d)
  out <- c(grab(u, "u_", c("(Intercept)" = "c", ls = "b1", ln = "b2")),
           grab(r, "r_", c("(Intercept)" = "c", ls_ln = "b1")))
  out$p <- ftest_p(r, u)
  a <- delta(function(b) b["ls_ln"] / (1 + b["ls_ln"]), coef(r), vcov(r))
  out$alpha <- a["est"]; out$alpha_se <- a["se"]; out$nobs <- nobs(u); out
}
tab2_run <- function(d) {
  u <- lm(ly1 ~ ls + ln + lh, data = d)
  r <- lm(ly1 ~ ls_ln + lh_ln, data = d)
  out <- c(grab(u, "u_", c("(Intercept)" = "c", ls = "b1", ln = "b2", lh = "b3")),
           grab(r, "r_", c("(Intercept)" = "c", ls_ln = "b1", lh_ln = "b2")))
  out$p <- ftest_p(r, u)
  den <- function(b) 1 + b["ls_ln"] + b["lh_ln"]
  a <- delta(function(b) b["ls_ln"] / den(b), coef(r), vcov(r))
  be <- delta(function(b) b["lh_ln"] / den(b), coef(r), vcov(r))
  out$alpha <- a["est"]; out$alpha_se <- a["se"]
  out$beta <- be["est"]; out$beta_se <- be["se"]; out$nobs <- nobs(u); out
}
tab3_run <- function(d, Tyrs) {
  m <- lm(dy ~ ly0, data = d)
  out <- grab(m, "", c("(Intercept)" = "c", ly0 = "b1"))
  l <- delta(lambda_fun(Tyrs), coef(m), vcov(m))
  out$lambda <- l["est"]; out$lambda_se <- l["se"]; out$nobs <- nobs(m); out
}
tab4_run <- function(d, Tyrs) {
  m <- lm(dy ~ ly0 + ls + ln, data = d)
  out <- grab(m, "", c("(Intercept)" = "c", ly0 = "b1", ls = "b2", ln = "b3"))
  l <- delta(lambda_fun(Tyrs), coef(m), vcov(m))
  out$lambda <- l["est"]; out$lambda_se <- l["se"]; out$nobs <- nobs(m); out
}
tab5_run <- function(d, Tyrs) {
  m <- lm(dy ~ ly0 + ls + ln + lh, data = d)
  out <- grab(m, "", c("(Intercept)" = "c", ly0 = "b1", ls = "b2", ln = "b3", lh = "b4"))
  l <- delta(lambda_fun(Tyrs), coef(m), vcov(m))
  out$lambda <- l["est"]; out$lambda_se <- l["se"]; out$nobs <- nobs(m); out
}
tab6_run <- function(d, Tyrs) {
  u <- lm(dy ~ ly0 + ls + ln + lh, data = d)
  r <- lm(dy ~ ly0 + ls_ln + lh_ln, data = d)
  out <- grab(r, "", c("(Intercept)" = "c", ly0 = "b1", ls_ln = "b2", lh_ln = "b3"))
  out$p <- ftest_p(r, u)
  l  <- delta(lambda_fun(Tyrs), coef(r), vcov(r))
  denom <- function(b) -b["ly0"] + b["ls_ln"] + b["lh_ln"]
  a  <- delta(function(b) b["ls_ln"] / denom(b), coef(r), vcov(r))
  be <- delta(function(b) b["lh_ln"] / denom(b), coef(r), vcov(r))
  out$lambda <- l["est"]; out$lambda_se <- l["se"]
  out$alpha <- a["est"];  out$alpha_se <- a["se"]
  out$beta <- be["est"];  out$beta_se <- be["se"]; out$nobs <- nobs(r); out
}

# Lay the results out like the paper
sample_flags <- c("Non-oil" = "N", "Intermediate" = "I", "OECD" = "O")

fmt  <- function(x, d) if (is.null(x) || is.na(x)) "" else formatC(x, format = "f", digits = d)
fmts <- function(x, d) if (is.null(x) || is.na(x)) "" else paste0("(", formatC(x, format = "f", digits = d), ")")

assemble <- function(res, spec) {
  rows <- lapply(spec, function(sp) {
    if (is.null(sp$est)) return(matrix(c(sp$label, rep("", length(res))), nrow = 1))
    est <- sapply(res, function(r) fmt(r[[sp$est]], sp$d))
    r1  <- matrix(c(sp$label, est), nrow = 1)
    if (is.null(sp$se)) return(r1)
    se  <- sapply(res, function(r) fmts(r[[sp$se]], sp$d))
    rbind(r1, c("", se))
  })
  m <- do.call(rbind, rows)
  df <- as.data.frame(m); names(df) <- c("", names(res)); df
}
R <- function(label, est = NULL, se = NULL, d = 2) list(label = label, est = est, se = se, d = d)

# Row layout of each table
spec1 <- list(
  R("Dependent variable: ln(Y_end/L_end)"),
  R("CONSTANT", "u_c", "u_c_se"),
  R("ln(I/GDP)", "u_b1", "u_b1_se"),
  R("ln(n+g+delta)", "u_b2", "u_b2_se"),
  R("Adjusted R-squared", "u_adj"), R("s.e.e.", "u_see"),
  R("Restricted regression:"),
  R("CONSTANT", "r_c", "r_c_se"),
  R("ln(I/GDP) - ln(n+g+delta)", "r_b1", "r_b1_se"),
  R("Adjusted R-squared", "r_adj"), R("s.e.e.", "r_see"),
  R("Test of restriction: p-value", "p"),
  R("Implied alpha", "alpha", "alpha_se"),
  R("Observations", "nobs", d = 0))
spec2 <- list(
  R("Dependent variable: ln(Y_end/L_end)"),
  R("CONSTANT", "u_c", "u_c_se"),
  R("ln(I/GDP)", "u_b1", "u_b1_se"),
  R("ln(n+g+delta)", "u_b2", "u_b2_se"),
  R("ln(SCHOOL)", "u_b3", "u_b3_se"),
  R("Adjusted R-squared", "u_adj"), R("s.e.e.", "u_see"),
  R("Restricted regression:"),
  R("CONSTANT", "r_c", "r_c_se"),
  R("ln(I/GDP) - ln(n+g+delta)", "r_b1", "r_b1_se"),
  R("ln(SCHOOL) - ln(n+g+delta)", "r_b2", "r_b2_se"),
  R("Adjusted R-squared", "r_adj"), R("s.e.e.", "r_see"),
  R("Test of restriction: p-value", "p"),
  R("Implied alpha", "alpha", "alpha_se"),
  R("Implied beta", "beta", "beta_se"),
  R("Observations", "nobs", d = 0))
spec3 <- list(
  R("Dependent variable: ln(Y_end/L_end) - ln(Y_start/L_start)"),
  R("CONSTANT", "c", "c_se", 3),
  R("ln(Y_start/L_start)", "b1", "b1_se", 4),
  R("Adjusted R-squared", "adj"), R("s.e.e.", "see"),
  R("Implied lambda", "lambda", "lambda_se", 5),
  R("Observations", "nobs", d = 0))
spec4 <- list(
  R("Dependent variable: ln(Y_end/L_end) - ln(Y_start/L_start)"),
  R("CONSTANT", "c", "c_se", 3),
  R("ln(Y_start/L_start)", "b1", "b1_se", 3),
  R("ln(I/GDP)", "b2", "b2_se", 3),
  R("ln(n+g+delta)", "b3", "b3_se", 3),
  R("Adjusted R-squared", "adj"), R("s.e.e.", "see"),
  R("Implied lambda", "lambda", "lambda_se", 5),
  R("Observations", "nobs", d = 0))
spec5 <- list(
  R("Dependent variable: ln(Y_end/L_end) - ln(Y_start/L_start)"),
  R("CONSTANT", "c", "c_se", 3),
  R("ln(Y_start/L_start)", "b1", "b1_se", 3),
  R("ln(I/GDP)", "b2", "b2_se", 3),
  R("ln(n+g+delta)", "b3", "b3_se", 3),
  R("ln(SCHOOL)", "b4", "b4_se", 3),
  R("Adjusted R-squared", "adj"), R("s.e.e.", "see"),
  R("Implied lambda", "lambda", "lambda_se", 5),
  R("Observations", "nobs", d = 0))
spec6 <- list(
  R("Dependent variable: ln(Y_end/L_end) - ln(Y_start/L_start)"),
  R("CONSTANT", "c", "c_se", 3),
  R("ln(Y_start/L_start)", "b1", "b1_se", 3),
  R("ln(I/GDP) - ln(n+g+delta)", "b2", "b2_se", 3),
  R("ln(SCHOOL) - ln(n+g+delta)", "b3", "b3_se", 3),
  R("Adjusted R-squared", "adj"), R("s.e.e.", "see"),
  R("Test of restriction: p-value", "p"),
  R("Implied lambda", "lambda", "lambda_se", 5),
  R("Implied alpha", "alpha", "alpha_se"),
  R("Implied beta", "beta", "beta_se"),
  R("Observations", "nobs", d = 0))

# Run all tables for one dataset
run_all <- function(d, Tyrs) {
  by_sample <- function(fun, ...) {
    out <- lapply(sample_flags, function(fl) fun(d[d[[fl]] == 1, ], ...))
    names(out) <- names(sample_flags); out
  }
  res <- list(T1 = by_sample(tab1_run), T2 = by_sample(tab2_run),
              T3 = by_sample(tab3_run, Tyrs), T4 = by_sample(tab4_run, Tyrs),
              T5 = by_sample(tab5_run, Tyrs), T6 = by_sample(tab6_run, Tyrs))
  tabs <- list(
    "Table I - Textbook Solow model"                 = assemble(res$T1, spec1),
    "Table II - Augmented Solow model"               = assemble(res$T2, spec2),
    "Table III - Unconditional convergence"          = assemble(res$T3, spec3),
    "Table IV - Conditional convergence"             = assemble(res$T4, spec4),
    "Table V - Conditional convergence + SCHOOL"     = assemble(res$T5, spec5),
    "Table VI - Conditional convergence, restricted" = assemble(res$T6, spec6))
  list(res = res, tabs = tabs)
}

outA <- run_all(dA, T_A)
outB <- run_all(dB, T_B)

# Compare 1960-85 results with the paper
published <- list(
  list("T1", "u_b1",   c(1.42, 1.31, 0.50)),   list("T1", "u_b2", c(-1.97, -2.01, -0.76)),
  list("T1", "u_adj",  c(0.59, 0.59, 0.01)),   list("T1", "r_b1", c(1.48, 1.43, 0.56)),
  list("T1", "p",      c(0.38, 0.26, 0.79)),   list("T1", "alpha", c(0.60, 0.59, 0.36)),
  list("T2", "u_b1",   c(0.69, 0.70, 0.28)),   list("T2", "u_b2", c(-1.73, -1.50, -1.07)),
  list("T2", "u_b3",   c(0.66, 0.73, 0.76)),   list("T2", "u_adj", c(0.78, 0.77, 0.24)),
  list("T2", "p",      c(0.41, 0.89, 0.97)),   list("T2", "alpha", c(0.31, 0.29, 0.14)),
  list("T2", "beta",   c(0.28, 0.30, 0.37)),
  list("T3", "b1",     c(0.0943, -0.00423, -0.341)), list("T3", "lambda", c(-0.00360, 0.00017, 0.0167)),
  list("T4", "b1",     c(-0.141, -0.228, -0.351)),   list("T4", "b2", c(0.647, 0.644, 0.392)),
  list("T4", "lambda", c(0.00606, 0.0104, 0.0173)),
  list("T5", "b1",     c(-0.289, -0.366, -0.398)),   list("T5", "b4", c(0.233, 0.271, 0.223)),
  list("T5", "lambda", c(0.0137, 0.0182, 0.0203)),
  list("T6", "b1",     c(-0.299, -0.372, -0.402)),   list("T6", "p", c(0.40, 0.42, 0.47)),
  list("T6", "lambda", c(0.0142, 0.0186, 0.0206)),
  list("T6", "alpha",  c(0.48, 0.44, 0.38)),         list("T6", "beta", c(0.23, 0.23, 0.23)))
check <- do.call(rbind, lapply(published, function(p) {
  mine <- sapply(outA$res[[p[[1]]]], function(r) as.numeric(r[[p[[2]]]]))
  data.frame(table = p[[1]], statistic = p[[2]], sample = names(sample_flags),
             paper = p[[3]], replicated = round(mine, 4), diff = round(mine - p[[3]], 4))
}))
rownames(check) <- NULL
check$ok <- abs(check$diff) <= ifelse(check$statistic == "p", 0.05, 0.02) |
            (check$statistic %in% c("lambda") & abs(check$diff) <= 0.0006)

# Figure I
figure1 <- function(d, Tyrs, file, period_label) {
  d <- d[d$I == 1, ]
  d$growth <- d$dy / Tyrs
  xlab <- paste0("Log output per working-age adult: ", sub("-.*", "", period_label))
  panel_plot <- function(x, y, main, xl, yl, labs) {
    fit <- lm(y ~ x); b <- summary(fit)$coefficients["x", ]
    plot(x, y, pch = 1, cex = 0.9, main = main, xlab = xl, ylab = yl, las = 1, cex.main = 1.0)
    abline(h = 0, col = "grey85"); abline(fit, lwd = 2)
    if (LABEL_POINTS) text(x, y, labs, cex = 0.45, pos = 3, col = "grey35")
    legend("topright", bty = "n", cex = 0.85,
           legend = sprintf("slope = %.4f (s.e. %.4f)", b[1], b[2]))
  }
  png(file, width = 2000, height = 3300, res = 300)
  par(mfrow = c(3, 1), mar = c(4.2, 4.6, 3, 1))
  panel_plot(d$ly0, d$growth, paste0("A. Unconditional (Intermediate sample, ", period_label, ")"),
             xlab, "Average annual growth rate", d$countrycode)
  yB <- resid(lm(growth ~ ls + ln, data = d)); xB <- resid(lm(ly0 ~ ls + ln, data = d))
  panel_plot(xB, yB, "B. Conditional on saving and population growth",
             "Log output per working-age adult (partialled out)",
             "Growth rate (partialled out)", d$countrycode)
  yC <- resid(lm(growth ~ ls + ln + lh, data = d)); xC <- resid(lm(ly0 ~ ls + ln + lh, data = d))
  panel_plot(xC, yC, "C. Conditional on saving, population growth and human capital",
             "Log output per working-age adult (partialled out)",
             "Growth rate (partialled out)", d$countrycode)
  dev.off()
  invisible(NULL)
}
figure1(dA, T_A, file.path(OUT_DIR, "Figure_I_1960_1985.png"), "1960-1985")
figure1(dB, T_B, file.path(OUT_DIR, paste0("Figure_I_1980_", END_GDP, ".png")),
        paste0("1980-", END_GDP))

# Print and save tables
period_B <- paste0("1980-", END_GDP)
cat("\n\n################  1960-1985 (replication of the paper)  ################\n")
for (nm in names(outA$tabs)) { cat("\n", nm, "  [1960-1985]\n", sep = ""); print(outA$tabs[[nm]], row.names = FALSE, right = FALSE) }
cat("\n\n################  ", period_B, " (new data: PWT 10.01 + WDI)  ################\n", sep = "")
for (nm in names(outB$tabs)) { cat("\n", nm, "  [", period_B, "]\n", sep = ""); print(outB$tabs[[nm]], row.names = FALSE, right = FALSE) }
cat("\n\n################  CHECK: replicated vs published (1960-1985)  ################\n")
print(check, row.names = FALSE)
cat("\n", sum(check$ok), " of ", nrow(check), " checked statistics are within tolerance of the paper.\n", sep = "")

wb <- createWorkbook()
hs <- createStyle(textDecoration = "bold", border = "bottom", fgFill = "#D9E1F2")
for (i in seq_along(outA$tabs)) {
  a <- outA$tabs[[i]]; b <- outB$tabs[[i]]
  combo <- cbind(a, " " = "", b[, -1])
  names(combo)[1] <- "Variable"
  names(combo)[2:4] <- paste("1960-1985:", names(a)[-1])
  names(combo)[6:8] <- paste0(period_B, ": ", names(b)[-1])
  nm <- paste0("Table ", c("I", "II", "III", "IV", "V", "VI")[i])
  addWorksheet(wb, nm); writeData(wb, nm, combo, headerStyle = hs)
  setColWidths(wb, nm, cols = 1:8, widths = c(52, rep(16, 3), 3, rep(16, 3)))
  freezePane(wb, nm, firstRow = TRUE, firstCol = TRUE)
}
addWorksheet(wb, "Check vs paper"); writeData(wb, "Check vs paper", check, headerStyle = hs)
saveWorkbook(wb, file.path(OUT_DIR, "MRW_regression_tables.xlsx"), overwrite = TRUE)

txt <- capture.output({
  cat("MRW (1992) replication - tables\n")
  for (nm in names(outA$tabs)) { cat("\n", nm, " [1960-1985]\n", sep = ""); print(outA$tabs[[nm]], row.names = FALSE, right = FALSE) }
  for (nm in names(outB$tabs)) { cat("\n", nm, " [", period_B, "]\n", sep = ""); print(outB$tabs[[nm]], row.names = FALSE, right = FALSE) }
  cat("\nCheck vs paper\n"); print(check, row.names = FALSE)
})
writeLines(txt, file.path(OUT_DIR, "MRW_tables.txt"))

# Save the final dataset to Excel
cs_out <- dataB
cs_out$ln_n_g_delta <- log(cs_out$n + G_PLUS_DELTA)
cs_out$growth_annual <- (log(cs_out$y1) - log(cs_out$y0)) / T_B
names(cs_out)[names(cs_out) == "y0"] <- paste0("gdp_per_wa_", START_YEAR)
names(cs_out)[names(cs_out) == "y1"] <- paste0("gdp_per_wa_", END_GDP)
names(cs_out)[names(cs_out) == "n"]  <- "n_workingage_growth"
names(cs_out)[names(cs_out) == "s"]  <- "s_invest_share_GDP"
names(cs_out)[names(cs_out) == "school"] <- "SCHOOL"
cs_out$in_final_sample <- ifelse(cs_out$complete, 1, 0)
cs_out$complete <- NULL

panel_out <- panel
names(panel_out) <- c("countrycode", "year", "country", "N_nonoil", "I_intermediate", "O_oecd",
                      "rgdpna_mil2017USD", "csh_i", "pop_total", "pop_15_64", "share_15_64_pct",
                      "female_15_19_pct", "male_15_19_pct", "enrol_secondary_gross_pct",
                      "gdp_per_working_age_2017USD", "SCHOOL_t")
panel_out <- panel_out[, c("countrycode", "country", "year", "N_nonoil", "I_intermediate", "O_oecd",
                           "rgdpna_mil2017USD", "csh_i", "pop_total", "pop_15_64", "share_15_64_pct",
                           "female_15_19_pct", "male_15_19_pct", "enrol_secondary_gross_pct",
                           "gdp_per_working_age_2017USD", "SCHOOL_t")]

readme <- data.frame(Item = c(
  "Purpose", "Sources", "Country list", "Sample period",
  "GDP per working-age person", "n", "I/GDP", "SCHOOL", "g + delta",
  "Sheets", "Limitations"),
  Description = c(
  "Dataset for the replication of Mankiw, Romer and Weil (1992) with newer data (Group 2).",
  "Penn World Table 10.01 (rgdpna, csh_i); World Bank WDI (SP.POP.1564.TO, SP.POP.1564.TO.ZS, SP.POP.1519.FE.5Y, SP.POP.1519.MA.5Y, SE.SEC.ENRR, SP.POP.TOTL).",
  "The 121 countries of the MRW Appendix (pp. 434-436), mapped to current ISO codes. N / I / O flags are the paper's original sample flags.",
  paste0("PWT 10.01 ends in 2019, so GDP and investment cover ", START_YEAR, "-", END_GDP,
         ". WDI covers 1980-2020 (the panel sheet keeps 2020). Cross-section uses ",
         START_YEAR, "-", END_GDP, " for GDP/investment and ", START_YEAR, "-", END_WDI, " for n and SCHOOL."),
  "rgdpna (millions of 2017 US$) x 1,000,000 / population aged 15-64 (SP.POP.1564.TO) of the same year.",
  paste0("Average annual log growth of the 15-64 population: (ln L_", END_WDI, " - ln L_", START_YEAR, ") / ", T_n, ". Decimal, not percent."),
  "Arithmetic mean of csh_i (investment share of GDP) over the sample years. Fraction, not percent.",
  "SCHOOL_t = (SE.SEC.ENRR/100) x [((FE15-19 + MA15-19)/2) / (share of pop aged 15-64)], averaged over the available years. Fraction, not percent.",
  "0.05, as in MRW.",
  "CrossSection = one row per country used in the regressions; Panel_1980_2020 = merged country-year data; Appendix_1960_1985 = paper's original data.",
  "SCHOOL uses gross secondary enrolment (can exceed 100%) and a population-share proxy, unlike MRW's measure; PWT/WDI country coverage differs from 1985 (e.g. Somalia, Papua New Guinea and Afghanistan are not in PWT 10.01); some countries have few enrolment observations."))

ds <- createWorkbook()
for (sh in list(list("README", readme), list(paste0("CrossSection_1980_", END_GDP), cs_out),
                list("Panel_1980_2020", panel_out), list("Appendix_1960_1985", master))) {
  addWorksheet(ds, sh[[1]]); writeData(ds, sh[[1]], sh[[2]], headerStyle = hs)
  freezePane(ds, sh[[1]], firstRow = TRUE)
  setColWidths(ds, sh[[1]], cols = seq_len(ncol(sh[[2]])), widths = "auto")
}
setColWidths(ds, "README", cols = 1:2, widths = c(28, 140))
saveWorkbook(ds, file.path(OUT_DIR, "MRW_dataset_1980_2020.xlsx"), overwrite = TRUE)
write.csv(cs_out,    file.path(OUT_DIR, paste0("MRW_crosssection_1980_", END_GDP, ".csv")), row.names = FALSE)
write.csv(panel_out, file.path(OUT_DIR, "MRW_panel_1980_2020.csv"), row.names = FALSE)
write.csv(master,    file.path(OUT_DIR, "MRW_appendix_1960_1985.csv"), row.names = FALSE)

cat("\nDONE. Files saved in: ", normalizePath(OUT_DIR, winslash = "/"), "\n", sep = "")
