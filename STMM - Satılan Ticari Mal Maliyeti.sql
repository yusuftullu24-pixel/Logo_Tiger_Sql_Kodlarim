/* =====================================================================
   STMM - Satılan Ticari Mal Maliyeti (v2)  -  ticari mallar (CARDTYPE = 1)
   Yer tutucular: {FIRMNR} {PERIODNRPP} 20260101 20261231  (tarihler YYYYMMDD)
   v1'e göre değişenler (çıktı sütun adları AYNI):
     - Miktar ve tutarlar IOCODE yerine hareket türüne (STLINE.TRCODE) göre ayrılır:
         Devir           : 14
         Alış            : 1  (satınalma)      eksi 6 (satınalma iadesi)
         Satış           : 7, 8 (perakende/toptan) eksi 2, 3 (satış iadeleri)
       Böylece satış iadesi "alış" sayılmaz, ambar transferi (IOCODE 2/3)
       giriş ve satış miktarını şişirmez, satınalma iadesi hasılat sayılmaz.
     - Birim maliyet = (devir tutarı + net alış tutarı) / (devir miktarı + net alış miktarı)
       (v1'de pay sadece faturalı alışlar, payda tüm girişlerdi)
     - Tarih aralığı parametreli
   ===================================================================== */
;WITH HAREKET AS (
    SELECT
        STL.STOCKREF,
        STL.TRCODE,
        STL.IOCODE,
        STL.AMOUNT,
        CASE WHEN STL.VATMATRAH <> 0 THEN STL.VATMATRAH ELSE STL.LINENET END AS TUTAR,
        CASE WHEN STL.INVOICEREF > 0 THEN 1 ELSE 0 END AS FATURALI
    FROM LG_{FIRMNR}_{PERIODNRPP}_STLINE STL WITH(NOLOCK)
    INNER JOIN LG_{FIRMNR}_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF
    WHERE STL.CANCELLED = 0
      AND STL.LINETYPE NOT IN (2, 3)
      AND ITM.CARDTYPE = 1
      AND STL.DATE_ >= '20260101' AND STL.DATE_ <= '20261231'
),
OZET AS (
    SELECT
        H.STOCKREF,
        SUM(CASE WHEN H.TRCODE = 14 THEN H.AMOUNT ELSE 0 END)                              AS DEVIR_MIKTAR,
        SUM(CASE WHEN H.TRCODE = 14 THEN H.TUTAR  ELSE 0 END)                              AS DEVIR_TUTAR,
        SUM(CASE WHEN H.TRCODE = 1 THEN H.AMOUNT WHEN H.TRCODE = 6 THEN -H.AMOUNT ELSE 0 END) AS ALIS_MIKTAR,
        SUM(CASE WHEN H.FATURALI = 1 AND H.TRCODE = 1 THEN H.TUTAR
                 WHEN H.FATURALI = 1 AND H.TRCODE = 6 THEN -H.TUTAR ELSE 0 END)            AS ALIS_TUTAR,
        SUM(CASE WHEN H.TRCODE IN (7, 8) THEN H.AMOUNT
                 WHEN H.TRCODE IN (2, 3) THEN -H.AMOUNT ELSE 0 END)                        AS SATIS_MIKTAR,
        SUM(CASE WHEN H.FATURALI = 1 AND H.TRCODE IN (7, 8) THEN H.TUTAR
                 WHEN H.FATURALI = 1 AND H.TRCODE IN (2, 3) THEN -H.TUTAR ELSE 0 END)      AS SATIS_TUTAR,
        SUM(CASE WHEN H.IOCODE IN (1, 2) THEN H.AMOUNT ELSE -H.AMOUNT END)                 AS ELDE_KALAN
    FROM HAREKET H
    GROUP BY H.STOCKREF
),
HESAP AS (
    SELECT
        ITM.CODE AS KOD,
        ITM.NAME AS AD,
        O.DEVIR_MIKTAR,
        O.SATIS_MIKTAR,
        O.ELDE_KALAN,
        O.SATIS_TUTAR,
        (O.DEVIR_TUTAR + O.ALIS_TUTAR) / NULLIF(O.DEVIR_MIKTAR + O.ALIS_MIKTAR, 0) AS BIRIM_MALIYET
    FROM OZET O
    INNER JOIN LG_{FIRMNR}_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = O.STOCKREF
    WHERE O.ALIS_MIKTAR > 0 OR O.SATIS_MIKTAR > 0 OR O.DEVIR_MIKTAR > 0
)
SELECT
    KOD AS [TICARI MAL KODU],
    AD  AS [TICARI MAL ADI],
    DEVIR_MIKTAR AS [DONEM BASI MIKTAR],
    SATIS_MIKTAR AS [NET SATIS MIKTARI],
    ELDE_KALAN   AS [ELDE KALAN MIKTAR],
    ROUND(SATIS_TUTAR, 2) AS [NET SATIS HASILATI],
    ROUND(BIRIM_MALIYET, 4) AS [BIRIM MALIYET],
    ROUND(SATIS_MIKTAR * BIRIM_MALIYET, 2) AS [STMM],
    ROUND(SATIS_TUTAR - SATIS_MIKTAR * ISNULL(BIRIM_MALIYET, 0), 2) AS [BRUT KAR / ZARAR],
    ROUND(CASE WHEN SATIS_TUTAR > 0
               THEN (SATIS_TUTAR - SATIS_MIKTAR * ISNULL(BIRIM_MALIYET, 0)) / SATIS_TUTAR * 100.0
               ELSE 0 END, 2) AS [KAR MARJI %]
FROM HESAP
ORDER BY KOD
