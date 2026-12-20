' ============================================================
' Gelir Tablosu, Bilanço, SMM ve STMM Maliyet Analizi
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: GELİR TABLOSU (Sayfa9)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()
    Dim conn As Object
    Dim rapor As Object
    Dim ws As Worksheet
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim SqlText As String
    Dim FIRMANO As String, BaslangicTarihi As String, BitisTarihi As String
    
    On Error GoTo Hata_Yakala
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set ws = ActiveSheet
    
    ' --- 1. VERİTABANI BAĞLANTI BİLGİLERİ ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' --- 2. EXCEL'DEN PARAMETRELERİ ALMA ---
    FIRMANO = Format(Trim(ws.Range("A1").Value), "000")
    
    If Not IsDate(ws.Range("G1").Value) Or Not IsDate(ws.Range("H1").Value) Then
        MsgBox "Lütfen G1 ve H1 hücrelerine geçerli bir başlangıç ve bitiş tarihi giriniz.", vbCritical, "Tarih Hatası"
        GoTo Cleanup
    End If
    
    BaslangicTarihi = Format(ws.Range("G1").Value, "yyyyMMdd")
    BitisTarihi = Format(ws.Range("H1").Value, "yyyyMMdd")
    
    If FIRMANO = "000" Or FIRMANO = "" Then
        MsgBox "Lütfen A1 hücresine geçerli bir firma numarası giriniz.", vbCritical, "Firma No Hatası"
        GoTo Cleanup
    End If

    ' --- 3. BAĞLANTIYI KURMA ---
    Set conn = CreateObject("ADODB.Connection")
    Set rapor = CreateObject("ADODB.Recordset")
    
    conn.ConnectionString = "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";Auto Translate=False"
    conn.CommandTimeout = 240
    conn.Open
    
    rapor.CursorLocation = 3 ' adUseClient (CTE sorgularının boş dönmesini engeller)

    ' --- 4. SQL SORGUSU ---
    SqlText = "SET NOCOUNT ON; " & vbCrLf
    
    ' 0.1 ADIM: Ticari Mal Stok Miktarları
    SqlText = SqlText & "WITH StokSayimi AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ITM.LOGICALREF AS ITEMREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.AMOUNT ELSE 0 END) AS [GIRIS_MIKTARI], " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.IOCODE IN (3, 4) THEN STL.AMOUNT ELSE 0 END) AS [NET_SATIS_MIKTARI] " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_ITEMS ITM WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "        ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "        AND STL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "        AND STL.LINETYPE NOT IN (2, 3) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "      AND ITM.CARDTYPE = 1 " & vbCrLf
    SqlText = SqlText & "    GROUP BY ITM.LOGICALREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 0.2 ADIM: Ticari Mal Alış Tutarları
    SqlText = SqlText & "FaturaAnaliz AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        STL.STOCKREF AS ITEMREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.VATMATRAH ELSE 0 END) AS [TOPLAM_ALIS_TUTARI] " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_01_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = STL.INVOICEREF " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND INV.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.LINETYPE NOT IN (2, 3) " & vbCrLf
    SqlText = SqlText & "      AND ITM.CARDTYPE = 1 " & vbCrLf
    SqlText = SqlText & "      AND STL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 0.3 ADIM: Ticari Malların Toplam STMM Hesabı
    SqlText = SqlText & "HESAPLANAN_621_SMM AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM( " & vbCrLf
    SqlText = SqlText & "            ROUND(S.NET_SATIS_MIKTARI * (ISNULL(F.TOPLAM_ALIS_TUTARI, 0) / NULLIF(S.GIRIS_MIKTARI, 0)), 2) " & vbCrLf
    SqlText = SqlText & "        ), 0) AS TOPLAM_621_SMM " & vbCrLf
    SqlText = SqlText & "    FROM StokSayimi S " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN FaturaAnaliz F ON S.ITEMREF = F.ITEMREF " & vbCrLf
    SqlText = SqlText & "    WHERE S.GIRIS_MIKTARI > 0 OR S.NET_SATIS_MIKTARI > 0 " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 0.4 ADIM: Mamül Üretim Maliyeti Alt Sorguları
    SqlText = SqlText & "HAMMADDE_ALIS AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        STL.STOCKREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.VATMATRAH > 0 THEN STL.VATMATRAH ELSE STL.LINENET END) / NULLIF(SUM(STL.AMOUNT), 0) AS ORT_ALIS_MALIYETI " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.LINETYPE = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.IOCODE = 1 " & vbCrLf
    SqlText = SqlText & "      AND STL.TRCODE IN (1, 13, 14) " & vbCrLf
    SqlText = SqlText & "      AND STL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "MAMUL_RECETE_TOPLAM_MALIYET AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        CMP.MAINCREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CMP.AMNT * ISNULL(HA.ORT_ALIS_MALIYETI, 0)) AS BIRIM_RECETE_MALIYETI " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_STCOMPLN CMP WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN HAMMADDE_ALIS HA ON HA.STOCKREF = CMP.STCREF " & vbCrLf
    SqlText = SqlText & "    GROUP BY CMP.MAINCREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "MAMUL_STOK_HAREKETLERI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        STL.STOCKREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.TRCODE = 14 THEN STL.AMOUNT ELSE 0 END) AS DONEM_BASI_MAMUL, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE " & vbCrLf
    SqlText = SqlText & "            WHEN STL.TRCODE IN (7, 8) THEN STL.AMOUNT " & vbCrLf
    SqlText = SqlText & "            WHEN STL.TRCODE IN (2, 3) THEN -STL.AMOUNT " & vbCrLf
    SqlText = SqlText & "            ELSE 0 " & vbCrLf
    SqlText = SqlText & "        END) AS SATILAN_MAMUL_ADETI, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE " & vbCrLf
    SqlText = SqlText & "            WHEN STL.TRCODE IN (7, 8) THEN STL.VATMATRAH " & vbCrLf
    SqlText = SqlText & "            WHEN STL.TRCODE IN (2, 3) THEN -STL.VATMATRAH " & vbCrLf
    SqlText = SqlText & "            ELSE 0 " & vbCrLf
    SqlText = SqlText & "        END) AS TOPLAM_SATIS_HASILATI, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE " & vbCrLf
    SqlText = SqlText & "            WHEN STL.IOCODE IN (1, 2) THEN STL.AMOUNT " & vbCrLf
    SqlText = SqlText & "            WHEN STL.IOCODE IN (3, 4) THEN -STL.AMOUNT " & vbCrLf
    SqlText = SqlText & "            ELSE 0 " & vbCrLf
    SqlText = SqlText & "        END) AS DONEM_SONU_KALAN_MAMUL " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.LINETYPE = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "GENEL_URETIM_GIDERLERI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(NFL.DEBIT - NFL.CREDIT), 0) AS TOPLAM_7X_GIDER " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_EMFLINE NFL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_EMUHACC ACC WITH(NOLOCK) ON ACC.LOGICALREF = NFL.ACCOUNTREF " & vbCrLf
    SqlText = SqlText & "    WHERE (ACC.CODE LIKE '710%' OR ACC.CODE LIKE '720%' OR ACC.CODE LIKE '730%') " & vbCrLf
    SqlText = SqlText & "      AND NFL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND NFL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "TOPLAM_HASILAT_HAVUZU AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM( " & vbCrLf
    SqlText = SqlText & "            CASE " & vbCrLf
    SqlText = SqlText & "                WHEN STL.TRCODE IN (7, 8) THEN STL.VATMATRAH " & vbCrLf
    SqlText = SqlText & "                WHEN STL.TRCODE IN (2, 3) THEN -STL.VATMATRAH " & vbCrLf
    SqlText = SqlText & "                ELSE 0 " & vbCrLf
    SqlText = SqlText & "            END " & vbCrLf
    SqlText = SqlText & "        ), 0) AS GENEL_TOPLAM_HASILAT " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.LINETYPE = 0 " & vbCrLf
    SqlText = SqlText & "      AND STL.TRCODE IN (2, 3, 7, 8) " & vbCrLf
    SqlText = SqlText & "      AND STL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "HESAPLANAN_620_SMM AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM( " & vbCrLf
    SqlText = SqlText & "            ROUND( " & vbCrLf
    SqlText = SqlText & "                (ISNULL(MSH.SATILAN_MAMUL_ADETI, 0) * ISNULL(MRTM.BIRIM_RECETE_MALIYETI, 0)) " & vbCrLf
    SqlText = SqlText & "                + " & vbCrLf
    SqlText = SqlText & "                (ISNULL(GUG.TOPLAM_7X_GIDER, 0) * (ISNULL(MSH.TOPLAM_SATIS_HASILATI, 0) / NULLIF(THH.GENEL_TOPLAM_HASILAT, 0))), " & vbCrLf
    SqlText = SqlText & "                2 " & vbCrLf
    SqlText = SqlText & "            ) " & vbCrLf
    SqlText = SqlText & "        ), 0) AS TOPLAM_620_SMM " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_ITEMS MAMUL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN MAMUL_RECETE_TOPLAM_MALIYET MRTM " & vbCrLf
    SqlText = SqlText & "        ON MRTM.MAINCREF = MAMUL.LOGICALREF " & vbCrLf
    SqlText = SqlText & "        OR MRTM.MAINCREF = ( " & vbCrLf
    SqlText = SqlText & "            SELECT TOP 1 LOGICALREF " & vbCrLf
    SqlText = SqlText & "            FROM LG_" & FIRMANO & "_ITEMS WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "            WHERE CODE = REPLACE(MAMUL.CODE, '152.', '151.') " & vbCrLf
    SqlText = SqlText & "        ) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN MAMUL_STOK_HAREKETLERI MSH ON MSH.STOCKREF = MAMUL.LOGICALREF " & vbCrLf
    SqlText = SqlText & "    CROSS JOIN GENEL_URETIM_GIDERLERI GUG " & vbCrLf
    SqlText = SqlText & "    CROSS JOIN TOPLAM_HASILAT_HAVUZU THH " & vbCrLf
    SqlText = SqlText & "    WHERE MAMUL.CARDTYPE = 12 " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 1. ADIM: Hesap bazında net bakiyeler
    SqlText = SqlText & "HESAP_BAKIYELERI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        LEFT(ACC.CODE, 3) AS HESAP_KODU, " & vbCrLf
    SqlText = SqlText & "        SUM( " & vbCrLf
    SqlText = SqlText & "            CASE " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '60%' THEN EMF.CREDIT - EMF.DEBIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '64%' THEN EMF.CREDIT - EMF.DEBIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '67%' THEN EMF.CREDIT - EMF.DEBIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '61%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '62%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '65%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '68%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '691%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '740%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '750%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '760%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '770%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                WHEN ACC.CODE LIKE '780%' THEN EMF.DEBIT - EMF.CREDIT " & vbCrLf
    SqlText = SqlText & "                ELSE 0 " & vbCrLf
    SqlText = SqlText & "            END " & vbCrLf
    SqlText = SqlText & "        ) AS TUTAR " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_EMFLINE EMF WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_EMUHACC ACC WITH(NOLOCK) ON ACC.LOGICALREF = EMF.ACCOUNTREF " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_01_EMFICHE FIC WITH(NOLOCK) ON FIC.LOGICALREF = EMF.ACCFICHEREF " & vbCrLf
    SqlText = SqlText & "    WHERE EMF.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "      AND EMF.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "      AND NOT (FIC.TRCODE = 4 AND FIC.SPECODE = 'GELIRTABLO') " & vbCrLf
    SqlText = SqlText & "    GROUP BY LEFT(ACC.CODE, 3) " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 2. ADIM: Ana Grupların Toplamları
    SqlText = SqlText & "ANA_GRUP_TOPLAMLARI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '60%' THEN TUTAR ELSE 0 END), 0) AS G_60, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '61%' THEN TUTAR ELSE 0 END), 0) AS G_61, " & vbCrLf
    SqlText = SqlText & "        (SELECT TOPLAM_620_SMM FROM HESAPLANAN_620_SMM) " & vbCrLf
    SqlText = SqlText & "        + (SELECT TOPLAM_621_SMM FROM HESAPLANAN_621_SMM) " & vbCrLf
    SqlText = SqlText & "        + CASE " & vbCrLf
    SqlText = SqlText & "            WHEN ISNULL(SUM(CASE WHEN HESAP_KODU = '740' THEN TUTAR ELSE 0 END), 0) <> 0 " & vbCrLf
    SqlText = SqlText & "            THEN ISNULL(SUM(CASE WHEN HESAP_KODU = '740' THEN TUTAR ELSE 0 END), 0) " & vbCrLf
    SqlText = SqlText & "            ELSE ISNULL(SUM(CASE WHEN HESAP_KODU = '622' THEN TUTAR ELSE 0 END), 0) " & vbCrLf
    SqlText = SqlText & "          END " & vbCrLf
    SqlText = SqlText & "        + ISNULL(SUM(CASE WHEN HESAP_KODU = '623' THEN TUTAR ELSE 0 END), 0) AS G_62, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU IN ('750', '760', '770') THEN TUTAR ELSE 0 END), 0) AS G_63, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '64%' THEN TUTAR ELSE 0 END), 0) AS G_64, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '65%' THEN TUTAR ELSE 0 END), 0) AS G_65, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU = '780' THEN TUTAR ELSE 0 END), 0) AS G_66, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '67%' THEN TUTAR ELSE 0 END), 0) AS G_67, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU LIKE '68%' THEN TUTAR ELSE 0 END), 0) AS G_68, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(CASE WHEN HESAP_KODU = '691' THEN TUTAR ELSE 0 END), 0) AS G_691 " & vbCrLf
    SqlText = SqlText & "    FROM HESAP_BAKIYELERI " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 3. ADIM: Matematiksel Hesaplamalar
    SqlText = SqlText & "MATEMATIK AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        G_60, G_61, G_62, G_63, G_64, G_65, G_66, G_67, G_68, G_691, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61) AS NET_SATIS, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61 - G_62) AS BRUT_KAR, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61 - G_62 - G_63) AS FAALIYET_KARI, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61 - G_62 - G_63 + G_64 - G_65 - G_66) AS OLAGAN_KAR, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61 - G_62 - G_63 + G_64 - G_65 - G_66 + G_67 - G_68) AS DONEM_KARI, " & vbCrLf
    SqlText = SqlText & "        (G_60 - G_61 - G_62 - G_63 + G_64 - G_65 - G_66 + G_67 - G_68 - G_691) AS DONEM_NET_KARI " & vbCrLf
    SqlText = SqlText & "    FROM ANA_GRUP_TOPLAMLARI " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    ' 4. ADIM: Sunum Şablonu
    SqlText = SqlText & "SABIT AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT 1 AS SIRA, 'A-BRÜT SATIŞLAR' AS KALEM_ADI, '' AS MUH_KODU, '60' AS GRUP " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 2, '  1-Yurt İçi Satışlar', '600', '600' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 3, '  2-Yurt Dışı Satışlar', '601', '601' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 4, '  3-Diğer Gelirler', '602', '602' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 5, 'B-SATIŞ İNDİRİMLERİ ( - )', '', '61' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 6, '  1-Satıştan İadeler ( - )', '610', '610' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 7, '  2-Satış İskontoları ( - )', '611', '611' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 8, '  3-Diğer İndirimler ( - )', '612', '612' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 9, 'C-NET SATIŞLAR', '', 'NET_SATIS' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 10, 'D-SATIŞLARIN MALİYETİ ( - )', '', '62' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 11, '  1-Satılan Mamüller Maliyeti ( - )', '620', '620' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 12, '  2-Satılan Ticari Mallar Maliyeti ( - )', '621', '621' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 13, '  3-Satılan Hizmet Maliyeti ( - )', '622', '622' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 14, '  4-Diğer Satışların Maliyeti ( - )', '623', '623' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 15, 'BRÜT SATIŞ KARI VEYA ZARARI', '', 'BRUT_KAR' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 16, 'E-FAALİYET GİDERLERİ', '', '63' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 17, '  1-Araştırma ve Geliştirme Giderleri ( - )', '630', '630' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 18, '  2-Pazarlama, Satış ve Dağıtım Giderleri (-)', '631', '631' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 19, '  3-Genel Yönetim Giderleri ( - )', '632', '632' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 20, 'FAALİYET KARI VEYA ZARARI', '', 'FAALIYET_KARI' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 21, 'F-DİĞER FAALİYETLERDEN OLAĞAN GELİR VE KARLAR', '', '64' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 22, '  1-İştiraklerden Temettü Gelirleri', '640', '640' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 23, '  2-Bağlı Ortaklıklardan Temettü Gelirleri', '641', '641' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 24, '  3-Faiz Gelirleri', '642', '642' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 25, '  4-Komisyon Gelirleri', '643', '643' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 26, '  5-Konusu Kalmayan Karşılıklar', '644', '644' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 27, '  6-Menkul Kıymet Satış Karları', '645', '645' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 28, '  7-Kambiyo Karları', '646', '646' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 29, '  8-Reeskont Faiz Gelirleri', '647', '647' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 30, '  9-Enflasyon Düzeltmesi Karları', '648', '648' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 31, '  10-Faaliyetlerle İlgili Diğer Olağan Gelir ve Karlar', '649', '649' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 32, 'G-DİĞER FAAL. OLAĞAN GİDER VE ZARARLAR(-)', '', '65' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 33, '  1-Komisyon Giderleri ( - )', '653', '653' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 34, '  2-Karşılık Giderleri ( - )', '654', '654' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 35, '  3-Menkul Kıymet Satış Zararları ( - )', '655', '655' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 36, '  4-Kambiyo Zararları ( - )', '656', '656' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 37, '  5-Reeskont Faiz Giderleri ( - )', '657', '657' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 38, '  6-Diğer olağan Gider ve Zararlar ( - )', '659', '659' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 39, 'H-FİNANSMAN GİDERLERİ ( - )', '', '66' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 40, '  1-Kısa Vadeli Borçlanma Giderleri ( - )', '660', '660' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 41, '  2-Uzun Vadeli Borçlanma Giderleri ( - )', '661', '661' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 42, 'OLAĞAN KAR VEYA ZARAR', '', 'OLAGAN_KAR' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 43, 'I-OLAĞAN DIŞI GELİR VE KARLAR', '', '67' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 44, '  1-Önceki Dönem Gelir ve Karları', '671', '671' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 45, '  2-Diğer Olağandışı Gelir ve Karlar', '679', '679' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 46, 'J-OLAĞANDIŞI GİDER VE ZARARLAR ( - )', '', '68' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 47, '  1-Çalışmayan Kısım Gider ve Zararları ( - )', '680', '680' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 48, '  2-Önceki Dönem Gider ve Zararları ( - )', '681', '681' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 49, '  3-Diğer Olağandışı Gider ve Zararlar ( - )', '689', '689' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 50, 'DÖNEM KARI VEYA ZARARI', '690', '690' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 51, 'K-DÖNEM KARI VERGİ VE DİĞER YASAL YÜK. KARŞ.(-)', '691', '691' " & vbCrLf
    SqlText = SqlText & "    UNION ALL SELECT 52, 'DÖNEM NET KARI VEYA ZARARI', '692', '692' " & vbCrLf
    SqlText = SqlText & ") " & vbCrLf

    ' 5. ADIM: Sonuçların Eşleştirilmesi
    SqlText = SqlText & "SELECT " & vbCrLf
    SqlText = SqlText & "    SABIT.SIRA, " & vbCrLf
    SqlText = SqlText & "    SABIT.KALEM_ADI, " & vbCrLf
    SqlText = SqlText & "    CAST(SABIT.MUH_KODU AS VARCHAR(50)) AS MUH_KODU, " & vbCrLf
    SqlText = SqlText & "    CASE SABIT.GRUP " & vbCrLf
    SqlText = SqlText & "        WHEN '60' THEN M.G_60 " & vbCrLf
    SqlText = SqlText & "        WHEN '61' THEN M.G_61 " & vbCrLf
    SqlText = SqlText & "        WHEN '62' THEN M.G_62 " & vbCrLf
    SqlText = SqlText & "        WHEN '63' THEN M.G_63 " & vbCrLf
    SqlText = SqlText & "        WHEN '64' THEN M.G_64 " & vbCrLf
    SqlText = SqlText & "        WHEN '65' THEN M.G_65 " & vbCrLf
    SqlText = SqlText & "        WHEN '66' THEN M.G_66 " & vbCrLf
    SqlText = SqlText & "        WHEN '67' THEN M.G_67 " & vbCrLf
    SqlText = SqlText & "        WHEN '68' THEN M.G_68 " & vbCrLf
    SqlText = SqlText & "        WHEN 'NET_SATIS' THEN M.NET_SATIS " & vbCrLf
    SqlText = SqlText & "        WHEN 'BRUT_KAR' THEN M.BRUT_KAR " & vbCrLf
    SqlText = SqlText & "        WHEN 'FAALIYET_KARI' THEN M.FAALIYET_KARI " & vbCrLf
    SqlText = SqlText & "        WHEN 'OLAGAN_KAR' THEN M.OLAGAN_KAR " & vbCrLf
    SqlText = SqlText & "        WHEN '690' THEN M.DONEM_KARI " & vbCrLf
    SqlText = SqlText & "        WHEN '691' THEN M.G_691 " & vbCrLf
    SqlText = SqlText & "        WHEN '692' THEN M.DONEM_NET_KARI " & vbCrLf
    SqlText = SqlText & "        WHEN '620' THEN (SELECT TOPLAM_620_SMM FROM HESAPLANAN_620_SMM) " & vbCrLf
    SqlText = SqlText & "        WHEN '621' THEN (SELECT TOPLAM_621_SMM FROM HESAPLANAN_621_SMM) " & vbCrLf
    SqlText = SqlText & "        WHEN '622' THEN " & vbCrLf
    SqlText = SqlText & "            CASE " & vbCrLf
    SqlText = SqlText & "                WHEN ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI WHERE HESAP_KODU = '740'), 0) <> 0 " & vbCrLf
    SqlText = SqlText & "                THEN (SELECT TUTAR FROM HESAP_BAKIYELERI WHERE HESAP_KODU = '740') " & vbCrLf
    SqlText = SqlText & "                ELSE ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI WHERE HESAP_KODU = '622'), 0) " & vbCrLf
    SqlText = SqlText & "            END " & vbCrLf
    SqlText = SqlText & "        WHEN '630' THEN ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI HB WHERE HB.HESAP_KODU = '750'), 0) " & vbCrLf
    SqlText = SqlText & "        WHEN '631' THEN ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI HB WHERE HB.HESAP_KODU = '760'), 0) " & vbCrLf
    SqlText = SqlText & "        WHEN '632' THEN ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI HB WHERE HB.HESAP_KODU = '770'), 0) " & vbCrLf
    SqlText = SqlText & "        WHEN '660' THEN ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI HB WHERE HB.HESAP_KODU = '780'), 0) " & vbCrLf
    SqlText = SqlText & "        ELSE ISNULL((SELECT TUTAR FROM HESAP_BAKIYELERI HB WHERE HB.HESAP_KODU = SABIT.GRUP), 0) " & vbCrLf
    SqlText = SqlText & "    END AS TUTAR " & vbCrLf
    SqlText = SqlText & "FROM SABIT " & vbCrLf
    SqlText = SqlText & "CROSS JOIN MATEMATIK M " & vbCrLf
    SqlText = SqlText & "ORDER BY SABIT.SIRA;"

    ' --- 5. SORGUNUN ÇALIŞTIRILMASI VE EXCEL'E YAZDIRMA ---
    rapor.Open SqlText, conn, 1, 1
    
    ws.Range("A4:D1048576").ClearContents
    
    ws.Range("A3:D3").Value = Array("SIRA", "KALEM ADI", "MUH KODU", "TUTAR")
    ws.Range("A3:D3").Font.Bold = True
    
    If Not rapor.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rapor
        ws.Columns("D:D").NumberFormat = "#,##0.00"
        MsgBox "Reçete ve Stok Bazlı Gelir Tablosu başarıyla oluşturuldu!", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Bu kriterlere uygun kayıt bulunamadı.", vbExclamation, "Veri Yok"
    End If
    
Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    On Error Resume Next
    If Not rapor Is Nothing Then If rapor.State = 1 Then rapor.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Bir hata oluştu: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub

' ------------------------------------------------------------
' Sayfa: BİLANÇO (Sayfa10)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim ws As Worksheet
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim SqlText As String
    Dim FIRMANO As String, BaslangicTarihi As String, BitisTarihi As String
    
    On Error GoTo Hata_Yakala
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' İşlem yapılacak sayfa
    Set ws = ActiveSheet
    
    ' --- 1. VERİTABANI BAĞLANTI BİLGİLERİ ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' --- 2. EXCEL'DEN DEĞERLERİ ALMA ---
    FIRMANO = Format(Trim(ws.Range("A1").Value), "000") ' A1'den 3 haneli firma no
    
    ' Tarih Doğrulaması (G1 ve H1 hücrelerinden)
    If Not IsDate(ws.Range("G1").Value) Or Not IsDate(ws.Range("H1").Value) Then
        MsgBox "Lütfen geçerli bir başlangıç ve bitiş tarihi giriniz (G1 ve H1).", vbCritical, "Tarih Hatası"
        GoTo Cleanup
    End If
    
    ' Bölgesel ayar hatalarını önleyen SQL tarih formatı: YYYYMMDD
    BaslangicTarihi = Format(ws.Range("G1").Value, "yyyyMMdd")
    BitisTarihi = Format(ws.Range("H1").Value, "yyyyMMdd")
    
    If FIRMANO = "000" Or FIRMANO = "" Then
        MsgBox "Lütfen A1 hücresine geçerli bir firma numarası giriniz.", vbCritical, "Firma No Hatası"
        GoTo Cleanup
    End If

    ' --- 3. BAĞLANTIYI KURMA ---
    conn.ConnectionString = "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";Auto Translate=False"
    conn.CommandTimeout = 150
    conn.Open
    
    rapor.CursorLocation = 3 ' CTE sorgularının Excel'de boş gelmesini engeller

    ' --- 4. SQL SORGUSU (Bilanço) ---
    SqlText = "SET NOCOUNT ON; " & vbCrLf
    
    SqlText = SqlText & "WITH BAKIYELER AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        LEFT(ACC.CODE, 3) AS ANA_KOD, " & vbCrLf
    SqlText = SqlText & "        SUM(EMF.DEBIT - EMF.CREDIT) AS NET_BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_01_EMFLINE EMF WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_EMUHACC ACC WITH(NOLOCK) ON ACC.LOGICALREF = EMF.ACCOUNTREF " & vbCrLf
    SqlText = SqlText & "    WHERE EMF.CANCELLED = 0 AND EMF.STATUS = 0 " & vbCrLf
    SqlText = SqlText & "    AND EMF.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY LEFT(ACC.CODE, 3) " & vbCrLf
    SqlText = SqlText & "    HAVING ABS(SUM(EMF.DEBIT - EMF.CREDIT)) >= 0.01 " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "ANA_HESAPLAR AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        '(' + B.ANA_KOD + ')' AS FORMATLI_KOD, " & vbCrLf
    SqlText = SqlText & "        B.ANA_KOD, " & vbCrLf
    SqlText = SqlText & "        ISNULL((SELECT TOP 1 DEFINITION_ FROM LG_" & FIRMANO & "_EMUHACC WITH(NOLOCK) WHERE CODE = B.ANA_KOD AND ACTIVE = 0), 'BİLİNMEYEN HESAP') AS ADI, " & vbCrLf
    SqlText = SqlText & "        B.NET_BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM BAKIYELER B " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "AKTIF AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ROW_NUMBER() OVER(ORDER BY ANA_KOD) AS SIRA, " & vbCrLf
    SqlText = SqlText & "        FORMATLI_KOD AS AKTIF_KOD, " & vbCrLf
    SqlText = SqlText & "        ADI AS AKTIF_ADI, " & vbCrLf
    SqlText = SqlText & "        ROUND(NET_BAKIYE, 2) AS AKTIF_BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM ANA_HESAPLAR " & vbCrLf
    SqlText = SqlText & "    WHERE LEFT(ANA_KOD, 1) IN ('1', '2') " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "PASIF AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ROW_NUMBER() OVER(ORDER BY ANA_KOD) AS SIRA, " & vbCrLf
    SqlText = SqlText & "        FORMATLI_KOD AS PASIF_KOD, " & vbCrLf
    SqlText = SqlText & "        ADI AS PASIF_ADI, " & vbCrLf
    SqlText = SqlText & "        ROUND(NET_BAKIYE * -1, 2) AS PASIF_BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM ANA_HESAPLAR " & vbCrLf
    SqlText = SqlText & "    WHERE LEFT(ANA_KOD, 1) IN ('3', '4', '5') " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf

    SqlText = SqlText & "BILANCO AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ISNULL(A.AKTIF_KOD, '') AS AKTIF_KOD, " & vbCrLf
    SqlText = SqlText & "        ISNULL(A.AKTIF_ADI, '') AS AKTIF_ADI, " & vbCrLf
    SqlText = SqlText & "        ISNULL(A.AKTIF_BAKIYE, 0) AS AKTIF_BAKIYE, " & vbCrLf
    SqlText = SqlText & "        ISNULL(P.PASIF_KOD, '') AS PASIF_KOD, " & vbCrLf
    SqlText = SqlText & "        ISNULL(P.PASIF_ADI, '') AS PASIF_ADI, " & vbCrLf
    SqlText = SqlText & "        ISNULL(P.PASIF_BAKIYE, 0) AS PASIF_BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM AKTIF A " & vbCrLf
    SqlText = SqlText & "    FULL OUTER JOIN PASIF P ON A.SIRA = P.SIRA " & vbCrLf
    SqlText = SqlText & ") " & vbCrLf

    SqlText = SqlText & "SELECT " & vbCrLf
    SqlText = SqlText & "    AKTIF_KOD, AKTIF_ADI, AKTIF_BAKIYE, " & vbCrLf
    SqlText = SqlText & "    PASIF_KOD, PASIF_ADI, PASIF_BAKIYE " & vbCrLf
    SqlText = SqlText & "FROM BILANCO " & vbCrLf
    
    SqlText = SqlText & "UNION ALL " & vbCrLf
    
    SqlText = SqlText & "SELECT " & vbCrLf
    SqlText = SqlText & "    '', " & vbCrLf
    SqlText = SqlText & "    'AKTİF TOPLAMI', " & vbCrLf
    SqlText = SqlText & "    ISNULL((SELECT SUM(AKTIF_BAKIYE) FROM AKTIF), 0), " & vbCrLf
    SqlText = SqlText & "    '', " & vbCrLf
    SqlText = SqlText & "    'PASİF TOPLAMI', " & vbCrLf
    SqlText = SqlText & "    ISNULL((SELECT SUM(PASIF_BAKIYE) FROM PASIF), 0);" & vbCrLf

    ' --- 5. EXCEL'E YAZDIRMA ---
    rapor.Open SqlText, conn
    
    ' Verileri temizle ve Başlık at
    ws.Range("A3:F1048576").ClearContents
    ws.Range("A3:F3").Value = Array("AKTİF KOD", "AKTİF ADI", "AKTİF BAKİYE", "PASİF KOD", "PASİF ADI", "PASİF BAKİYE")
    ws.Range("A3:F3").Font.Bold = True
    
    If Not rapor.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rapor
        
        ' Rakam kolonlarını (C ve F) formatla
        ws.Columns("C:C").NumberFormat = "#,##0.00"
        ws.Columns("F:F").NumberFormat = "#,##0.00"
        
        MsgBox "Bilanço başarıyla oluşturuldu!", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Bu kriterlere uygun muhasebe kaydı bulunamadı.", vbExclamation, "Veri Yok"
    End If
    
Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    On Error Resume Next
    If Not rapor Is Nothing Then If rapor.State = 1 Then rapor.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Bir hata oluştu: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub
Sub MasterBilancoRaporuAyrintili()
    Dim wsBilanco As Worksheet, wsGelir As Worksheet
    Dim i As Long, maxRow As Long, maxRowGelir As Long
    Dim htmlOutput As String, tempHtml As String, stream As Object
    
    ' Bilanço Değişkenleri
    Dim donenVarliklar As Double, kvyk As Double, uvyk As Double
    Dim stoklar As Double, hazirDegerler As Double, ticariAlacaklar As Double
    Dim ozkaynaklar As Double, pasifToplami As Double, aktifToplami As Double
    Dim kodA As String, kodD As String, bakiyeA As Double, bakiyeP As Double
    
    ' Gelir Tablosu Değişkenleri
    Dim netSatislar As Double, satislarinMaliyeti As Double
    Dim brutKar As Double, faaliyetKari As Double, netKar As Double
    Dim kalemAdi As String
    
    ' Rasyo Değişkenleri
    Dim cariOran As Double, likitOran As Double, nakitOrani As Double
    Dim aktifDevir As Double, stokDevir As Double, alacakDevir As Double
    Dim maliYapi As Double, kaldirac As Double, finansman As Double
    Dim roe As Double, roa As Double, brutMarj As Double, faalMarj As Double, netMarj As Double

    Set wsBilanco = ThisWorkbook.ActiveSheet
    
    ' --- 1. GELİR TABLOSUNDAN VERİ ÇEKME ---
    On Error Resume Next
    Set wsGelir = ThisWorkbook.Sheets("GELİR TABLOSU")
    On Error GoTo 0
    
    If Not wsGelir Is Nothing Then
        maxRowGelir = wsGelir.Cells(wsGelir.Rows.Count, "B").End(xlUp).Row
        For i = 4 To maxRowGelir
            kalemAdi = UCase(Replace(Trim(wsGelir.Cells(i, 2).Value), " ", ""))
            
            ' Satış ve Karlılık Verileri
            If kalemAdi = "C-NETSATIŞLAR" Or Trim(wsGelir.Cells(i, 3).Value) = "600" Then
                netSatislar = CDbl(wsGelir.Cells(i, 4).Value)
            ElseIf kalemAdi = "D-SATIŞLARINMALİYETİ(-)" Then
                satislarinMaliyeti = Abs(CDbl(wsGelir.Cells(i, 4).Value))
            ElseIf kalemAdi = "BRÜTSATIŞKARIVEYAZARARI" Then
                brutKar = CDbl(wsGelir.Cells(i, 4).Value)
            ElseIf kalemAdi = "FAALİYETKARIVEYAZARARI" Then
                faaliyetKari = CDbl(wsGelir.Cells(i, 4).Value)
            ElseIf kalemAdi = "DÖNEMNETKARIVEYAZARARI" Then
                netKar = CDbl(wsGelir.Cells(i, 4).Value)
            End If
        Next i
    End If
    
    ' --- 2. BİLANÇODAN VERİ ÇEKME ---
    maxRow = wsBilanco.Cells(wsBilanco.Rows.Count, "B").End(xlUp).Row
    If wsBilanco.Cells(wsBilanco.Rows.Count, "E").End(xlUp).Row > maxRow Then
        maxRow = wsBilanco.Cells(wsBilanco.Rows.Count, "E").End(xlUp).Row
    End If
    
    For i = 4 To maxRow
        ' AKTİF TARAFI
        kodA = Replace(Replace(Trim(wsBilanco.Cells(i, 1).Value), "(", ""), ")", "")
        If IsNumeric(wsBilanco.Cells(i, 3).Value) And wsBilanco.Cells(i, 3).Value <> "" Then
            bakiyeA = CDbl(wsBilanco.Cells(i, 3).Value)
            If IsNumeric(kodA) Then aktifToplami = aktifToplami + bakiyeA
            
            If Len(kodA) >= 3 Then
                If Left(kodA, 1) = "1" Then donenVarliklar = donenVarliklar + bakiyeA
                If Left(kodA, 2) = "10" Then hazirDegerler = hazirDegerler + bakiyeA
                If Left(kodA, 2) = "12" Then ticariAlacaklar = ticariAlacaklar + bakiyeA
                If Left(kodA, 2) = "15" Then stoklar = stoklar + bakiyeA
            End If
        End If
        
        ' PASİF TARAFI
        kodD = Replace(Replace(Trim(wsBilanco.Cells(i, 4).Value), "(", ""), ")", "")
        If IsNumeric(wsBilanco.Cells(i, 6).Value) And wsBilanco.Cells(i, 6).Value <> "" Then
            bakiyeP = CDbl(wsBilanco.Cells(i, 6).Value)
            If IsNumeric(kodD) Then pasifToplami = pasifToplami + bakiyeP
            
            If Len(kodD) >= 3 Then
                If Left(kodD, 1) = "3" Then kvyk = kvyk + bakiyeP
                If Left(kodD, 1) = "4" Then uvyk = uvyk + bakiyeP
                If Left(kodD, 1) = "5" Then ozkaynaklar = ozkaynaklar + bakiyeP
            End If
        End If
    Next i
    
    If aktifToplami = 0 And pasifToplami > 0 Then aktifToplami = pasifToplami
    
    ' --- 3. RASYOLARIN HESAPLANMASI ---
    
    ' 1. Likidite
    If kvyk > 0 Then
        cariOran = donenVarliklar / kvyk
        likitOran = (donenVarliklar - stoklar) / kvyk
        nakitOrani = hazirDegerler / kvyk
    End If
    
    ' 2. Finansal Yapı
    If pasifToplami > 0 Then
        maliYapi = ozkaynaklar / pasifToplami
        kaldirac = (kvyk + uvyk) / pasifToplami
    End If
    If (kvyk + uvyk) > 0 Then finansman = ozkaynaklar / (kvyk + uvyk)
    
    ' 3. Faaliyet
    If aktifToplami > 0 Then aktifDevir = netSatislar / aktifToplami
    If stoklar > 0 Then stokDevir = satislarinMaliyeti / stoklar
    If ticariAlacaklar > 0 Then alacakDevir = netSatislar / ticariAlacaklar
    
    ' 4. Karlılık
    If netSatislar > 0 Then
        brutMarj = (brutKar / netSatislar) * 100
        faalMarj = (faaliyetKari / netSatislar) * 100
        netMarj = (netKar / netSatislar) * 100
    End If
    If aktifToplami > 0 Then roa = (netKar / aktifToplami) * 100
    If ozkaynaklar > 0 Then roe = (netKar / ozkaynaklar) * 100
    
    ' --- 4. HTML TASARIMI VE ÇIKTISI ---
    htmlOutput = "<!DOCTYPE html><html><head><meta charset='utf-8'><title>Detaylı Rasyo Analiz Raporu</title>"
    htmlOutput = htmlOutput & "<style>"
    htmlOutput = htmlOutput & "body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f6; color: #333; margin: 0; padding: 40px; }"
    htmlOutput = htmlOutput & ".container { max-width: 1000px; margin: auto; background: #fff; padding: 30px; border-radius: 10px; box-shadow: 0 4px 8px rgba(0,0,0,0.1); }"
    
    ' Header ve Sarus Logosu
    htmlOutput = htmlOutput & ".header { display: flex; align-items: center; border-bottom: 2px solid #3498db; padding-bottom: 15px; margin-bottom: 20px; }"
    htmlOutput = htmlOutput & ".logo { font-family: 'Arial', sans-serif; text-align: left; }"
    htmlOutput = htmlOutput & ".logo-sarus { font-size: 40px; font-weight: normal; letter-spacing: -2px; color: #111; display: inline-block; position: relative; }"
    htmlOutput = htmlOutput & ".logo-arrow { display: inline-block; width: 0; height: 0; border-left: 15px solid transparent; border-right: 15px solid transparent; border-bottom: 30px solid #bdc3c7; transform: rotate(30deg); position: absolute; right: -30px; top: -10px; }"
    htmlOutput = htmlOutput & ".logo-sub { font-size: 14px; font-weight: normal; color: #555; margin-top: -5px; letter-spacing: 0.5px; }"
    htmlOutput = htmlOutput & "h1 { text-align: center; color: #2c3e50; flex-grow: 1; margin: 0; font-size: 24px; }"
    
    ' Kartlar ve Bilgi Butonu
    htmlOutput = htmlOutput & ".section-container { margin-bottom: 40px; padding: 20px; border: 1px solid #e1e8ed; border-radius: 8px; background-color: #f9fbfd; }"
    htmlOutput = htmlOutput & ".section-title { font-size: 20px; color: #2c3e50; margin-bottom: 20px; border-left: 5px solid #3498db; padding-left: 10px; display: flex; align-items: center; gap: 10px; font-weight: bold; }"
    htmlOutput = htmlOutput & ".grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 20px; }"
    htmlOutput = htmlOutput & ".card { background: #fff; padding: 20px; border-radius: 8px; text-align: center; border: 1px solid #e1e8ed; box-shadow: 0 2px 4px rgba(0,0,0,0.02); position: relative; }"
    htmlOutput = htmlOutput & ".card-header { display: flex; justify-content: center; align-items: center; gap: 8px; margin-bottom: 10px; }"
    htmlOutput = htmlOutput & ".card h2 { margin: 0; font-size: 1.1em; color: #7f8c8d; }"
    htmlOutput = htmlOutput & ".card .value { font-size: 2.5em; font-weight: bold; margin-bottom: 5px; color:#2c3e50; }"
    
    ' Küçük (??) Bilgi Butonu (Emoji yerine HTML Karakteri)
    htmlOutput = htmlOutput & ".info-icon { cursor: pointer; font-size: 1.1em; color: #3498db; text-decoration: none; }"
    htmlOutput = htmlOutput & ".info-icon:hover { color: #2980b9; transform: scale(1.1); transition: 0.2s; }"
    
    ' Modal (Açılır Bilgi Penceresi)
    htmlOutput = htmlOutput & ".modal { display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 10; justify-content: center; align-items: center; }"
    htmlOutput = htmlOutput & ".modal-content { background: #fff; padding: 30px; width: 90%; max-width: 500px; border-radius: 8px; box-shadow: 0 5px 15px rgba(0,0,0,0.3); text-align: left; }"
    htmlOutput = htmlOutput & ".close-btn { color: #aaa; float: right; font-size: 28px; font-weight: bold; cursor: pointer; margin-top:-10px; }"
    htmlOutput = htmlOutput & ".modal-title { font-size: 20px; color: #e74c3c; margin-top:0; border-bottom: 2px solid #ecf0f1; padding-bottom: 10px; }"
    htmlOutput = htmlOutput & ".modal-formula { background: #ecf0f1; padding: 10px; border-radius: 5px; font-family: monospace; font-weight: bold; color: #2c3e50; margin: 15px 0; }"
    
    ' Veri Tablosu
    htmlOutput = htmlOutput & ".details-container { border: 2px solid #e74c3c; padding: 2px; margin-top: 40px; } "
    htmlOutput = htmlOutput & ".details { border-collapse: collapse; width: 100%; font-size: 1em; }"
    htmlOutput = htmlOutput & ".details th, .details td { padding: 15px 20px; border-bottom: 1px solid #eee; text-align: left; }"
    htmlOutput = htmlOutput & ".details th { background-color: #34495e; color: white; border-bottom: 2px solid #2c3e50; font-weight: normal; }"
    htmlOutput = htmlOutput & ".details td:last-child { color: #555; }"
    
    htmlOutput = htmlOutput & "</style>"
    
    ' Modal Yönetimi için JavaScript
    htmlOutput = htmlOutput & "<script>"
    htmlOutput = htmlOutput & "function openModal(title, formula, desc) {"
    htmlOutput = htmlOutput & "  document.getElementById('mTitle').innerText = title;"
    htmlOutput = htmlOutput & "  document.getElementById('mFormula').innerText = formula;"
    htmlOutput = htmlOutput & "  document.getElementById('mDesc').innerHTML = desc;"
    htmlOutput = htmlOutput & "  document.getElementById('infoModal').style.display = 'flex';"
    htmlOutput = htmlOutput & "}"
    htmlOutput = htmlOutput & "function closeModal() { document.getElementById('infoModal').style.display = 'none'; }"
    htmlOutput = htmlOutput & "</script></head><body>"
    
    htmlOutput = htmlOutput & "<div class='container'>"
    
    ' Header
    htmlOutput = htmlOutput & "<div class='header'>"
    htmlOutput = htmlOutput & "<div class='logo'><div class='logo-sarus'>sarus<div class='logo-arrow'></div></div>"
    htmlOutput = htmlOutput & "<div class='logo-sub'>Yeminli Mali Müşavirlik</div></div>"
    htmlOutput = htmlOutput & "<h1>?? Kapsamlı Rasyo Analiz Raporu</h1></div>"
    
    ' --- BÖLÜM 1: LİKİDİTE ---
    htmlOutput = htmlOutput & "<div class='section-container'>"
    htmlOutput = htmlOutput & "<div class='section-title'>1. Likidite Oranları (Kısa Vadeli Borç Ödeme Gücü)</div>"
    htmlOutput = htmlOutput & "<div class='grid'>"
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Cari Oran</h2><a class='info-icon' onclick=""openModal('Cari Oran', 'Dönen Varlıklar / Kısa Vadeli Yabancı Kaynaklar', 'Şirketin kısa vadeli (1 yıl içinde ödenecek) borçlarını ödeme kapasitesini gösterir.<br><b>İdeal: 1.5 - 2</b>')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#3498db;'>" & Replace(Round(cariOran, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Likit (Asit-Test) Oranı</h2><a class='info-icon' onclick=""openModal('Likit Oran', '(Dönen Varlıklar - Stoklar) / KVYK', 'Stoklar satılamasa bile şirketin kısa vadeli borçlarını ödeme kapasitesini gösterir.<br><b>İdeal: 1 veya üzeri</b>')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#9b59b6;'>" & Replace(Round(likitOran, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Nakit Oranı</h2><a class='info-icon' onclick=""openModal('Nakit Oranı', 'Hazır Değerler / KVYK', 'Sadece kasadaki/bankadaki hazır nakit ile kısa vadeli borçların ne kadarının ödenebileceğini gösterir.<br><b>İdeal: 0.20 ve üzeri</b>')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#e67e22;'>" & Replace(Round(nakitOrani, 2), ",", ".") & "</div></div>"
    htmlOutput = htmlOutput & "</div></div>"
    
    ' --- BÖLÜM 2: FİNANSAL YAPI ---
    htmlOutput = htmlOutput & "<div class='section-container'>"
    htmlOutput = htmlOutput & "<div class='section-title'>2. Finansal Yapı (Kaldıraç) Oranları</div>"
    htmlOutput = htmlOutput & "<div class='grid'>"
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Mali Yapı Oranı</h2><a class='info-icon' onclick=""openModal('Mali Yapı Oranı', 'Özkaynaklar / Pasif Toplamı', 'Şirketin varlıklarının yüzde kaçının öz sermaye ile finanse edildiğini gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#e74c3c;'>" & Replace(Round(maliYapi, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Kaldıraç Oranı</h2><a class='info-icon' onclick=""openModal('Kaldıraç (Borç) Oranı', '(KVYK + UVYK) / Pasif Toplamı', 'Şirketin varlıklarının yüzde kaçının borçla finanse edildiğini gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>" & Replace(Round(kaldirac, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Finansman Oranı</h2><a class='info-icon' onclick=""openModal('Finansman Oranı', 'Özkaynaklar / Toplam Borç', 'Öz sermayenin toplam borçları karşılama gücünü ölçer.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>" & Replace(Round(finansman, 2), ",", ".") & "</div></div>"
    htmlOutput = htmlOutput & "</div></div>"
    
    ' --- BÖLÜM 3: FAALİYET ---
    htmlOutput = htmlOutput & "<div class='section-container'>"
    htmlOutput = htmlOutput & "<div class='section-title'>3. Faaliyet Oranları (Devir Hızları)</div>"
    htmlOutput = htmlOutput & "<div class='grid'>"
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Aktif Devir Hızı</h2><a class='info-icon' onclick=""openModal('Aktif Devir Hızı', 'Net Satışlar / Aktif Toplamı', 'Şirketin varlıklarını ne kadar verimli kullanarak satışa dönüştürdüğünü gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#1abc9c;'>" & Replace(Round(aktifDevir, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Stok Devir Hızı</h2><a class='info-icon' onclick=""openModal('Stok Devir Hızı', 'Satışların Maliyeti / Stoklar', 'Şirketin stoklarını ne kadar hızlı erittiğini (satışa çevirdiğini) gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value' style='color:#f1c40f;'>" & Replace(Round(stokDevir, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Alacak Devir Hızı</h2><a class='info-icon' onclick=""openModal('Alacak Devir Hızı', 'Net Satışlar / Ticari Alacaklar', 'Şirketin alacaklarını tahsil etme hızını ve verimliliğini gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>" & Replace(Round(alacakDevir, 2), ",", ".") & "</div></div>"
    htmlOutput = htmlOutput & "</div></div>"
    
    ' --- BÖLÜM 4: KARLILIK ---
    htmlOutput = htmlOutput & "<div class='section-container'>"
    htmlOutput = htmlOutput & "<div class='section-title'>4. Karlılık Oranları</div>"
    htmlOutput = htmlOutput & "<div class='grid'>"
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Öz Sermaye Karlılığı (ROE)</h2><a class='info-icon' onclick=""openModal('ROE', 'Net Dönem Karı / Özkaynaklar', 'Şirket ortaklarının koyduğu sermayenin ne kadar kar getirdiğini gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>%" & Replace(Round(roe, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Aktif Karlılığı (ROA)</h2><a class='info-icon' onclick=""openModal('ROA', 'Net Dönem Karı / Aktif Toplamı', 'Şirketin varlıklarını ne kadar karlı kullandığını gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>%" & Replace(Round(roa, 2), ",", ".") & "</div></div>"
    
    htmlOutput = htmlOutput & "<div class='card'><div class='card-header'><h2>Net Kar Marjı</h2><a class='info-icon' onclick=""openModal('Net Kar Marjı', 'Net Dönem Karı / Net Satışlar', 'Satışların yüzde kaçının saf kar olarak kaldığını gösterir.')"">&#9432;</a></div>"
    htmlOutput = htmlOutput & "<div class='value'>%" & Replace(Round(netMarj, 2), ",", ".") & "</div></div>"
    htmlOutput = htmlOutput & "</div></div>"
    
    ' --- BİLANÇO KALEMLERİ TABLOSU (? işareti TL olarak değiştirildi) ---
    htmlOutput = htmlOutput & "<div class='details-container'>"
    htmlOutput = htmlOutput & "<table class='details'>"
    htmlOutput = htmlOutput & "<tr><th>Bilanço Kalemi</th><th>Hesaplanan Tutar</th></tr>"
    htmlOutput = htmlOutput & "<tr><td>Net Satışlar Toplamı</td><td>" & Format(netSatislar, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "<tr><td>Dönen Varlıklar Toplamı</td><td>" & Format(donenVarliklar, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "<tr><td>Stoklar Toplamı</td><td>" & Format(stoklar, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "<tr><td>Ticari Alacaklar (12'li Hesaplar)</td><td>" & Format(ticariAlacaklar, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "<tr><td>Kısa Vadeli Yabancı Kaynaklar</td><td>" & Format(kvyk, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "<tr><td>Özkaynaklar Toplamı</td><td>" & Format(ozkaynaklar, "#,##0.00") & " TL</td></tr>"
    htmlOutput = htmlOutput & "</table>"
    htmlOutput = htmlOutput & "</div>"
    
    htmlOutput = htmlOutput & "</div>" ' Container Sonu
    
    ' --- MODAL (BİLGİ PENCERESİ) HTML ---
    htmlOutput = htmlOutput & "<div id='infoModal' class='modal'>"
    htmlOutput = htmlOutput & "<div class='modal-content'>"
    htmlOutput = htmlOutput & "<span class='close-btn' onclick='closeModal()'>&times;</span>"
    htmlOutput = htmlOutput & "<h2 id='mTitle' class='modal-title'>Başlık</h2>"
    htmlOutput = htmlOutput & "<div id='mFormula' class='modal-formula'>Formül</div>"
    htmlOutput = htmlOutput & "<p id='mDesc'>Açıklama</p>"
    htmlOutput = htmlOutput & "</div></div>"
    
    htmlOutput = htmlOutput & "</body></html>"
    
    ' Dosyaya kaydet ve çalıştır
    tempHtml = Environ("TEMP") & "\Master_Bilanco_" & Format(Now, "hhmmss") & ".html"
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText htmlOutput
    stream.SaveToFile tempHtml, 2
    stream.Close
    
    CreateObject("WScript.Shell").Run """" & tempHtml & """"
End Sub

' ------------------------------------------------------------
' Sayfa: SMM (Sayfa11)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim ws As Worksheet
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim SqlText As String
    Dim FIRMANO As String, Donem As String
    Dim BasTarih As String, BitTarih As String
    
    On Error GoTo Hata_Yakala
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set ws = ActiveSheet
    
    ' --- 1. ESKİ VERİLERİ TEMİZLE (Sadece veriler temizlenir, format bozulmaz) ---
    ws.Range("A3:I1048576").ClearContents
    
    ' --- 2. VERİTABANI BAĞLANTI BİLGİLERİ ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    Donem = "01"
    
    ' --- 3. FİRMA NO VE TARİH KONTROLLERİ ---
    FIRMANO = Format(Trim(ws.Range("A1").Value), "000")
    
    If FIRMANO = "000" Or FIRMANO = "" Then
        MsgBox "Lütfen A1 hücresine geçerli bir firma numarası giriniz.", vbCritical, "Firma No Hatası"
        GoTo Cleanup
    End If

    If Not IsDate(ws.Range("G1").Value) Or Not IsDate(ws.Range("H1").Value) Then
        MsgBox "G1 ve H1 hücrelerine geçerli tarih girin bakalım!", vbExclamation, "Tarih Hatası"
        GoTo Cleanup
    End If
    
    ' Tarih hücrelerinin metne dönüşmesini engellemek için formatı kilitliyoruz
    ws.Range("G1:H1").NumberFormat = "dd.mm.yyyy"
    
    BasTarih = Format(ws.Range("G1").Value, "yyyy-mm-dd")
    BitTarih = Format(ws.Range("H1").Value, "yyyy-mm-dd")

    ' --- 4. SQL BAĞLANTISI ---
    conn.ConnectionString = "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";Auto Translate=False"
    conn.CommandTimeout = 300
    conn.Open
    
    rapor.CursorLocation = 3

    ' --- 5. SMM SQL SORGUSU ---
    SqlText = "SET DATEFORMAT YMD; SET NOCOUNT ON; " & vbCrLf
    
    SqlText = SqlText & ";WITH HAMMADDE_ALIS AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT STL.STOCKREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.VATMATRAH > 0 THEN STL.VATMATRAH ELSE STL.LINENET END) / NULLIF(SUM(STL.AMOUNT), 0) AS ORT_ALIS_MALIYETI " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_" & Donem & "_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 AND STL.LINETYPE = 0 AND STL.IOCODE = 1 AND STL.TRCODE IN (1, 13, 14) " & vbCrLf
    SqlText = SqlText & "    AND STL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "MAMUL_RECETE_TOPLAM_MALIYET AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT CMP.MAINCREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CMP.AMNT * ISNULL(HA.ORT_ALIS_MALIYETI, 0)) AS BIRIM_RECETE_MALIYETI " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_STCOMPLN CMP WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN HAMMADDE_ALIS HA ON HA.STOCKREF = CMP.STCREF " & vbCrLf
    SqlText = SqlText & "    GROUP BY CMP.MAINCREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "MAMUL_STOK_HAREKETLERI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT STL.STOCKREF, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.TRCODE = 14 THEN STL.AMOUNT ELSE 0 END) AS DONEM_BASI_MAMUL, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.TRCODE IN (7, 8) THEN STL.AMOUNT WHEN STL.TRCODE IN (2, 3) THEN -STL.AMOUNT ELSE 0 END) AS SATILAN_MAMUL_ADETI, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.TRCODE IN (7, 8) THEN STL.VATMATRAH WHEN STL.TRCODE IN (2, 3) THEN -STL.VATMATRAH ELSE 0 END) AS TOPLAM_SATIS_HASILATI, " & vbCrLf
    SqlText = SqlText & "        SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.AMOUNT WHEN STL.IOCODE IN (3, 4) THEN -STL.AMOUNT ELSE 0 END) AS DONEM_SONU_KALAN_MAMUL " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_" & Donem & "_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 AND STL.LINETYPE = 0 " & vbCrLf
    SqlText = SqlText & "    AND STL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "GENEL_URETIM_GIDERLERI AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT ISNULL(SUM(NFL.DEBIT - NFL.CREDIT), 0) AS TOPLAM_7X_GIDER " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_" & Donem & "_EMFLINE NFL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_EMUHACC ACC WITH(NOLOCK) ON ACC.LOGICALREF = NFL.ACCOUNTREF " & vbCrLf
    SqlText = SqlText & "    WHERE (ACC.CODE LIKE '710%' OR ACC.CODE LIKE '720%' OR ACC.CODE LIKE '730%') AND NFL.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "    AND NFL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "TOPLAM_HASILAT_HAVUZU AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT ISNULL(SUM(CASE WHEN STL.TRCODE IN (7, 8) THEN STL.VATMATRAH WHEN STL.TRCODE IN (2, 3) THEN -STL.VATMATRAH ELSE 0 END), 0) AS GENEL_TOPLAM_HASILAT " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_" & Donem & "_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 AND STL.LINETYPE = 0 AND STL.TRCODE IN (2, 3, 7, 8) " & vbCrLf
    SqlText = SqlText & "    AND STL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "SONUC_TABLOSU AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT MAMUL.CODE AS MAMUL_KODU, MAMUL.NAME AS MAMUL_ADI, " & vbCrLf
    SqlText = SqlText & "        ISNULL(MSH.DONEM_BASI_MAMUL, 0) AS DONEM_BASI_MAMUL, " & vbCrLf
    SqlText = SqlText & "        ISNULL(MSH.SATILAN_MAMUL_ADETI, 0) AS DONEM_ICINDE_SATILAN_MAMUL, " & vbCrLf
    SqlText = SqlText & "        ISNULL(MSH.DONEM_SONU_KALAN_MAMUL, 0) AS DONEM_SONU_KALAN_MAMUL, " & vbCrLf
    SqlText = SqlText & "        ROUND(ISNULL(MSH.TOPLAM_SATIS_HASILATI, 0), 2) AS TOPLAM_SATIS_HASILATI, " & vbCrLf
    SqlText = SqlText & "        ROUND((ISNULL(MSH.SATILAN_MAMUL_ADETI, 0) * ISNULL(MRTM.BIRIM_RECETE_MALIYETI, 0)) + (ISNULL(GUG.TOPLAM_7X_GIDER, 0) * (ISNULL(MSH.TOPLAM_SATIS_HASILATI, 0) / NULLIF(THH.GENEL_TOPLAM_HASILAT, 0))), 2) AS SMM_SATILAN_MALIN_MALIYETI " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_ITEMS MAMUL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN MAMUL_RECETE_TOPLAM_MALIYET MRTM ON MRTM.MAINCREF = MAMUL.LOGICALREF OR MRTM.MAINCREF = (SELECT TOP 1 LOGICALREF FROM LG_" & FIRMANO & "_ITEMS WITH(NOLOCK) WHERE CODE = REPLACE(MAMUL.CODE, '152.', '151.')) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN MAMUL_STOK_HAREKETLERI MSH ON MSH.STOCKREF = MAMUL.LOGICALREF " & vbCrLf
    SqlText = SqlText & "    CROSS JOIN GENEL_URETIM_GIDERLERI GUG " & vbCrLf
    SqlText = SqlText & "    CROSS JOIN TOPLAM_HASILAT_HAVUZU THH " & vbCrLf
    SqlText = SqlText & "    WHERE MAMUL.CARDTYPE = 12 " & vbCrLf
    SqlText = SqlText & "    GROUP BY MAMUL.CODE, MAMUL.NAME, MSH.DONEM_BASI_MAMUL, MSH.SATILAN_MAMUL_ADETI, MSH.DONEM_SONU_KALAN_MAMUL, MSH.TOPLAM_SATIS_HASILATI, MRTM.BIRIM_RECETE_MALIYETI, GUG.TOPLAM_7X_GIDER, THH.GENEL_TOPLAM_HASILAT " & vbCrLf
    SqlText = SqlText & ") " & vbCrLf
    
    SqlText = SqlText & "SELECT MAMUL_KODU, MAMUL_ADI, DONEM_BASI_MAMUL, DONEM_ICINDE_SATILAN_MAMUL, DONEM_SONU_KALAN_MAMUL, TOPLAM_SATIS_HASILATI, " & vbCrLf
    SqlText = SqlText & "    SMM_SATILAN_MALIN_MALIYETI AS [SMM (7LI HESAPLAR DAHIL)], " & vbCrLf
    SqlText = SqlText & "    ROUND(TOPLAM_SATIS_HASILATI - SMM_SATILAN_MALIN_MALIYETI, 2) AS BRUT_KAR_ZARAR, " & vbCrLf
    SqlText = SqlText & "    ROUND((TOPLAM_SATIS_HASILATI - SMM_SATILAN_MALIN_MALIYETI) / NULLIF(TOPLAM_SATIS_HASILATI, 0) * 100, 2) AS KAR_MARJI_YUZDE " & vbCrLf
    SqlText = SqlText & "FROM SONUC_TABLOSU ORDER BY MAMUL_KODU;"

    ' --- 6. RAPORU BASTIRMA ---
    rapor.Open SqlText, conn
    
    ws.Range("A3:I3").Value = Array("MAMÜL KODU", "MAMÜL ADI", "DÖNEM BAŞI", "SATILAN ADET", "KALAN ADET", "SATIŞ HASILATI", "SMM (7'Lİ DAHİL)", "BRÜT KÂR/ZARAR", "KÂR MARJI %")
    ws.Range("A3:I3").Font.Bold = True
    
    If Not rapor.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rapor
        ws.Columns("F:I").NumberFormat = "#,##0.00"
        ws.Columns("A:I").AutoFit
        MsgBox "SMM Raporu başarıyla çekildi!", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Seçilen tarihlerde kriterlere uygun kayıt bulunamadı.", vbExclamation, "Boş Sonuç"
    End If

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    On Error Resume Next
    If Not rapor Is Nothing Then If rapor.State = 1 Then rapor.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Patladık: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub

' ------------------------------------------------------------
' Sayfa: STMM (Sayfa12)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()
    Dim conn As Object, rs As Object
    Dim ws As Worksheet
    Dim SqlText As String
    Dim SERVER As String, FIRMA As String, SUBE As String, SQLKUL As String, SQLPASS As String
    Dim FIRMANO As String, Donem As String
    Dim BasTarih As String, BitTarih As String
    Dim i As Integer
    
    On Error GoTo Hata_Yakala
    
    Set ws = ActiveSheet
    
    ' Sunucu parametreleri
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SUBE = "0"
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' A1'den Firma Numarası, G1 ve H1'den Tarih Okuma
    FIRMANO = Format(ws.Range("A1").Value, "000")
    
    If FIRMANO = "000" Or FIRMANO = "" Then
        MsgBox "A1 hücresine geçerli bir firma numarası girin!", vbCritical
        Exit Sub
    End If
    
    If Not IsDate(ws.Range("G1").Value) Or Not IsDate(ws.Range("H1").Value) Then
        MsgBox "G1 ve H1 hücrelerine geçerli tarih girin!", vbExclamation
        Exit Sub
    End If
    
    BasTarih = Format(ws.Range("G1").Value, "yyyy-mm-dd")
    BitTarih = Format(ws.Range("H1").Value, "yyyy-mm-dd")
    Donem = "01"
    
    Set conn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")
    
    conn.Open "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";"
    
    SqlText = "SET DATEFORMAT YMD; " & vbCrLf
    SqlText = SqlText & ";WITH StokSayimi AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT ITM.LOGICALREF AS ITEMREF, ITM.CODE AS [TİCARİ MAL KODU], ITM.NAME AS [TİCARİ MAL ADI], " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.TRCODE = 14 THEN STL.AMOUNT ELSE 0 END) AS [DÖNEM BAŞI MİKTAR], " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.AMOUNT ELSE 0 END) AS [GIRIS_MIKTARI], " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.IOCODE IN (3, 4) THEN STL.AMOUNT ELSE 0 END) AS [NET SATIŞ MİKTARI], " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.AMOUNT ELSE -STL.AMOUNT END) AS [ELDE KALAN MİKTAR] " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_ITEMS ITM WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_" & Donem & "_STLINE STL WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 AND STL.LINETYPE NOT IN (2, 3) AND STL.DATE_ IS NOT NULL AND ITM.CARDTYPE = 1 " & vbCrLf
    SqlText = SqlText & "    AND STL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY ITM.LOGICALREF, ITM.CODE, ITM.NAME " & vbCrLf
    SqlText = SqlText & "), " & vbCrLf
    
    SqlText = SqlText & "FaturaAnaliz AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT STL.STOCKREF AS ITEMREF, " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.IOCODE IN (1, 2) THEN STL.VATMATRAH ELSE 0 END) AS [TOPLAM_ALIS_TUTARI], " & vbCrLf
    SqlText = SqlText & "    SUM(CASE WHEN STL.IOCODE IN (3, 4) THEN STL.VATMATRAH ELSE 0 END) AS [NET SATIŞ HASILATI] " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_" & Donem & "_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_" & Donem & "_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = STL.INVOICEREF " & vbCrLf
    SqlText = SqlText & "    INNER JOIN LG_" & FIRMANO & "_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    SqlText = SqlText & "    WHERE STL.CANCELLED = 0 AND INV.CANCELLED = 0 AND STL.LINETYPE NOT IN (2, 3) AND ITM.CARDTYPE = 1 " & vbCrLf
    SqlText = SqlText & "    AND STL.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' " & vbCrLf
    SqlText = SqlText & "    GROUP BY STL.STOCKREF " & vbCrLf
    SqlText = SqlText & ") " & vbCrLf
    
    SqlText = SqlText & "SELECT S.[TİCARİ MAL KODU], S.[TİCARİ MAL ADI], S.[DÖNEM BAŞI MİKTAR], S.[NET SATIŞ MİKTARI], S.[ELDE KALAN MİKTAR], " & vbCrLf
    SqlText = SqlText & "    ROUND(ISNULL(F.[NET SATIŞ HASILATI], 0), 2) AS [NET SATIŞ HASILATI], " & vbCrLf
    SqlText = SqlText & "    ROUND(ISNULL(F.TOPLAM_ALIS_TUTARI, 0) / NULLIF(S.GIRIS_MIKTARI, 0), 4) AS [BİRİM MALİYET], " & vbCrLf
    SqlText = SqlText & "    ROUND(S.[NET SATIŞ MİKTARI] * (ISNULL(F.TOPLAM_ALIS_TUTARI, 0) / NULLIF(S.GIRIS_MIKTARI, 0)), 2) AS [STMM], " & vbCrLf
    SqlText = SqlText & "    ROUND(ISNULL(F.[NET SATIŞ HASILATI], 0) - (S.[NET SATIŞ MİKTARI] * (ISNULL(F.TOPLAM_ALIS_TUTARI, 0) / NULLIF(S.GIRIS_MIKTARI, 0))), 2) AS [BRÜT KÂR / ZARAR], " & vbCrLf
    SqlText = SqlText & "    ROUND(CASE WHEN ISNULL(F.[NET SATIŞ HASILATI], 0) > 0 THEN ((ISNULL(F.[NET SATIŞ HASILATI], 0) - (S.[NET SATIŞ MİKTARI] * (ISNULL(F.TOPLAM_ALIS_TUTARI, 0) / NULLIF(S.GIRIS_MIKTARI, 0)))) / F.[NET SATIŞ HASILATI]) * 100.0 ELSE 0 END, 2) AS [KÂR MARJI %] " & vbCrLf
    SqlText = SqlText & "FROM StokSayimi S " & vbCrLf
    SqlText = SqlText & "LEFT JOIN FaturaAnaliz F ON S.ITEMREF = F.ITEMREF " & vbCrLf
    SqlText = SqlText & "WHERE S.GIRIS_MIKTARI > 0 OR S.[NET SATIŞ MİKTARI] > 0 " & vbCrLf
    SqlText = SqlText & "ORDER BY S.[TİCARİ MAL KODU];"
    
    rs.Open SqlText, conn, 3, 1
    
    ' Eski verileri 3. satırdan itibaren temizle
    ws.Range("A3:Z1048576").ClearContents
    
    If Not rs.EOF Then
        ' Başlıkları doğrudan 3. satıra (yani filtrenin olduğu orijinal yere) yazdırıyoruz
        For i = 0 To rs.Fields.Count - 1
            ws.Cells(3, i + 1).Value = rs.Fields(i).Name
            ws.Cells(3, i + 1).Font.Bold = True
        Next i
        
        ' Verileri de 4. satırdan başlatıyoruz
        ws.Cells(4, 1).CopyFromRecordset rs
        ws.Columns.AutoFit
        MsgBox "Tamamlandı!", vbInformation, "Hizalandı"
    Else
        MsgBox "Seçilen tarihlerde herhangi bir hareket bulunamadı.", vbExclamation, "Veri Yok"
    End If

Temizlik:
    If Not rs Is Nothing Then If rs.State = 1 Then rs.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Set rs = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Patladık: " & Err.Description, vbCritical, "Hata"
    Resume Temizlik
End Sub
