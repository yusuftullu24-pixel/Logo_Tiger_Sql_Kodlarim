' ============================================================
' Satır Ayrıntılı Fatura Dökümü (Hacim ve Cari Hesap Fişleri)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: RAPOR (Sayfa9)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset

    Dim SERVER As String
    Dim FIRMA As String
    Dim SUBE As String
    Dim SQLKUL As String
    Dim SQLPASS As String

    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    Dim SqlText As String

    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 300
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With

  ' SQL SORGUSU BAŞLANGICI
    SqlText = ""
    
    SqlText = SqlText & " SELECT " & vbCrLf
    SqlText = SqlText & " INV.DATE_, " & vbCrLf
    SqlText = SqlText & " INV.FICHENO, " & vbCrLf
    SqlText = SqlText & " INV.DOCODE AS BELGE_NO, " & vbCrLf
    
    SqlText = SqlText & " CASE INV.TRCODE " & vbCrLf
    SqlText = SqlText & "    WHEN 1 THEN 'Satınalma Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 8 THEN 'Toptan Satış Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 6 THEN 'Satınalma İade Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 4 THEN 'Alınan Hizmet Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 13 THEN 'Satınalma Fiyat Farkı Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 3 THEN 'Toptan Satış İade Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 9 THEN 'Verilen Hizmet Faturası' " & vbCrLf
    SqlText = SqlText & "    WHEN 14 THEN 'Satış Fiyat Farkı Faturası' " & vbCrLf
    SqlText = SqlText & "    ELSE 'Diğer' " & vbCrLf
    SqlText = SqlText & " END AS FATURA_TURU, " & vbCrLf

    SqlText = SqlText & " DIV.NAME AS [İŞYERİ]," & vbCrLf
    
    SqlText = SqlText & " CLD.CODE AS [CARİ HESAP KODU], " & vbCrLf
    SqlText = SqlText & " CLD.DEFINITION_, " & vbCrLf
    SqlText = SqlText & " CLD.TAXOFFICE, " & vbCrLf
    SqlText = SqlText & " ISNULL(NULLIF(CLD.TAXNR, ''), CLD.TCKNO) AS KIMLIK_NO, " & vbCrLf

    SqlText = SqlText & " CASE " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE IN (0,6,7,1,8) THEN ISNULL(ITM.CODE,'') " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE = 4 THEN ISNULL(SRV.CODE,'') " & vbCrLf
    SqlText = SqlText & "        ELSE '' " & vbCrLf
    SqlText = SqlText & " END AS ITEM_CODE, " & vbCrLf

    SqlText = SqlText & " CASE " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE IN (0,6,7,1,8) THEN ITM.NAME " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE = 2 THEN 'INDIRIM' " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE = 4 THEN SRV.DEFINITION_ " & vbCrLf
    SqlText = SqlText & "        ELSE '' " & vbCrLf
    SqlText = SqlText & " END AS ITEM_DESCRIPTION, " & vbCrLf
    
    
    SqlText = SqlText & " CASE " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE IN (0,6,7,1,8) THEN ITM.NAME2 " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE = 2 THEN 'INDIRIM' " & vbCrLf
    SqlText = SqlText & "        WHEN STL.LINETYPE = 4 THEN SRV.DEFINITION_ " & vbCrLf
    SqlText = SqlText & "        ELSE '' " & vbCrLf
    SqlText = SqlText & " END AS ITEM_DESCRIPTION2, " & vbCrLf
    
    

    SqlText = SqlText & " STL.AMOUNT, " & vbCrLf
    SqlText = SqlText & " ISNULL(UNT.NAME,'') AS BIRIMI, " & vbCrLf
    
    ' GTIP_NO'DAN SONRAYA MALZEME HACMİ EKLENDİ
    SqlText = SqlText & " ISNULL(ITM.GTIPCODE, '') AS GTIP_NO, " & vbCrLf
    SqlText = SqlText & " CASE WHEN STL.LINETYPE IN (0,1,6,7,8) THEN ISNULL(ITMU.VOLUME_, 0) ELSE 0 END AS MALZEME_HACMI, " & vbCrLf
    
    SqlText = SqlText & " STL.VATMATRAH, " & vbCrLf
    SqlText = SqlText & " STL.ADDTAXAMOUNT, " & vbCrLf
    SqlText = SqlText & " STL.VATAMNT, " & vbCrLf
    SqlText = SqlText & " STL.VAT, " & vbCrLf
    SqlText = SqlText & " STL.DEDUCTCODE AS TEVKIFAT_KODU, " & vbCrLf
    SqlText = SqlText & " INV.TRADINGGRP AS TICARI_ISLEM_GRUBU, " & vbCrLf
    SqlText = SqlText & " ISNULL(LGUSER.NAME,'') AS [KULLANICI ADI], " & vbCrLf
    SqlText = SqlText & " INV.SPECODE AS FATURA_OZEL_KODU, " & vbCrLf
    
    SqlText = SqlText & " CASE " & vbCrLf
    SqlText = SqlText & "    WHEN INV.TRCODE IN (13,14) THEN " & vbCrLf
    SqlText = SqlText & "      CASE " & vbCrLf
    SqlText = SqlText & "        WHEN INV.DECPRDIFF = 1 THEN 'AZALTILACAK' " & vbCrLf
    SqlText = SqlText & "        WHEN INV.DECPRDIFF = 0 THEN 'ARTIRILACAK' " & vbCrLf
    SqlText = SqlText & "        ELSE '' " & vbCrLf
    SqlText = SqlText & "      END " & vbCrLf
    SqlText = SqlText & "    ELSE '' " & vbCrLf
    SqlText = SqlText & " END AS TURU, " & vbCrLf
    
    SqlText = SqlText & " STL.OWNER AS [MAL SAHİBİ], " & vbCrLf
    SqlText = SqlText & " STL.SPECODE2 AS HAREKET_OZEL_KODU2, " & vbCrLf
    
    SqlText = SqlText & " ISNULL(ACC.CODE, '') AS [MUH_KODU], " & vbCrLf
    SqlText = SqlText & " ISNULL(ACC.DEFINITION_, '') AS [MUH_ACIKLAMASI], " & vbCrLf
    
    SqlText = SqlText & " ISNULL(VATACC.CODE, '') AS [KDV_MUH_KODU], " & vbCrLf
    SqlText = SqlText & " ISNULL(VATACC.DEFINITION_, '') AS [KDV_MUH_ACIKLAMASI], " & vbCrLf
    
    ' --- FİYAT FARKI (MEVCUT ALANLARIN) ---
    SqlText = SqlText & "  CASE WHEN INV.TRCODE IN (13,14) THEN (SELECT INVV.DATE_ FROM LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE AS INVV WHERE INVV.LOGICALREF IN ((SELECT INVOICEREF FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE AS STLL WHERE STLL.LOGICALREF=STL.SOURCELINK)))  ELSE NULL END," & vbCrLf
    SqlText = SqlText & "  CASE WHEN INV.TRCODE IN (13,14) THEN (SELECT INVV.FICHENO FROM LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE AS INVV WHERE INVV.LOGICALREF IN ((SELECT INVOICEREF FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE AS STLL WHERE STLL.LOGICALREF=STL.SOURCELINK)))  ELSE '' END, " & vbCrLf

    ' --- YENİ EKLENEN İRSALİYE BİLGİLERİ (EN SONDA) ---
    SqlText = SqlText & " ISNULL(STF.FICHENO, '') AS [İRSALİYE NO], " & vbCrLf
    SqlText = SqlText & " STF.DATE_ AS [İRSALİYE TARİHİ] " & vbCrLf
    
    ' --- FROM VE JOINLER ---
    SqlText = SqlText & " FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = STL.INVOICEREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_01_STFICHE STF WITH(NOLOCK) ON STL.STFICHEREF = STF.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_CLCARD CLD WITH(NOLOCK) ON INV.CLIENTREF = CLD.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    
    ' HACİM BİLGİSİ İÇİN ITMUNITA JOINİ EKLENDİ
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_ITMUNITA ITMU WITH(NOLOCK) ON ITMU.ITEMREF = STL.STOCKREF AND ITMU.LINENR = 1 " & vbCrLf
    
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_UNITSETL UNT WITH(NOLOCK) ON STL.UOMREF = UNT.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_SRVCARD SRV WITH(NOLOCK) ON STL.STOCKREF = SRV.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN L_CAPIUSER LGUSER WITH(NOLOCK) ON INV.CAPIBLOCK_CREATEDBY = LGUSER.NR " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_EMUHACC ACC WITH(NOLOCK) ON STL.ACCOUNTREF = ACC.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_EMUHACC VATACC WITH(NOLOCK) ON STL.VATACCREF = VATACC.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN L_CAPIDIV DIV WITH(NOLOCK) ON INV.BRANCH = DIV.NR AND DIV.FIRMNR = " & Sayfa9.Cells(1, 6) & "" & vbCrLf
    
    ' --- FİLTRELER ---
    SqlText = SqlText & " WHERE INV.DATE_ BETWEEN '" & Format(Sayfa9.Cells(1, 3).Value, "yyyyMMdd") & "' AND '" & Format(Sayfa9.Cells(1, 4).Value, "yyyyMMdd") & "' " & vbCrLf
    SqlText = SqlText & " AND INV.TRCODE IN (" & Sayfa9.Cells(1, 5) & ") " & vbCrLf
    SqlText = SqlText & " AND STL.LINETYPE NOT IN (2,3,7) " & vbCrLf
    SqlText = SqlText & " AND INV.CANCELLED = 0 "

    rapor.Open SqlText, conn

    ' Dinamik satır temizliği
    Sayfa9.Range("A4:AZ" & Sayfa9.Rows.Count).ClearContents

    If Not rapor.EOF Then
        Sayfa9.Activate
        Sayfa9.Cells(4, 1).Select
        Worksheets("RAPOR").Cells(4, 1).CopyFromRecordset rapor
        MsgBox "...::: Güncelleme Tamamlandı :::...", vbOKOnly, "Rival Yazılım"
    Else
        MsgBox "Kayıt bulunamadı!", vbExclamation, "Bilgi"
    End If

    rapor.Close
    conn.Close
    Set rapor = Nothing
    Set conn = Nothing

End Sub

' ------------------------------------------------------------
' Sayfa: CARİ HESAP FİŞLERİ (Sayfa1)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("CARİ HESAP FİŞLERİ")

    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    ' Bağlantı
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With

    ' SQL sorgusu (sadece fiş satır bilgileri)
    Dim SqlText As String
SqlText = ""
SqlText = SqlText & "SET DATEFORMAT DMY "
SqlText = SqlText & " SELECT "
SqlText = SqlText & " CLD.CODE AS [Cari Kodu],"
SqlText = SqlText & " CLD.DEFINITION_ AS [Cari Unvan],"
SqlText = SqlText & " CASE WHEN CLF.TRCODE = 46 THEN 'Alınan Serbest Meslek Makbuzu' "
SqlText = SqlText & "      WHEN CLF.TRCODE = 6 THEN 'Kur Farkı Fişi' END AS [Fiş Türü],"
SqlText = SqlText & " CLF.DATE_ AS [Tarih],"
SqlText = SqlText & " CLF.TRANNO AS [Fiş No],"
SqlText = SqlText & " CLF.DOCODE AS [Belge No],"
SqlText = SqlText & " CLF.LINEEXP AS [Açıklama],"
SqlText = SqlText & " CLF.AMOUNT AS [Matrah],"
SqlText = SqlText & " CLF.VATRATE AS [KDV Oranı],"
SqlText = SqlText & " (CLF.AMOUNT * CLF.VATRATE / 100) AS [KDV Tutarı]"
SqlText = SqlText & " FROM LG_" & ws.Range("B1").Value & "_01_CLFLINE CLF"
SqlText = SqlText & " LEFT JOIN LG_" & ws.Range("B1").Value & "_CLCARD CLD ON CLF.CLIENTREF = CLD.LOGICALREF"
SqlText = SqlText & " WHERE CLF.TRCODE IN (46,6)"
SqlText = SqlText & " AND CLF.DATE_ BETWEEN '" & ws.Range("D2").Value & "' AND '" & ws.Range("E2").Value & "'"
SqlText = SqlText & " AND CLF.CANCELLED = 0"
SqlText = SqlText & " ORDER BY CLF.DATE_, CLF.TRANNO"



    ' Veriyi çek
    rs.Open SqlText, conn

    ws.Range("A5:Z65536").ClearContents ' kolon genişletildi
    ws.Range("A5").CopyFromRecordset rs

    rs.Close
    conn.Close

    MsgBox "Cari Hesap Fişleri (SMM) Raporu Hazır.", vbInformation, "Logo Tiger"

End Sub
