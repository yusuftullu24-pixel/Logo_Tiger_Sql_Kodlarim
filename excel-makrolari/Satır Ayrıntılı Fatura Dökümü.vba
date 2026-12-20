' ============================================================
' Satır Ayrıntılı Fatura Dökümü (Muhasebe Entegrasyonlu ve Cari Hesap Fişleri)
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
    SUBE = "0"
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
    SqlText = SqlText & "     INV.DATE_ AS [TARİH], " & vbCrLf
    SqlText = SqlText & "     INV.FICHENO AS [FİŞ NO], " & vbCrLf
    SqlText = SqlText & "     INV.DOCODE AS [BELGE_NO], " & vbCrLf
    SqlText = SqlText & "     ISNULL(NULLIF(CAST(EMF.JOURNALNO AS VARCHAR), '0'), EMF.FICHENO) AS [YEVMİYE NO], " & vbCrLf
    SqlText = SqlText & "     CASE INV.TRCODE " & vbCrLf
    SqlText = SqlText & "         WHEN 1 THEN 'Satınalma Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 8 THEN 'Toptan Satış Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 6 THEN 'Satınalma İade Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 4 THEN 'Alınan Hizmet Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 13 THEN 'Satınalma Fiyat Farkı Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 3 THEN 'Toptan Satış İade Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 9 THEN 'Verilen Hizmet Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 14 THEN 'Satış Fiyat Farkı Faturası' " & vbCrLf
    SqlText = SqlText & "         WHEN 26 THEN 'Müstahsil Makbuzu' " & vbCrLf
    SqlText = SqlText & "         ELSE 'Diğer' " & vbCrLf
    SqlText = SqlText & "     END AS [FATURA_TURU], " & vbCrLf
    SqlText = SqlText & "     DIV.NAME AS [İŞYERİ], " & vbCrLf
    SqlText = SqlText & "     INV.CYPHCODE AS [Fatura_Özel_Kodu], " & vbCrLf
    SqlText = SqlText & "     ISNULL(WH.NAME, '') AS [AMBAR_ADI], " & vbCrLf
    SqlText = SqlText & "     CLD.CODE AS [CARİ HESAP KODU], " & vbCrLf
    SqlText = SqlText & "     CLD.DEFINITION_ AS [CARİ ADI], " & vbCrLf
    SqlText = SqlText & "     CLD.TAXOFFICE AS [VERGİ DAİRESİ], " & vbCrLf
    SqlText = SqlText & "     ISNULL(NULLIF(CLD.TAXNR, ''), CLD.TCKNO) AS [KİMLİK_NO], " & vbCrLf
    SqlText = SqlText & "     INV.TRNET AS [İŞLEM_DÖVİZİ_TUTARI], " & vbCrLf
    SqlText = SqlText & "     CASE INV.TRCURR " & vbCrLf
    SqlText = SqlText & "         WHEN 0 THEN 'TL' " & vbCrLf
    SqlText = SqlText & "         WHEN 1 THEN 'USD' " & vbCrLf
    SqlText = SqlText & "         WHEN 20 THEN 'EUR' " & vbCrLf
    SqlText = SqlText & "         WHEN 17 THEN 'GBP' " & vbCrLf
    SqlText = SqlText & "         ELSE CAST(INV.TRCURR AS VARCHAR) " & vbCrLf
    SqlText = SqlText & "     END AS [DÖVİZ_BİRİMİ], " & vbCrLf
    SqlText = SqlText & "     CASE " & vbCrLf
    SqlText = SqlText & "         WHEN STL.LINETYPE IN (0,6,7,1,8) THEN ISNULL(ITM.CODE,'') " & vbCrLf
    SqlText = SqlText & "         WHEN STL.LINETYPE = 4 THEN ISNULL(SRV.CODE,'') " & vbCrLf
    SqlText = SqlText & "         ELSE '' " & vbCrLf
    SqlText = SqlText & "     END AS [MALZEME_HİZMET_KODU], " & vbCrLf
    SqlText = SqlText & "     CASE " & vbCrLf
    SqlText = SqlText & "         WHEN STL.LINETYPE IN (0,6,7,1,8) THEN ITM.NAME " & vbCrLf
    SqlText = SqlText & "         WHEN STL.LINETYPE = 2 THEN 'İNDİRİM' " & vbCrLf
    SqlText = SqlText & "         WHEN STL.LINETYPE = 4 THEN SRV.DEFINITION_ " & vbCrLf
    SqlText = SqlText & "         ELSE '' " & vbCrLf
    SqlText = SqlText & "     END AS [AÇIKLAMA], " & vbCrLf
    SqlText = SqlText & "     STL.AMOUNT AS [MİKTAR], " & vbCrLf
    SqlText = SqlText & "     ISNULL(UNT.NAME,'') AS [BİRİMİ], " & vbCrLf
    SqlText = SqlText & "     ISNULL(ITM.GTIPCODE, '') AS [GTIP_NO], " & vbCrLf
    SqlText = SqlText & "     STL.VATMATRAH AS [KDV_MATRAH], " & vbCrLf
    SqlText = SqlText & "     STL.ADDTAXAMOUNT AS [EK_VERGİ], " & vbCrLf
    SqlText = SqlText & "     STL.VATAMNT AS [KDV_TUTARI], " & vbCrLf
    SqlText = SqlText & "     STL.VAT AS [KDV_ORANI], " & vbCrLf
    SqlText = SqlText & "     STL.DEDUCTCODE AS [TEVKİFAT_KODU], " & vbCrLf
    SqlText = SqlText & "     INV.TRADINGGRP AS [TİCARİ_İŞLEM_GRUBU], " & vbCrLf
    SqlText = SqlText & "     ISNULL(LGUSER.NAME,'') AS [KULLANICI ADI], " & vbCrLf
    SqlText = SqlText & "     INV.SPECODE AS [FATURA_ÖZEL_KODU], " & vbCrLf
    SqlText = SqlText & "     CASE " & vbCrLf
    SqlText = SqlText & "         WHEN INV.TRCODE IN (13,14) THEN " & vbCrLf
    SqlText = SqlText & "             CASE " & vbCrLf
    SqlText = SqlText & "                 WHEN INV.DECPRDIFF = 1 THEN 'AZALTILACAK' " & vbCrLf
    SqlText = SqlText & "                 WHEN INV.DECPRDIFF = 0 THEN 'ARTIRILACAK' " & vbCrLf
    SqlText = SqlText & "                 ELSE '' " & vbCrLf
    SqlText = SqlText & "             END " & vbCrLf
    SqlText = SqlText & "         ELSE '' " & vbCrLf
    SqlText = SqlText & "     END AS [FİYAT_FARKI_TÜRÜ], " & vbCrLf
    SqlText = SqlText & "     CASE WHEN INV.TRCODE IN (13,14) THEN (SELECT INVV.DATE_ FROM LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE AS INVV WHERE INVV.LOGICALREF IN (SELECT STLL.INVOICEREF FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE AS STLL WHERE STLL.LOGICALREF=STL.SOURCELINK)) ELSE NULL END AS [FF_FATURA_TARİHİ], " & vbCrLf
    SqlText = SqlText & "     CASE WHEN INV.TRCODE IN (13,14) THEN (SELECT INVV.FICHENO FROM LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE AS INVV WHERE INVV.LOGICALREF IN (SELECT STLL.INVOICEREF FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE AS STLL WHERE STLL.LOGICALREF=STL.SOURCELINK)) ELSE '' END AS [FF_FATURA_NO], " & vbCrLf
    SqlText = SqlText & "     ISNULL(STF.FICHENO, '') AS [İRSALİYE NO], " & vbCrLf
    SqlText = SqlText & "     STF.DATE_ AS [İRSALİYE TARİHİ], " & vbCrLf
    SqlText = SqlText & "     STL.OWNER AS [KAYNAK FATURA NO], " & vbCrLf
    SqlText = SqlText & "     STL.SPECODE2 AS [KAYNAK FATURA TARİHİ], " & vbCrLf
    SqlText = SqlText & "     ISNULL(ACC.CODE, '') AS [MUH_KODU], " & vbCrLf
    SqlText = SqlText & "     ISNULL(ACC.DEFINITION_, '') AS [MUH_AÇIKLAMASI], " & vbCrLf
    SqlText = SqlText & "     ISNULL(((STL.TOTAL - STL.DISTDISC) / NULLIF((SELECT SUM(S3.TOTAL - S3.DISTDISC) FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE S3 WITH(NOLOCK) WHERE S3.INVOICEREF = STL.INVOICEREF AND S3.ACCOUNTREF = STL.ACCOUNTREF), 0)) * ISNULL((SELECT SUM(EMF_SUB.DEBIT + EMF_SUB.CREDIT) FROM LG_" & Sayfa9.Cells(1, 6) & "_01_EMFLINE EMF_SUB WITH(NOLOCK) WHERE EMF_SUB.ACCFICHEREF = INV.ACCFICHEREF AND EMF_SUB.ACCOUNTREF = STL.ACCOUNTREF AND INV.ACCFICHEREF > 0), 0), 0) AS [SATIR_MUHASEBE_MATRAH_TUTARI], " & vbCrLf
    SqlText = SqlText & "     ISNULL(VATACC.CODE, '') AS [KDV_MUH_KODU], " & vbCrLf
    SqlText = SqlText & "     ISNULL(VATACC.DEFINITION_, '') AS [KDV_MUH_ACIKLAMASI], " & vbCrLf
    SqlText = SqlText & "     ISNULL((STL.VATAMNT / NULLIF((SELECT SUM(S2.VATAMNT) FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE S2 WITH(NOLOCK) WHERE S2.INVOICEREF = STL.INVOICEREF AND S2.VATACCREF = STL.VATACCREF), 0)) * ISNULL((SELECT SUM(EMF_SUB.DEBIT + EMF_SUB.CREDIT) FROM LG_" & Sayfa9.Cells(1, 6) & "_01_EMFLINE EMF_SUB WITH(NOLOCK) WHERE EMF_SUB.ACCFICHEREF = INV.ACCFICHEREF AND EMF_SUB.ACCOUNTREF = STL.VATACCREF AND INV.ACCFICHEREF > 0), 0), 0) AS [SATIR_MUHASEBE_KDV_TUTARI] " & vbCrLf
    SqlText = SqlText & " FROM LG_" & Sayfa9.Cells(1, 6) & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_01_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = STL.INVOICEREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_01_STFICHE STF WITH(NOLOCK) ON STL.STFICHEREF = STF.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_CLCARD CLD WITH(NOLOCK) ON INV.CLIENTREF = CLD.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_ITEMS ITM WITH(NOLOCK) ON ITM.LOGICALREF = STL.STOCKREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_UNITSETL UNT WITH(NOLOCK) ON STL.UOMREF = UNT.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_SRVCARD SRV WITH(NOLOCK) ON STL.STOCKREF = SRV.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN L_CAPIUSER LGUSER WITH(NOLOCK) ON INV.CAPIBLOCK_CREATEDBY = LGUSER.NR " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_EMUHACC ACC WITH(NOLOCK) ON STL.ACCOUNTREF = ACC.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_EMUHACC VATACC WITH(NOLOCK) ON STL.VATACCREF = VATACC.LOGICALREF " & vbCrLf
    SqlText = SqlText & " LEFT JOIN L_CAPIDIV DIV WITH(NOLOCK) ON INV.BRANCH = DIV.NR AND DIV.FIRMNR = " & Sayfa9.Cells(1, 6) & vbCrLf
    SqlText = SqlText & " LEFT JOIN L_CAPIWHOUSE WH WITH(NOLOCK) ON STL.SOURCEINDEX = WH.NR AND WH.FIRMNR = " & Sayfa9.Cells(1, 6) & vbCrLf
    SqlText = SqlText & " LEFT JOIN LG_" & Sayfa9.Cells(1, 6) & "_01_EMFICHE EMF WITH(NOLOCK) ON INV.ACCFICHEREF = EMF.LOGICALREF " & vbCrLf
    SqlText = SqlText & " WHERE INV.DATE_ BETWEEN '" & Format(Sayfa9.Cells(1, 3).Value, "yyyy-MM-dd") & "' AND '" & Format(Sayfa9.Cells(1, 4).Value, "yyyy-MM-dd") & "' " & vbCrLf
    SqlText = SqlText & "   AND INV.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "   AND STL.LINETYPE NOT IN (2,3,7) "

    rapor.Open SqlText, conn

    ' Temizliği A3'ten başlatıyoruz ki eski başlıklar da süpürülsün
    Sayfa9.Range("A3:AZ" & Sayfa9.Rows.Count).ClearContents

    If Not rapor.EOF Then
        Sayfa9.Activate
        
        ' SQL sorgundaki sütun isimlerini A3 satırına sırayla dizme
        Dim i As Long
        For i = 0 To rapor.Fields.Count - 1
            Sayfa9.Cells(3, i + 1).Value = rapor.Fields(i).Name
        Next i
        
        ' Verileri başlıkların hemen altına, A4'e doldurma
        Sayfa9.Cells(4, 1).CopyFromRecordset rapor
        MsgBox "...::: Güncelleme Tamamlandı :::...", vbOKOnly, "Durum"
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
