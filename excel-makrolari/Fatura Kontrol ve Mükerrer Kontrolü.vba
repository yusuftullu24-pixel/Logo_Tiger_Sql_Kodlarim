' ============================================================
' Fatura Kontrol ve Mükerrer Fatura Kontrolü
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SUBE As String, SQLKUL As String, SQLPASS As String
    Dim SQLText As String
    Dim ws As Worksheet
    Dim sonSatir As Long, i As Long
    Dim mukerrerSayaci As Long
    
    ' Performans artırma (Ekranı dondur)
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Çalışılacak sayfa
    Set ws = Sayfa9
    
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SUBE = "0"
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' ADO Connection Yapılandırması
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 120
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    
    ' --- DEDEK TİF SQL SORGU METNİ ---
    SQLText = ""
    SQLText = SQLText & "SELECT " & vbCrLf
    SQLText = SQLText & "    INV.DATE_ AS [TARIH], " & vbCrLf
    SQLText = SQLText & "    INV.FICHENO AS [FATURA NO], " & vbCrLf
    SQLText = SQLText & "    INV.DOCODE AS [BELGE NO], " & vbCrLf
    SQLText = SQLText & "    ISNULL(NULLIF(EMF.JOURNALNO, ''), EMF.FICHENO) AS [YEVMİYE NO], " & vbCrLf
    SQLText = SQLText & "    CASE INV.TRCODE " & vbCrLf
    SQLText = SQLText & "        WHEN 1 THEN 'Satınalma Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 8 THEN 'Toptan Satış Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 6 THEN 'Satınalma İade Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 4 THEN 'Alınan Hizmet Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 13 THEN 'Satınalma Fiyat Farkı Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 3 THEN 'Toptan Satış İade Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 9 THEN 'Verilen Hizmet Faturası' " & vbCrLf
    SQLText = SQLText & "        WHEN 14 THEN 'Satış Fiyat Farkı Faturası' " & vbCrLf
    SQLText = SQLText & "        ELSE 'Diğer' " & vbCrLf
    SQLText = SQLText & "    END AS [FATURA TÜRÜ], " & vbCrLf
    SQLText = SQLText & "    CLD.CODE AS [CARİ HESAP KODU], " & vbCrLf
    SQLText = SQLText & "    CLD.DEFINITION_ AS [UNVAN], " & vbCrLf
    SQLText = SQLText & "    CLD.TAXOFFICE AS [VERGİ DAİRESİ], " & vbCrLf
    SQLText = SQLText & "    ISNULL(NULLIF(CLD.TAXNR,''), CLD.TCKNO) AS [KİMLİK NO], " & vbCrLf
    SQLText = SQLText & "    SUM(STL.VATMATRAH) AS [MATRAH], " & vbCrLf
    SQLText = SQLText & "    SUM(STL.ADDTAXAMOUNT) AS [EK VERGİ MATRAH], " & vbCrLf
    SQLText = SQLText & "    SUM(STL.VATAMNT) AS [KDV TUTARI], " & vbCrLf
    SQLText = SQLText & "    SUM(STL.VATMATRAH + STL.VATAMNT) AS [FATURA TOPLAMI], " & vbCrLf
    SQLText = SQLText & "    INV.TRADINGGRP AS [TICARI_ISLEM_GRUBU], " & vbCrLf
    SQLText = SQLText & "    CASE " & vbCrLf
    SQLText = SQLText & "        WHEN INV.TRCODE IN (13, 14) AND INV.DECPRDIFF = 1 THEN 'AZALTILACAK' " & vbCrLf
    SQLText = SQLText & "        WHEN INV.TRCODE IN (13, 14) AND INV.DECPRDIFF = 0 THEN 'ARTIRILACAK' " & vbCrLf
    SQLText = SQLText & "        ELSE '' " & vbCrLf
    SQLText = SQLText & "    END AS [TÜRÜ], " & vbCrLf
    SQLText = SQLText & "    MAX(STL.DEDUCTIONPART1) AS [TEVKIFAT_PAY], " & vbCrLf
    SQLText = SQLText & "    MAX(STL.DEDUCTIONPART2) AS [TEVKIFAT_PAYDA], " & vbCrLf
    SQLText = SQLText & "    MAX(STL.DEDUCTCODE) AS [TEVKIFAT_KODU], " & vbCrLf
    SQLText = SQLText & "    MAX(STL.VATEXCEPTCODE) AS [KDV_MUAFIYET_KODU], " & vbCrLf
    SQLText = SQLText & "    ISNULL(LGUSER.NAME, '') AS [KULLANICI ADI], " & vbCrLf
    SQLText = SQLText & "    INV.SPECODE AS [FATURA_OZEL_KODU], " & vbCrLf
    SQLText = SQLText & "    INV.DOCTRACKINGNR AS [BELGE İZLEME NO], " & vbCrLf
    SQLText = SQLText & "    CASE INV.CANCELLED " & vbCrLf
    SQLText = SQLText & "        WHEN 1 THEN 'EVET İPTAL' " & vbCrLf
    SQLText = SQLText & "        WHEN 0 THEN 'HAYIR' " & vbCrLf
    SQLText = SQLText & "        ELSE 'BİLİNMİYOR' " & vbCrLf
    SQLText = SQLText & "    END AS [İPTAL DURUMU], " & vbCrLf
    SQLText = SQLText & "    ISNULL(NULLIF(CLD.TAXNR,''), CLD.TCKNO) + ' ' + RIGHT(INV.FICHENO, 3) + ' ' + CAST(SUM(STL.VATAMNT) AS VARCHAR) AS [BIRLESIK KONTROL], " & vbCrLf
    SQLText = SQLText & "    CASE " & vbCrLf
    SQLText = SQLText & "        WHEN COUNT(*) OVER(PARTITION BY ISNULL(NULLIF(CLD.TAXNR,''), CLD.TCKNO) + ' ' + RIGHT(INV.FICHENO, 3) + ' ' + CAST(SUM(STL.VATAMNT) AS VARCHAR)) > 1 " & vbCrLf
    SQLText = SQLText & "        THEN 'Mükerrer olabilir' " & vbCrLf
    SQLText = SQLText & "        ELSE '' " & vbCrLf
    SQLText = SQLText & "    END AS [MUKERRER DURUMU] " & vbCrLf
    SQLText = SQLText & "FROM LG_" & ws.Cells(1, 6).Value & "_01_STLINE STL WITH(NOLOCK) " & vbCrLf
    SQLText = SQLText & "LEFT JOIN LG_" & ws.Cells(1, 6).Value & "_01_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = STL.INVOICEREF " & vbCrLf
    SQLText = SQLText & "LEFT JOIN LG_" & ws.Cells(1, 6).Value & "_CLCARD CLD WITH(NOLOCK) ON INV.CLIENTREF = CLD.LOGICALREF " & vbCrLf
    SQLText = SQLText & "LEFT JOIN L_CAPIUSER LGUSER WITH(NOLOCK) ON INV.CAPIBLOCK_CREATEDBY = LGUSER.NR " & vbCrLf
    SQLText = SQLText & "LEFT JOIN LG_" & ws.Cells(1, 6).Value & "_01_EMFICHE EMF WITH(NOLOCK) ON INV.ACCFICHEREF = EMF.LOGICALREF " & vbCrLf
    SQLText = SQLText & "WHERE INV.DATE_ BETWEEN '" & Format(ws.Cells(1, 3).Value, "yyyy-MM-dd") & "' AND '" & Format(ws.Cells(1, 4).Value, "yyyy-MM-dd") & "' " & vbCrLf
    
    If ws.Cells(1, 5).Value <> "" Then
        SQLText = SQLText & "  AND INV.TRCODE IN (" & ws.Cells(1, 5).Value & ") " & vbCrLf
    End If
    
    SQLText = SQLText & "  AND STL.LINETYPE NOT IN (2, 3, 7) " & vbCrLf
    SQLText = SQLText & "  AND INV.CANCELLED IN (0, 1) " & vbCrLf
    SQLText = SQLText & "GROUP BY " & vbCrLf
    SQLText = SQLText & "    INV.DATE_, INV.FICHENO, INV.DOCODE, CLD.CODE, CLD.DEFINITION_, CLD.TAXOFFICE, " & vbCrLf
    SQLText = SQLText & "    CLD.TAXNR, CLD.TCKNO, INV.TRADINGGRP, INV.TRCODE, INV.DECPRDIFF, INV.DOCTRACKINGNR, " & vbCrLf
    SQLText = SQLText & "    LGUSER.NAME, INV.SPECODE, INV.CANCELLED, EMF.JOURNALNO, EMF.FICHENO "

    ' Sorguyu Çalıştır
    rapor.Open SQLText, conn
    
    ' Eski Verileri ve Renkleri Temizle
    ws.Range("A4:AZ1000000").ClearContents
    ws.Range("A4:AZ1000000").Interior.Color = xlNone
    
    ' Veriyi Yapıştır
    If Not rapor.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rapor
    End If
    
    ' --- MÜKERRER KAYITLARI SARIYA BOYAMA OPERASYONU ---
    sonSatir = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    mukerrerSayaci = 0
    
    ' SQL'deki [MUKERRER DURUMU] Kolonu 25. Kolondadır (Y Sütunu)
    Const MUKERRER_SUTUN As Long = 25
    
    If sonSatir >= 4 Then
        For i = 4 To sonSatir
            If ws.Cells(i, MUKERRER_SUTUN).Value = "Mükerrer olabilir" Then
                ' Satırın tamamını (A'dan Y'ye kadar) Civciv Sarısına Boya!
                ws.Range(ws.Cells(i, 1), ws.Cells(i, MUKERRER_SUTUN)).Interior.Color = vbYellow
                mukerrerSayaci = mukerrerSayaci + 1
            End If
        Next i
    End If

    ' Temizlik ve Bağlantıları Kapatma
    rapor.Close
    conn.Close
    Set rapor = Nothing
    Set conn = Nothing

    ' Ayarları geri aç
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    ' Kullanıcıya Şov Yapma Bildirimi
    If mukerrerSayaci > 0 Then
        MsgBox "Aksiyon Tamamlandı! Toplam " & mukerrerSayaci & " adet 'Mükerrer Olabilir' satır tespit edildi ve SARI renkle işaretlendi. ??", vbExclamation, "Mükerrer Avcısı"
    Else
        MsgBox "Rapor çekildi. Tertemiz! Hiçbir mükerrer şüphesi olan kayıt bulunamadı. ??", vbInformation, "İşlem Başarılı"
    End If
    
End Sub
