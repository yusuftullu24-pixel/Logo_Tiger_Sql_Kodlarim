' ============================================================
' Ayrıntılı Muavin (Ekleyen ve Değiştiren Bilgisiyle)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()

    On Error GoTo HATA

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset

    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim d1 As Date, d2 As Date
    Dim baslangic As String, bitis As String
    Dim SqlText As String
    Dim wsR As Worksheet
    Dim FNo As String

    ' --- Sayfayı al ---
    Set wsR = Worksheets("MUAVİN")
    
    ' --- Firma Numarası (E1) ve Tarihleri (C1-D1) Al ---
    FNo = Format(wsR.Range("E1").Value, "000")
    
    If FNo = "000" Or FNo = "" Then
        MsgBox "E1 hücresine geçerli bir firma numarası (ör: 001) girin!", vbCritical
        Exit Sub
    End If

    ' --- Tarihleri doğrula ---
    If Not IsDate(wsR.Range("C1").Value) Or Not IsDate(wsR.Range("D1").Value) Then
        MsgBox "Lütfen C1 ve D1 hücrelerine geçerli tarih girin.", vbExclamation
        Exit Sub
    End If

    d1 = CDate(wsR.Range("C1").Value)
    d2 = CDate(wsR.Range("D1").Value)

    If d1 > d2 Then
        Dim tmp As Date: tmp = d1: d1 = d2: d2 = tmp
    End If

    ' SQL için formatla (ISO Format)
    baslangic = Format$(d1, "yyyy-mm-dd")
    bitis = Format$(d2, "yyyy-mm-dd")

    ' --- SQL bağlantı bilgileri ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    ' --- Bağlantı ---
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With

  ' --- SQL Sorgusu (Ham Tarih Formatı ile) ---
    SqlText = ""
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "ACC.CODE AS [HESAP KODU], "                             ' 1
    SqlText = SqlText & "ACC.DEFINITION_ AS [HESAP AÇIKLAMASI], "               ' 2
    SqlText = SqlText & "EMFL.DATE_ AS [TARIH], "                               ' 3 (Excel bunu Tarih görür)
    SqlText = SqlText & "EMF.FICHENO AS [FIS NO], "                             ' 4
    SqlText = SqlText & "EMF.JOURNALNO AS [YEVMİYE NO], "                       ' 5
    SqlText = SqlText & "ISNULL(INV.FICHENO, '') AS [FATURA NO], "               ' 6
    SqlText = SqlText & "EMFL.LINEEXP AS [ACIKLAMA], "                          ' 7
    
    ' Fiş Türü
    SqlText = SqlText & "CASE EMFL.TRCODE WHEN 1 THEN 'Açılış' WHEN 2 THEN 'Tahsil Fişi' WHEN 3 THEN 'Tediye Fişi' "
    SqlText = SqlText & "WHEN 4 THEN 'Mahsup Fişi' WHEN 6 THEN 'Kur Farkı' WHEN 7 THEN 'Kapanış Fişi' ELSE 'Bilinmiyor' END AS [FIS TURU], " ' 8

    ' --- AÇIKLAMA'ya göre fatura türü ---
    SqlText = SqlText & "CASE "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%TOPTAN SATIŞ İADE FATURASI%' THEN 'Toptan Satış İade Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%TOPTAN SATIŞ FATURASI%' THEN 'Toptan Satış Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA İADE FATURASI%' THEN 'Satınalma İade Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA FATURASI%' THEN 'Satınalma Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%VERİLEN HİZMET FATURASI%' THEN 'Verilen Hizmet Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%ALINAN HİZMET FATURASI%' THEN 'Alınan Hizmet Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%ALINAN SERBEST MESLEK MAKBUZU%' THEN 'Alınan Serbest Meslek Makbuzu' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATIŞ FİYAT FARKI FATURASI%' THEN 'Satış Fiyat Farkı Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA FİYAT FARKI FATURASI%' THEN 'Satınalma Fiyat Farkı Faturası' "
    SqlText = SqlText & "ELSE 'Diğer' END AS FATURA_TURU, "                     ' 9

    SqlText = SqlText & "EMFL.DEBIT AS [BORC], "                                 ' 10
    SqlText = SqlText & "EMFL.CREDIT AS [ALACAK], "                               ' 11
    
    ' Bakiye
    SqlText = SqlText & "SUM(EMFL.DEBIT - EMFL.CREDIT) OVER (PARTITION BY EMFL.ACCOUNTREF ORDER BY EMFL.DATE_, EMFL.LOGICALREF) AS [BAKIYE], " ' 12
    
    ' Tarihleri Ham (Date) Formatında Gönderiyoruz
    SqlText = SqlText & "EMF.CAPIBLOCK_CREADEDDATE AS [EKLEME TARIHI], "          ' 13
    SqlText = SqlText & "EMF.CAPIBLOCK_MODIFIEDDATE AS [DEGISTIRME TARIHI], "    ' 14
    SqlText = SqlText & "U1.NAME AS [EKLEYEN KULLANICI], "                        ' 15
    SqlText = SqlText & "ISNULL(U2.NAME, '') AS [SON DEGISTIREN] "                ' 16

    SqlText = SqlText & "FROM LG_" & FNo & "_01_EMFLINE EMFL WITH(NOLOCK) "
    SqlText = SqlText & "LEFT JOIN LG_" & FNo & "_01_EMFICHE EMF WITH(NOLOCK) ON EMF.LOGICALREF = EMFL.ACCFICHEREF "
    SqlText = SqlText & "LEFT JOIN LG_" & FNo & "_01_INVOICE INV WITH(NOLOCK) ON INV.LOGICALREF = EMF.SOURCEFREF "
    SqlText = SqlText & "LEFT JOIN LG_" & FNo & "_EMUHACC ACC WITH(NOLOCK) ON ACC.LOGICALREF = EMFL.ACCOUNTREF "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U1 ON U1.NR = EMF.CAPIBLOCK_CREATEDBY "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U2 ON U2.NR = EMF.CAPIBLOCK_MODIFIEDBY "
    
    SqlText = SqlText & "WHERE EMFL.CANCELLED = 0 AND EMFL.DATE_ BETWEEN '" & baslangic & "' AND '" & bitis & "' "
    SqlText = SqlText & "ORDER BY ACC.CODE, EMFL.DATE_, EMFL.LOGICALREF "

    ' --- Verileri Temizle ve Yaz ---
    rapor.Open SqlText, conn
    wsR.Range("A4:Z1048576").ClearContents
    wsR.Cells(4, 1).CopyFromRecordset rapor

KAPAT:
    On Error Resume Next
    If Not rapor Is Nothing Then If rapor.State = 1 Then rapor.Close
    Set rapor = Nothing
    If conn.State = 1 Then conn.Close
    Set conn = Nothing
    On Error GoTo 0
    MsgBox "Muavin Güncellendi!", vbInformation
    Exit Sub

HATA:
    MsgBox "Hata: " & Err.Description, vbCritical
    Resume KAPAT

End Sub
