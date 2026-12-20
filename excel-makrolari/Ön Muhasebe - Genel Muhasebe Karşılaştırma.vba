' ============================================================
' Ön Muhasebe - Genel Muhasebe Karşılaştırma ve Mizan
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: ÖN MUHASEBE BAKİYE (Sayfa2)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    ' Gerekli ADODB nesneleri ve değişkenler
    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim FIRMANO As String, CariKodFiltresi As String
    Dim SqlText As String
    Dim ws As Worksheet
    Dim SonSatir As Long
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Sadece Cari Bakiyeleri çekiliyor... Muhasebe sütunları iptal edildi."

    On Error GoTo Hata_Yakala
    
    Set ws = Worksheets("ÖN MUHASEBE BAKİYE")
    
    ' --- PARAMETRE OKUMA ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    FIRMANO = Format(ws.Range("B2").Value, "000") ' Firma Numarası (Örn: 202)
    CariKodFiltresi = Trim(ws.Range("A4").Value) ' Cari Filtresi
    
    ' Tarih kontrolü ve okuma
    If Not IsDate(ws.Range("B4").Value) Or Not IsDate(ws.Range("C4").Value) Then
        MsgBox "Lütfen geçerli bir tarih aralığı girin (B4 ve C4).", vbCritical, "Hata"
        GoTo Cleanup
    End If
    
    BaslangicTarihi = Format(ws.Range("B4").Value, "dd/mm/yyyy")
    BitisTarihi = Format(ws.Range("C4").Value, "dd/mm/yyyy")
    
    If CDate(BitisTarihi) < CDate(BaslangicTarihi) Then
        MsgBox "Bitiş tarihi başlangıç tarihinden önce olamaz.", vbCritical, "Hata"
        GoTo Cleanup
    End If
    
    If FIRMANO = "000" Or CariKodFiltresi = "" Then
        MsgBox "Firma No veya Cari Kodu Filtresi boş bırakılamaz.", vbCritical, "Hata"
        GoTo Cleanup
    End If
    
    Dim SQLFiltre As String
    SQLFiltre = Replace(CariKodFiltresi, "*", "%")
    
    ' --- SQL BAĞLANTISI ---
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 120
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    
    ' --- VERİ SİLME ---
    SonSatir = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If SonSatir > 5 Then
        ws.Range("A6:" & ws.Cells(SonSatir, "F").Address).ClearContents
    End If

    ' --- SADELEŞTİRİLMİŞ CARİ + MUHASEBE SORGUSU ---
   SqlText = "SET DATEFORMAT DMY; " & _
              "SELECT " & _
              "  C.CODE AS [CARİ HESAP KODU], C.DEFINITION_ AS [CARİ UNVAN], " & _
              "  ROUND(ISNULL(SUM(CASE WHEN CL.SIGN = 0 THEN CL.AMOUNT ELSE -CL.AMOUNT END), 0), 2) AS [BAKİYE], " & _
              "  ISNULL(EMU.CODE, '') AS [MUHASEBE KODU], ISNULL(EMU.DEFINITION_, '') AS [MUHASEBE AÇIKLAMA], " & _
              "  ROUND(ISNULL((SELECT SUM(F.DEBIT - F.CREDIT) FROM LG_" & FIRMANO & "_01_EMFLINE F " & _
              "           WHERE F.CANCELLED = 0 AND F.ACCOUNTCODE = EMU.CODE AND F.DATE_ <= '" & BitisTarihi & "'), 0), 2) AS [MUHASEBE BAKİYE] " & _
              "FROM LG_" & FIRMANO & "_CLCARD C " & _
              "LEFT JOIN LG_" & FIRMANO & "_01_CLFLINE CL ON CL.CLIENTREF = C.LOGICALREF " & _
              "      AND CL.CANCELLED = 0 AND CL.STATUS = 0 AND CL.PAIDINCASH = 0 AND CL.DATE_ <= '" & BitisTarihi & "' " & _
              "LEFT JOIN LG_" & FIRMANO & "_CRDACREF CRD ON CRD.CARDREF = C.LOGICALREF AND CRD.TRCODE = 5 " & _
              "LEFT JOIN LG_" & FIRMANO & "_EMUHACC EMU ON EMU.LOGICALREF = CRD.ACCOUNTREF " & _
              "WHERE C.CODE LIKE '" & SQLFiltre & "' AND C.ACTIVE = 0 " & _
              "GROUP BY C.CODE, C.DEFINITION_, EMU.CODE, EMU.DEFINITION_ " & _
              "HAVING ROUND(ISNULL(SUM(CASE WHEN CL.SIGN = 0 THEN CL.AMOUNT ELSE -CL.AMOUNT END), 0), 2) <> 0 " & _
              "ORDER BY C.CODE"

    ' Sorguyu çalıştır
    Set rs = conn.Execute(SqlText)

    ' --- VERİYİ EXCEL'E YAZMA ---
    If Not rs.EOF Then
        ws.Range("A6").CopyFromRecordset rs
        MsgBox rs.RecordCount & " adet cari için (Sadece Cari Bakiye) başarıyla çekildi. Avansta olanlar tutmaz!!!.", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Belirtilen filtre (" & CariKodFiltresi & ") ve tarihler arasında veri bulunamadı.", vbExclamation, "Veri Yok"
    End If

Cleanup:
    Application.StatusBar = False
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rs = Nothing
    Set conn = Nothing
    Set ws = Nothing
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub
    
Hata_Yakala:
    MsgBox "Hata oluştu: " & Err.Description & vbCrLf & "Hata Kaynağı: " & Err.Source & vbCrLf & "SQL Text: " & SqlText, vbCritical, "SQL/VBA Hata"
    Resume Cleanup
    
End Sub

' ------------------------------------------------------------
' Sayfa: MİZAN (Sayfa1)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    
    Dim SERVER As String
    Dim FIRMA As String
    Dim SQLKUL As String
    Dim SQLPASS As String
    Dim FIRMANO As String
    Dim SqlText As String
    Dim Filtre As String
    
    ' Tarih Değişkenleri
    Dim BaslangicTarihi As String
    Dim BitisTarihi As String

    On Error GoTo Hata_Yakala ' Hata durumunda buraya git

    ' Bağlantı Bilgilerini Buraya Girin
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' Excel Sayfalarından Gerekli Bilgileri Alma
    FIRMANO = Worksheets("MİZAN").Cells(1, 3).Value ' Firma numarasını MİZAN sayfasının C1 hücresinden alır.
    BaslangicTarihi = Worksheets("MİZAN").Cells(2, 6).Value ' Başlangıç tarihini MİZAN sayfasının F2 hücresinden alır.
    BitisTarihi = Worksheets("MİZAN").Cells(2, 7).Value    ' Bitiş tarihini MİZAN sayfasının G2 hücresinden alır.
    Filtre = Worksheets("MİZAN").Cells(1, 4).Value ' Filtreyi MİZAN sayfasının D1 hücresinden alır.
    
    ' Tarih bilgilerinin formatı kontrol ediliyor
    If Not IsDate(BaslangicTarihi) Or Not IsDate(BitisTarihi) Then
        MsgBox "Lütfen geçerli bir başlangıç ve bitiş tarihi giriniz.", vbCritical, "Hata!"
        Exit Sub
    End If

    ' ADO bağlantısını kurma
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    
    ' SQL Sorgusu (Tarih Filtresi Eklendi)
    SqlText = "SET DATEFORMAT DMY "
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "ACC.CODE AS HESAP_KODU, "
    SqlText = SqlText & "ACC.DEFINITION_ AS HESAP_ADI, "
    SqlText = SqlText & "SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) AS BAKIYE "
    SqlText = SqlText & "FROM "
    SqlText = SqlText & "LG_" & FIRMANO & "_01_EMFLINE EMFL "
    SqlText = SqlText & "INNER JOIN LG_" & FIRMANO & "_EMUHACC ACC ON ACC.LOGICALREF = EMFL.ACCOUNTREF "
    SqlText = SqlText & "WHERE EMFL.DATE_ BETWEEN '" & Format(BaslangicTarihi, "dd/mm/yyyy") & "' AND '" & Format(BitisTarihi, "dd/mm/yyyy") & "' "
    
    If Filtre <> "" Then
        SqlText = SqlText & "AND ACC.CODE LIKE '" & Replace(Filtre, "*", "%") & "' "
    End If
    
    SqlText = SqlText & "GROUP BY "
    SqlText = SqlText & "ACC.CODE, ACC.DEFINITION_ "
    SqlText = SqlText & "ORDER BY "
    SqlText = SqlText & "ACC.CODE"
    
    ' Sorguyu çalıştırma ve verileri alma
    rapor.Open SqlText, conn
    
    ' Excel sayfasını temizleme ve verileri yapıştırma
    Worksheets("MİZAN").Range("A4:Z1048576").ClearContents
    Worksheets("MİZAN").Cells(4, 1).CopyFromRecordset rapor
    
    ' Başarılı mesajı
    MsgBox "...::: Güncelleme Tamamlandı :::...", vbOKOnly, "Mini Mizan"
    
    ' Kaynakları serbest bırakma
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set conn = Nothing
    
    Exit Sub
    
Hata_Yakala:
    ' Hata mesajı
    MsgBox "Bir hata oluştu: " & Err.Description, vbCritical, "Hata!"
    
    ' Kaynakları serbest bırakma (hata durumunda da)
    If Not rapor Is Nothing Then If rapor.State = adStateOpen Then rapor.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set conn = Nothing

End Sub
