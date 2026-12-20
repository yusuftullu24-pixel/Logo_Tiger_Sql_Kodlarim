' ============================================================
' Ters Bakiye Kontrol ve Mizan
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: KONTROL (Sayfa2)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim FIRMANO As String, SqlText As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim AnaHesapFiltre As String, KapanisFiltre As String
    Dim TrCodes As String

    Dim ws As Worksheet
    Dim sonSatir As Long, i As Long
    Dim hataSayaci As Integer, uyariSayaci As Integer
    Dim hesapKodu As String, ilkKarakter As String
    Dim borcBakiye As Double, alacakBakiye As Double, netBakiye As Double
    Dim isAktifDuzenleyici As Boolean, isPasifDuzenleyici As Boolean
    Dim durumMetni As String

    On Error GoTo Hata_Yakala

    ' Performans Ayarlarını Kapat
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' --- 1. AYARLAR VE SAYFA TANIMI ---
    Set ws = Worksheets("KONTROL")

    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' KONTROL Sayfasının 1. Satırından Verileri Okuma
    FIRMANO = ws.Cells(1, 2).Value ' B1
    
    If Not IsDate(ws.Cells(1, 3).Value) Or Not IsDate(ws.Cells(1, 4).Value) Then
        MsgBox "Lütfen C1 ve D1 hücrelerine geçerli başlangıç ve bitiş tarihi giriniz.", vbCritical, "Tarih Hatası!"
        GoTo Cleanup
    End If
    
    BaslangicTarihi = Format(ws.Cells(1, 3).Value, "yyyy-mm-dd") ' C1
    BitisTarihi = Format(ws.Cells(1, 4).Value, "yyyy-mm-dd")     ' D1
    
    AnaHesapFiltre = Trim(ws.Cells(1, 5).Value) ' E1
    KapanisFiltre = UCase(Trim(ws.Cells(1, 6).Value)) ' F1

    If KapanisFiltre = "KAPANIŞ HARİÇ" Then
        TrCodes = "1,2,3,4,6"
    Else
        TrCodes = "1,2,3,4,6,7"
    End If

    ' --- 2. VERİTABANI BAĞLANTISI VE SQL SORGU (Sadece 1-5 Hesaplar) ---
    conn.Open "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";"
    
    SqlText = "WITH EnAltHesaplar AS ( " & vbCrLf
    SqlText = SqlText & "    SELECT " & vbCrLf
    SqlText = SqlText & "        ACC.LOGICALREF, ACC.CODE, ACC.DEFINITION_, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(EMF.DEBIT), 0) AS BORC, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(EMF.CREDIT), 0) AS ALACAK, " & vbCrLf
    SqlText = SqlText & "        CASE WHEN ISNULL(SUM(EMF.DEBIT - EMF.CREDIT), 0) > 0 THEN ISNULL(SUM(EMF.DEBIT - EMF.CREDIT), 0) ELSE 0 END AS BORC_BAKIYE, " & vbCrLf
    SqlText = SqlText & "        CASE WHEN ISNULL(SUM(EMF.DEBIT - EMF.CREDIT), 0) < 0 THEN ABS(ISNULL(SUM(EMF.DEBIT - EMF.CREDIT), 0)) ELSE 0 END AS ALACAK_BAKIYE, " & vbCrLf
    SqlText = SqlText & "        ISNULL(SUM(EMF.DEBIT - EMF.CREDIT), 0) AS BAKIYE " & vbCrLf
    SqlText = SqlText & "    FROM LG_" & FIRMANO & "_EMUHACC ACC WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    LEFT JOIN LG_" & FIRMANO & "_01_EMFLINE EMF WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "        ON EMF.ACCOUNTREF = ACC.LOGICALREF " & vbCrLf
    SqlText = SqlText & "       AND EMF.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "       AND EMF.STATUS = 0 " & vbCrLf
    SqlText = SqlText & "       AND EMF.TRCODE IN (" & TrCodes & ") " & vbCrLf
    SqlText = SqlText & "       AND EMF.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    WHERE ACC.ACTIVE = 0 AND ACC.SUBACCOUNTS = 0 " & vbCrLf
    SqlText = SqlText & "      AND LEFT(ACC.CODE, 1) IN ('1', '2', '3', '4', '5') " & vbCrLf
    SqlText = SqlText & "    GROUP BY ACC.LOGICALREF, ACC.CODE, ACC.DEFINITION_ " & vbCrLf
    SqlText = SqlText & ") " & vbCrLf
    SqlText = SqlText & "SELECT " & vbCrLf
    SqlText = SqlText & "    PARENT.CODE AS [HESAP_KODU], " & vbCrLf
    SqlText = SqlText & "    PARENT.DEFINITION_ AS [HESAP_ADI], " & vbCrLf
    SqlText = SqlText & "    ROUND(SUM(CHILD.BORC), 2) AS [BORÇ], " & vbCrLf
    SqlText = SqlText & "    ROUND(SUM(CHILD.ALACAK), 2) AS [ALACAK], " & vbCrLf
    SqlText = SqlText & "    ROUND(SUM(CHILD.BORC_BAKIYE), 2) AS [BORÇ_BAKİYE], " & vbCrLf
    SqlText = SqlText & "    ROUND(SUM(CHILD.ALACAK_BAKIYE), 2) AS [ALACAK_BAKİYE], " & vbCrLf
    SqlText = SqlText & "    ROUND(SUM(CHILD.BAKIYE), 2) AS [BAKİYE] " & vbCrLf
    SqlText = SqlText & "FROM LG_" & FIRMANO & "_EMUHACC PARENT WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "INNER JOIN EnAltHesaplar CHILD WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    ON CHILD.CODE = PARENT.CODE OR CHILD.CODE LIKE PARENT.CODE + '.%' " & vbCrLf
    SqlText = SqlText & "WHERE PARENT.ACTIVE = 0 AND PARENT.CODE NOT LIKE '%.%' " & vbCrLf
    SqlText = SqlText & "  AND LEFT(PARENT.CODE, 1) IN ('1', '2', '3', '4', '5') " & vbCrLf
    
    If AnaHesapFiltre <> "" Then
        SqlText = SqlText & "  AND PARENT.CODE LIKE '" & AnaHesapFiltre & "%' " & vbCrLf
    End If
    
    SqlText = SqlText & "GROUP BY PARENT.CODE, PARENT.DEFINITION_ " & vbCrLf
    SqlText = SqlText & "HAVING ABS(ROUND(SUM(CHILD.BAKIYE), 2)) >= 0.01 OR ABS(ROUND(SUM(CHILD.BORC), 2)) >= 0.01 " & vbCrLf
    SqlText = SqlText & "ORDER BY PARENT.CODE"

    rapor.Open SqlText, conn
    
    ' Sayfayı Temizle ve SQL Verisini A4'ten Başlayarak Yazdır
    ws.Range("A4:Z1048576").ClearContents
    ws.Range("A4:Z1048576").Interior.Color = xlNone
    
    If Not rapor.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rapor
    End If

    ' --- 3. TEK TIKLA OTOMATİK BİLANÇO DENETİMİ & SARI ALARM ---
    Const BASLANGIC_SATIR As Long = 4
    Const HESAP_KODU_SUTUN As Long = 1   ' A: Hesap Kodu
    Const BORC_BAKIYE_SUTUN As Long = 5  ' E: Borç Bakiye
    Const ALACAK_BAKIYE_SUTUN As Long = 6 ' F: Alacak Bakiye
    Const NET_BAKIYE_SUTUN As Long = 7   ' G: Net Bakiye
    Const DURUM_SUTUN As Long = 8        ' H: Durum Açıklama
    Const TOLERANS As Double = 0.01

    ' Tekdüzen Hesap Planı Düzenleyici Hesap Listeleri
    Dim aktifiDuzenleyici As Variant, pasifiDuzenleyici As Variant
    aktifiDuzenleyici = Array("103", "119", "122", "129", "137", "139", "158", "199", "222", "229", "237", "239", "241", "243", "244", "247", "249", "257", "268", "278", "298", "299")
    pasifiDuzenleyici = Array("302", "308", "322", "337", "371", "402", "408", "422", "437", "501", "503", "580", "591")

    sonSatir = ws.Cells(ws.Rows.Count, HESAP_KODU_SUTUN).End(xlUp).Row
    
    ws.Cells(3, DURUM_SUTUN).Value = "DURUM / AÇIKLAMA"
    ws.Cells(3, DURUM_SUTUN).Font.Bold = True

    hataSayaci = 0
    uyariSayaci = 0

    If sonSatir >= BASLANGIC_SATIR Then
        For i = BASLANGIC_SATIR To sonSatir
            hesapKodu = Trim(CStr(ws.Cells(i, HESAP_KODU_SUTUN).Value))
            If hesapKodu = "" Then GoTo SonrakiSatir
            
            ilkKarakter = Left(hesapKodu, 1)
            borcBakiye = GuvenliSayi(ws.Cells(i, BORC_BAKIYE_SUTUN).Value)
            alacakBakiye = GuvenliSayi(ws.Cells(i, ALACAK_BAKIYE_SUTUN).Value)
            netBakiye = GuvenliSayi(ws.Cells(i, NET_BAKIYE_SUTUN).Value)
            durumMetni = ""

            ' Kontrol 1: Çift Yönlü Çalışan Alt Hesap Karmaşası
            If borcBakiye > TOLERANS And alacakBakiye > TOLERANS Then
                durumMetni = "UYARI: Alt hesaplarda çelişki var! (Hem Borç hem Alacak Bakiye dolu) "
                uyariSayaci = uyariSayaci + 1
            End If

            ' Kontrol 2: Bilanço Bakiye Yönü Uyumsuzlukları
            Select Case ilkKarakter
                Case "1", "2" ' Aktif Varlık Hesapları
                    isAktifDuzenleyici = Not IsError(Application.Match(hesapKodu, aktifiDuzenleyici, 0))
                    If isAktifDuzenleyici Then
                        If borcBakiye > TOLERANS Or netBakiye > TOLERANS Then
                            durumMetni = durumMetni & "HATA: Aktifi düzenleyici hesap Borç bakiye veriyor!"
                            hataSayaci = hataSayaci + 1
                        End If
                    Else
                        If alacakBakiye > TOLERANS Or netBakiye < -TOLERANS Then
                            durumMetni = durumMetni & "HATA: Aktif hesap Alacak bakiye veriyor (Ters Bakiye)!"
                            hataSayaci = hataSayaci + 1
                        End If
                    End If

                Case "3", "4", "5" ' Pasif Kaynak Hesapları
                    isPasifDuzenleyici = Not IsError(Application.Match(hesapKodu, pasifiDuzenleyici, 0))
                    If isPasifDuzenleyici Then
                        If alacakBakiye > TOLERANS Or netBakiye < -TOLERANS Then
                            durumMetni = durumMetni & "HATA: Pasifi düzenleyici hesap Alacak bakiye veriyor!"
                            hataSayaci = hataSayaci + 1
                        End If
                    Else
                        If borcBakiye > TOLERANS Or netBakiye > TOLERANS Then
                            durumMetni = durumMetni & "HATA: Pasif hesap Borç bakiye veriyor (Ters Bakiye)!"
                            hataSayaci = hataSayaci + 1
                        End If
                    End If
            End Select

            ' Yazdırma ve Sarı Renklendirme
            If durumMetni <> "" Then
                ws.Cells(i, DURUM_SUTUN).Value = Trim(durumMetni)
                ws.Range(ws.Cells(i, 1), ws.Cells(i, DURUM_SUTUN)).Interior.Color = vbYellow
            Else
                ws.Cells(i, DURUM_SUTUN).Value = "Tamam"
            End If

SonrakiSatir:
        Next i
    End If

    ws.Columns(DURUM_SUTUN).AutoFit

    If hataSayaci > 0 Or uyariSayaci > 0 Then
        MsgBox "Mizan SQL'den aktarıldı ve denetlendi!" & vbCrLf & _
               "Toplam " & hataSayaci & " HATA ve " & uyariSayaci & " UYARI tespit edildi (Sarı renkle işaretlendi).", vbExclamation, "İşlem Tamam"
    Else
        MsgBox "Mizan aktarıldı. Bilançoda hiçbir ters bakiye veya alt hesap hatası yok!", vbInformation, "İşlem Başarılı"
    End If

Cleanup:
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub

Hata_Yakala:
    MsgBox "Hata oluştu: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub

Private Function GuvenliSayi(val As Variant) As Double
    If IsError(val) Or IsEmpty(val) Then
        GuvenliSayi = 0
    ElseIf IsNumeric(val) Then
        GuvenliSayi = CDbl(val)
    Else
        GuvenliSayi = 0
    End If
End Function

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
    FIRMANO = Worksheets("MİZAN").Cells(1, 2).Value ' Firma numarasını BAĞLANTI sayfasının B1 hücresinden alır.
    BaslangicTarihi = Worksheets("MİZAN").Cells(2, 2).Value ' Başlangıç tarihini BAĞLANTI sayfasının B2 hücresinden alır.
    BitisTarihi = Worksheets("MİZAN").Cells(2, 3).Value    ' Bitiş tarihini BAĞLANTI sayfasının C2 hücresinden alır.
    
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
    SqlText = SqlText & "(SELECT CODE FROM LG_" & FIRMANO & "_EMUHACC ACC WHERE ACC.LOGICALREF=EMFL.ACCOUNTREF) AS HESAP_KODU, "
    SqlText = SqlText & "(SELECT DEFINITION_ FROM LG_" & FIRMANO & "_EMUHACC ACC WHERE ACC.LOGICALREF=EMFL.ACCOUNTREF) AS HESAP_ADI, "
    SqlText = SqlText & "SUM(EMFL.DEBIT) AS BORC, "
    SqlText = SqlText & "SUM(EMFL.CREDIT) AS ALACAK, "
    SqlText = SqlText & "CASE WHEN SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) > 0 THEN SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) ELSE 0 END AS BAKIYE_BORC, "
    SqlText = SqlText & "CASE WHEN SUM(EMFL.CREDIT) - SUM(EMFL.DEBIT) > 0 THEN SUM(EMFL.CREDIT) - SUM(EMFL.DEBIT) ELSE 0 END AS BAKIYE_ALACAK, "
    SqlText = SqlText & "SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) AS BAKIYE "
    SqlText = SqlText & "FROM "
    SqlText = SqlText & "LG_" & FIRMANO & "_01_EMFLINE EMFL "
    SqlText = SqlText & "WHERE EMFL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " ' Yeni eklenen satır
    SqlText = SqlText & "GROUP BY "
    SqlText = SqlText & "EMFL.ACCOUNTREF "
    SqlText = SqlText & "ORDER BY "
    SqlText = SqlText & "HESAP_KODU"
    
    ' Sorguyu çalıştırma ve verileri alma
    rapor.Open SqlText, conn
    
    ' Excel sayfasını temizleme ve verileri yapıştırma
    Worksheets("MİZAN").Range("A4:Z1048576").ClearContents
    Worksheets("MİZAN").Cells(4, 1).CopyFromRecordset rapor
    
    ' Başarılı mesajı
    MsgBox "...::: Güncelleme Tamamlandı :::...", vbOKOnly, "Çek bi Mizan"
    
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
