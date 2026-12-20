' ============================================================
' Mizan
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim FIRMANO As String, SqlText As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim AnaHesapFiltre As String, KapanisFiltre As String
    Dim TrCodes As String

    On Error GoTo Hata_Yakala

    ' Bağlantı Bilgileri
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' Excel'den verileri alma
    FIRMANO = Worksheets("MİZAN").Cells(1, 2).Value
    
    ' Tarih Doğrulaması
    If Not IsDate(Worksheets("MİZAN").Cells(2, 2).Value) Or Not IsDate(Worksheets("MİZAN").Cells(2, 3).Value) Then
        MsgBox "Lütfen hücrelere geçerli başlangıç ve bitiş tarihi giriniz.", vbCritical, "Tarih Hatası!"
        Exit Sub
    End If
    
    ' SQL Standart ISO Tarih Formatı (yyyy-mm-dd)
    BaslangicTarihi = Format(Worksheets("MİZAN").Cells(2, 2).Value, "yyyy-mm-dd")
    BitisTarihi = Format(Worksheets("MİZAN").Cells(2, 3).Value, "yyyy-mm-dd")
    
    AnaHesapFiltre = Trim(Worksheets("MİZAN").Cells(2, 4).Value)
    KapanisFiltre = UCase(Trim(Worksheets("MİZAN").Cells(2, 5).Value))

    ' Kapanış fişi (7 numara) kontrolü
    If KapanisFiltre = "KAPANIŞ HARİÇ" Then
        TrCodes = "1,2,3,4,6"
    Else
        TrCodes = "1,2,3,4,6,7"
    End If

    ' Veritabanı Bağlantısı
    conn.Open "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";"
    
    ' CTE Mimarili Hiyerarşik Mizan Sorgusu (Sadece Mizan Kolonları)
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
    SqlText = SqlText & "WHERE PARENT.ACTIVE = 0 " & vbCrLf
    
    ' Ana Hesap Filtresi Varsa
    If AnaHesapFiltre <> "" Then
        SqlText = SqlText & "  AND PARENT.CODE LIKE '" & AnaHesapFiltre & "%' " & vbCrLf
    End If
    
    SqlText = SqlText & "GROUP BY PARENT.CODE, PARENT.DEFINITION_ " & vbCrLf
    SqlText = SqlText & "HAVING ABS(ROUND(SUM(CHILD.BAKIYE), 2)) >= 0.01 OR ABS(ROUND(SUM(CHILD.BORC), 2)) >= 0.01 " & vbCrLf
    SqlText = SqlText & "ORDER BY PARENT.CODE"

    ' Sorguyu Çalıştır
    rapor.Open SqlText, conn
    
    ' MİZAN Sayfasına Aktar (A4'ten Başlayarak)
    Worksheets("MİZAN").Range("A4:Z1048576").ClearContents
    Worksheets("MİZAN").Cells(4, 1).CopyFromRecordset rapor
    
    MsgBox "Mizan hazır!", vbInformation, "İşlem Tamam"
    
Cleanup:
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Yine bir şeyler koptu: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub
