' ============================================================
' Mizan (Sadece Alt Kırılımlar)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    
    Dim SERVER As String, FIRMA As String
    Dim SQLKUL As String, SQLPASS As String
    Dim FIRMANO As String, SqlText As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim KapanisFiltresi As String

    On Error GoTo Hata_Yakala ' Göz yaşları Hata_Yakala kısmına akar

    ' Bağlantı Bilgileri (sa şifren hala yerinde, hackerlar beğendi ??)
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' Excel Sayfalarından Gerekli Bilgileri Alma
    FIRMANO = Worksheets("MİZAN").Cells(1, 2).Value
    BaslangicTarihi = Worksheets("MİZAN").Cells(2, 2).Value
    BitisTarihi = Worksheets("MİZAN").Cells(2, 3).Value
    
    ' İşte senin meşhur E1 hücresi kontrolü. Büyük/küçük harfe takılmasın diye UCase yapıyoruz.
    ' Eğer E1'de "KAPANIŞ HARİÇ" yazıyorsa SQL'e "Kapanış fişlerini getirme" diyeceğiz.
    If UCase(Trim(Worksheets("MİZAN").Range("E1").Value)) = "KAPANIŞ HARİÇ" Then
        ' Logo Muhasebe Fişlerinde TRCODE = 7 Kapanış Fişidir.
        ' Bunu EMFLINE içindeki FROM_K_REFS üzerinden kontrol etmek en temizidir.
        KapanisFiltresi = "AND EMFL.TRCODE <> 7 "
    Else
        KapanisFiltresi = ""
    End If
    
    ' Tarih kontrolü (Muhasebedekiler yanlış girmesin diye önlem)
    If Not IsDate(BaslangicTarihi) Or Not IsDate(BitisTarihi) Then
        MsgBox "Geçerli bir tarih gir usta, hayali takvimlerle çalışmıyoruz.", vbCritical, "Hata!"
        Exit Sub
    End If

    ' ADO ile veritabanına çıkarma yapıyoruz
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    
    ' SQL Sorgusu (E1 Filtresi ve LEFT JOIN İle Güçlendirildi)
    SqlText = "SET DATEFORMAT DMY; "
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "ACC.CODE AS HESAP_KODU, "
    SqlText = SqlText & "ACC.DEFINITION_ AS HESAP_ADI, "
    SqlText = SqlText & "SUM(EMFL.DEBIT) AS BORC, "
    SqlText = SqlText & "SUM(EMFL.CREDIT) AS ALACAK, "
    SqlText = SqlText & "CASE WHEN SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) > 0 THEN SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) ELSE 0 END AS BAKIYE_BORC, "
    SqlText = SqlText & "CASE WHEN SUM(EMFL.CREDIT) - SUM(EMFL.DEBIT) > 0 THEN SUM(EMFL.CREDIT) - SUM(EMFL.DEBIT) ELSE 0 END AS BAKIYE_ALACAK, "
    SqlText = SqlText & "SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT) AS BAKIYE "
    SqlText = SqlText & "FROM LG_" & FIRMANO & "_01_EMFLINE EMFL "
    SqlText = SqlText & "LEFT JOIN LG_" & FIRMANO & "_EMUHACC ACC ON EMFL.ACCOUNTREF = ACC.LOGICALREF "
    SqlText = SqlText & "WHERE EMFL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' "
    
    ' E1 hücresinden gelen "kapanış hariç" emri buraya ekleniyor:
    SqlText = SqlText & KapanisFiltresi
    
    SqlText = SqlText & "GROUP BY ACC.CODE, ACC.DEFINITION_ "
    SqlText = SqlText & "ORDER BY ACC.CODE;"
    
    ' Sorguyu fırlat
    rapor.Open SqlText, conn
    
    ' Temizlik imandandır, eski verileri uçuralım
    Worksheets("MİZAN").Range("A4:Z1048576").ClearContents
    Worksheets("MİZAN").Cells(4, 1).CopyFromRecordset rapor
    
    ' Tebrikler, patrona gösterebileceğin bir mizan daha hazır
    MsgBox "...::: Mizan Güncellendi (E1 Kontrol Edildi) :::...", vbOKOnly, "Durum"
    
    ' Kaynakları doğaya geri salıyoruz
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing: Set conn = Nothing
    
    Exit Sub
    
Hata_Yakala:
    MsgBox "Yine bir şeyler koptu arkada: " & Err.Description, vbCritical, "Hata!"
    If Not rapor Is Nothing Then If rapor.State = adStateOpen Then rapor.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing: Set conn = Nothing

End Sub
