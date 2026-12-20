' ============================================================
' İlişkili Şirketler Mutabakat (Genel Muhasebe)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim firmaNo As String, hesapKodu As String
    Dim SqlText As String
    Dim i As Long, j As Long
    Dim ws As Worksheet
    
    On Error GoTo Hata_Yakala
    
    Set ws = Worksheets("BAĞLANTI")
    
    ' SQL bağlantı bilgileri
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' Tarih aralığı
    BaslangicTarihi = ws.Range("B2").Value
    BitisTarihi = ws.Range("C2").Value
    
    If Not IsDate(BaslangicTarihi) Or Not IsDate(BitisTarihi) Then
        MsgBox "Lütfen geçerli bir tarih aralığı girin (B2 ve C2).", vbCritical, "Hata"
        Exit Sub
    End If
    
    ' SQL bağlantısı aç
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    
    ' Firma numaraları ve ilgili kolonlar
    Dim firmaKolonlari As Variant
    firmaKolonlari = Array("C", "E", "G", "I", "K", "M", "O", "Q")
    
    ' 8 firma için döngü
    For i = LBound(firmaKolonlari) To UBound(firmaKolonlari)
        firmaNo = ws.Range(firmaKolonlari(i) & "7").Value
        
        If Trim(firmaNo) <> "" Then
            ' Muhasebe kodlarını sırayla kontrol et
            For j = 9 To 37
                hesapKodu = ws.Range(firmaKolonlari(i) & j).Value
                
                If Trim(hesapKodu) <> "" Then
                    SqlText = "SET DATEFORMAT DMY " & _
                              "SELECT ISNULL(SUM(DEBIT) - SUM(CREDIT),0) AS BAKIYE " & _
                              "FROM LG_" & firmaNo & "_01_EMFLINE EMFL " & _
                              "INNER JOIN LG_" & firmaNo & "_EMUHACC ACC ON ACC.LOGICALREF = EMFL.ACCOUNTREF " & _
                              "WHERE EMFL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & _
                              "AND ACC.CODE = '" & hesapKodu & "'"
                    
                    rapor.Open SqlText, conn
                    
                    If Not rapor.EOF Then
                        ' Bakiyeyi yan hücreye yaz (ör: C -> D)
                        ws.Range(Chr(Asc(firmaKolonlari(i)) + 1) & j).Value = rapor.Fields("BAKIYE").Value
                    Else
                        ws.Range(Chr(Asc(firmaKolonlari(i)) + 1) & j).Value = 0
                    End If
                    
                    rapor.Close
                End If
            Next j
        End If
    Next i
    
    MsgBox "...::: İşlem Tamamlandı :::...", vbInformation, "Durum"
    
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set conn = Nothing
    
    Exit Sub
    
Hata_Yakala:
    MsgBox "Hata oluştu: " & Err.Description, vbCritical, "Hata"
    If Not rapor Is Nothing Then If rapor.State = adStateOpen Then rapor.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set conn = Nothing
    
End Sub
