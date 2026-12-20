' ============================================================
' Ortaklar Bakiye Durumu (Genel Muhasebe)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: HOLDİNG (Sayfa1 - Çoklu Firma)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim firmaNo As String, hesapKodu As String
    Dim SqlText As String
    Dim i As Long, startRow As Long, endRow As Long
    Dim ws As Worksheet
    
    On Error GoTo Hata_Yakala
    
    Set ws = Worksheets("HOLDİNG")
    
    ' SQL bağlantı bilgileri
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' Tarih aralığı HOLDİNG sayfasındaki B1 ve C1 hücrelerinden
    BaslangicTarihi = ws.Range("B1").Value
    BitisTarihi = ws.Range("C1").Value
    
    If Not IsDate(BaslangicTarihi) Or Not IsDate(BitisTarihi) Then
        MsgBox "Lütfen geçerli bir tarih aralığı girin (HOLDİNG!B1 ve C1).", vbCritical, "Hata"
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
    
    ' Firma numaraları H sütununda: H8, H10, H12, H14, H16, H18
    For i = 8 To 18 Step 2
        firmaNo = Trim(ws.Range("H" & i).Value)
        
        If firmaNo <> "" Then
            startRow = i
            If i + 1 <= ws.Rows.Count Then
                endRow = i + 1
            Else
                endRow = i
            End If
            
            Dim r As Long
            For r = startRow To endRow
                hesapKodu = Trim(ws.Range("J" & r).Value)
                
                If hesapKodu <> "" Then
                    SqlText = "SET DATEFORMAT DMY " & _
                              "SELECT ISNULL(SUM(DEBIT) - SUM(CREDIT),0) AS BAKIYE " & _
                              "FROM LG_" & firmaNo & "_01_EMFLINE EMFL " & _
                              "INNER JOIN LG_" & firmaNo & "_EMUHACC ACC ON ACC.LOGICALREF = EMFL.ACCOUNTREF " & _
                              "WHERE EMFL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & _
                              "AND ACC.CODE = '" & hesapKodu & "'"
                    
                    rapor.Open SqlText, conn
                    
                    If Not rapor.EOF Then
                        ws.Range("K" & r).Value = rapor.Fields("BAKIYE").Value
                    Else
                        ws.Range("K" & r).Value = 0
                    End If
                    
                    rapor.Close
                End If
            Next r
        End If
    Next i
    
    MsgBox "...::: HOLDİNG (Çoklu Firma) İşlem Tamamlandı :::...", vbInformation, "Durum"
    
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

' ------------------------------------------------------------
' Sayfa: BAĞLANTI (Sayfa2)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim dBas As Date, dBit As Date
    Dim sBas As String, sBit As String
    Dim firmaNo As String, hesapKodu As String, hesapKoduSQL As String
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
    
    ' Tarih aralığı (ISO format)
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("C2").Value) Then
        MsgBox "Lütfen geçerli bir tarih aralığı girin (B2 ve C2).", vbCritical, "Hata"
        Exit Sub
    End If
    dBas = CDate(ws.Range("B2").Value)
    dBit = CDate(ws.Range("C2").Value)
    sBas = Format$(dBas, "yyyy-mm-dd")
    sBit = Format$(dBit, "yyyy-mm-dd")
    
    ' SQL bağlantısı aç
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
    

    ' Yeni çift: Kod T sütununda, firma no S sütununda
    Dim kodKolonlari As Variant, firmaKolonlari As Variant
    kodKolonlari = Array("C", "E", "G", "I", "K", "M", "O", "Q", "T")
    firmaKolonlari = Array("C", "E", "G", "I", "K", "M", "O", "Q", "S")
    
    For i = LBound(kodKolonlari) To UBound(kodKolonlari)
        firmaNo = Trim$(CStr(ws.Range(firmaKolonlari(i) & "7").Value))
        If Len(firmaNo) > 0 Then
            ' Logo formatı: 3 haneli firma
            firmaNo = Right$("000" & firmaNo, 3)
            
            For j = 9 To 37
                hesapKodu = Trim$(CStr(ws.Range(kodKolonlari(i) & j).Value))
                
                If Len(hesapKodu) > 0 Then
                    ' SQL injection'a karşı basic kaçış
                    hesapKoduSQL = Replace(hesapKodu, "'", "''")
                    
                    SqlText = _
                        "SELECT ISNULL(SUM(EMFL.DEBIT) - SUM(EMFL.CREDIT),0) AS BAKIYE " & _
                        "FROM [LG_" & firmaNo & "_01_EMFLINE] EMFL " & _
                        "INNER JOIN [LG_" & firmaNo & "_EMUHACC] ACC ON ACC.LOGICALREF = EMFL.ACCOUNTREF " & _
                        "WHERE EMFL.DATE_ >= '" & sBas & "' AND EMFL.DATE_ <= '" & sBit & "' " & _
                        "AND ACC.CODE = '" & hesapKoduSQL & "';"
                    
                    rapor.Open SqlText, conn, adOpenForwardOnly, adLockReadOnly
                    
                    If Not rapor.EOF Then
                        ws.Range(NextColLetter(kodKolonlari(i)) & j).Value = rapor.Fields("BAKIYE").Value
                    Else
                        ws.Range(NextColLetter(kodKolonlari(i)) & j).Value = 0
                    End If
                    rapor.Close
                End If
            Next j
        End If
    Next i
    
    MsgBox "...::: İşlem Tamamlandı :::...", vbInformation, "Durum"
Kapat:
    If Not rapor Is Nothing Then If rapor.State = adStateOpen Then rapor.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set conn = Nothing
    Exit Sub

Hata_Yakala:
    ' son SQL'i görmek istersen şunu açabilirsin:
    ' Debug.Print SqlText
    MsgBox "Hata oluştu: " & Err.Description, vbCritical, "Hata"
    Resume Kapat

End Sub

Private Function NextColLetter(ByVal colLetter As String) As String
    ' Tek harfli kolonlar için yeterli (A..Z aralığında)
    NextColLetter = Chr$(Asc(UCase$(colLetter)) + 1)
End Function
