' ============================================================
' Ortaklar ve İlişkili Şirketler Bakiye Durumu (Ön Muhasebe)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim cmd As New ADODB.Command
    Dim rapor As New ADODB.Recordset
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim firmaNo As String, cariKodu As String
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
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("C2").Value) Then
        MsgBox "Lütfen geçerli bir tarih aralığı girin (B2 ve C2).", vbCritical, "Hata"
        Exit Sub
    End If
   
    BaslangicTarihi = Format(ws.Range("B2").Value, "dd/mm/yyyy")
    BitisTarihi = Format(ws.Range("C2").Value, "dd/mm/yyyy")
   
    If CDate(BitisTarihi) < CDate(BaslangicTarihi) Then
        MsgBox "Bitiş tarihi başlangıç tarihinden önce olamaz.", vbCritical, "Hata"
        Exit Sub
    End If
   
    ' SQL bağlantısı aç
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 60 ' Daha makul bir timeout
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With
   
    ' Firma numaraları ve ilgili kolonlar
    Dim firmaKolonlari As Variant
    firmaKolonlari = Array("C", "E", "G", "I", "K", "M", "O", "Q")
   
    ' 8 firma için döngü
    For i = LBound(firmaKolonlari) To UBound(firmaKolonlari)
        firmaNo = Format(ws.Range(firmaKolonlari(i) & "7").Value, "000") ' 3 haneli yap
       
        If Trim(firmaNo) <> "000" Then
            ' Cari kodlarını sırayla kontrol et
            For j = 9 To 37
                cariKodu = Trim(ws.Range(firmaKolonlari(i) & j).Value)
               
                If cariKodu <> "" Then
SqlText = "SET DATEFORMAT DMY " & _
          "SELECT ROUND(ISNULL(SUM(CASE WHEN CLFL.SIGN = 0 THEN CLFL.AMOUNT ELSE -CLFL.AMOUNT END), 0), 2) AS BAKIYE " & _
          "FROM LG_" & firmaNo & "_01_CLFLINE CLFL " & _
          "INNER JOIN LG_" & firmaNo & "_CLCARD CLC ON CLC.LOGICALREF = CLFL.CLIENTREF " & _
          "WHERE CLFL.DATE_ BETWEEN ? AND ? " & _
          "AND CLC.CODE = ? " & _
          "AND CLFL.CANCELLED = 0 " & _
          "AND CLFL.PAIDINCASH = 0" ' Mükerrer bakiye yaratan peşin ödemeleri eledik
                   
                    ' Parametreli sorgu hazırla
                    With cmd
                        .ActiveConnection = conn
                        .CommandText = SqlText
                        .CommandType = adCmdText
                        .Parameters.Append .CreateParameter("Baslangic", adDBDate, adParamInput, , CDate(BaslangicTarihi))
                        .Parameters.Append .CreateParameter("Bitis", adDBDate, adParamInput, , CDate(BitisTarihi))
                        .Parameters.Append .CreateParameter("CariKodu", adVarChar, adParamInput, 50, cariKodu)
                    End With
                   
                    ' Sorguyu çalıştır
                    Set rapor = cmd.Execute
                   
                    If Not rapor.EOF Then
                        ' Bakiyeyi yan hücreye yaz (ör: C -> D)
                        ws.Range(Chr(Asc(firmaKolonlari(i)) + 1) & j).Value = rapor.Fields("BAKIYE").Value
                    Else
                        ws.Range(Chr(Asc(firmaKolonlari(i)) + 1) & j).Value = 0
                    End If
                   
                    rapor.Close
                    cmd.Parameters.Delete "Baslangic"
                    cmd.Parameters.Delete "Bitis"
                    cmd.Parameters.Delete "CariKodu"
                End If
            Next j
        End If
    Next i
   
    MsgBox "...::: İşlem Tamamlandı :::...", vbInformation, "Durum"
   
Cleanup:
    If rapor.State = adStateOpen Then rapor.Close
    If conn.State = adStateOpen Then conn.Close
    Set rapor = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    Exit Sub
   
Hata_Yakala:
    MsgBox "Hata oluştu: " & Err.Description, vbCritical, "Hata"
    Resume Cleanup
End Sub
