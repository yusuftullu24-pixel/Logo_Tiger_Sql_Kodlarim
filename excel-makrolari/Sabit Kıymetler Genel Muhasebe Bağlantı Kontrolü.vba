' ============================================================
' Sabit Kıymetlerin Genel Muhasebe Bağlantı Kontrolü
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim SqlText As String
    Dim firmaNo As String
    Dim basTarih As String, bitTarih As String
    Dim SERVER As String, DB_NAME As String, SQLKUL As String, SQLPASS As String
    
    ' --- Koordinatları Alıyoruz (B1, C1, D1) ---
    firmaNo = Range("B1").Value
    ' Tarihleri SQL formatına çeviriyoruz
    If IsDate(Range("C1").Value) And IsDate(Range("D1").Value) Then
        basTarih = Format(Range("C1").Value, "yyyy-mm-dd")
        bitTarih = Format(Range("D1").Value, "yyyy-mm-dd")
    End If
    
    ' Boşluk kontrolü
    If firmaNo = "" Or Range("C1").Value = "" Or Range("D1").Value = "" Then
        MsgBox "B1, C1 veya D1'i doldurmadan çalıştırmam!", vbExclamation, "Eksik Bilgi!"
        Exit Sub
    End If

    ' --- Bağlantı Ayarları ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    DB_NAME = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    On Error GoTo Hata_Yakala

    With conn
        .Provider = "sqloledb"
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = DB_NAME
    End With

    ' --- Demirbaş Eşleme Sorgusu (CREADEDDATE Düzeltmeli) ---
    SqlText = ""
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "    ACC.CODE AS [MUHASEBE HESAP KODU], "
    SqlText = SqlText & "    ACC.DEFINITION_ AS [MUHASEBE HESAP ADI], "
    SqlText = SqlText & "    ITM.CODE AS [DEMIRBAS KODU], "
    SqlText = SqlText & "    ITM.NAME AS [DEMIRBAS ADI], "
    SqlText = SqlText & "    CASE WHEN ACC.CODE = ITM.CODE THEN 'DOĞRU' ELSE 'Sıkıntı' END AS [DURUM], "
    SqlText = SqlText & "    ISNULL(U1.NAME, 'Bilinmiyor') AS [HESABI EKLEYEN], "
    SqlText = SqlText & "    CAST(ACC.CAPIBLOCK_CREADEDDATE AS DATE) AS [HESAP ACILIS TARIHI], "
    SqlText = SqlText & "    ISNULL(U2.NAME, 'Bilinmiyor') AS [DEMIRBASI EKLEYEN], "
    SqlText = SqlText & "    CAST(ITM.CAPIBLOCK_CREADEDDATE AS DATE) AS [DEMIRBAS ACILIS TARIHI] "
    SqlText = SqlText & "FROM LG_" & firmaNo & "_EMUHACC ACC WITH(NOLOCK) "
    SqlText = SqlText & "INNER JOIN LG_" & firmaNo & "_CRDACREF CRA WITH(NOLOCK) ON ACC.LOGICALREF = CRA.ACCOUNTREF AND CRA.TYP = 1 "
    SqlText = SqlText & "INNER JOIN LG_" & firmaNo & "_ITEMS ITM WITH(NOLOCK) ON CRA.CARDREF = ITM.LOGICALREF "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U1 WITH(NOLOCK) ON ACC.CAPIBLOCK_CREATEDBY = U1.NR "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U2 WITH(NOLOCK) ON ITM.CAPIBLOCK_CREATEDBY = U2.NR "
    SqlText = SqlText & "WHERE ITM.CARDTYPE = 4 "
    SqlText = SqlText & "AND (ACC.CODE LIKE '25%' OR ACC.CODE LIKE '26%') "
    SqlText = SqlText & "AND (ACC.CAPIBLOCK_CREADEDDATE BETWEEN '" & basTarih & " 00:00:00' AND '" & bitTarih & " 23:59:59' "
    SqlText = SqlText & "     OR ITM.CAPIBLOCK_CREADEDDATE BETWEEN '" & basTarih & " 00:00:00' AND '" & bitTarih & " 23:59:59') "
    SqlText = SqlText & "AND ACC.ACTIVE = 0 AND ITM.ACTIVE = 0 "
    SqlText = SqlText & "ORDER BY ACC.CAPIBLOCK_CREADEDDATE DESC"

    ' --- Veriyi Excel'e Aktarma ---
    Set rs = conn.Execute(SqlText)
    Application.ScreenUpdating = False
    
    ' A4'ten aşağısını temizle
    Rows("4:" & Rows.Count).ClearContents
    
    ' Başlıkları A4'e yaz
    Dim i As Integer
    For i = 0 To rs.Fields.Count - 1
        Cells(4, i + 1).Value = rs.Fields(i).Name
    Next i
    
    ' Veriyi A5'ten başlat
    Range("A5").CopyFromRecordset rs
    
    MsgBox "Demirbaş listesi A4'ten itibaren döküldü.", vbInformation, "İşlem Tamam"

Cleanup:
    Application.ScreenUpdating = True
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Exit Sub

Hata_Yakala:
    MsgBox "Hata: " & Err.Description, vbCritical, "Eyvah Eyvah!"
    Resume Cleanup
End Sub
