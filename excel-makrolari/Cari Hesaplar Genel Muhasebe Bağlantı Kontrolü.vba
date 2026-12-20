' ============================================================
' Cari Hesapların Genel Muhasebe Bağlantı Kontrolü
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
    
    ' --- Koordinatları Alıyoruz ---
    firmaNo = Range("B1").Value
    If IsDate(Range("C1").Value) And IsDate(Range("D1").Value) Then
        basTarih = Format(Range("C1").Value, "yyyy-mm-dd")
        bitTarih = Format(Range("D1").Value, "yyyy-mm-dd")
    End If
    
    If firmaNo = "" Or Range("C1").Value = "" Or Range("D1").Value = "" Then
        MsgBox "B1, C1 veya D1 boş. Bilgileri gir de işimize bakalım!", vbExclamation, "Eksik Bilgi!"
        Exit Sub
    End If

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

    ' --- SQL (A4 Başlangıcı İçin Aynı Sorgu) ---
    SqlText = ""
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "  ACC.CODE AS [MUHASEBE HESAP KODU], "
    SqlText = SqlText & "  ACC.DEFINITION_ AS [MUHASEBE HESAP ADI], "
    SqlText = SqlText & "  CLC.CODE AS [CARI KODU], "
    SqlText = SqlText & "  CLC.DEFINITION_ AS [CARI ADI], "
    SqlText = SqlText & "  CASE WHEN ACC.CODE = CLC.CODE THEN 'Doğru' ELSE 'Sıkıntı' END AS [DURUM], "
    SqlText = SqlText & "  ISNULL(U1.NAME, 'Bilinmiyor') AS [HESABI EKLEYEN], "
    SqlText = SqlText & "  CAST(ACC.CAPIBLOCK_CREADEDDATE AS DATE) AS [HESAP ACILIS TARIHI], "
    SqlText = SqlText & "  ISNULL(U2.NAME, 'Bilinmiyor') AS [CARIYI EKLEYEN], "
    SqlText = SqlText & "  CAST(CLC.CAPIBLOCK_CREADEDDATE AS DATE) AS [CARI ACILIS TARIHI] "
    SqlText = SqlText & "FROM LG_" & firmaNo & "_EMUHACC ACC WITH(NOLOCK) "
    SqlText = SqlText & "INNER JOIN LG_" & firmaNo & "_CRDACREF CRA WITH(NOLOCK) ON ACC.LOGICALREF = CRA.ACCOUNTREF AND CRA.TYP = 1 "
    SqlText = SqlText & "INNER JOIN LG_" & firmaNo & "_CLCARD CLC WITH(NOLOCK) ON CRA.CARDREF = CLC.LOGICALREF "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U1 WITH(NOLOCK) ON ACC.CAPIBLOCK_CREATEDBY = U1.NR "
    SqlText = SqlText & "LEFT JOIN L_CAPIUSER U2 WITH(NOLOCK) ON CLC.CAPIBLOCK_CREATEDBY = U2.NR "
    SqlText = SqlText & "WHERE (ACC.CODE LIKE '120%' OR ACC.CODE LIKE '320%') "
    SqlText = SqlText & "AND (ACC.CAPIBLOCK_CREADEDDATE BETWEEN '" & basTarih & " 00:00:00' AND '" & bitTarih & " 23:59:59' "
    SqlText = SqlText & "     OR CLC.CAPIBLOCK_CREADEDDATE BETWEEN '" & basTarih & " 00:00:00' AND '" & bitTarih & " 23:59:59') "
    SqlText = SqlText & "AND ACC.ACTIVE = 0 AND CLC.ACTIVE = 0 "
    SqlText = SqlText & "ORDER BY ACC.CAPIBLOCK_CREADEDDATE DESC"

    Set rs = conn.Execute(SqlText)
    Application.ScreenUpdating = False
    
    ' --- Temizlik (A4 ve aşağısını süpürüyoruz) ---
    Rows("4:" & Rows.Count).ClearContents
    
    ' --- Başlıklar A4'e ---
    Dim i As Integer
    For i = 0 To rs.Fields.Count - 1
        Cells(4, i + 1).Value = rs.Fields(i).Name
    Next i
    
    ' --- Veriler A5'e ---
    Range("A5").CopyFromRecordset rs
    
    MsgBox "Veriler A4'ten itibaren döküldü. Kolay gelsin!", vbInformation, "İşlem Tamam"

Cleanup:
    Application.ScreenUpdating = True
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Exit Sub

Hata_Yakala:
    MsgBox "Bir aksilik çıktı: " & Err.Description, vbCritical, "Eyvah Eyvah!"
    Resume Cleanup
End Sub
