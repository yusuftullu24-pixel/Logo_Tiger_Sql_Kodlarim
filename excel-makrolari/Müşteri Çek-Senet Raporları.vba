' ============================================================
' Müşteri Çek-Senet Raporları
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()

    Dim conn As Object, rs As Object
    Dim ws As Worksheet
    Dim SqlText As String
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim firmaNo As String, paddedFirma As String

    On Error GoTo Hata_Yakala
    Set ws = Worksheets("RAPOR")

    ' --- BAĞLANTI BİLGİLERİ ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    ' --- TARİH & FİRMA ---
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("C2").Value) Then
        MsgBox "Tarih alanları hatalı", vbCritical
        Exit Sub
    End If

    BaslangicTarihi = Format(ws.Range("B2").Value, "yyyy-MM-dd")
    BitisTarihi = Format(ws.Range("C2").Value, "yyyy-MM-dd")

    firmaNo = Trim(ws.Range("C7").Value)
    If firmaNo = "" Then
        MsgBox "Firma no boş", vbCritical
        Exit Sub
    End If

    paddedFirma = Right("000" & firmaNo, 3)

    ' --- BAĞLANTI ---
    Set conn = CreateObject("ADODB.Connection")
    conn.ConnectionString = "Provider=SQLOLEDB;Data Source=" & SERVER & _
                            ";User ID=" & SQLKUL & ";Password=" & SQLPASS & _
                            ";Initial Catalog=" & FIRMA
    conn.CommandTimeout = 15000
    conn.Open

    Set rs = CreateObject("ADODB.Recordset")
    rs.CursorLocation = 3 ' adUseClient

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ws.Range("B9:K1048576").ClearContents

    ' --- SQL (ÇALIŞAN, DOĞRU MUHASEBE KONTROLLÜ) ---
    SqlText = _
        "SELECT " & _
        "ISNULL(NULLIF(CS.NEWSERINO,''),CS.SERINO) AS SERINO, " & _
        "ISNULL(CS.BANKNAME,'') AS BANKA_ADI, " & _
        "CASE WHEN CS.DOC=0 THEN 'M.Ç.' ELSE 'M.S.' END AS TUR, " & _
        "CS.DUEDATE AS VADE, " & _
        "CS.AMOUNT AS TUTAR, " & _
        "CASE CS.CURRSTAT " & _
        "WHEN 0 THEN 'Portföy' WHEN 1 THEN 'Portföy' WHEN 2 THEN 'Ciro Edildi' " & _
        "WHEN 3 THEN 'Teminata Verildi' WHEN 4 THEN 'Tahsile Verildi' " & _
        "WHEN 6 THEN 'İade Edildi' WHEN 7 THEN 'Karşılıksız' " & _
        "WHEN 8 THEN 'Tahsil Edildi' ELSE 'Diğer' END AS DURUM, " & _
        "ISNULL(CS.OWING,'') AS BORCLU_CARI, " & _
        "ISNULL(CS.KEFIL,'') AS CIRO_EDEN, " & _
        "CS.SETDATE AS DUZEN_TARIH, " & _
        "CASE WHEN EXISTS ( " & _
        "   SELECT 1 FROM LG_" & paddedFirma & "_01_CSTRANS TR WITH(NOLOCK) " & _
        "   JOIN LG_" & paddedFirma & "_01_CSROLL R WITH(NOLOCK) ON TR.ROLLREF=R.LOGICALREF " & _
        "   WHERE TR.CSREF=CS.LOGICALREF AND R.ACCFICHEREF>0 ) " & _
        "THEN 'MUHASEBELEŞTİ' ELSE 'MUHASEBELEŞMEDİ' END AS MUHASEBE_DURUMU " & _
        "FROM LG_" & paddedFirma & "_01_CSCARD CS WITH(NOLOCK) " & _
        "WHERE CS.DUEDATE BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' " & _
        "AND ISNULL(CS.CANCELLED,0)=0 " & _
        "ORDER BY CS.DUEDATE"

    rs.Open SqlText, conn, 1, 1 ' adOpenForwardOnly, adLockReadOnly

    ' --- TEK HAMLEDE EXCEL'E BAS ---
    ws.Range("B9").CopyFromRecordset rs

    rs.Close
    conn.Close

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "İşlem tamamlandı.", vbInformation
    Exit Sub

Hata_Yakala:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Hata: " & Err.Description, vbCritical

End Sub
