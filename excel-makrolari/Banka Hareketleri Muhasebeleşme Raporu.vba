' ============================================================
' Banka Hareketleri - Muhasebeleşme Raporu
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()

    Dim conn As Object, rs As Object
    Dim ws As Worksheet
    Dim SqlText As String
    Dim SERVER As String, DB As String, SQLKUL As String, SQLPASS As String
    Dim BaslangicTarihi As String, BitisTarihi As String
    Dim firmaNo As String, paddedFirma As String

    On Error GoTo HATA

    Set ws = Worksheets("RAPOR")

    '--- BAĞLANTI ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    DB = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    '--- TARİHLER ---
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("C2").Value) Then
        MsgBox "Tarihleri kontrol et", vbCritical
        Exit Sub
    End If

    BaslangicTarihi = Format(ws.Range("B2").Value, "yyyy-MM-dd")
    BitisTarihi = Format(ws.Range("C2").Value, "yyyy-MM-dd")

    '--- FİRMA NO ---
    firmaNo = Trim(ws.Range("C7").Value)
    If firmaNo = "" Or Not IsNumeric(firmaNo) Then
        MsgBox "Firma no C7 hatalı", vbCritical
        Exit Sub
    End If
    paddedFirma = Right("000" & firmaNo, 3)

    '--- BAĞLANTI AÇ ---
    Set conn = CreateObject("ADODB.Connection")
    conn.Open "Provider=SQLOLEDB;Data Source=" & SERVER & _
              ";Initial Catalog=" & DB & _
              ";User ID=" & SQLKUL & _
              ";Password=" & SQLPASS

    Set rs = CreateObject("ADODB.Recordset")

    Application.ScreenUpdating = False
    ws.Range("B9:Z100000").ClearContents

    '--- SQL ---
    SqlText = ""
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "BNC.CODE + ' - ' + BNC.DEFINITION_ AS BANKA, "
    SqlText = SqlText & "BNL.DATE_ AS TARIH, "
    SqlText = SqlText & "BNL.TRANNO AS ISLEM_NO, "
    SqlText = SqlText & "CASE BNL.TRCODE "
    SqlText = SqlText & " WHEN 1 THEN 'Banka Islem Fisi' "
    SqlText = SqlText & " WHEN 2 THEN 'Banka Virman Fisi' "
    SqlText = SqlText & " WHEN 3 THEN 'Gelen Havale EFT' "
    SqlText = SqlText & " WHEN 4 THEN 'Gonderilen EFT Havale' "
    SqlText = SqlText & " WHEN 5 THEN 'Banka Acilis Fisi' "
    SqlText = SqlText & " WHEN 6 THEN 'Banka Kur Farki Fisi' "
    SqlText = SqlText & " WHEN 16 THEN 'Alinan Hizmet Faturasi' "
    SqlText = SqlText & " WHEN 17 THEN 'Verilen Hizmet Faturasi' "
    SqlText = SqlText & " WHEN 18 THEN 'Cek Odemesi' "
    SqlText = SqlText & " WHEN 19 THEN 'Senet Odemesi' END AS ISLEM_TURU, "
    SqlText = SqlText & "BA.CODE AS HESAP_KODU, "
    SqlText = SqlText & "CL.CODE AS CARI_KODU, "
    SqlText = SqlText & "CL.DEFINITION_ AS CARI_ADI, "
    SqlText = SqlText & "BNL.LINEEXP AS ACIKLAMA, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=0 AND BNL.TRCURR=0 THEN BNL.TRNET ELSE 0 END AS BORC_TL, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=1 AND BNL.TRCURR=0 THEN BNL.TRNET ELSE 0 END AS ALACAK_TL, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=0 AND BNL.TRCURR=1 THEN BNL.TRNET ELSE 0 END AS BORC_USD, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=1 AND BNL.TRCURR=1 THEN BNL.TRNET ELSE 0 END AS ALACAK_USD, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=0 AND BNL.TRCURR=20 THEN BNL.TRNET ELSE 0 END AS BORC_EUR, "
    SqlText = SqlText & "CASE WHEN BNL.SIGN=1 AND BNL.TRCURR=20 THEN BNL.TRNET ELSE 0 END AS ALACAK_EUR, "
    SqlText = SqlText & "CASE WHEN EXISTS ( "
    SqlText = SqlText & "SELECT 1 FROM LG_" & paddedFirma & "_01_EMFICHE MF "
    SqlText = SqlText & "WHERE MF.LOGICALREF = BNF.ACCFICHEREF) "
    SqlText = SqlText & "THEN 'MUHASEBELESTI' ELSE 'MUHASEBELESMEDI' END AS MUH_DURUM "
    SqlText = SqlText & "FROM LG_" & paddedFirma & "_BNCARD BNC "
    SqlText = SqlText & "JOIN LG_" & paddedFirma & "_01_BNFLINE BNL ON BNC.LOGICALREF = BNL.BANKREF "
    SqlText = SqlText & "JOIN LG_" & paddedFirma & "_01_BNFICHE BNF ON BNF.LOGICALREF = BNL.SOURCEFREF "
    SqlText = SqlText & "LEFT JOIN LG_" & paddedFirma & "_BANKACC BA ON BA.LOGICALREF = BNL.BNACCREF "
    SqlText = SqlText & "LEFT JOIN LG_" & paddedFirma & "_CLCARD CL ON CL.LOGICALREF = BNL.CLIENTREF "
    SqlText = SqlText & "WHERE BNL.DATE_ BETWEEN '" & BaslangicTarihi & "' AND '" & BitisTarihi & "' "
    SqlText = SqlText & "AND BNL.TRCODE IN (1,2,3,4,5,6,16,17,18,19) "
    SqlText = SqlText & "AND BNL.TRANSTYPE NOT IN (2,3) "
    SqlText = SqlText & "ORDER BY BNL.DATE_"

    rs.Open SqlText, conn
    ws.Range("B9").CopyFromRecordset rs

    rs.Close
    conn.Close
    Application.ScreenUpdating = True

    MsgBox "Banka hareketleri çekildi", vbInformation
    Exit Sub

HATA:
    Application.ScreenUpdating = True
    MsgBox Err.Description, vbCritical

End Sub
