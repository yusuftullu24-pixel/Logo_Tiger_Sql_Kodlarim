' ============================================================
' İthalat Raporu ve TCMB Kur Kontrolü
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim ws As Worksheet
    
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim SqlText As String
    Dim FirmaNo As String, baslangicTarihi As String, BitisTarihi As String
    Dim sonSatir As Long, i As Long
    
    On Error GoTo Hata_Yakala
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set ws = ThisWorkbook.Sheets("İTHALAT")
    
    ' --- 1. BAĞLANTI BİLGİLERİ ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın
    
    ' --- 2. HÜCRELERDEN PARAMETRELERİ ALMA ---
    FirmaNo = Format(Trim(ws.Range("F1").Value), "000")
    
    If Not IsDate(ws.Range("C1").Value) Or Not IsDate(ws.Range("D1").Value) Then
        MsgBox "Lütfen C1 ve D1 hücrelerine geçerli bir başlangıç ve bitiş tarihi giriniz.", vbCritical, "Tarih Hatası"
        GoTo Cleanup
    End If
    
    baslangicTarihi = Format(ws.Range("C1").Value, "yyyy-MM-dd")
    BitisTarihi = Format(ws.Range("D1").Value, "yyyy-MM-dd")
    
    If FirmaNo = "000" Or FirmaNo = "" Then
        MsgBox "Lütfen F1 hücresine geçerli bir firma numarası giriniz.", vbCritical, "Firma No Hatası"
        GoTo Cleanup
    End If

    ' --- 3. ADODB BAĞLANTISI KURMA ---
    conn.ConnectionString = "Provider=sqloledb;Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User Id=" & SQLKUL & ";Password=" & SQLPASS & ";Auto Translate=False"
    conn.CommandTimeout = 180
    conn.Open
    
    rs.CursorLocation = 3

    ' --- 4. SQL SORGUSU (İthalat Revizesi) ---
    SqlText = "SET NOCOUNT ON; " & vbCrLf
    SqlText = SqlText & "SELECT " & vbCrLf
    SqlText = SqlText & "    CL.COUNTRY      AS [ULKE], " & vbCrLf
    SqlText = SqlText & "    INV.DATE_       AS [FATURA_TARIHI], " & vbCrLf
    SqlText = SqlText & "    INV.FICHENO     AS [FATURA_NO], " & vbCrLf
    SqlText = SqlText & "    CL.CODE         AS [CARI_KOD], " & vbCrLf
    SqlText = SqlText & "    CL.DEFINITION_  AS [CARI_UNVAN], " & vbCrLf
    SqlText = SqlText & "    CASE " & vbCrLf
    SqlText = SqlText & "        WHEN INV.TRCURR = 0 THEN INV.NETTOTAL " & vbCrLf
    SqlText = SqlText & "        ELSE INV.TRNET " & vbCrLf
    SqlText = SqlText & "    END             AS [FATURA_TUTARI_DOVIZLI], " & vbCrLf
    SqlText = SqlText & "    INV.NETTOTAL    AS [FATURA_TUTARI_TL], " & vbCrLf
    SqlText = SqlText & "    CASE INV.TRCURR " & vbCrLf
    SqlText = SqlText & "        WHEN 0  THEN 'TL' " & vbCrLf
    SqlText = SqlText & "        WHEN 1  THEN 'USD' " & vbCrLf
    SqlText = SqlText & "        WHEN 20 THEN 'EUR' " & vbCrLf
    SqlText = SqlText & "        WHEN 10 THEN 'GBP' " & vbCrLf
    SqlText = SqlText & "        ELSE STR(INV.TRCURR) " & vbCrLf
    SqlText = SqlText & "    END             AS [DOVIZ_BIRIMI], " & vbCrLf
    SqlText = SqlText & "    IIF.CUSTDOCNO   AS [GB_NO], " & vbCrLf
    SqlText = SqlText & "    IIF.CLOSEDDATE  AS [KAPANIS_TARIHI], " & vbCrLf
    SqlText = SqlText & "    ( " & vbCrLf
    SqlText = SqlText & "        SELECT SUM(EMF_SUB.DEBIT - EMF_SUB.CREDIT) " & vbCrLf
    SqlText = SqlText & "        FROM LG_" & FirmaNo & "_01_EMFLINE EMF_SUB WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "        INNER JOIN LG_" & FirmaNo & "_EMUHACC ACC_SUB WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "            ON ACC_SUB.LOGICALREF = EMF_SUB.ACCOUNTREF " & vbCrLf
    SqlText = SqlText & "        WHERE EMF_SUB.ACCFICHEREF = INV.ACCFICHEREF " & vbCrLf
    SqlText = SqlText & "            AND (ACC_SUB.CODE LIKE '12%' OR ACC_SUB.CODE LIKE '32%') " & vbCrLf
    SqlText = SqlText & "    ) AS [MUHASEBE_TUTARI], " & vbCrLf
    SqlText = SqlText & "    INV.TRADINGGRP  AS [TICARI_ISLEM_GRUBU] " & vbCrLf
    SqlText = SqlText & "FROM LG_" & FirmaNo & "_01_INVOICE INV WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "LEFT JOIN LG_" & FirmaNo & "_CLCARD CL WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    ON CL.LOGICALREF = INV.CLIENTREF " & vbCrLf
    SqlText = SqlText & "INNER JOIN LG_" & FirmaNo & "_01_INVEXIMINFO IIF WITH(NOLOCK) " & vbCrLf
    SqlText = SqlText & "    ON IIF.INVOICEREF = INV.LOGICALREF " & vbCrLf
    SqlText = SqlText & "WHERE INV.DATE_ BETWEEN '" & baslangicTarihi & "' AND '" & BitisTarihi & "' " & vbCrLf
    SqlText = SqlText & "    AND INV.CANCELLED = 0 " & vbCrLf
    SqlText = SqlText & "    AND INV.TRCODE = 1 " & vbCrLf
    ' Yalnızca Kapanış tarihi (CLOSEDDATE) girilmiş veriler:
    SqlText = SqlText & "    AND IIF.CLOSEDDATE IS NOT NULL AND IIF.CLOSEDDATE > '1900-01-01' " & vbCrLf
    SqlText = SqlText & "ORDER BY INV.DATE_, INV.FICHENO;"

    ' --- 5. RAPORU ÇALIŞTIRMA VE VERİYİ AKTARMA ---
    rs.Open SqlText, conn, 1, 1
    
    ' Eski verileri 4. satırdan itibaren temizleme (A-N arası)
    ws.Range("A4:N1048576").ClearContents
    
    If Not rs.EOF Then
        ws.Cells(4, 1).CopyFromRecordset rs
        sonSatir = ws.Cells(ws.Rows.Count, "J").End(xlUp).Row
        
        ' --- 6. OTOMATİK KUR HESAPLAMA VE TCMB DENETİMİ ---
        Dim kapanisTarihi As Date, cekilenKur As Double, kapanisKuru As Double
        Dim doviz As String, fTutar As Double, kTutar As Double

        For i = 4 To sonSatir
            ' M Sütunu: Kapanış Kuru Hesapla (K / F)
            fTutar = Val(Replace(ws.Cells(i, "F").Value, ",", "."))
            kTutar = Val(Replace(ws.Cells(i, "K").Value, ",", "."))

            If fTutar <> 0 Then
                kapanisKuru = Round(kTutar / fTutar, 4)
                ws.Cells(i, "M").Value = kapanisKuru
            Else
                ws.Cells(i, "M").Value = 0
                kapanisKuru = 0
            End If

            ' N Sütunu: TCMB Kur Denetimi
            doviz = UCase(Trim(ws.Cells(i, "H").Value))

            If doviz = "TL" Or doviz = "TRY" Or doviz = "" Then
                ws.Cells(i, "N").Value = "Tamam"
            ElseIf IsDate(ws.Cells(i, "J").Value) Then
                kapanisTarihi = CDate(ws.Cells(i, "J").Value)
                cekilenKur = GecerliKuruBul(kapanisTarihi, doviz)

                If Round(cekilenKur, 4) <> kapanisKuru Then
                    ws.Cells(i, "N").Value = Round(cekilenKur, 4)
                Else
                    ws.Cells(i, "N").Value = "Tamam"
                End If
            Else
                ws.Cells(i, "N").Value = "Tarih Hatalı"
            End If
        Next i
        
        ' Tarih Sütunlarını Biçimlendir (B ve J)
        ws.Range("B4:B" & sonSatir).NumberFormat = "dd.mm.yyyy"
        ws.Range("J4:J" & sonSatir).NumberFormat = "dd.mm.yyyy"
        
        ' Tutar Sütunlarını Biçimlendir (F, G ve K)
        ws.Range("F4:G" & sonSatir).NumberFormat = "#,##0.00"
        ws.Range("K4:K" & sonSatir).NumberFormat = "#,##0.00"
        
        MsgBox "İthalat raporu tamamlandı. TCMB kurları denetlendi.", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Kapanış tarihi olan geçerli bir ithalat (TRCODE = 1) faturası bulunamadı.", vbExclamation, "Kayıt Yok"
    End If

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = 1 Then rs.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Set rs = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Bir hata oluştu: " & Err.Description, vbCritical, "Hata!"
    Resume Cleanup
End Sub

' Kur çeken yardımcı fonksiyon (Alt kısıma aynen yapıştırılacak)
Function GecerliKuruBul(ByVal baslangicTarihi As Date, ByVal dovizKodu As String) As Double
    Dim xmlDoc As Object, xmlURL As String, klasor As String, dosya As String
    Dim bulundu As Boolean, kurNode As Object, denemeTarihi As Date

    denemeTarihi = baslangicTarihi - 1
    bulundu = False
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False

    While Not bulundu
        klasor = Format(denemeTarihi, "yyyyMM")
        dosya = Format(denemeTarihi, "ddMMyyyy")
        xmlURL = "https://www.tcmb.gov.tr/kurlar/" & klasor & "/" & dosya & ".xml"

        xmlDoc.Load xmlURL

        If xmlDoc.parseError.ErrorCode = 0 Then
            Set kurNode = xmlDoc.SelectSingleNode("//Currency[@CurrencyCode='" & dovizKodu & "']/ForexBuying")
            If Not kurNode Is Nothing Then
                GecerliKuruBul = CDbl(Replace(kurNode.Text, ".", ","))
                bulundu = True
            Else
                denemeTarihi = denemeTarihi - 1
            End If
        Else
            denemeTarihi = denemeTarihi - 1
        End If
    Wend
End Function
