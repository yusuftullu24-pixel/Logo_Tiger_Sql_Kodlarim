' ============================================================
' İhracat Raporu ve TCMB İntaç Kuru Kontrolü
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Private Sub CommandButton1_Click()
    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim SqlText As String
    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim firmaNo As String, BasTarih As String, BitTarih As String
    Dim ws As Worksheet

    ' --- 1. AYARLAR VE VERİTABANI BAĞLANTISI ---
    Set ws = ThisWorkbook.Sheets("İHRACAT")
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    ' Firma No F1 hücresinden alınacak şekilde güncellendi
    firmaNo = Format(Trim(ws.Range("F1").Value), "000")
    
    If firmaNo = "000" Or firmaNo = "" Then
        MsgBox "Lütfen F1 hücresine geçerli bir firma numarası giriniz.", vbCritical, "Firma No Hatası"
        Exit Sub
    End If

    BasTarih = Format(ws.Range("C1").Value, "yyyyMMdd")
    BitTarih = Format(ws.Range("D1").Value, "yyyyMMdd")

    On Error GoTo Hata_Yakala
    conn.Provider = "sqloledb"
    conn.ConnectionString = "Data Source=" & SERVER & ";Initial Catalog=" & FIRMA & ";User ID=" & SQLKUL & ";Password=" & SQLPASS & ";"
    conn.Open

    ' --- 2. SQL SORGUSU ---
    SqlText = "SELECT "
    SqlText = SqlText & "  CL.COUNTRY        AS [ÜLKE], "
    SqlText = SqlText & "  INV.DATE_         AS [FATURA TARİHİ], "
    SqlText = SqlText & "  INV.FICHENO       AS [FATURA NO], "
    SqlText = SqlText & "  CL.CODE           AS [CARİ KOD], "
    SqlText = SqlText & "  CL.DEFINITION_    AS [CARİ UNVAN], "
    SqlText = SqlText & "  CASE WHEN INV.TRCURR = 0 THEN INV.NETTOTAL ELSE INV.TRNET END AS [FATURA TUTARI DÖVİZLİ], "
    SqlText = SqlText & "  INV.NETTOTAL      AS [FATURA TUTARI TL], "
    SqlText = SqlText & "  CASE INV.TRCURR WHEN 0 THEN 'TL' WHEN 1 THEN 'USD' WHEN 20 THEN 'EUR' WHEN 10 THEN 'GBP' ELSE STR(INV.TRCURR) END AS [DÖVİZ BİRİMİ], "
    SqlText = SqlText & "  IIF.CUSTDOCNO     AS [GB NO], "
    SqlText = SqlText & "  IIF.RESULTDATE0   AS [İNTAC TARİHİ], "
    SqlText = SqlText & "  (SELECT SUM(EMF_SUB.DEBIT - EMF_SUB.CREDIT) FROM LG_" & firmaNo & "_01_EMFLINE EMF_SUB WITH(NOLOCK) INNER JOIN LG_" & firmaNo & "_EMUHACC ACC_SUB WITH(NOLOCK) ON ACC_SUB.LOGICALREF = EMF_SUB.ACCOUNTREF WHERE EMF_SUB.ACCFICHEREF = INV.ACCFICHEREF AND (ACC_SUB.CODE LIKE '12%' OR ACC_SUB.CODE LIKE '32%')) AS [MUHASEBE TUTARI], "
    SqlText = SqlText & "  INV.TRADINGGRP    AS [TİCARİ İŞLEM GRUBU] "
    SqlText = SqlText & " FROM LG_" & firmaNo & "_01_INVOICE INV WITH(NOLOCK) "
    SqlText = SqlText & " LEFT JOIN LG_" & firmaNo & "_CLCARD CL WITH(NOLOCK) ON CL.LOGICALREF = INV.CLIENTREF "
    SqlText = SqlText & " INNER JOIN LG_" & firmaNo & "_01_INVEXIMINFO IIF WITH(NOLOCK) ON IIF.INVOICEREF = INV.LOGICALREF "
    SqlText = SqlText & " WHERE INV.DATE_ BETWEEN '" & BasTarih & "' AND '" & BitTarih & "' AND INV.CANCELLED = 0 "
    
    ' Sadece intaç tarihi dolu olanları getir (Logo'daki 1899'lu boş tarihleri eler)
    SqlText = SqlText & " AND IIF.RESULTDATE0 IS NOT NULL AND IIF.RESULTDATE0 > '1900-01-01' "
    SqlText = SqlText & " ORDER BY INV.DATE_"

    rs.Open SqlText, conn, 3, 1

    ' A4 ile N50000 arasını temizle (4. satırdan başlayacak şekilde güncellendi)
    ws.Range("A4:N50000").ClearContents

    If Not rs.EOF Then
        ' SQL verisini A4'ten itibaren yaz (4. satırdan başlayacak şekilde güncellendi)
        ws.Range("A4").CopyFromRecordset rs

        ' --- 3. OTOMATİK KUR HESAPLAMA VE TCMB DENETİMİ ---
        Dim sonSatir As Long, i As Long
        Dim intacTarihi As Date, cekilenKur As Double, intacKuru As Double
        Dim doviz As String, fTutar As Double, kTutar As Double

        sonSatir = ws.Cells(ws.Rows.Count, "J").End(xlUp).Row

        ' Döngü 4. satırdan başlayacak şekilde güncellendi
        For i = 4 To sonSatir
            ' M Sütunu: İntaç Kuru Hesapla (K / F)
            fTutar = Val(Replace(ws.Cells(i, "F").Value, ",", "."))
            kTutar = Val(Replace(ws.Cells(i, "K").Value, ",", "."))

            If fTutar <> 0 Then
                intacKuru = Round(kTutar / fTutar, 4)
                ws.Cells(i, "M").Value = intacKuru
            Else
                ws.Cells(i, "M").Value = 0
                intacKuru = 0
            End If

            ' N Sütunu: TCMB Kur Denetimi
            doviz = UCase(Trim(ws.Cells(i, "H").Value))

            If doviz = "TL" Or doviz = "TRY" Or doviz = "" Then
                ws.Cells(i, "N").Value = "Tamam"
            ElseIf IsDate(ws.Cells(i, "J").Value) Then
                intacTarihi = CDate(ws.Cells(i, "J").Value)
                cekilenKur = GecerliKuruBul(intacTarihi, doviz)

                If Round(cekilenKur, 4) <> intacKuru Then
                    ws.Cells(i, "N").Value = Round(cekilenKur, 4)
                Else
                    ws.Cells(i, "N").Value = "Tamam"
                End If
            Else
                ws.Cells(i, "N").Value = "Tarih Hatalı"
            End If
        Next i

        MsgBox "Veriler başarıyla çekildi. (Yalnızca İntaç tarihi bulunan faturalar listelendi).", vbInformation, "İşlem Tamam"
    Else
        MsgBox "Belirtilen tarihler arasında 'İntaç Tarihi' dolu olan bir fatura bulunamadı.", vbExclamation, "Kayıt Yok"
    End If

Cleanup:
    If rs.State = 1 Then rs.Close
    If conn.State = 1 Then conn.Close
    Set rs = Nothing: Set conn = Nothing
    Exit Sub

Hata_Yakala:
    MsgBox "Hata oluştu: " & Err.Description, vbCritical
    Resume Cleanup
End Sub

' Kur çeken yardımcı fonksiyon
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
