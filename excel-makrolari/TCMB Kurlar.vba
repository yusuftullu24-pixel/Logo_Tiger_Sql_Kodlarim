' ============================================================
' TCMB Döviz Kurları Çekme Makrosu
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

Sub KurlariGetir()
    Dim xmlURL As String
    Dim girilenTarih As Date
    Dim sorguTarihiKlasor As String
    Dim sorguTarihiDosya As String
    Dim xmlDoc As Object
    Dim kurNode As Object
    Dim i As Integer
    Dim wsKur As Worksheet
    Dim wsBirim As Worksheet

    ' Sayfa adlarıyla tanımlama
    On Error GoTo SayfaHatasi
    Set wsKur = ThisWorkbook.Sheets("TCMB")
    Set wsBirim = ThisWorkbook.Sheets("Birimler")
    On Error GoTo 0

    ' A1 hücresindeki tarihi al
    girilenTarih = wsKur.Range("A1").Value

    ' Geçerli tarih mi kontrolü
    If Not IsDate(girilenTarih) Then
        MsgBox "Lütfen geçerli bir tarih girin.", vbExclamation
        Exit Sub
    End If

    ' Hafta sonu kontrolü (Cumartesi = 6, Pazar = 7)
    If Weekday(girilenTarih, vbMonday) > 5 Then
        MsgBox "Seçilen tarih hafta sonuna denk geliyor. TCMB bu günlerde veri yayınlamaz.", vbExclamation
        Exit Sub
    End If

    ' TCMB formatına uygun klasör ve dosya adı oluştur
    sorguTarihiKlasor = Format(girilenTarih, "yyyyMM")
    sorguTarihiDosya = Format(girilenTarih, "ddMMyyyy")
    xmlURL = "https://www.tcmb.gov.tr/kurlar/" & sorguTarihiKlasor & "/" & sorguTarihiDosya & ".xml"

    ' XML verisini yükle
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.Load xmlURL

    If xmlDoc.readyState = 4 And xmlDoc.parseError.ErrorCode = 0 Then
        i = 4
        wsKur.Range("A4:E100").ClearContents
        wsBirim.Range("A1:A100").ClearContents

        ' Başlıkları ekle
        wsKur.Range("A3:E3").Value = Array("Döviz Kodu", "Döviz Alış", "Döviz Satış", "Efektif Alış", "Efektif Satış")

        For Each kurNode In xmlDoc.DocumentElement.ChildNodes
            If kurNode.NodeType = 1 Then
                wsKur.Cells(i, 1).Value = kurNode.Attributes.getNamedItem("CurrencyCode").Text
                wsKur.Cells(i, 2).Value = Val(kurNode.SelectSingleNode("ForexBuying").Text)
                wsKur.Cells(i, 3).Value = Val(kurNode.SelectSingleNode("ForexSelling").Text)
                wsKur.Cells(i, 4).Value = Val(kurNode.SelectSingleNode("BanknoteBuying").Text)
                wsKur.Cells(i, 5).Value = Val(kurNode.SelectSingleNode("BanknoteSelling").Text)

                wsBirim.Cells(i - 3, 1).Value = kurNode.Attributes.getNamedItem("CurrencyCode").Text
                i = i + 1
            End If
        Next kurNode

        MsgBox "Kurlar başarıyla alındı!"
    Else
        MsgBox "Veri alınamadı. Haftasonu veya Tatil.", vbExclamation
    End If
    Exit Sub

SayfaHatasi:
    MsgBox "Lütfen 'TCMB' ve 'Birimler' adında iki sayfa oluşturduğunuzdan emin olun.", vbCritical
End Sub
