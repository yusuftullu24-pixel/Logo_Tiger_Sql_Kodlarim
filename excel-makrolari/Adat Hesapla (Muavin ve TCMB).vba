' ============================================================
' Adat Hesaplama (Muavin + TCMB Avans Faiz Oranı)
' Not: Çalıştırmadan önce SERVER, FIRMA/DB, SQLKUL ve SQLPASS
'      alanlarına kendi bağlantı bilgilerinizi giriniz.
' ============================================================

' ------------------------------------------------------------
' Sayfa: MUAVİN (Sayfa9)
' ------------------------------------------------------------

Private Sub CommandButton1_Click()

    On Error GoTo Hata

    Dim conn As New ADODB.Connection
    Dim rapor As New ADODB.Recordset

    Dim SERVER As String, FIRMA As String, SQLKUL As String, SQLPASS As String
    Dim d1 As Date, d2 As Date
    Dim baslangic As String, bitis As String
    Dim SqlText As String
    Dim wsR As Worksheet
    Dim FNo As String
    Dim HspFiltre As String ' Yeni filtre değişkeni

    ' --- Sayfayı al ---
    Set wsR = Worksheets("MUAVİN")
    
    ' --- Firma Numarası (E1), Tarih (C1-D1) ve Hesap Filtresini (F1) Al ---
    FNo = Format(wsR.Range("E1").Value, "000")
    HspFiltre = Trim(wsR.Range("F1").Value)
    
    ' Excel'deki * işaretini SQL'in % işaretine çevir ve otomatik tamamla
    HspFiltre = Replace(HspFiltre, "*", "%")
    If HspFiltre <> "" And Right(HspFiltre, 1) <> "%" Then
        HspFiltre = HspFiltre & "%"
    End If
    
    If FNo = "000" Or FNo = "" Then
        MsgBox "E1 hücresine geçerli bir firma numarası (ör: 001) girin!", vbCritical
        Exit Sub
    End If

    ' --- Tarihleri doğrula ---
    If Not IsDate(wsR.Range("C1").Value) Or Not IsDate(wsR.Range("D1").Value) Then
        MsgBox "Lütfen C1 ve D1 hücrelerine geçerli tarih girin.", vbExclamation
        Exit Sub
    End If

    d1 = CDate(wsR.Range("C1").Value)
    d2 = CDate(wsR.Range("D1").Value)

    ' Tarih sırasını düzelt (Küçük olan d1 olsun)
    If d1 > d2 Then
        Dim tmp As Date
        tmp = d1: d1 = d2: d2 = tmp
    End If

    ' SQL için güvenli ISO formatına çevir[cite: 1]
    baslangic = Format$(d1, "yyyy-mm-dd")
    bitis = Format$(d2, "yyyy-mm-dd")

    ' --- SQL bağlantı bilgileri ---
    SERVER = "" ' SQL Server adınızı / IP adresinizi yazın
    FIRMA = "" ' Logo veritabanı adınızı yazın
    SQLKUL = "" ' SQL kullanıcı adınızı yazın
    SQLPASS = "" ' SQL şifrenizi yazın

    ' --- Bağlantı ---
    With conn
        .Provider = "sqloledb"
        .CommandTimeout = 15000
        .ConnectionString = "Data Source=" & SERVER & ";USER ID=" & SQLKUL & ";PASSWORD=" & SQLPASS & ";AUTO TRANSLATE=FALSE"
        .Open
        .DefaultDatabase = FIRMA
    End With

    ' --- SQL Sorgusu ---
    SqlText = "SET DATEFORMAT YMD "
    SqlText = SqlText & "SELECT "
    SqlText = SqlText & "(SELECT CODE FROM LG_" & FNo & "_EMUHACC ACC WHERE ACC.LOGICALREF=EMFL.ACCOUNTREF) AS HESAP_KODU, "
    SqlText = SqlText & "(SELECT DEFINITION_ FROM LG_" & FNo & "_EMUHACC ACC WHERE ACC.LOGICALREF=EMFL.ACCOUNTREF) AS HESAP_AÇIKLAMASI, "
    SqlText = SqlText & "EMFL.DATE_ AS TARIH, "
    SqlText = SqlText & "EMF.FICHENO AS FIS_NO, "
    SqlText = SqlText & "EMF.JOURNALNO AS YEVMİYE_NO, "
    SqlText = SqlText & "(SELECT INVOICENO FROM LG_" & FNo & "_01_EMFICHE EMF WHERE EMF.LOGICALREF=EMFL.ACCFICHEREF) AS FATURA_NO, "
    SqlText = SqlText & "EMFL.LINEEXP AS ACIKLAMA, "
    SqlText = SqlText & "CASE WHEN EMFL.TRCODE=1 THEN 'Açılış' WHEN EMFL.TRCODE=2 THEN 'Tahsil Fişi' WHEN EMFL.TRCODE=3 THEN 'Tediye Fişi' "
    SqlText = SqlText & "WHEN EMFL.TRCODE=4 THEN 'Mahsup Fişi' WHEN EMFL.TRCODE=6 THEN 'Kur Farkı' WHEN EMFL.TRCODE=7 THEN 'Kapanış Fişi' ELSE 'Bilinmiyor' END AS FIS_TURU, "

    ' --- AÇIKLAMA'ya göre fatura türü ---
    SqlText = SqlText & "CASE "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%TOPTAN SATIŞ İADE FATURASI%' THEN 'Toptan Satış İade Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%TOPTAN SATIŞ FATURASI%' THEN 'Toptan Satış Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA İADE FATURASI%' THEN 'Satınalma İade Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA FATURASI%' THEN 'Satınalma Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%VERİLEN HİZMET FATURASI%' THEN 'Verilen Hizmet Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%ALINAN HİZMET FATURASI%' THEN 'Alınan Hizmet Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%ALINAN SERBEST MESLEK MAKBUZU%' THEN 'Alınan Serbest Meslek Makbuzu' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATIŞ FİYAT FARKI FATURASI%' THEN 'Satış Fiyat Farkı Faturası' "
    SqlText = SqlText & "WHEN EMFL.LINEEXP LIKE '%SATINALMA FİYAT FARKI FATURASI%' THEN 'Satınalma Fiyat Farkı Faturası' "
    SqlText = SqlText & "ELSE 'Diğer' END AS FATURA_TURU, "

    SqlText = SqlText & "EMFL.DEBIT AS BORC, EMFL.CREDIT AS ALACAK, "
    SqlText = SqlText & "SUM(EMFL.DEBIT-EMFL.CREDIT) OVER (PARTITION BY EMFL.ACCOUNTREF ORDER BY EMFL.DATE_, EMFL.LOGICALREF) AS BAKIYE "
    SqlText = SqlText & "FROM LG_" & FNo & "_01_EMFLINE EMFL "
    SqlText = SqlText & "LEFT JOIN LG_" & FNo & "_01_EMFICHE EMF ON EMF.LOGICALREF = EMFL.ACCFICHEREF "
    SqlText = SqlText & "WHERE EMFL.CANCELLED = 0 AND EMFL.DATE_ BETWEEN '" & baslangic & "' AND '" & bitis & "' "
    
    ' *** F1 HÜCRESİNDEN GELEN HESAP KODU FİLTRESİ ***
    If HspFiltre <> "" Then
        SqlText = SqlText & "AND EMFL.ACCOUNTREF IN (SELECT LOGICALREF FROM LG_" & FNo & "_EMUHACC WITH(NOLOCK) WHERE CODE LIKE '" & HspFiltre & "') "
    End If

    SqlText = SqlText & "ORDER BY EMFL.ACCOUNTREF, EMFL.DATE_, EMFL.LOGICALREF;"

    ' --- Verileri Temizle ve Yaz ---
    rapor.Open SqlText, conn
    wsR.Range("A4:Z1048576").ClearContents
    If Not rapor.EOF Then wsR.Cells(4, 1).CopyFromRecordset rapor

KAPAT:
    On Error Resume Next
    If Not rapor Is Nothing Then If rapor.State = 1 Then rapor.Close
    Set rapor = Nothing
    If conn.State = 1 Then conn.Close
    Set conn = Nothing
    On Error GoTo 0

    MsgBox "...::: Güncelleme Tamamlandı :::...", vbOKOnly, "Durum"
    Exit Sub

Hata:
    MsgBox "İşlem sırasında hata oluştu:" & vbCrLf & Err.Number & " - " & Err.Description, vbCritical, "Hata"
    Resume KAPAT

End Sub

' ------------------------------------------------------------
' Modül: Module1 (TCMB ve Adat Hesaplama)
' ------------------------------------------------------------

Option Explicit

Sub AdatHesaplaTCMB()
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim bitisTarihi As Date, islemTarihi As Date
    Dim borc As Double, alacak As Double
    Dim gunFarki As Long
    Dim toplamAdat As Double
    Dim faizOrani As Double
    Dim hesaplananFaiz As Double
    Dim tarihGirdisi As String
    Dim cekilenOran As Double
    Dim defaultOranStr As String
    Dim userRate As String
    
    Set ws = ThisWorkbook.ActiveSheet
    
    ' --- 1. HESAPLAMA DÖNEMİ SONUNU KULLANICIYA SOR ---
    tarihGirdisi = InputBox("Adat hesaplamasının hangi tarihe kadar (Dönem Sonu) yapılmasını istiyorsunuz?" & vbCrLf & _
                            "(Örn: 30.06.2026, 31.12.2026)", "Hesaplama Dönemi Sonu", Format(Date, "dd.mm.yyyy"))
    
    If Trim(tarihGirdisi) = "" Then Exit Sub
    
    If IsDate(tarihGirdisi) Then
        bitisTarihi = CDate(tarihGirdisi)
    Else
        MsgBox "Lütfen geçerli bir tarih formatı giriniz.", vbCritical, "Hatalı Tarih"
        Exit Sub
    End If
    
    ' --- 2. TCMB'DEN ORANI ÇEK VE KULLANICIYA ONAYLAT ---
    ' Makro önce arka planda siteye gidip oranı bulmaya çalışır
    cekilenOran = GetAvansRateByQueryTable()
    
    ' Bulursa yerel ondalık formata çevirir, bulamazsa varsayılan bir rakam (örn: 39,75) hazırlar
    If cekilenOran > 0 Then
        defaultOranStr = Replace(CStr(cekilenOran), ".", Application.International(xlDecimalSeparator))
    Else
        defaultOranStr = "39,75" ' TCMB'ye ulaşılamazsa önerilecek yedek oran
    End If
    
    ' Oranı kullanıcıya sun ve onayını bekle
    userRate = InputBox("TCMB sisteminden güncel oran çekildi/kontrol edildi." & vbCrLf & vbCrLf & _
                        "Lütfen hesaplamada kullanılacak FAİZ ORANINI onaylayın veya değiştirip Tamam'a basın:", _
                        "Faiz Oranı Onayı", defaultOranStr)
    
    ' Kullanıcı İptal derse veya boş bırakırsa çık
    If Trim(userRate) = "" Then
        MsgBox "Faiz oranı belirlenmediği için işlem iptal edildi.", vbExclamation, "İptal"
        Exit Sub
    End If
    
    ' Kullanıcının onayladığı metni güvenli sayıya çevir
    faizOrani = ToNumber_Adat(userRate)
    
    If faizOrani = 0 Then
        MsgBox "Geçerli bir faiz oranı girmediniz!", vbCritical, "Hata"
        Exit Sub
    End If
    
    ' --- 3. ADAT HESAPLAMASI ---
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    toplamAdat = 0
    
    For i = 4 To lastRow
        If IsDate(ws.Cells(i, "C").Value) Then
            islemTarihi = CDate(ws.Cells(i, "C").Value)
            
            If islemTarihi <= bitisTarihi Then
                borc = ToNumber_Adat(ws.Cells(i, "J").Text)
                alacak = ToNumber_Adat(ws.Cells(i, "K").Text)
                
                gunFarki = DateDiff("d", islemTarihi, bitisTarihi)
                
                If borc > 0 Then toplamAdat = toplamAdat + (borc * gunFarki)
                If alacak > 0 Then toplamAdat = toplamAdat - (alacak * gunFarki)
            End If
        End If
    Next i
    
    ' ADAT FAİZİ HESAPLAMA FORMÜLÜ (/ 36500)
    hesaplananFaiz = (toplamAdat * faizOrani) / 36500
    
    ' Sonucu Bildirim Olarak Ver
    MsgBox "Kullanılan Faiz Oranı: %" & Format(faizOrani, "0.00") & vbCrLf & _
           "Hesaplama Dönemi Sonu: " & Format(bitisTarihi, "dd.mm.yyyy") & vbCrLf & vbCrLf & _
           "Toplam Adat (Borç Gün - Alacak Gün): " & Format(toplamAdat, "#,##0.00") & vbCrLf & vbCrLf & _
           "HESAPLANAN ADAT FAİZİ: " & Format(hesaplananFaiz, "#,##0.00") & " TL", vbInformation, "Adat Hesaplama Sonucu"

End Sub

' --- YARDIMCI FONKSİYONLAR ---

' TCMB Web Sayfasını Gizli Bir Sayfaya İndirip En Son Tarihli Avans Oranını Bulan Fonksiyon
Function GetAvansRateByQueryTable() As Double
    Dim wsTemp As Worksheet
    Dim qt As QueryTable
    Dim rng As Range, rngTarih As Range
    Dim headerRow As Long, colAvans As Long, colTarih As Long
    Dim i As Long, lastRow As Long
    Dim maxTarih As Date, currentTarih As Date
    Dim latestRate As Double
    
    On Error GoTo Hata
    Application.ScreenUpdating = False
    
    Set wsTemp = ThisWorkbook.Worksheets.Add
    wsTemp.Visible = xlSheetHidden
    
    Set qt = wsTemp.QueryTables.Add(Connection:="URL;https://www.tcmb.gov.tr/wps/wcm/connect/TR/TCMB+TR/Main+Menu/Temel+Faaliyetler/Para+Politikasi/Reeskont+ve+Avans+Faiz+Oranlari", Destination:=wsTemp.Range("A1"))
    With qt
        .WebFormatting = xlWebFormattingNone
        .WebSelectionType = xlEntirePage
        .Refresh BackgroundQuery:=False
    End With
    
    Set rng = wsTemp.Cells.Find(What:="Avans İşlemlerinde", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
    If Not rng Is Nothing Then
        headerRow = rng.Row
        colAvans = rng.Column
        
        Set rngTarih = wsTemp.Rows(headerRow).Find(What:="Yürürlük Tarihi", LookIn:=xlValues, LookAt:=xlPart)
        If Not rngTarih Is Nothing Then colTarih = rngTarih.Column Else colTarih = 1
        
        lastRow = wsTemp.Cells(wsTemp.Rows.Count, colAvans).End(xlUp).Row
        maxTarih = 0
        latestRate = 0
        
        For i = headerRow + 1 To lastRow
            If IsDate(wsTemp.Cells(i, colTarih).Value) Then
                currentTarih = CDate(wsTemp.Cells(i, colTarih).Value)
                If currentTarih > maxTarih Then
                    maxTarih = currentTarih
                    If IsNumeric(Replace(wsTemp.Cells(i, colAvans).Value, ",", ".")) Then
                        latestRate = CDbl(Replace(wsTemp.Cells(i, colAvans).Value, ".", ","))
                    End If
                End If
            End If
        Next i
        
        GetAvansRateByQueryTable = latestRate
    Else
        GetAvansRateByQueryTable = 0
    End If
    
Hata:
    On Error Resume Next
    Application.DisplayAlerts = False
    wsTemp.Delete
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Function

' Noktalı, virgüllü ve boşluklu tutarları kusursuz şekilde saf sayıya dönüştüren fonksiyon
Function ToNumber_Adat(ByVal valStr As String) As Double
    If Trim(valStr) = "" Or Trim(valStr) = "-" Then
        ToNumber_Adat = 0
        Exit Function
    End If
    
    Dim RegEx As Object
    Set RegEx = CreateObject("VBScript.RegExp")
    RegEx.Global = True
    RegEx.Pattern = "[^\d\.,]"
    valStr = RegEx.Replace(valStr, "")
    
    If valStr = "" Then
        ToNumber_Adat = 0
        Exit Function
    End If
    
    If InStr(valStr, ".") > 0 And InStr(valStr, ",") > 0 Then
        valStr = Replace(valStr, ".", "")
    End If
    
    Dim decSep As String
    decSep = Application.International(xlDecimalSeparator)
    valStr = Replace(valStr, ".", decSep)
    valStr = Replace(valStr, ",", decSep)
    
    If IsNumeric(valStr) Then
        ToNumber_Adat = CDbl(valStr)
    Else
        ToNumber_Adat = 0
    End If
End Function
