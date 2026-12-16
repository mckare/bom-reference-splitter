Attribute VB_Name = "Module1"
' @2026 Mehmet CAY
Option Explicit

Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, ByVal uType As Long) As Long

Sub BOM_Referans_Cozucu()
    Dim ws As Worksheet, wsVeri As Worksheet
    Dim regEx As Object, matches As Object, match As Object
    Dim liste As Collection
    Dim sonSatir As Long, s As Long, i As Long, j As Long, k As Long
    Dim baslangic As Long, bitis As Long
    Dim doluSatir As Long, toplamRef As Long, uyariSayisi As Long
    Dim hucreMetni As String, sonucMetni As String, uyari As String
    Dim harf As String, bitisHarfi As String

    Set ws = ThisWorkbook.Sheets("Bom_Ref_Coz")
    Set wsVeri = ThisWorkbook.Sheets("Veri_Giris")

    sonSatir = SonDoluSatir(wsVeri)
    If sonSatir < 2 Then
        Mesaj TR("Veri_Giris sayfas^inda i^slenecek veri bulunamad^i!"), vbExclamation
        Exit Sub
    End If

    ' Onceki sonuclari sil, basliklari yaz
    Sonuc_Temizle
    ws.Cells(2, 1).Value = "Orijinal Veri"
    ws.Cells(2, 2).Value = "Referans Adedi"
    ws.Cells(2, 3).Value = TR("A^c^ilm^i^s Referanslar (Virg^ull^u)")
    ws.Cells(2, 4).Value = TR("Uyar^i")
    ws.Range("A2:D2").Font.Bold = True

    Set regEx = CreateObject("VBScript.RegExp")
    regEx.Global = True
    regEx.IgnoreCase = True
    regEx.Pattern = "([A-Z]+)([0-9]+)(?: *- *([A-Z]*)([0-9]+))?"

    For i = 2 To sonSatir
        ' Bolunmus metni dogrudan giris sayfasindan birlestir
        hucreMetni = ""
        For s = 1 To 3
            If Not IsError(wsVeri.Cells(i, s).Value) Then
                hucreMetni = hucreMetni & CStr(wsVeri.Cells(i, s).Value)
            End If
        Next s
        hucreMetni = MetinDuzenle(hucreMetni)

        If hucreMetni <> "" Then
            doluSatir = doluSatir + 1
            Set matches = regEx.Execute(hucreMetni)
            Set liste = New Collection
            uyari = ""

            For Each match In matches
                harf = match.SubMatches(0)
                baslangic = CLng(match.SubMatches(1))

                If match.SubMatches(3) = "" Then
                    ' Tekil referans: R1
                    liste.Add harf & CStr(baslangic)
                Else
                    ' Aralik: R1-R5 veya R1-5
                    bitisHarfi = match.SubMatches(2)
                    bitis = CLng(match.SubMatches(3))
                    If bitisHarfi = "" Then bitisHarfi = harf

                    If LCase(bitisHarfi) = LCase(harf) And bitis >= baslangic Then
                        For j = baslangic To bitis
                            liste.Add harf & CStr(j)
                        Next j
                    Else
                        ' Ters veya karisik aralik: acma, iki ucu yaz ve uyar
                        liste.Add harf & CStr(baslangic)
                        liste.Add bitisHarfi & CStr(bitis)
                        uyari = uyari & "Kontrol et: " & match.Value & "  "
                    End If
                End If
            Next match

            If liste.Count = 0 Then uyari = TR("Referans bulunamad^i")
            If uyari <> "" Then uyariSayisi = uyariSayisi + 1

            sonucMetni = ""
            For k = 1 To liste.Count
                If k > 1 Then sonucMetni = sonucMetni & ", "
                sonucMetni = sonucMetni & liste(k)
            Next k

            ws.Cells(i + 1, 1).Value = hucreMetni
            ws.Cells(i + 1, 2).Value = liste.Count
            ws.Cells(i + 1, 3).Value = sonucMetni
            ws.Cells(i + 1, 4).Value = Trim(uyari)
            toplamRef = toplamRef + liste.Count
        End If
    Next i

    ' Sutun genislikleri sabit kalsin, uzun metin hucre icinde alt satira gecsin
    ws.Columns("B").ColumnWidth = 15
    ws.Columns("C").ColumnWidth = 100
    ws.Columns("D").ColumnWidth = 30
    With ws.Range("A3:D" & (sonSatir + 1))
        .WrapText = True
        .VerticalAlignment = xlTop
        .Rows.AutoFit
    End With
    ws.Activate

    If toplamRef = 0 Then
        Mesaj doluSatir & TR(" sat^ir okundu ama hi^c referans bulunamad^i.") & vbCrLf & _
              TR("Do^gru s^utunu yap^i^st^ird^i^g^in^iz^i kontrol edin."), vbExclamation
    Else
        Mesaj doluSatir & TR(" sat^irda ") & toplamRef & TR(" referans ^c^oz^uld^u.") & vbCrLf & _
              TR("Uyar^i olan sat^ir: ") & uyariSayisi, vbInformation
    End If
End Sub

Sub Veri_Ekle()
    ' Kopyalanan listeyi giris sayfasindaki ilk bos satira ekler
    Dim wsVeri As Worksheet
    Dim ilkSatir As Long, eklenen As Long

    Set wsVeri = ThisWorkbook.Sheets("Veri_Giris")
    ilkSatir = SonDoluSatir(wsVeri) + 1

    wsVeri.Activate
    wsVeri.Cells(ilkSatir, 1).Select
    On Error Resume Next
    If Application.CutCopyMode <> False Then
        Selection.PasteSpecial Paste:=xlPasteValues
    Else
        wsVeri.Paste
    End If
    On Error GoTo 0
    Application.CutCopyMode = False

    eklenen = SonDoluSatir(wsVeri) - ilkSatir + 1
    ThisWorkbook.Sheets("Bom_Ref_Coz").Activate
    If eklenen < 1 Then
        Mesaj TR("Eklenecek veri yok. ^Once BOM listesindeki referans s^utununu kopyalay^in."), vbExclamation
    Else
        Mesaj eklenen & TR(" sat^ir eklendi. ^Simdi Referans ^C^oz butonuna bas^in."), vbInformation
    End If
End Sub

Private Function SonDoluSatir(wsVeri As Worksheet) As Long
    ' A, B ve C sutunlarindaki son dolu satir
    Dim s As Long, k As Long
    SonDoluSatir = 1
    For s = 1 To 3
        k = wsVeri.Cells(wsVeri.Rows.Count, s).End(xlUp).Row
        If k > SonDoluSatir Then SonDoluSatir = k
    Next s
End Function

Private Function TR(ByVal t As String) As String
    ' ^i, ^s, ^g gibi yazimlari Turkce harfe cevirir; Windows dilinden etkilenmez
    Dim harfler As Variant, kodlar As Variant, i As Long
    harfler = Array("^c", "^C", "^g", "^G", "^i", "^I", "^o", "^O", "^s", "^S", "^u", "^U")
    kodlar = Array(231, 199, 287, 286, 305, 304, 246, 214, 351, 350, 252, 220)
    For i = 0 To 11
        t = Replace(t, harfler(i), ChrW(kodlar(i)))
    Next i
    TR = t
End Function

Private Sub Mesaj(ByVal metin As String, ByVal simge As Long)
    Dim baslik As String
    baslik = TR("BOM Ref Ay^ir^ic^i")
    MessageBoxW Application.Hwnd, StrPtr(metin), StrPtr(baslik), simge
End Sub

Private Function MetinDuzenle(ByVal t As String) As String
    Dim kod As Variant
    ' Bolunmez bosluk, sekme ve satir sonlarini bosluga cevir
    For Each kod In Array(160, 9, 10, 13)
        t = Replace(t, ChrW(kod), " ")
    Next kod
    ' Farkli tire karakterlerini normal tireye cevir
    For Each kod In Array(8208, 8209, 8211, 8212, 8722)
        t = Replace(t, ChrW(kod), "-")
    Next kod
    MetinDuzenle = Trim(t)
End Function
