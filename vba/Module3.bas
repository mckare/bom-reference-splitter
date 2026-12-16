Attribute VB_Name = "Module3"
Sub Giris_Temizle()
    With ThisWorkbook.Sheets("Veri_Giris")
        .Range("A2:C" & .Rows.Count).ClearContents
    End With
End Sub
