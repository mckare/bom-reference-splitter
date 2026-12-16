Attribute VB_Name = "Module2"
Sub Sonuc_Temizle()
    With ThisWorkbook.Sheets("Bom_Ref_Coz")
        .Range("A3:D" & .Rows.Count).ClearContents
    End With
End Sub
