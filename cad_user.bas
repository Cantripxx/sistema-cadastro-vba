Attribute VB_Name = "Módulo1"
Sub cadastro_test1()

    Dim wsCad As Worksheet, wsDB As Worksheet
    Dim proxLinha As Long

    Set wsCad = Sheets("Cadastro")
    Set wsDB = Sheets("Bco de dados")

    ' Próxima linha vazia na coluna A (sempre desce)
    proxLinha = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row + 1

    ' Copia H14:H17 e cola transposto como valores (A:D) na linha encontrada
    wsDB.Range("A" & proxLinha & ":D" & proxLinha).Value = _
        Application.Transpose(wsCad.Range("H14:H17").Value)

    ' Volta o cursor pro primeiro campo
    wsCad.Range("H14").Select

End Sub


Sub Macro6()
'
' Macro6 Macro
'

'
    Range("H14:H17").Select
    Selection.Copy
    Sheets("Bco de dados").Select
    Selection.End(xlDown).Select
    Selection.End(xlUp).Select
    ActiveCell.Offset(1, 0).Range("A1").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=True
    ActiveCell.Offset(1, 0).Range("A1").Select
    Sheets("Cadastro").Select
    Application.CutCopyMode = False
    Selection.ClearContents
    Range("H14").Select
End Sub

