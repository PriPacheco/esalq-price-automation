Sub Atualizar_ESALQ()

    Dim wsA As Worksheet
    Dim wsH As Worksheet
    Dim wsP As Worksheet

    Dim tblA As ListObject
    Dim tblH As ListObject
    Dim tblP As ListObject

    Dim ultData As Variant
    Dim ultRS As Variant
    Dim ultUS As Variant

    Dim achou As Range
    Dim ultimaLinha As Long
    
    Set wsA = Worksheets("ESALQ - ANIDRO")
    Set wsH = Worksheets("ESALQ - HIDRATADO")
    Set wsP = Worksheets("Preços")

    Set tblA = wsA.ListObjects("ESALQ___ANIDRO")
    Set tblH = wsH.ListObjects("ESALQ___HIDRATADO")
    Set tblP = wsP.ListObjects("Preços")

    '=================================================
    ' ANIDRO
    '=================================================

    With tblA.ListRows(tblA.ListRows.Count).Range

        ultData = .Cells(1, 2).Value
        ultRS = .Cells(1, 3).Value
        ultUS = .Cells(1, 4).Value

    End With

    Set achou = wsA.Columns("G").Find(ultData, LookAt:=xlWhole)

    If achou Is Nothing Then

        ultimaLinha = wsA.Cells(wsA.Rows.Count, "G").End(xlUp).Row + 1

        wsA.Cells(ultimaLinha, "G").Value = ultData
        wsA.Cells(ultimaLinha, "H").Value = ultRS
        wsA.Cells(ultimaLinha, "I").Value = ultUS

    End If

    '=================================================
    ' HIDRATADO
    '=================================================

    With tblH.ListRows(tblH.ListRows.Count).Range

        ultData = .Cells(1, 2).Value
        ultRS = .Cells(1, 3).Value
        ultUS = .Cells(1, 4).Value

    End With

    Set achou = wsH.Columns("G").Find(ultData, LookAt:=xlWhole)

    If achou Is Nothing Then

        ultimaLinha = wsH.Cells(wsH.Rows.Count, "G").End(xlUp).Row + 1

        wsH.Cells(ultimaLinha, "G").Value = ultData
        wsH.Cells(ultimaLinha, "H").Value = ultRS
        wsH.Cells(ultimaLinha, "I").Value = ultUS

    End If

    '=================================================
    ' PREÇOS
    '=================================================

    Set achou = tblP.DataBodyRange.Columns(1).Find(ultData, LookAt:=xlWhole)

    If achou Is Nothing Then

        With tblP.ListRows.Add
            .Range.Cells(1, 1).Value = ultData
        End With

    End If

    MsgBox "Atualização concluída!", vbInformation

End Sub
