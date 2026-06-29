Sub GenerateLucyUpdateChecklist()

    Dim wsRules As Worksheet
    Dim wsOut As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim outRow As Long
    Dim r As Long, c As Long
    Dim ruleID As String
    Dim actionType As String
    Dim cellFill As Long
    Dim fontColor As Long
    Dim headerName As String
    Dim cellValue As Variant

    Set wsRules = ThisWorkbook.Worksheets("R-Rules")
    Set wsOut = ThisWorkbook.Worksheets("Validation Findings")

    wsOut.Cells.Clear

    wsOut.Range("A1:H1").Value = Array("Action", "Rule ID", "Lucy Task", "Field / Parameter", "New Value", "Source Row", "Source Column", "Notes")
    outRow = 2

    lastRow = wsRules.Cells(wsRules.Rows.Count, "A").End(xlUp).Row
    lastCol = wsRules.Cells(5, wsRules.Columns.Count).End(xlToLeft).Column

    'Assumption: headers are on row 5, data starts row 6
    For r = 6 To lastRow

        ruleID = Trim(wsRules.Cells(r, 1).Value)

        If ruleID <> "" Then

            cellFill = wsRules.Cells(r, 1).Interior.Color
            actionType = DetectRowAction(wsRules, r, lastCol)

            If actionType = "DELETE" Then

                wsOut.Cells(outRow, 1).Value = "DELETE"
                wsOut.Cells(outRow, 2).Value = ruleID
                wsOut.Cells(outRow, 3).Value = "Delete entire rule in Lucy"
                wsOut.Cells(outRow, 4).Value = "All fields"
                wsOut.Cells(outRow, 5).Value = "N/A"
                wsOut.Cells(outRow, 6).Value = r
                wsOut.Cells(outRow, 7).Value = "Entire row"
                wsOut.Cells(outRow, 8).Value = "Row highlighted red"
                outRow = outRow + 1

            ElseIf actionType = "ADD" Then

                wsOut.Cells(outRow, 1).Value = "ADD"
                wsOut.Cells(outRow, 2).Value = ruleID
                wsOut.Cells(outRow, 3).Value = "Create new rule in Lucy"
                wsOut.Cells(outRow, 4).Value = "All fields"
                wsOut.Cells(outRow, 5).Value = "Use full row values"
                wsOut.Cells(outRow, 6).Value = r
                wsOut.Cells(outRow, 7).Value = "Entire row"
                wsOut.Cells(outRow, 8).Value = "Row highlighted green"
                outRow = outRow + 1

            ElseIf actionType = "MODIFY" Then

                For c = 1 To lastCol

                    fontColor = wsRules.Cells(r, c).Font.Color

                    If IsRedFont(fontColor) Then

                        headerName = wsRules.Cells(5, c).Value
                        cellValue = wsRules.Cells(r, c).Value

                        wsOut.Cells(outRow, 1).Value = "MODIFY"
                        wsOut.Cells(outRow, 2).Value = ruleID
                        wsOut.Cells(outRow, 3).Value = "Edit existing rule in Lucy"
                        wsOut.Cells(outRow, 4).Value = headerName
                        wsOut.Cells(outRow, 5).Value = cellValue
                        wsOut.Cells(outRow, 6).Value = r
                        wsOut.Cells(outRow, 7).Value = c
                        wsOut.Cells(outRow, 8).Value = "Yellow row + red font parameter"
                        outRow = outRow + 1

                    End If

                Next c

            End If

        End If

    Next r

    wsOut.Columns.AutoFit

    MsgBox "Lucy update checklist generated. Total tasks: " & outRow - 2, vbInformation

End Sub


Function DetectRowAction(ws As Worksheet, rowNum As Long, lastCol As Long) As String

    Dim redCount As Long, greenCount As Long, yellowCount As Long
    Dim c As Long
    Dim fillColor As Long

    For c = 1 To lastCol
        fillColor = ws.Cells(rowNum, c).Interior.Color

        If IsRedFill(fillColor) Then redCount = redCount + 1
        If IsGreenFill(fillColor) Then greenCount = greenCount + 1
        If IsYellowFill(fillColor) Then yellowCount = yellowCount + 1
    Next c

    If redCount >= lastCol * 0.5 Then
        DetectRowAction = "DELETE"
    ElseIf greenCount >= lastCol * 0.5 Then
        DetectRowAction = "ADD"
    ElseIf yellowCount >= lastCol * 0.3 Then
        DetectRowAction = "MODIFY"
    Else
        DetectRowAction = "NONE"
    End If

End Function


Function IsRedFont(colorValue As Long) As Boolean
    IsRedFont = IsRedFill(colorValue)
End Function


Function IsRedFill(colorValue As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    r = colorValue Mod 256
    g = (colorValue \ 256) Mod 256
    b = (colorValue \ 65536) Mod 256

    IsRedFill = (r > 180 And g < 100 And b < 100)
End Function


Function IsGreenFill(colorValue As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    r = colorValue Mod 256
    g = (colorValue \ 256) Mod 256
    b = (colorValue \ 65536) Mod 256

    IsGreenFill = (g > 120 And r < 120 And b < 120)
End Function


Function IsYellowFill(colorValue As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    r = colorValue Mod 256
    g = (colorValue \ 256) Mod 256
    b = (colorValue \ 65536) Mod 256

    IsYellowFill = (r > 180 And g > 150 And b < 120)
End Function
