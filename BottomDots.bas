Attribute VB_Name = "BottomDots"
' Excel Add-in: Bottom Dots
' Applies a dotted bottom border to all selected cells

Sub ApplyBottomDots()
    ' Apply dotted bottom border to all selected cells
    On Error Resume Next
    
    Dim selectedRange As Range
    Set selectedRange = Selection
    
    ' Check if selection is valid
    If selectedRange Is Nothing Then
        MsgBox "Please select cells first.", vbInformation, "Bottom Dots"
        Exit Sub
    End If
    
    ' Apply dotted bottom border to all cells in selection
    With selectedRange.Borders(xlEdgeBottom)
        .LineStyle = xlDot
        .Weight = xlThin
        .ColorIndex = xlAutomatic
    End With
    
    On Error GoTo 0
End Sub

