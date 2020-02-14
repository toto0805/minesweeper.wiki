Const Boom = 9788
'Const Mask = 57350
Const Mask = 57641

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)

    Application.DisplayFormulaBar = False
    Dim range_M
    getRange range_M
   
    If Selection.Cells.Count = 1 And Selection.Cells.Row < range_M + 1 And Selection.Cells.Column < range_M + 1 Then
        
        
        Dim rs0
        Call 計算結果(rs0)
        If Not rs0 Then
            If Selection.Cells.Value <> ChrW(Boom) Then
                On Error Resume Next
                Selection.Cells.Interior.ColorIndex = 0
                'Selection.Cells.Borders.Color = RGB(0, 0, 0)
                'Call AutoOpen(Selection.Cells.Row, Selection.Cells.Column)
                Dim S As Range
                Dim r1, c1
                r1 = Selection.Cells.Row
                c1 = Selection.Cells.Column
                Set S = Cells(r1, c1)
                Call AutoOpen(S, S, 0)
                Set S = Nothing
            ElseIf Selection.Cells.Value = ChrW(Boom) Then
               Call PlayOver
            End If
        End If
        Cancel = True
    End If
End Sub

Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Application.DisplayFormulaBar = False
    If Selection.Cells.Count = 1 Then
        If ActiveSheet.Name = "Sheet1" Then
            Cancel = True
        End If
        
        Dim rs
        Call 計算結果(rs)
        If Not rs Then
            If Selection.Cells.Value <> ChrW(Mask) Then
                On Error Resume Next
                Selection.Cells.Value = ChrW(Mask)
                 Selection.Cells.Interior.ColorIndex = 0
            Else
                
                Selection.Cells.Value = Sheet3.Cells(Selection.Cells.Row, Selection.Cells.Column).Value
                Selection.Cells.Interior.ColorIndex = 16
            End If
           
        End If
    Else
        Cancel = False
    End If
     
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)

End Sub