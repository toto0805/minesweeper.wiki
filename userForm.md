Private Sub ComboBox1_Enter()

        Call ComboxAdd
    
End Sub
Private Sub ComboBox2_Enter()

        Call ComboxAdd
    
End Sub

Const Boom = 9788
Private Sub CommandButton1_Click()

    Sheet2.Activate
    If ComboBox1.Text <> "" Then
        init_Play (Int(ComboBox1.Text))
    End If
    Sheet3.Visible = xlSheetHidden
   
    Sheet1.Select
    Call TimerStart
End Sub

Private Sub GETFmt_BT_Click()

    ActiveCell.NumberFormatLocal = ComboBox2.Text
    
End Sub

Private Sub EmjBT_Click()
'Sheet1.Cells(1, 34) = ChrW(57657)
End Sub

Private Sub GETNum_BT_Click()
    'Call ExitPlay
  'Call ConnectDB("100", "1")
  For i = 1 To 256
   
            Sheet3.Cells(i, 1).Interior.Color = XlRgbColor.rgbMistyRose
  
  Next i
  
End Sub

Private Sub Hidde_BT_Click()
    ActiveCell.EntireColumn.Hidden = True
End Sub

Private Sub UserForm_Activate()

    Call ComboxAdd
    
End Sub

Private Sub UserForm_Click()

End Sub

Private Sub ComboxAdd()

    ComboBox1.Clear
    
        With ComboBox1
                .AddItem "30"
                .AddItem "16"
                .AddItem "9"
        End With
    
End Sub