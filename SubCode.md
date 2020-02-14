Const Boom = 9788
Const Flag = 57641
Public Declare PtrSafe Function SetTimer Lib "USER32" _
                                        (ByVal hwnd As Long, _
                                        ByVal nIDEvent As Long, _
                                        ByVal uElapse As Long, _
                                        ByVal lpTimerFunc As LongPtr) As Long
Public Declare PtrSafe Function KillTimer Lib "USER32" _
                                        (ByVal hwnd As Long, _
                                        ByVal nIDEvent As Long) As Long
Public mTimerID As Long
Dim starTM
Dim OpTMS
Public Otms As Integer


Sub init_Play(n)
'Sheet1.Cells(n, n).Value = 1
Call TimerStop
Sheet1.Cells.Range("A1:AH32").Clear
Sheet3.Cells.Range("A1:AH32").Clear
Dim rx, ry, t

  M = n
    If n = 9 Then
        t = 10
        
    ElseIf n = 16 Then
       t = 25
    Else
        t = 100
    End If

    For i = 1 To M
    
        For j = 1 To n
            With Sheet1.Cells(i, j)
                .ColumnWidth = 3
                .RowHeight = 19
                .Borders.LineStyle = 1
                .Borders.Color = RGB(168, 168, 168)
                .Interior.Color = RGB(128, 128, 128)
                .Font.Color = RGB(128, 128, 128)
                .Font.Size = 14
                .Font.Bold = True
                
            End With
            
             With Sheet3.Cells(i, j)
                .ColumnWidth = 3
                .RowHeight = 19
                
            End With
        Next j
    Next i
    Sheet1.Select
    Range(Cells(1, 1), Cells(n, n)).BorderAround Weight:=xlMedium
     Sheet2.Select
    Dim Dic, buf As String, Keys
    Set Dic = CreateObject("Scripting.Dictionary")
    
    Do Until Dic.Count = t
        randamM M, n, rx, ry
        On Error Resume Next                  ''中間配列を処理する
        buf = str(rx) & ":" & str(ry)    ''中間配列の値を変数bufに格納する
        If Not Dic.Exists(buf) Then     ''まだ登録されていなかったら…
            Dic.Add buf, buf            ''中間配列の値を連想配列に登録する
            Sheet1.Cells(rx, ry) = ChrW(Boom)
            Sheet1.Cells.HorizontalAlignment = xlCenter
            Sheet1.Cells.VerticalAlignment = xlCenter
            
            Sheet3.Cells(rx, ry) = ChrW(Boom)
            Sheet3.Cells.HorizontalAlignment = xlCenter
            Sheet3.Cells.VerticalAlignment = xlCenter
            
        End If
    Loop
    
    Set Dic = Nothing
    For i = 1 To M
        For j = 1 To M
        
        Dim P_Arry()
        Dim Arry()
        GetP P_Arry
        
            For k = 0 To 7
                Arry = P_Arry(k)
                If i = 1 And Arry(0) = -1 Then
                'Arry(0) = 0
                GoTo CONTINUE
                End If
                If j = 1 And Arry(1) = -1 Then
                'Arry(1) = 0
                 GoTo CONTINUE
                End If
                
                If Sheet1.Cells(i, j).Offset(Arry(0), Arry(1)) = ChrW(Boom) Then
                    Sheet1.Cells(i, j) = Sheet1.Cells(i, j) + 1
                     Sheet3.Cells(i, j) = Sheet3.Cells(i, j) + 1
                End If
                
CONTINUE:
            Next k
        Next j
    Next i
       
 
    For v = 1 To M + 1
        Sheet1.Cells(M + 1, v) = ""
        Sheet1.Cells(v, M + 1) = ""
    Next v
    Sheet1.Activate
    
    If M = 30 Then
        ActiveWindow.Zoom = 75
    Else
        ActiveWindow.Zoom = 100
    End If
    Sheet1.Cells(1, M + 2) = t
    Sheet1.Cells(1, M + 2).Select
    Application.DisplayFormulaBar = False
End Sub

Sub 計算結果(ByRef Re)
    Dim E
    Dim TTLok
    
    Dim sRange
    getRange sRange
    With Sheet1
    
        If .Cells(1, sRange + 3) < .Cells(1, sRange + 2) Then
            .Cells(1, sRange + 3) = WorksheetFunction.CountIf(.Range(.Cells(1, 1), .Cells(sRange, sRange)), "=" & ChrW(Flag))
             TTLok = False
        Else
            TTLok = True
        End If
   
    Dim colors
    
    Dim ComRate
    For i = 1 To sRange
        For j = 1 To sRange
        colors = .Cells(i, j).Interior.ColorIndex
            If colors = -4142 Then
                ComRate = ComRate + 1
            End If
        Next j
    Next i
    End With
    
    If ComRate = sRange ^ 2 And TTLok Then
        Re = True
        Call TimerStop
        MsgBox ("完成！時間：" & Sheet1.Cells(1, sRange + 4) & "秒")
    Else
        Re = False
    End If
    
End Sub
Sub PlayOver()
Call TimerStop
    Dim rg
    getRange rg
    Sheet1.Range(Cells(1, 1), Cells(rg, rg)).Interior.ColorIndex = 0
    Application.DisplayFormulaBar = True
    Sheet3.Visible = xlSheetVisible
End Sub
Sub getRange(ByRef range_M)
    If Cells(1, 11) = 10 Then range_M = 9
    If Cells(1, 18) = 25 Then range_M = 16
    If Cells(1, 32) = 100 Then range_M = 30
End Sub

Sub TimerProc()
    Dim rg
    getRange rg
   

    If mTimerID = 0 Then End '終了できない時の対策
    On Error Resume Next 'デバッグ出すとExcelが固まるので
    'starTM = starTM + Second(Now())
    starTM = starTM + 1
    Sheet1.Cells(1, rg + 4) = starTM
    
End Sub

Sub TimerStart()
    If mTimerID <> 0 Then
        MsgBox "起動済です。"
        Exit Sub
    End If
    mTimerID = SetTimer(0&, 1&, 1000, AddressOf TimerProc)
End Sub

Sub TimerStop()
    
    Call KillTimer(0&, mTimerID)
    mTimerID = 0
    starTM = 0
End Sub


Public Sub AutoOpen(ByVal c As Range, saveR As Range, ByRef Tms)
    Dim rg
    getRange rg
  
    Dim r1, c1
    c1 = c.Cells.Column
    r1 = c.Cells.Row
    
    If Not (c1 > 0 And r1 > 0 And c1 <= rg And r1 <= rg) Then
   
        Set c = saveR
    
    End If
           
    Dim P_Arry()
    
      GetP P_Arry
   
    'GetCrossP P_Arry
    
    If c.Value <> ChrW(Boom) Then
        Dim Arry()
        Dim M
        M = 0
         For i = 0 To UBound(P_Arry) - 1
            Arry = P_Arry(i)
            If c.Offset(Arry(0), Arry(1)).Value <> ChrW(Boom) Then
                If c1 = 1 And Arry(1) = -1 Then GoTo CONTINUE 'Arry(1) = 0
                If r1 = 1 And Arry(0) = -1 Then GoTo CONTINUE 'Arry(0) = 0
                
                c.Offset(Arry(0), Arry(1)).Interior.ColorIndex = 0
                
                Otms = Otms + 1
                
                If Otms < 64 And c.Offset(Arry(0), Arry(1)).Value = "" Then
                    Call AutoOpen(c.Offset(Arry(0), Arry(1)), saveR, Otms)
                End If
                Otms = Tms
            Else
             'Call PlayOver
             'Exit Sub
            End If
                        
CONTINUE:
       Next i
       
      
    End If
 
End Sub
