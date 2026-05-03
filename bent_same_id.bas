Attribute VB_Name = "Module1"
'
Sub bent_same_id()
'
Dim i As Long
With ActiveWindow
    .WindowState = xlMinimized
End With
Worksheets("入力シート").Activate
For i = 3 To 2000
If Cells(i, 1) <> "" Then
  If Cells(i, 1) = Cells(i - 1, 1) Then
    Cells(i, 1).EntireRow.Hidden = True
  End If
Else
    Exit For
End If
Next i
With ActiveWindow
    .WindowState = xlMaximized
End With
End Sub
'
Sub rebent_same_id()
'
Dim i As Long
With ActiveWindow
    .WindowState = xlMinimized
End With
Worksheets("入力シート").Activate
For i = 3 To 2000
If Cells(i, 1) <> "" Then
  If Cells(i, 1) = Cells(i - 1, 1) Then
    Cells(i, 1).EntireRow.Hidden = False
  End If
Else
    Exit For
End If
Next i
With ActiveWindow
    .WindowState = xlMaximized
End With
End Sub
