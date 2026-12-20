Attribute VB_Name = "Module1"
Sub primer2_1()
i = 1
For x = -5 To 5 Step 0.1
If x <= 0 Then
y = Abs(2 + x)
ElseIf (x > 0) And (x < 1) Then
y = -x + 2 * Exp(-2 * x)
Else
y = Abs(2 - x)
End If
Cells(i, 1).Value = x
Cells(i, 2).Value = y
i = i + 1
Next x
End Sub

Sub primer2_2()
Set d = Range("D1").CurrentRegion
m = d.Rows.Count
n = d.Columns.Count
maxEl = d.Cells(1, 1).Value
maxi = 1
maxj = 1
For i = 1 To m
For j = 1 To n
If (d.Cells(i, j).Value > maxEl) Then
maxEl = d.Cells(i, j).Value
maxi = i
maxj = j
End If
Next j
Next i
For i = 1 To m
d.Cells(i, maxj).Value = 0
Next i
For j = 1 To n
d.Cells(maxi, j).Value = 0
Next j
d.Cells(m + 2, 1).Value = maxi
d.Cells(m + 2, 2).Value = maxj
End Sub

Sub primer2_3()
Set d = Selection.CurrentRegion
Dim sumRows() As Single, part() As Single
m = d.Rows.Count
n = d.Columns.Count
ReDim sumRows(1 To m), part(1 To m)
Sum = 0
For i = 1 To m
For j = 1 To n
sumRows(i) = sumRows(i) + d.Cells(i, j).Value
Sum = Sum + d.Cells(i, j).Value
Next j
Next i
For i = 1 To m
part(i) = sumRows(i) / Sum * 100
Next i
maxPart = part(1)
maxPartRow = 1
For i = 1 To m
If (part(i) > maxPart) Then
maxPart = part(i)
maxPartRow = i
End If
Next i
If (maxPartRow = 1) Then
d.Cells(m + 2, 1).Value = "‘троки не менЯютсЯ"
Exit Sub
Else
For j = 1 To n
t = d.Cells(1, j).Value
d.Cells(1, j).Value = d.Cells(maxPartRow, j).Value
d.Cells(maxPartRow, j).Value = t
Next j
Set List = Worksheets.Add
List.Name = "ЏоменЯвшиесЯ местами строки"
For j = 1 To n
Worksheets("ЏоменЯвшиесЯ местами строки").Cells(1, j).Value = d.Cells(1, j).Value
Worksheets("ЏоменЯвшиесЯ местами строки").Cells(2, j).Value = d.Cells(maxPartRow, j).Value
Next j
End If
End Sub
