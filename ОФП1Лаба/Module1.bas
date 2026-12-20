Attribute VB_Name = "Module1"
Sub primer1_1()
Dim x As Double, y As Double, a As Double, b As Double, s As Single
a = InputBox("‚ведите a: ")
b = InputBox("‚ведите b: ")
s = InputBox("‚ведите s: ")
i = 1
For x = a To b Step s
If (x <= 0) Then
y = Abs(x) ^ (1 / 2)
ElseIf (x > 0) And (x < 1) Then
y = -x + 2 * Exp(2 * x)
Else
y = Abs(2 - x)
End If
Cells(i, 1).Value = x
Cells(i, 2).Value = y
i = i + 1
Next x
End Sub

Sub primer1_2()
Dim a(1 To 3, 1 To 4) As Integer, b(1 To 4) As Integer
For i = 1 To 3
For j = 1 To 4
a(i, j) = InputBox("‚ведите элемент двумерного массива a(" & i & ", " & j & "): ")
Next j
Next i
For i = 1 To 4
b(i) = InputBox("‚ведите элемент одномерного массива b(" & i & "): ")
Next i
For i = 1 To 3
For j = 1 To 4
If a(i, j) > b(j) Then a(i, j) = b(j)
Next j
Next i
For i = 1 To 3
For j = 1 To 4
Cells(i, j + 4).Value = a(i, j)
Next j
Next i
End Sub

Sub primer1_3()
Dim x As Double, s As Double
x = InputBox("‚ведите x: ")
s = InputBox("‚ведите точность: ")
y = SinTaylor(x, s)
Cells(1, 11).Value = "sin(" & x & ")"
Cells(1, 12).Value = y
End Sub

Function SinTaylor(x, s)
n = 0
element = x
Sum = 0
Do While Abs(element) >= s
    Sum = Sum + element
    n = n + 1
    element = -element * x * x / ((2 * n) * (2 * n + 1))
Loop
SinTaylor = Sum
End Function
