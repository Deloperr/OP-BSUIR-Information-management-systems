Attribute VB_Name = "Module1"
Option Explicit

' ===================================================================
' Лабораторная работа 5. Использование функций MS Excel в программах на VBA
' Вариант 1
' ===================================================================

' ---------------- ЗАДАНИЕ 1 ----------------
' Лист "Задание 1": A - фамилии, B - подразделения, C - заработные платы.
' В столбце F перечислены некоторые подразделения.
' Для каждого из них находим:
'   a) суммарную зарплату работников (СУММЕСЛИ / SumIf)          -> столбец G
'   б) количество работников с зарплатой от a до b (СЧЕТЕСЛИМН / CountIfs) -> столбец H
Sub Zadanie1()
    Dim s As String, a As Double, b As Double, t As Double

    s = InputBox("Введите нижнюю границу зарплаты a", "Задание 1", "1000")
    If s = "" Then Exit Sub
    If Not IsNumeric(s) Then MsgBox "Значение a должно быть числом": Exit Sub
    a = CDbl(s)
    s = InputBox("Введите верхнюю границу зарплаты b", "Задание 1", "2000")
    If s = "" Then Exit Sub
    If Not IsNumeric(s) Then MsgBox "Значение b должно быть числом": Exit Sub
    b = CDbl(s)
    If a > b Then t = a: a = b: b = t      ' если границы введены наоборот

    Raschet1 a, b
    MsgBox "Расчет выполнен. Результаты - в столбцах G и H."
End Sub

Sub Raschet1(ByVal a As Double, ByVal b As Double)
    Dim ws As Worksheet, d As Range
    Dim diap_otd As Range, diap_zp As Range
    Dim m As Long, k As Long, otd As String

    Set ws = Sheet1                           ' лист "Задание 1"
    Set d = ws.Range("A1").CurrentRegion      ' база данных о работниках (A:C)
    m = d.Rows.Count
    ' Строка 1 - заголовки, данные - со второй строки
    Set diap_otd = ws.Range(d.Cells(2, 2), d.Cells(m, 2))   ' подразделения
    Set diap_zp = ws.Range(d.Cells(2, 3), d.Cells(m, 3))    ' зарплаты

    ws.Range("G1").Value = "Суммарная зарплата"
    ws.Range("H1").Value = "Кол-во с зарплатой от " & a & " до " & b
    ws.Range("G2:H1000").ClearContents

    k = 2
    Do While ws.Cells(k, 6).Value <> ""
        otd = ws.Cells(k, 6).Value
        ' а) суммарная зарплата работников подразделения
        ws.Cells(k, 7).Value = Application.WorksheetFunction.SumIf(diap_otd, otd, diap_zp)
        ' б) количество работников подразделения с зарплатой в диапазоне [a; b]
        ws.Cells(k, 8).Value = Application.WorksheetFunction.CountIfs( _
            diap_otd, otd, _
            diap_zp, ">=" & CStr(a), _
            diap_zp, "<=" & CStr(b))
        k = k + 1
    Loop
End Sub

' ---------------- ЗАДАНИЕ 2 ----------------
' Лист "Задание 2": квадратная матрица, начиная с ячейки A3.
' Находим обратную матрицу (МОБР / MInverse) и умножаем ее на исходную
' (МУМНОЖ / MMult). Определитель (МОПРЕД / MDeterm) проверяется заранее,
' так как для вырожденной матрицы обратной не существует.
Sub Zadanie2()
    Dim ws As Worksheet, d As Range
    Dim n As Long, opred As Double
    Dim obr As Variant, proizv As Variant
    Dim c1 As Long, c2 As Long

    Set ws = Sheet2                           ' лист "Задание 2"
    Set d = ws.Range("A3").CurrentRegion
    n = d.Rows.Count
    If d.Columns.Count <> n Then
        MsgBox "Матрица должна быть квадратной (сейчас " & n & " x " & d.Columns.Count & ")"
        Exit Sub
    End If

    opred = Application.WorksheetFunction.MDeterm(d)
    If Abs(opred) < 0.0000000001 Then
        MsgBox "Определитель равен нулю - обратной матрицы не существует"
        Exit Sub
    End If

    obr = Application.WorksheetFunction.MInverse(d)          ' обратная матрица
    proizv = Application.WorksheetFunction.MMult(obr, d)     ' A^(-1) * A

    ' Очищаем область вывода справа от исходной матрицы
    ws.Range(ws.Cells(1, n + 2), ws.Cells(n + 3, 3 * n + 10)).Clear

    c1 = n + 2            ' обратная матрица - через один столбец от исходной
    c2 = 2 * n + 3        ' результат умножения - через один столбец от обратной

    ws.Cells(1, c1).Value = "Обратная матрица A^(-1)"
    ws.Cells(1, c1).Font.Bold = True
    With ws.Range(ws.Cells(3, c1), ws.Cells(n + 2, c1 + n - 1))
        .Value = obr
        .NumberFormat = "0.0000"
        .Borders.LineStyle = xlContinuous
    End With

    ws.Cells(1, c2).Value = "Произведение A^(-1) * A"
    ws.Cells(1, c2).Font.Bold = True
    With ws.Range(ws.Cells(3, c2), ws.Cells(n + 2, c2 + n - 1))
        .Value = proizv
        .NumberFormat = "0.0000"
        .Borders.LineStyle = xlContinuous
    End With

    ws.Cells(n + 4, c1).Value = "Определитель исходной матрицы:"
    ws.Cells(n + 4, c2).Value = opred
End Sub
