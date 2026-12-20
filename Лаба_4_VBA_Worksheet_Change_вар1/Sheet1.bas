Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

' Лабораторная работа 4, вариант 1.
' В столбце A - названия предприятий, в следующих столбцах - доходы за несколько лет
' (первая строка - заголовки: "Предприятие", годы).
' Доход, который меньше, чем в предыдущем году, выделяется красным цветом,
' больше, чем в предыдущем году - зеленым. Для первого года выделение не требуется.
' Процедура выполняется автоматически при любом изменении рабочего листа.

Private Sub Worksheet_Change(ByVal target As Range)
    Dim d As Range, vvod As Range
    Dim m As Long, n As Long, i As Long, j As Long
    Dim tek As Variant, pred As Variant

    Set d = Range("A1").CurrentRegion
    m = d.Rows.Count       ' количество строк (вместе со строкой заголовков)
    n = d.Columns.Count    ' количество столбцов (вместе со столбцом названий)

    Set vvod = Application.Intersect(target, d)
    If Not (vvod Is Nothing) Then
        For i = 2 To m
            ' Сначала все доходы предприятия оформляем черным, не полужирным шрифтом
            For j = 2 To n
                d.Cells(i, j).Font.Color = vbBlack
                d.Cells(i, j).Font.Bold = False
            Next j
            ' Сравниваем доход каждого года (начиная со второго) с предыдущим годом
            For j = 3 To n
                tek = d.Cells(i, j).Value
                pred = d.Cells(i, j - 1).Value
                If IsNumeric(tek) And IsNumeric(pred) And Not IsEmpty(tek) And Not IsEmpty(pred) Then
                    If tek < pred Then
                        d.Cells(i, j).Font.Color = vbRed
                        d.Cells(i, j).Font.Bold = True
                    ElseIf tek > pred Then
                        d.Cells(i, j).Font.Color = RGB(0, 160, 0)
                        d.Cells(i, j).Font.Bold = True
                    End If
                End If
            Next j
        Next i
    End If
End Sub
