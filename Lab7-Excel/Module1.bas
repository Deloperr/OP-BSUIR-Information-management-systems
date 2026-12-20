Attribute VB_Name = "Module1"
Sub Zadanie1()
Dim sred() As Double, koleb() As Double

Set diap = Range("A1").CurrentRegion
m = diap.Rows.Count
n = diap.Columns.Count
ReDim sred(1 To m)
ReDim koleb(1 To m)
kol = 0
max_koleb = 0

For i = 2 To m
minimum = diap.Cells(i, 2).Value
maximum = minimum
summa = 0

For j = 2 To n
cena = diap.Cells(i, j).Value
summa = summa + cena
If cena < minimum Then minimum = cena
If cena > maximum Then maximum = cena
Next j

sred(i) = summa / (n - 1)
koleb(i) = maximum - minimum

If koleb(i) > 0.2 * sred(i) Then
kol = kol + 1
If koleb(i) > max_koleb Then
max_koleb = koleb(i)
imax = i
End If
End If
Next i

Set result = CreateObject("Word.Application")
result.Visible = True
result.Documents.Add

With result.Selection
.Font.Bold = True
.Font.Size = 18
.ParagraphFormat.Alignment = wdAlignParagraphCenter
.TypeText Text:="Otchet o cenah"
.TypeParagraph
.Font.Size = 12
.TypeText Text:="Izdeliya s kolebaniyami cen svyshe 20%"
.TypeParagraph

.Tables.Add Range:=result.Selection.Range, NumRows:=kol + 1, NumColumns:=n + 2

For j = 1 To n
.Font.Bold = True
.TypeText Text:=CStr(diap.Cells(1, j).Value)
.MoveRight Unit:=wdCell
Next j
.Font.Bold = True
.TypeText Text:="Kolebaniya"
.MoveRight Unit:=wdCell
.Font.Bold = True
.TypeText Text:="Srednyaya cena"

For i = 2 To m
If koleb(i) > 0.2 * sred(i) Then
For j = 1 To n
.MoveRight Unit:=wdCell
.Font.Bold = (i = imax)
.TypeText Text:=CStr(diap.Cells(i, j).Value)
Next j
.MoveRight Unit:=wdCell
.Font.Bold = (i = imax)
.TypeText Text:=CStr(koleb(i))
.MoveRight Unit:=wdCell
.Font.Bold = (i = imax)
.TypeText Text:=CStr(sred(i))
End If
Next i

.MoveDown
.Font.Bold = False
.ParagraphFormat.Alignment = wdAlignParagraphLeft
.TypeText Text:="Kolichestvo vybrannyh izdeliy: " & CStr(kol)
End With
End Sub
