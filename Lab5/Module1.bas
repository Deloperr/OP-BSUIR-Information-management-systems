Attribute VB_Name = "Module1"
Sub zadanie1()
Dim fam() As String, sred() As Single
Set fso = CreateObject("scripting.filesystemobject")
otkr_file = Application.GetOpenFilename("Text Files (*.txt), *.txt")
If otkr_file = False Then Exit Sub
Set d = Range("A1").CurrentRegion
m = d.Rows.Count
Set vvod = fso.OpenTextFile(otkr_file, ForReading)
nomer = 0
Do While Not vvod.AtEndOfStream
stroka = vvod.ReadLine
nomer = nomer + 1
stroka = Trim(stroka)
Do While (InStr(stroka, "  ") <> 0)
stroka = Replace(stroka, "  ", " ")
Loop
If stroka <> "" Then
zapis = Split(stroka)
If UBound(zapis) <> 1 Then
MsgBox ("V stroke " & nomer & " nevernyi format")
Exit Sub
End If
If IsNumeric(zapis(1)) = False Then
MsgBox ("V stroke " & nomer & " ocenka ne chislo")
Exit Sub
End If
For i = 1 To m
If d.Cells(i, 1).Value = zapis(0) Then d.Cells(i, 5).Value = CSng(zapis(1))
Next i
End If
Loop
vvod.Close
ReDim fam(1 To m), sred(1 To m)
For i = 1 To m
summa = 0
For j = 2 To 5
summa = summa + d.Cells(i, j).Value
Next j
fam(i) = d.Cells(i, 1).Value
sred(i) = summa / 4
Next i
For i = 1 To m - 1
For j = i + 1 To m
If StrComp(fam(i), fam(j)) = 1 Then
x = fam(i): fam(i) = fam(j): fam(j) = x
y = sred(i): sred(i) = sred(j): sred(j) = y
End If
Next j
Next i
Set f1 = fso.OpenTextFile("C:\Lab5\vyshe8.txt", ForWriting, True)
Set f2 = fso.OpenTextFile("C:\Lab5\ostalnye.txt", ForWriting, True)
For i = 1 To m
stroka = fam(i) + " " + CStr(sred(i))
If sred(i) > 8 Then
f1.WriteLine (stroka)
Else
f2.WriteLine (stroka)
End If
Next i
f1.Close
f2.Close
End Sub

Sub zadanie2()
Set fso = CreateObject("scripting.filesystemobject")
otkr_file = Application.GetOpenFilename("Text Files (*.txt), *.txt")
If otkr_file = False Then Exit Sub
rez_file = "C:\Lab5\pervoe_poslednee.txt"
Set ishod = fso.OpenTextFile(otkr_file, ForReading)
Set rezult = fso.OpenTextFile(rez_file, ForWriting, True)
Do While Not ishod.AtEndOfStream
stroka = ishod.ReadLine
stroka = Trim(stroka)
Do While (InStr(stroka, "  ") <> 0)
stroka = Replace(stroka, "  ", " ")
Loop
If stroka <> "" Then
zapis = Split(stroka)
elem = UBound(zapis)
If elem = 0 Then
rezult.WriteLine (zapis(0))
Else
rezult.WriteLine (zapis(0) + " " + zapis(elem))
End If
End If
Loop
ishod.Close
rezult.Close
End Sub
