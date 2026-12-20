Attribute VB_Name = "Module1"
Sub Laba8()
Dim fso As Object
Dim spisok As Document, zapoln As Document
Dim yach As Cell, ryad As Row

papka = ThisDocument.Path & "\"
ishod_file = papka & "Shablon.docx"

Set fso = CreateObject("Scripting.FileSystemObject")
Set spisok = Documents.Open(FileName:=papka & "Dannye.docx")

n = spisok.Tables(1).Range.Columns.Count
If n <> 4 Then
MsgBox "Nevernoe kolichestvo stolbcov."
spisok.Close
Exit Sub
End If

i = 0

For Each ryad In spisok.Tables(1).Range.Rows
i = i + 1

If i > 1 Then
Set yach = ryad.Range.Cells(1)
soderzh = yach.Range.Text
fio = Mid(soderzh, 1, Len(soderzh) - 2)

Set yach = ryad.Range.Cells(2)
soderzh = yach.Range.Text
gruppa = Mid(soderzh, 1, Len(soderzh) - 2)

Set yach = ryad.Range.Cells(3)
soderzh = yach.Range.Text
naznachenie = Mid(soderzh, 1, Len(soderzh) - 2)

Set yach = ryad.Range.Cells(4)
soderzh = yach.Range.Text
data = Mid(soderzh, 1, Len(soderzh) - 2)

novy_file = papka & "Zayavlenie_" & fio & ".docx"

If Dir(novy_file) = "" Then
fso.CopyFile ishod_file, novy_file
Set zapoln = Documents.Open(FileName:=novy_file)

zapoln.Range.Find.Execute FindText:="FIO_TAG", MatchCase:=True, _
ReplaceWith:=fio, Replace:=wdReplaceAll

zapoln.Range.Find.Execute FindText:="GROUP_TAG", MatchCase:=True, _
ReplaceWith:=gruppa, Replace:=wdReplaceAll

zapoln.Range.Find.Execute FindText:="PURPOSE_TAG", MatchCase:=True, _
ReplaceWith:=naznachenie, Replace:=wdReplaceAll

zapoln.Range.Find.Execute FindText:="DATE_TAG", MatchCase:=True, _
ReplaceWith:=data, Replace:=wdReplaceAll

zapoln.Save
zapoln.Close
Else
MsgBox "Fail uzhe sushchestvuet: " & novy_file
End If
End If

Next ryad

spisok.Close
End Sub

