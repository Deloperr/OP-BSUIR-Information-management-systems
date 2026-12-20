Attribute VB_Name = "Module1"
Sub Zadanie2()
Dim obrab_file As Document
Dim soderzh As Range

iskomoe = InputBox("Vvedi slovo risunok kirillicei")
If iskomoe = "" Then Exit Sub

ish_put = ThisDocument.Path & "\Ishodnye\"
rez_put = ThisDocument.Path & "\Rezultaty\"
imya = Dir(ish_put & "*.doc*")

Do While imya <> ""
Set obrab_file = Documents.Open(FileName:=ish_put & imya)
verno = False

If obrab_file.Paragraphs.Count >= 2 Then
Set soderzh = obrab_file.Paragraphs(2).Range
stroka = Trim(Left(soderzh.Text, soderzh.Characters.Count - 1))

If stroka <> "" Then
elem = Split(stroka, " ", 2)
If UBound(elem) = 1 Then
familiya = elem(0)
inicialy = Replace(elem(1), " ", "")

If inicialy <> "" And Not IsNumeric(familiya) Then
elem = Split(inicialy, ".")
If UBound(elem) = 2 Then
verno = elem(0) <> "" And elem(1) <> "" And elem(2) = "" _
And elem(0) = Left(elem(0), 1) And elem(1) = Left(elem(1), 1) _
And Not IsNumeric(elem(0)) And Not IsNumeric(elem(1))
End If
End If
End If
End If
End If

If verno Then
Set soderzh = obrab_file.Content
soderzh.Font.Name = "Times New Roman"
soderzh.Font.Size = 12
obrab_file.Paragraphs(1).Range.Font.Bold = True

For i = 1 To obrab_file.Paragraphs.Count
With obrab_file.Paragraphs(i).Range.ParagraphFormat
If i <= 2 Then
.Alignment = wdAlignParagraphCenter
.FirstLineIndent = 0
Else
.Alignment = wdAlignParagraphJustify
.FirstLineIndent = 72 / 2.54
End If
End With
Next i

With soderzh.Find
.Text = "<" & iskomoe & ">"
.MatchWildcards = True
.MatchCase = False
.Replacement.Text = "^&"
.Replacement.Font.Italic = True
.Execute Replace:=wdReplaceAll
End With

elem_name = Split(imya, ".")
imya_novogo_faila = elem_name(0) & "_" & familiya & "." & elem_name(1)
obrab_file.SaveAs FileName:=rez_put & imya_novogo_faila
Else
MsgBox "V faile " & imya & " neverno oformlen vtoroy abzac."
End If

obrab_file.Close
imya = Dir()
Loop
End Sub

