Attribute VB_Name = "Otbor"
Attribute VB_Base = "0{DA57B095-3011-45D4-B72C-6293A954A764}{C8D24C72-D143-4E00-9EE1-70D59B0EB97B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Type rabotnik
famil As String
special As String
dohod() As Single
End Type

Private Sub UserForm_Initialize()
Dim nazv() As String
Set d = Range("A1").CurrentRegion
m = d.Rows.Count
ReDim nazv(1 To m)
kol = 1: nazv(1) = d.Cells(1, 2).Value
For i = 2 To m
nazvanie = d.Cells(i, 2).Value
vklucheno = False
For j = 1 To kol
If nazvanie = nazv(j) Then vklucheno = True
Next j
If vklucheno = False Then
kol = kol + 1
nazv(kol) = nazvanie
End If
Next i
For k = 1 To kol
Spisok_spec.AddItem (nazv(k))
Next k
End Sub

Private Sub Ok_Click()
Dim rab() As rabotnik, otobr() As rabotnik
Set d = Range("A1").CurrentRegion
m = d.Rows.Count
n = d.Columns.Count
ReDim rab(1 To m), otobr(1 To m)
For i = 1 To m
ReDim rab(i).dohod(1 To n - 2)
Next i
For i = 1 To m
rab(i).famil = d.Cells(i, 1).Value
rab(i).special = d.Cells(i, 2).Value
For j = 1 To n - 2
rab(i).dohod(j) = d.Cells(i, j + 2).Value
Next j
Next i
k = 0
For i = 1 To m
min_doh = rab(i).dohod(1)
For j = 2 To n - 2
If rab(i).dohod(j) < min_doh Then min_doh = rab(i).dohod(j)
Next j
If Spisok_spec.ListIndex <> -1 And Min_dohod.Value = "" Then
If rab(i).special = Spisok_spec.Text Then
k = k + 1
otobr(k) = rab(i)
End If
End If
If Spisok_spec.ListIndex = -1 And Min_dohod.Value <> "" Then
x = CSng(Min_dohod.Value)
If min_doh >= x Then
k = k + 1
otobr(k) = rab(i)
End If
End If
If Spisok_spec.ListIndex <> -1 And Min_dohod.Value <> "" Then
x = CSng(Min_dohod.Value)
If rab(i).special = Spisok_spec.Text And min_doh >= x Then
k = k + 1
otobr(k) = rab(i)
End If
End If
Next i
Set rez = Range(Vyvod.Value)
For i = 1 To k
rez.Cells(i, 1).Value = otobr(i).famil
rez.Cells(i, 2).Value = otobr(i).special
For j = 1 To n - 2
rez.Cells(i, j + 2).Value = otobr(i).dohod(j)
Next j
Next i
End Sub

Private Sub Ochistka_Click()
Min_dohod.Value = ""
Vyvod.Value = ""
Spisok_spec.ListIndex = -1
End Sub

Private Sub Vyhod_Click()
Unload Otbor
End Sub
