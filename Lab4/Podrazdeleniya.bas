Attribute VB_Name = "Podrazdeleniya"
Attribute VB_Base = "0{9954BA01-C935-4C7D-9A8B-A9144098829F}{4AFF4711-1376-4FBB-BB13-76D201064A62}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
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
Spisok_podr.AddItem (nazv(k))
Next k
Spisok_podr.MultiSelect = 2
Zarplata.Value = True
End Sub

Private Sub Vyvesti_Click()
Set d = Range("A1").CurrentRegion
m = d.Rows.Count
Set rez = Range(Vyvod.Value)
vybrano = 0
With Spisok_podr
For i = 0 To .ListCount - 1
If .Selected(i) = True Then
vybrano = vybrano + 1
nazvanie = .List(i, 0)
summa = 0
kolich = 0
For j = 1 To m
If d.Cells(j, 2).Value = nazvanie Then
summa = summa + d.Cells(j, 3).Value
kolich = kolich + 1
End If
Next j
rez.Cells(vybrano, 1).Value = nazvanie
If Zarplata.Value = True Then
rez.Cells(vybrano, 2).Value = summa
Else
rez.Cells(vybrano, 2).Value = kolich
End If
End If
Next i
End With
If vybrano = 0 Then MsgBox ("Nichego ne vybrano")
End Sub

Private Sub Zakryt_Click()
Unload Podrazdeleniya
End Sub
