Attribute VB_Name = "Srednie"
Attribute VB_Base = "0{99BE79B9-4D68-41E2-849E-4A001331F557}{EAB7C89B-95C5-4C7E-8C7B-A79EC851D087}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub UserForm_Initialize()
Vid_granitsy.AddItem "Р“СЂР°РЅРёС†Р°"
Vid_granitsy.AddItem "РћР±С‰РµРµ СЃСЂРµРґРЅРµРµ"
Vid_granitsy.ListIndex = 0
End Sub

Private Sub Gran_Change()
Granitsa.Value = Gran.Value
End Sub

Private Sub Vypolnit_Click()
Set d = Range(Ish_dannye.Value)
Set rez = Range(Rezultaty.Value)
m = d.Rows.Count
n = d.Columns.Count
If Vid_granitsy.ListIndex = 0 Then
x = CSng(Granitsa.Value)
End If
If Vid_granitsy.ListIndex = 1 Then
Sum = 0
For i = 1 To m
For j = 1 To n
Sum = Sum + d.Cells(i, j).Value
Next j
Next i
x = Sum / (m * n)
End If
k = 0
For i = 1 To m
Sum = 0
For j = 1 To n
Sum = Sum + d.Cells(i, j).Value
Next j
srednee = Sum / n
If srednee > x Then
k = k + 1
rez.Cells(k, 1).Value = i
If Vyvod_sred.Value = True Then
rez.Cells(k, 2).Value = srednee
End If
End If
Next i
End Sub

Private Sub Vyhod_Click()
Unload Srednie
End Sub
