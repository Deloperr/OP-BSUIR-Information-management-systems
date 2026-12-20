Attribute VB_Name = "List2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Attribute VB_Control = "Perestavit, 1, 2, MSForms, CommandButton"
Attribute VB_Control = "Nomer1, 4, 3, MSForms, SpinButton"
Attribute VB_Control = "Nomer2, 5, 4, MSForms, SpinButton"
Attribute VB_Control = "Summa, 6, 5, MSForms, CheckBox"
Attribute VB_Control = "Summa_strok, 7, 6, MSForms, TextBox"
Attribute VB_Control = "Str_stolb, 8, 7, MSForms, ListBox"
Private Sub Perestavit_Click()
Set d = Selection
m = d.Rows.Count
n = d.Columns.Count
n1 = Nomer1.Value
n2 = Nomer2.Value
s = 0
If Str_stolb.ListIndex = 0 Then
For j = 1 To n
t = d.Cells(n1, j).Value
d.Cells(n1, j).Value = d.Cells(n2, j).Value
d.Cells(n2, j).Value = t
s = s + d.Cells(n1, j).Value + d.Cells(n2, j).Value
Next j
End If
If Str_stolb.ListIndex = 1 Then
For i = 1 To m
t = d.Cells(i, n1).Value
d.Cells(i, n1).Value = d.Cells(i, n2).Value
d.Cells(i, n2).Value = t
s = s + d.Cells(i, n1).Value + d.Cells(i, n2).Value
Next i
End If
If Summa.Value = True Then
Summa_strok.Value = s
Else
Summa_strok.Value = ""
End If
End Sub
