VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFilaC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents btnC As MSForms.CommandButton
Attribute btnC.VB_VarHelpID = -1
Public WithEvents btnF As MSForms.CommandButton
Attribute btnF.VB_VarHelpID = -1
Public WithEvents btnXC As MSForms.CommandButton
Attribute btnXC.VB_VarHelpID = -1
Public WithEvents btnXF As MSForms.CommandButton
Attribute btnXF.VB_VarHelpID = -1
Public WithEvents cboG As MSForms.ComboBox
Attribute cboG.VB_VarHelpID = -1
Public indice As Long
Public padre As Object

Private Sub btnC_Click()
    padre.FilaColorC indice, 1
End Sub

Private Sub btnF_Click()
    padre.FilaColorC indice, 2
End Sub

Private Sub btnXC_Click()
    padre.FilaQuitarC indice, 1
End Sub

Private Sub btnXF_Click()
    padre.FilaQuitarC indice, 2
End Sub

Private Sub cboG_Change()
    padre.FilaGrosorC indice, cboG.Text
End Sub
