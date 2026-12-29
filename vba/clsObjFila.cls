VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsObjFila"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Fila de la lista "Objetos del patron": nombre + ojo + flecha arriba + flecha abajo.
' Modulo de clase nuevo. Nombre: clsObjFila

Public WithEvents lblNom As MSForms.Label
Attribute lblNom.VB_VarHelpID = -1
Public WithEvents btnOjo As MSForms.CommandButton
Attribute btnOjo.VB_VarHelpID = -1
Public WithEvents btnSube As MSForms.CommandButton
Attribute btnSube.VB_VarHelpID = -1
Public WithEvents btnBaja As MSForms.CommandButton
Attribute btnBaja.VB_VarHelpID = -1
Public indice As Long
Public padre As Object

Private Sub lblNom_Click()
    padre.ObjFilaClick indice
End Sub

Private Sub btnOjo_Click()
    padre.ObjFilaOjo indice
End Sub

Private Sub btnSube_Click()
    padre.ObjFilaMover indice, -1
End Sub

Private Sub btnBaja_Click()
    padre.ObjFilaMover indice, 1
End Sub
