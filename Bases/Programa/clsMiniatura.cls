VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsMiniatura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Modulo de CLASE. Nombre (propiedad Name en F4): clsMiniatura
' Representa una miniatura de la galeria: imagen + nombre. Recibe los clics.

Public WithEvents img As MSForms.Image
Attribute img.VB_VarHelpID = -1
Public WithEvents lbl As MSForms.Label
Attribute lbl.VB_VarHelpID = -1
Public ruta As String
Public padre As Object

Private Sub Img_Click()
    padre.ElegirManga ruta
End Sub

Private Sub Lbl_Click()
    padre.ElegirManga ruta
End Sub

Public Sub Resaltar(ByVal si As Boolean)
    If si Then
        img.BorderStyle = fmBorderStyleSingle
        img.BorderColor = RGB(0, 120, 215)
        lbl.BackStyle = fmBackStyleOpaque
        lbl.BackColor = RGB(204, 228, 247)
    Else
        img.BorderStyle = fmBorderStyleNone
        lbl.BackStyle = fmBackStyleTransparent
    End If
End Sub
