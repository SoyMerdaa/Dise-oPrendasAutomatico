Attribute VB_Name = "Módulo1"
Sub ExportarTodo()
    Const CARPETA As String = "C:\Proyectos\Dise-oPrendasAutomatico"
    Dim comp As Object, ext As String
    Dim total As Integer, fallos As String

    If dir(CARPETA, vbDirectory) = "" Then
        MsgBox "No existe la carpeta: " & CARPETA
        Exit Sub
    End If

    On Error Resume Next
    For Each comp In Application.VBE.VBProjects("Plantillas_Chombas").VBComponents
        If Err.Number <> 0 Then Exit For
        Select Case comp.Type
            Case 1: ext = ".bas"
            Case 3: ext = ".frm"
            Case Else: ext = ".cls"
        End Select
        comp.Export CARPETA & "\" & comp.Name & ext
        If Err.Number = 0 Then
            total = total + 1
        Else
            fallos = fallos & vbCrLf & comp.Name & ": " & Err.Description
            Err.Clear
        End If
    Next comp
    If Err.Number <> 0 Then fallos = fallos & vbCrLf & "Acceso al proyecto: " & Err.Description

    MsgBox "Exportados: " & total & fallos
End Sub
