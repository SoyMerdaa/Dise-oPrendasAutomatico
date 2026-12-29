Attribute VB_Name = "modMiniaturas"
Option Explicit

' Genera la miniatura (.jpg con el mismo nombre) de cada patron .cdr de C:\Bases\Patrones\ y subcarpetas.
' Exporta SOLO el objeto "Icono" (lo busca en toda la hoja, dentro de grupos y PowerClips), centrado sobre
' fondo blanco y con mas contraste/saturacion para que se vea bien el patron.
' El .cdr original NO se modifica: se copia el Icono a un documento temporal.

Private Const BASE_PAT As String = "C:\Bases\Patrones\"
Private Const REGENERAR As Boolean = False    ' True = rehace TODAS las miniaturas (ponelo en False despues para hacer solo las que faltan)
Private Const LADO_PX As Long = 200          ' tamano de la miniatura (cuadrada)
Private Const MARGEN_PCT As Double = 0.08    ' margen blanco alrededor del icono (8%)
Private Const CONTRASTE As Double = 1.7      ' 1 = igual, 1.5 a 2 = bastante mas contraste
Private Const SATURACION As Double = 1.3     ' 1 = igual, mayor = colores mas vivos

Private informe As String

Public Sub GenerarMiniaturasPatrones()
    Dim archivos As New Collection
    Dim carpetas As New Collection
    Dim f As String
    Dim v As Variant
    Dim hechos As Long

    informe = ""
    carpetas.Add BASE_PAT
    f = dir(BASE_PAT, vbDirectory)
    Do While f <> ""
        If f <> "." And f <> ".." Then
            If (GetAttr(BASE_PAT & f) And vbDirectory) <> 0 Then carpetas.Add BASE_PAT & f & "\"
        End If
        f = dir()
    Loop

    For Each v In carpetas
        f = dir(CStr(v) & "*.cdr")
        Do While f <> ""
            archivos.Add CStr(v) & f
            f = dir()
        Loop
    Next v

    For Each v In archivos
        If MiniaturaDe(CStr(v)) Then hechos = hechos + 1
    Next v

    MsgBox "Listo: " & hechos & " miniaturas generadas de " & archivos.Count & " archivos." & _
           IIf(informe <> "", vbCrLf & vbCrLf & "Revisar:" & vbCrLf & informe, "")
End Sub

Private Function MiniaturaDe(ByVal cdr As String) As Boolean
    Dim jpg As String
    Dim doc As Document
    Dim nd As Document
    Dim ico As Shape
    Dim pegado As Shape
    Dim fondo As Shape
    Dim opts As StructExportOptions
    Dim flt As ExportFilter
    Dim lado As Double
    Dim w As Double
    Dim h As Double

    MiniaturaDe = False
    jpg = Left$(cdr, Len(cdr) - 4) & ".jpg"
    If Not REGENERAR Then
        If Len(dir(jpg)) > 0 Then Exit Function
    End If

    Set doc = OpenDocument(cdr)
    On Error GoTo fallo

    Set ico = BuscarIcono(doc)
    If ico Is Nothing Then
        informe = informe & "- Sin objeto Icono: " & cdr & vbCrLf
        GoTo fin
    End If

    ' Copiar solo el icono a un documento nuevo
    ico.Copy
    Set nd = CreateDocument
    nd.Unit = cdrMillimeter
    Set pegado = nd.ActiveLayer.Paste

    ' Mas contraste y colores mas vivos (solo en la copia)
    Contrastar pegado

    ' Fondo blanco cuadrado con margen, icono centrado
    w = pegado.SizeWidth
    h = pegado.SizeHeight
    If w <= 0 Or h <= 0 Then Err.Raise vbObjectError + 600, , "El Icono no tiene tamano"
    If w > h Then lado = w Else lado = h
    lado = lado * (1 + 2 * MARGEN_PCT)

    Set fondo = nd.ActiveLayer.CreateRectangle2(0, 0, lado, lado)
    fondo.Fill.ApplyUniformFill CreateRGBColor(255, 255, 255)
    fondo.Outline.SetNoOutline
    fondo.OrderToBack
    pegado.CenterX = fondo.CenterX
    pegado.CenterY = fondo.CenterY

    nd.SelectableShapes.All.CreateSelection

    Set opts = CreateStructExportOptions
    opts.ImageType = cdrRGBColorImage
    opts.ResolutionX = 96
    opts.ResolutionY = 96
    opts.AntiAliasingType = cdrNormalAntiAliasing
    opts.MaintainAspect = False
    opts.SizeX = LADO_PX
    opts.SizeY = LADO_PX
    opts.Overwrite = True

    Set flt = nd.ExportEx(jpg, cdrJPEG, cdrSelection, opts)
    flt.Finish
    MiniaturaDe = True
    GoTo fin

fallo:
    informe = informe & "- Error en " & cdr & ": " & Err.Description & vbCrLf
    Err.Clear
fin:
    On Error Resume Next
    If Not nd Is Nothing Then
        nd.Dirty = False
        nd.Close
    End If
    doc.Dirty = False
    doc.Close
    On Error GoTo 0
End Function

' ---------- Buscar el objeto "Icono" (en cualquier pagina, grupo o PowerClip) ----------

Private Function BuscarIcono(ByVal doc As Document) As Shape
    Dim p As Page
    Dim s As Shape
    Dim r As Shape

    Set BuscarIcono = Nothing
    For Each p In doc.Pages
        For Each s In p.Shapes
            Set r = BuscarRec(s)
            If Not r Is Nothing Then
                Set BuscarIcono = r
                Exit Function
            End If
        Next s
    Next p
End Function

Private Function BuscarRec(ByVal s As Shape) As Shape
    Dim h As Shape
    Dim r As Shape
    Dim pc As Object

    Set BuscarRec = Nothing
    If LCase$(Trim$(s.Name)) = "icono" Then
        Set BuscarRec = s
        Exit Function
    End If

    On Error Resume Next
    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            Set r = Nothing
            Set r = BuscarRec(h)
            If Not r Is Nothing Then
                Set BuscarRec = r
                Exit Function
            End If
        Next h
    End If

    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        For Each h In pc.Shapes
            Set r = Nothing
            Set r = BuscarRec(h)
            If Not r Is Nothing Then
                Set BuscarRec = r
                Exit Function
            End If
        Next h
    End If
    On Error GoTo 0
End Function

' ---------- Contraste y saturacion (vectorial, recursivo) ----------

Private Sub Contrastar(ByVal s As Shape)
    Dim c As Shape
    Dim pc As Object

    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            Contrastar c
        Next c
        Exit Sub
    End If

    AjustarColoresDe s

    On Error Resume Next
    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        For Each c In pc.Shapes
            Contrastar c
        Next c
    End If
    On Error GoTo 0
End Sub

Private Sub AjustarColoresDe(ByVal s As Shape)
    Dim r As Long
    Dim g As Long
    Dim b As Long

    On Error Resume Next
    If s.Fill.Type = cdrUniformFill Then
        Mejorar s.Fill.UniformColor, r, g, b
        s.Fill.ApplyUniformFill CreateRGBColor(r, g, b)
    End If
    If s.Outline.Type <> cdrNoOutline Then
        Mejorar s.Outline.Color, r, g, b
        s.Outline.Color.RGBAssign r, g, b
    End If
    On Error GoTo 0
End Sub

Private Sub Mejorar(ByVal origen As Color, r As Long, g As Long, b As Long)
    Dim c As Color
    Dim rr As Double
    Dim gg As Double
    Dim bb As Double
    Dim lum As Double

    Set c = CreateColor
    c.CopyAssign origen
    c.ConvertToRGB
    rr = c.RGBRed
    gg = c.RGBGreen
    bb = c.RGBBlue

    ' Saturacion: alejar cada canal del gris de su luminosidad
    lum = 0.3 * rr + 0.59 * gg + 0.11 * bb
    rr = lum + (rr - lum) * SATURACION
    gg = lum + (gg - lum) * SATURACION
    bb = lum + (bb - lum) * SATURACION

    ' Contraste: alejar cada canal del gris medio
    rr = (rr - 128) * CONTRASTE + 128
    gg = (gg - 128) * CONTRASTE + 128
    bb = (bb - 128) * CONTRASTE + 128

    r = Limitar(rr)
    g = Limitar(gg)
    b = Limitar(bb)
End Sub

Private Function Limitar(ByVal x As Double) As Long
    If x < 0 Then x = 0
    If x > 255 Then x = 255
    Limitar = CLng(x)
End Function

