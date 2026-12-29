VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPlantillas 
   Caption         =   "Herramienta Chombas"
   ClientHeight    =   9168.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   6084
   OleObjectBlob   =   "frmPlantillas.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmPlantillas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ---------- Selector de color de Windows (con cuentagotas: ver modCuentagotas) ----------
#If VBA7 Then
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Private Declare Function GetForegroundWindow Lib "user32" () As Long
#End If

Private Const MAX_LINEAS As Long = 20                ' tope escribiendo el numero a mano

' ---- Cuello ----
Private Const VISTAS_CUELLO As String = "_Izq_F,_Der_F,_MID_F,_MID_D,_MID_PI,_MID_PD"   ' frente: izq, der, medio; detras, perfil izq y perfil der: medio
Private Const NOM_CONT_C As String = "ContCuello"
Private Const NOM_LINEA_C As String = "LineaCuello"
' Objeto que esta detras de cada perfil (solo en _MID_PI y _MID_PD). Se busca por el comienzo del nombre,
' sin importar mayusculas, espacios, guiones ni sufijos: "PerfilDetras", "Perfil detras_MID_PI", etc.
Private Const PREFIJO_PERFIL_DET_C As String = "perfildetr"
Private Const ARCHIVO_LINEA_C As String = "Cuellos\LineaCuello.cdr"
Private Const ANGULO_C As Double = 90                ' sentido de referencia (0 = derecha, 90 = arriba)
' (Ya no se usa: el espaciado ahora sigue ANGULOS_SEP_CV.) (0 = derecha, 90 = arriba, 180 = izquierda, 270 = abajo).
' Formato: "vista=grados;vista=grados". Es el sentido en que se mueven las lineas al subir la barra
' (separacion y espaciado). La vista que no figura usa ANGULO_C.
' SEPARACION (scrSepC) y ESPACIADO (scrEspC): misma direccion EXACTA, por vista.
' 0 = derecha, 90 = arriba, 180 = izquierda, 270 = abajo; sirve cualquier numero (ej. 45, 135).
' Formato: "vista=grados;vista=grados". La vista que no figura usa ANGULO_C.
Private Const ANGULOS_SEP_CV As String = "_Izq_F=13;_Der_F=347;_MID_F=90;_MID_D=90;_MID_PI=72;_MID_PD=72"
' ESCALA por vista: cuanto crece o se achica la linea a medida que se mueve (separacion y espaciado).
' Valor en % por mm de recorrido. Positivo = crece cuando va en la direccion del angulo y se achica
' cuando va al reves. Negativo = al reves. 0 = no cambia de tamano. Formato: "vista=valor;vista=valor".
Private Const ESCALA_CV As String = "_Izq_F=5;_Der_F=5;_MID_F=5;_MID_D=5;_MID_PI=5;_MID_PD=5"
Private Const ANGULOS_CV As String = "_Izq_F=13;_Der_F=347;_MID_F=90;_MID_D=90;_MID_PI=72;_MID_PD=288"
Private Const INVERTIR_CV As String = "_Der_F"             ' vistas a invertir, SEPARADAS POR COMAS. Ej: "_Der_F,_MID_PD". Vacio = ninguna
Private Const INVERTIR_C As Boolean = False          ' True si se mueve para el lado contrario
Private Const PASO_C As Double = 0.002               ' por cada 1 de la barra de separacion
Private Const ESPACIADO_PERPENDICULAR As Boolean = True   ' True = el espaciado va perpendicular a cada linea (recomendado). False = usa el angulo de ANGULOS_SEP_CV
Private Const PASO_ESP_MM_C As Double = 0.05         ' por cada 1 de la barra de espaciado
 
Private nLineasC As Long
Private espLinC As Long
Private sepC As Double
Private lnContC(1 To MAX_LINEAS) As Long
Private lnFormaC(1 To MAX_LINEAS) As Long
Private lnGrosC(1 To MAX_LINEAS) As Double
Private hayOriC As Boolean
Private oriContC As Long
Private oriFormaC As Long
Private oriGrosC As Double
Private oriContCMYKC As String
Private oriFormaCMYKC As String
Private filasUIC As Collection
Private panelAbiertoC As Boolean
Private colContC As Long      ' color de forma de ContCuello; -1 = sin elegir, -2 = transparente
Private colDetalleC As Long   ' color de relleno de "Detalle"; -1 = sin elegir
Private WithEvents btnDetC As MSForms.CommandButton
Attribute btnDetC.VB_VarHelpID = -1
Private ctlAbajoC() As Object
Private topAbajoC() As Single
Private nAbajoC As Long
Private rutaEntC As Collection   ' PowerClips abiertos, de afuera hacia adentro
Private dentroC As Boolean

Private Const CC_RGBINIT As Long = &H1
Private Const CC_FULLOPEN As Long = &H2

Private Const ruta As String = "C:\Bases\"

' ---- Separacion (scrSep): mueve TODAS las lineas juntas ----
' Grados: 0 = derecha, 90 = arriba. Las vistas espejadas se definen en Direccion.
' Ahora solo se usa para elegir el SENTIDO; el movimiento real es perpendicular a cada linea.
Private Const ANGULO As Double = 48
' Cuanto se mueve por cada 1 de la barra, en unidades del documento.
Private Const paso As Double = 0.002

' ---- Espaciado (scrEsp): distancia entre una linea y la siguiente ----
Private Const ANGULO_LINEAS As Double = 48
Private Const PASO_ESP_MM As Double = 0.05

' ---- Vistas de las mangas ----
Private Const VISTAS_MANGA As String = "Izq_F,Der_F,Izq_D,Der_D,Izq_PI,Der_PD"
Private Const ANGULO_PERFIL As Double = 90           ' perfiles: 90 = hacia arriba

' Vistas cuyo sentido hay que invertir (separado por comas). Ej: "Der_F,Izq_PI"
Private Const INVERTIR As String = ""

Private Const MAX_DESPLEGABLE As Long = 5            ' opciones que muestra el desplegable
Private Const SIN_COLOR As Long = -2                 ' color quitado (transparente)
Private Const GROSOR_DEF_MM As Double = 0.2          ' para recuperar un contorno quitado
Private Const ALTO_FILA As Long = 24                 ' alto de cada fila del panel de lineas
Private Const NOM_LINEA As String = "Linea"          ' objetos LineaIzq_F, etc.
Private Const ARCHIVO_LINEA As String = "Mangas\Linea.cdr"
Private Const ARCHIVO_LINEA_BUZO As String = "Mangas\LineaCampera.cdr"   ' buzo / campera

' Cuantos mm vale 1 unidad de documento: 25.4 = pulgadas, 1 = milimetros.
Private Const MM_POR_UNIDAD As Double = 25.4

' Patrones del pecho: cada "Patron_X" va dentro del contenedor "Chomba_X".
Private Const NOM_CHOMBA As String = "Chomba"
Private Const NOM_PATRON As String = "Patron"
Private Const VISTAS_PATRON As String = "_F,_D,_PI,_PD"

' Galeria (solo Patrones)
Private Const CAT_GENERAL As String = "General"
Private Const TAM As Long = 56
Private Const ETIQ As Long = 22
Private Const gap As Long = 6

' Grupos: 0 = Mangas, 1 = Patrones (pecho)
Private Const G_MANGA As Long = 0
Private Const G_PATRON As Long = 1

Private cargando As Boolean
Private tipoActual As String                      ' "Chomba", "Buzo", "Bandera" o ""
Private nLineas As Long
Private espLin As Long
' Estilo de cada linea. -1 = sin definir, -2 = transparente
Private lnCont(1 To MAX_LINEAS) As Long
Private lnForma(1 To MAX_LINEAS) As Long
Private lnGros(1 To MAX_LINEAS) As Double
' Como viene la linea de Linea.cdr
Private hayOri As Boolean
Private oriCont As Long
Private oriForma As Long
Private oriGros As Double
Private oriContCMYK As String
Private oriFormaCMYK As String
Private filasUI As Collection
Private panelAbierto As Boolean
Private selG(0 To 1) As String
Private tilesG(0 To 1) As Collection
Private sepG(0 To 1) As Double
' Color de forma de ContIzq y MangIzq; -1 = sin elegir, -2 = transparente
Private colCont As Long      ' izquierda
Private colMang As Long      ' izquierda
Private colContD As Long     ' derecha
Private colMangD As Long     ' derecha
Private WithEvents btnColor1D As MSForms.CommandButton   ' puno derecho
Attribute btnColor1D.VB_VarHelpID = -1
Private WithEvents btnColor2D As MSForms.CommandButton   ' manga derecha
Attribute btnColor2D.VB_VarHelpID = -1
' Vistas donde el color va cruzado (Izq usa el de Der y al reves), separadas por comas. Ej: "Izq_D,Der_D"
Private Const CRUZAR_COLOR As String = ""
' Controles que estan debajo de la lista
Private ctlAbajo() As Object
Private topAbajo() As Single
Private nAbajo As Long
Private coloresProp(0 To 15) As Long
Private avisos As String
' Color de forma de todos los Chomba_x (pecho); -1 = sin elegir
Private colPecho As Long

' Lista de objetos del patron (debajo del selector de patrones)
Private Const MAX_OBJP As Long = 60
Private Const OBJP_ALTO As Single = 130
Private Const OBJP_BAJAR As Single = 25      ' puntos extra hacia abajo del panel de objetos (subi o baja este numero)
Private Const OBJP_CENTRAR As Boolean = True ' True = centrado horizontal en la pestana
Private fraLstObj As MSForms.Frame       ' reemplaza al ListBox: una fila por objeto (nombre + ojo + flechas)
Private filasObj As Collection            ' clsObjFila de cada fila
Private objSelIdx As Long                 ' objeto seleccionado (1..nObjP)
Private objNPat As Long                   ' cantidad de patrones (el "4" de [4/4])
Private ordenOtro As String               ' vecino respecto del cual se reordena
Private objOcu(1 To MAX_OBJP) As Boolean  ' True = objeto oculto
Private Const ALTO_OBJ As Single = 16
Private Const BTN_OBJ As Single = 20
' La lista va de arriba (capa de adelante) hacia abajo (capa de atras). Si las flechas hacen lo contrario, pone False.
Private Const OBJP_PRIMERO_ARRIBA As Boolean = True
' Simbolos (fuente Segoe UI Symbol): ojo visible / ojo tachado (oculto), triangulo arriba, triangulo abajo
Private Const FUENTE_SIMB As String = "Segoe UI Symbol"
Private WithEvents btnObjForma As MSForms.CommandButton
Attribute btnObjForma.VB_VarHelpID = -1
Private WithEvents btnObjCont As MSForms.CommandButton
Attribute btnObjCont.VB_VarHelpID = -1
Private WithEvents cboObjGros As MSForms.ComboBox
Attribute cboObjGros.VB_VarHelpID = -1
' ---- Voltear el patron ----
Private WithEvents btnVoltearH As MSForms.CommandButton
Attribute btnVoltearH.VB_VarHelpID = -1
Private WithEvents btnVoltearV As MSForms.CommandButton
Attribute btnVoltearV.VB_VarHelpID = -1
Private nObjP As Long
Private objNom(1 To MAX_OBJP) As String
Private objVis(1 To MAX_OBJP) As Long
Private objUlt(1 To MAX_OBJP) As Long
Private objForma(1 To MAX_OBJP) As Long
Private objCont(1 To MAX_OBJP) As Long
Private objGros(1 To MAX_OBJP) As Double
Private llenandoObj As Boolean
Private WithEvents mpW As MSForms.MultiPage
Attribute mpW.VB_VarHelpID = -1
Private zonaRueda As Long   ' 1 = galeria de patrones, 0 = pagina de Pecho

' ---------- Nombres segun el grupo ----------

' ---- Separacion de objetos del patron ----
' En PI y PD, el movimiento HORIZONTAL abre cada contenedor hacia su lado (afuera), sube y agranda
Private Const PERF_SUBE As Double = 0.5       ' mm que sube por cada mm hacia el costado
Private Const PERF_LARGO As Double = 0.005    ' cuanto se alarga por mm (0.005 = 0,5 %)
Private Const PERF_ALTO As Double = 0         ' cuanto crece en alto por mm (0 = no engorda)
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private WithEvents scrObjSep As MSForms.ScrollBar
Attribute scrObjSep.VB_VarHelpID = -1
Private WithEvents btnObjEje As MSForms.CommandButton       ' flechas: horizontal / vertical
Attribute btnObjEje.VB_VarHelpID = -1
Private WithEvents btnObjTipo As MSForms.CommandButton      ' S = separacion, P = posicion
Attribute btnObjTipo.VB_VarHelpID = -1
Private WithEvents btnObjReset As MSForms.CommandButton     ' reinicia solo el modo actual
Attribute btnObjReset.VB_VarHelpID = -1
Private WithEvents btnObjResetTodo As MSForms.CommandButton ' reinicia los 6 modos
Attribute btnObjResetTodo.VB_VarHelpID = -1
Private ejeH As Boolean, modoPos As Boolean
Private WithEvents btnObjSentido As MSForms.CommandButton
Attribute btnObjSentido.VB_VarHelpID = -1
Private lblObjSep As MSForms.Label
Private chkObjVarios As MSForms.CheckBox
Private chkObjVivo As MSForms.CheckBox
Private vivoFin As Single, vivoDura As Single   ' para no encimar actualizaciones en vivo
Private objMarc(1 To MAX_OBJP) As Boolean     ' True = marcado para separar
' Los 6 modos son independientes: 0/1 = separar parejo H/V, 2/3 = posicion H/V, 4/5 = mover juntas H/V
Private Const PERFIL_POS_ABRE As Boolean = True   ' True = en posicion horizontal los perfiles tambien abren y agrandan
Private objBarra(1 To MAX_OBJP, 0 To 5) As Double ' valor de la barra (mm) de cada modo
Private sepAccion As Long                         ' modo que se aplica; -1 = reiniciar todo
Private sepVal As Double, sepBarra As Double      ' desplazamiento y valor de barra que se aplican
Private sepModo As Long                       ' 0 = separar parejo (por defecto), 1 = mover juntas
Private objPosX(1 To MAX_OBJP) As Double      ' posicion original, para saber el orden en la prenda
Private objPosY(1 To MAX_OBJP) As Double
Private sepFactorX As Double                  ' sentido horizontal segun la vista
Private sepPerfil As Boolean                  ' True = se esta moviendo un perfil
Private ladoPerf As Double                    ' -1 = contenedor izquierdo, 1 = derecho
Private centroPerf As Double                  ' centro horizontal del perfil
Private hayCentro As Boolean
Private repartirY As Boolean                  ' True = separar parejo en vertical
Private pasoY As Double                       ' distancia entre franjas (mm)

Private Function Suf(ByVal g As Long) As String
    If g = G_PATRON Then Suf = "P" Else Suf = ""
End Function

Private Function Carp(ByVal g As Long) As String
    If g = G_PATRON Then Carp = "Patrones" Else Carp = "Mangas"
End Function

Private Function Pref(ByVal g As Long) As String
    If g = G_PATRON Then Pref = "P|" Else Pref = ""
End Function

' Nombres de objetos de las mangas
Private Function NMarco(lado As String) As String
    NMarco = "Mang" & lado
End Function

Private Function NCont(lado As String) As String
    NCont = "Cont" & lado
End Function

Private Function NBase(lado As String) As String
    NBase = NOM_LINEA & lado
End Function

' Vistas de la plantilla. Si no tiene nombres con vista (ej. buzo), usa Izq y Der.
Private Function Lados() As Variant
    Dim v As Variant

    For Each v In Split(VISTAS_MANGA, ",")
        If Not BuscarMang(CStr(v)) Is Nothing Then
            Lados = Split(VISTAS_MANGA, ",")
            Exit Function
        End If
    Next v
    Lados = Split("Izq,Der", ",")
End Function

' Sentido de referencia segun la vista (solo se usa para elegir hacia que lado
' de la normal se mueve; la direccion real sale de cada linea).
Private Sub Direccion(ByVal lado As String, ByVal dist As Double, ByVal grados As Double, _
                      dx As Double, dy As Double)
    Dim rad As Double

    If lado Like "*_P?" Then grados = ANGULO_PERFIL
    rad = grados * 3.14159265358979 / 180
    dx = dist * Cos(rad)
    dy = dist * Sin(rad)
    ' Vistas que se mueven espejadas: todas las del lado derecho
    If lado = "Der" Or lado = "Der_F" Or lado = "Der_D" Then dx = -dx
End Sub

' Direccion de la linea: devuelve su normal (perpendicular) normalizada.
Private Function NormalDe(ByVal s As Shape, nx As Double, ny As Double) As Boolean
    Dim h As Shape
    Dim sp As Object
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim ddx As Double
    Dim ddy As Double
    Dim l As Double
    Dim mejor As Double
    Dim vx As Double
    Dim vy As Double

    NormalDe = False
    On Error GoTo fin
    Set h = Hoja(s)
    If h Is Nothing Then Exit Function
    Set sp = h.Curve.SubPaths(1)
    n = sp.Nodes.Count
    If n < 2 Then Exit Function

    For i = 1 To n
        j = i + 1
        If j > n Then
            If sp.Closed Then j = 1 Else Exit For
        End If
        ddx = sp.Nodes(j).PositionX - sp.Nodes(i).PositionX
        ddy = sp.Nodes(j).PositionY - sp.Nodes(i).PositionY
        l = Sqr(ddx * ddx + ddy * ddy)
        If l > mejor Then
            mejor = l
            vx = ddx
            vy = ddy
        End If
    Next i

    If mejor <= 0 Then Exit Function
    nx = -vy / mejor
    ny = vx / mejor
    NormalDe = True
fin:
End Function

' Desplazamiento de "dist" perpendicular a la linea s, en el sentido de la vista.
Private Sub VectorLinea(ByVal lado As String, ByVal dist As Double, ByVal grados As Double, _
                        ByVal s As Shape, dx As Double, dy As Double)
    Dim rx As Double
    Dim ry As Double
    Dim nx As Double
    Dim ny As Double

    ' Sentido de referencia (vector unitario)
    Direccion lado, 1, grados, rx, ry
    If InStr("," & INVERTIR & ",", "," & lado & ",") > 0 Then
        rx = -rx
        ry = -ry
    End If

    If Not NormalDe(s, nx, ny) Then
        ' Si no se pudo leer la linea, se usa el angulo viejo
        dx = rx * dist
        dy = ry * dist
        Exit Sub
    End If

    ' Elegir el sentido de la normal que coincide con la referencia
    If rx * nx + ry * ny < 0 Then
        nx = -nx
        ny = -ny
    End If

    dx = nx * dist
    dy = ny * dist
End Sub

Private Function Ctl(ByVal nombre As String, ByVal g As Long) As Object
    Set Ctl = Me.Controls(nombre & Suf(g))
End Function

Private Sub UserForm_Initialize()
    Dim i As Long
    Dim g As Long

    cargando = True
    tipoActual = ""
    colCont = -1
    colMang = -1
    colContD = -1
    colMangD = -1
    colPecho = -1
    PrepararTipo imgChomba, lblChomba, "Chomba", "Chomba"
    PrepararTipo imgBuzo, lblBuzo, "Buzo", "Buzo / Campera"
    PrepararTipo imgBandera, lblBandera, "Bandera", "Bandera"
    PrepararListaObjetos
    LlenarLista cboCapucha, "Capuchas", True
    For i = 0 To 15
        coloresProp(i) = &HFFFFFF
    Next i
    For g = G_MANGA To G_PATRON
        IniciarGrupo g
    Next g
    IniciarCuello
    GuardarPosiciones
    GuardarPosicionesC
    RestaurarEstado
    RefrescarObjetosPatron
    LeerFilasDelDocumento
    LeerFilasDelDocumentoC
    ReconstruirPanel
    ReconstruirPanelC
    MostrarPanel
    MostrarPanelC
    MostrarCategorias
    MarcarTipos
    Set mpW = BuscarMultiPage()
    ' PonerGanchoRueda Me
    cargando = False
End Sub

Private Sub IniciarGrupo(ByVal g As Long)
    Dim i As Long

    sepG(g) = 0

    If g = G_MANGA Then
        nLineas = 0
        cboLineas.Clear
        For i = 0 To MAX_DESPLEGABLE
            cboLineas.AddItem CStr(i)
        Next i
        cboLineas.Style = fmStyleDropDownCombo
        cboLineas.MatchEntry = fmMatchEntryNone
        cboLineas.ListIndex = 0

        scrSep.Min = -100
        scrSep.Max = 100
        scrSep.SmallChange = 1
        scrSep.LargeChange = 5
        scrSep.Value = 0
        lblSep.Caption = "Separacion: 0"

        scrEsp.Min = 0
        scrEsp.Max = 30
        scrEsp.SmallChange = 1
        scrEsp.LargeChange = 3
        scrEsp.Value = 10
        espLin = 10
        lblEsp.Caption = "Espaciado: " & Format(10 * PASO_ESP_MM, "0.00") & " mm"

        ' Se crean antes de GuardarPosiciones para que suban y bajen con el panel de lineas
        CrearBotonesDerecha

        hayOri = False
        oriCont = -1
        oriForma = -1
        oriGros = -1
        oriContCMYK = ""
        oriFormaCMYK = ""
        For i = 1 To MAX_LINEAS
            lnCont(i) = -1
            lnForma(i) = -1
            lnGros(i) = -1
        Next i
        Set filasUI = New Collection
        panelAbierto = False
    Else
        selG(g) = "(Ninguno)"
        Set tilesG(g) = New Collection
        LlenarCategorias g
        CargarGaleria g, Ctl("cboCategoria", g).Value
    End If
End Sub

Private Sub LlenarLista(cbo As Object, CARPETA As String, conNinguno As Boolean)
    Dim f As String

    cbo.Clear
    If conNinguno Then cbo.AddItem "(Ninguno)"

    On Error Resume Next
    f = dir(ruta & CARPETA & "\*.cdr")
    On Error GoTo 0

    Do While f <> ""
        cbo.AddItem f
        f = dir()
    Loop

    If conNinguno Then cbo.ListIndex = 0
End Sub

' ---------- Seleccion de tipo con imagenes ----------

Private Sub imgChomba_Click()
    ElegirTipo "Chomba"
End Sub

Private Sub lblChomba_Click()
    ElegirTipo "Chomba"
End Sub

Private Sub imgBuzo_Click()
    ElegirTipo "Buzo"
End Sub

Private Sub lblBuzo_Click()
    ElegirTipo "Buzo"
End Sub

Private Sub imgBandera_Click()
    ElegirTipo "Bandera"
End Sub

Private Sub lblBandera_Click()
    ElegirTipo "Bandera"
End Sub

Private Sub PrepararTipo(img As MSForms.Image, lbl As MSForms.Label, _
                         ByVal tipo As String, ByVal titulo As String)
    Dim jpg As String

    lbl.Caption = titulo
    lbl.TextAlign = fmTextAlignCenter
    img.PictureSizeMode = fmPictureSizeModeZoom

    jpg = ruta & "Plantillas\" & tipo & ".jpg"
    On Error Resume Next
    If Len(dir(jpg)) > 0 Then img.Picture = LoadPicture(jpg)
    On Error GoTo 0
End Sub

Private Sub ElegirTipo(ByVal tipo As String)
    Dim anterior As String

    If Documents.Count = 0 Then
        MsgBox "Primero abri o crea un documento."
        Exit Sub
    End If

    If tipo = tipoActual Then
        If Not ActivePage.FindShape("BaseActual") Is Nothing Then Exit Sub
    End If

    If Len(dir(ruta & "Plantillas\" & tipo & ".cdr")) = 0 Then
        MsgBox "No encontre " & ruta & "Plantillas\" & tipo & ".cdr"
        Exit Sub
    End If

    anterior = tipoActual
    tipoActual = tipo
    If Not PonerBase() Then
        tipoActual = anterior
        Exit Sub
    End If

    MostrarCategorias
    MarcarTipos

    If UsaCat("Cuello") Then
        ReaplicarCuello
    Else
        nLineasC = 0
        cargando = True
        cboLineasC.ListIndex = 0
        cargando = False
        ReconstruirPanelC
        GuardarEstado
    End If
    ActualizarComponente UsaCat("Capucha"), "Capuchas", "Comp_Capucha", cboCapucha.Value

    If UsaCat("Mangas") Then
        PonerLineas
        If colCont <> -1 Or colMang <> -1 Or colContD <> -1 Or colMangD <> -1 Then AplicarFormasUI
    Else
        nLineas = 0
        cargando = True
        cboLineas.ListIndex = 0
        cargando = False
        ReconstruirPanel
        GuardarEstado
    End If

    If UsaCat("Patrones") Then
        PonerPatron
    Else
        selG(G_PATRON) = "(Ninguno)"
        ResaltarTiles G_PATRON
        GuardarEstado
        RefrescarObjetosPatron
    End If

    If UsaCat("Pecho") And colPecho <> -1 Then AplicarPechoUI False
End Sub

Private Function PonerBase() As Boolean
    Dim cuerpo As Shape
    Dim msg As String

    PonerBase = False
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Cambiar plantilla"

    BorrarPieza "BaseActual"
    ActiveLayer.Import ruta & "Plantillas\" & tipoActual & ".cdr"

    If ActiveSelection.Shapes.Count > 1 Then
        Set cuerpo = ActiveSelection.Group
    Else
        Set cuerpo = ActiveSelection.Shapes(1)
    End If
    cuerpo.Name = "BaseActual"

    ActiveDocument.EndCommandGroup
    PonerBase = True
    Exit Function

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error al insertar la plantilla: " & msg
End Function

Private Sub MarcarTipos()
    MarcarTipo imgChomba, lblChomba, (tipoActual = "Chomba")
    MarcarTipo imgBuzo, lblBuzo, (tipoActual = "Buzo")
    MarcarTipo imgBandera, lblBandera, (tipoActual = "Bandera")
End Sub

Private Sub MarcarTipo(img As MSForms.Image, lbl As MSForms.Label, ByVal si As Boolean)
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

' ---------- Eventos ----------

Private Sub cboCapucha_Change()
    If cargando Then Exit Sub
    PonerComponente "Capuchas", "Comp_Capucha", cboCapucha.Value
End Sub

' ---------- Color del pecho (todos los Chomba_x) ----------

' El boton btnColorPecho se crea a mano en el diseno del formulario (pestana Pecho).
Private Sub btnColorPecho_Click()
    Dim c As Long

    If Documents.Count = 0 Then Exit Sub
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    c = ElegirColor(colPecho)
    If c < 0 Then Exit Sub

    colPecho = c
    MostrarColorBoton btnColorPecho, c
    AplicarPechoUI True
End Sub

Private Sub AplicarPechoUI(ByVal avisarSiNada As Boolean)
    Dim msg As String
    Dim n As Long

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Color del pecho"
    n = PintarPecho()
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If n = 0 And avisarSiNada Then avisos = "No encontre objetos " & NOM_CHOMBA & "_x en la plantilla."
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

' Pinta la forma de todos los Chomba_x, incluidos los anidados (ej. Chomba_PI2 dentro de Chomba_PI1). Devuelve cuantos encontro.
Private Function PintarPecho() As Long
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Function

    Set res = New Collection
    Set rutas = New Collection
    JuntarPorPrefijo cuerpo, NOM_CHOMBA & "_", New Collection, res, rutas

    For i = 1 To res.Count
        PintarChomba res(i), rutas(i)
    Next i
    PintarPecho = res.Count
End Function

' Junta los objetos cuyo nombre empieza con prefijo. ruta = PowerClips que hay que abrir (de afuera hacia adentro) para llegar a el.
Private Sub JuntarPorPrefijo(ByVal s As Shape, ByVal prefijo As String, ByVal ruta As Collection, res As Collection, rutas As Collection)
    Dim h As Shape
    Dim pc As Object
    Dim nueva As Collection
    Dim o As Variant

    If Left$(LCase$(Trim$(s.Name)), Len(prefijo)) = LCase$(prefijo) Then
        res.Add s
        rutas.Add ruta
    End If

    On Error Resume Next
    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            JuntarPorPrefijo h, prefijo, ruta, res, rutas
        Next h
    End If

    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        Set nueva = New Collection
        For Each o In ruta
            nueva.Add o
        Next o
        nueva.Add s
        For Each h In pc.Shapes
            JuntarPorPrefijo h, prefijo, nueva, res, rutas
        Next h
    End If
End Sub

' Los que estan en la hoja se pintan directo; los que estan dentro de PowerClips se pintan entrando a editarlos.
Private Sub PintarChomba(ByVal s As Shape, ByVal ruta As Collection)
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim entrados As Long

    If ruta.Count = 0 Then
        On Error GoTo malDirecto
        AplicarColor s, colPecho, False
        Exit Sub
    End If

    On Error GoTo mal
    For i = 1 To ruta.Count
        Set o = ruta(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i

    Set d = ActiveLayer.FindShape(Name:=s.Name, Recursive:=True)
    If d Is Nothing Then Set d = s
    AplicarColor d, colPecho, False

    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
    Exit Sub

malDirecto:
    avisos = avisos & "No pude pintar " & s.Name & ": " & Err.Description & vbCrLf
    Exit Sub

mal:
    avisos = avisos & "No pude pintar " & s.Name & ": " & Err.Description & vbCrLf
    On Error Resume Next
    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
End Sub

' =====================================================================
' OBJETOS DEL PATRON: lista, deteccion y estilo (forma, contorno, grosor)
' =====================================================================

Private Sub PrepararListaObjetos()
    Dim fraP As Object
    Dim fra As Object
    Dim padre As Object
    Dim mp As Object
    Dim x As Single, y As Single, w As Single, wb As Single

    On Error Resume Next
    Set fra = Me.Controls("fraObjPatron")
    Set fraP = Me.Controls("fraPatrones")
    On Error GoTo 0
    If Not fra Is Nothing Then Exit Sub

    If Not fraP Is Nothing Then
        Set padre = fraP.Parent
        x = fraP.Left: y = fraP.Top + fraP.Height + 6: w = fraP.Width
    Else
        Set mp = BuscarMultiPage()
        If mp Is Nothing Then Exit Sub
        Set padre = mp.Pages(1)
        x = 12: y = 200: w = 220
    End If
    wb = (w - 24) / 3

    ' Nunca debajo del boton de color del pecho: queda siempre por debajo de el
    Dim bp As Object
    On Error Resume Next
    Set bp = Me.Controls("btnColorPecho")
    If Not bp Is Nothing Then
        If bp.Parent Is padre Then
            If bp.Top + bp.Height + 14 > y Then y = bp.Top + bp.Height + 14
        End If
    End If
    On Error GoTo 0
    y = y + OBJP_BAJAR
    If OBJP_CENTRAR Then
        On Error Resume Next
        If padre.InsideWidth > w Then x = (padre.InsideWidth - w) / 2
        On Error GoTo 0
    End If

    On Error GoTo mal
    ' Botones de volteo arriba de la lista; la lista baja para hacerles lugar
    CrearBotonesVoltear padre, x, y, w
    y = y + 28
    Set fra = padre.Controls.Add("Forms.Frame.1", "fraObjPatron", True)
    With fra
        .Left = x: .Top = y: .Width = w: .Height = OBJP_ALTO
        .Caption = "Objetos del patron"
    End With

    Set fraLstObj = fra.Controls.Add("Forms.Frame.1", "fraObjLista", True)
    With fraLstObj
        .Left = 6: .Top = 6: .Width = w - 18: .Height = 72
        .Caption = ""
        .BackColor = RGB(255, 255, 255)
        .SpecialEffect = fmSpecialEffectSunken
        .ScrollBars = fmScrollBarsVertical
        .KeepScrollBarsVisible = fmScrollBarsNone
    End With

    AgregarTituloObj fra, "hdrObjForma", 6, wb, "Forma"
    AgregarTituloObj fra, "hdrObjCont", 6 + wb + 6, wb, "Contorno"
    AgregarTituloObj fra, "hdrObjGros", 6 + 2 * (wb + 6), wb, "Grosor mm"

    Set btnObjForma = fra.Controls.Add("Forms.CommandButton.1", "btnObjForma", True)
    With btnObjForma
        .Left = 6: .Top = 94: .Width = wb: .Height = 22
        .ControlTipText = "Color de forma del objeto (en las 4 vistas)"
    End With

    Set btnObjCont = fra.Controls.Add("Forms.CommandButton.1", "btnObjCont", True)
    With btnObjCont
        .Left = 6 + wb + 6: .Top = 94: .Width = wb: .Height = 22
        .ControlTipText = "Color de contorno del objeto (en las 4 vistas)"
    End With

    Set cboObjGros = fra.Controls.Add("Forms.ComboBox.1", "cboObjGros", True)
    With cboObjGros
        .Left = 6 + 2 * (wb + 6): .Top = 94: .Width = wb: .Height = 22
        .ControlTipText = "Grosor del contorno en mm (en las 4 vistas)"
    End With

    fra.Height = OBJP_ALTO + 104
    Set lblObjSep = fra.Controls.Add("Forms.Label.1", "lblObjSep", True)
    With lblObjSep
        .Left = 6: .Top = 122: .Width = w - 18: .Height = 12
        .Font.Size = 7
    End With
    Set scrObjSep = fra.Controls.Add("Forms.ScrollBar.1", "scrObjSep", True)
    With scrObjSep
        .Left = 6: .Top = 158: .Width = w - 18: .Height = 14
        .Orientation = fmOrientationHorizontal
        .Min = -100: .Max = 100
        .SmallChange = 1: .LargeChange = 5
    End With
    Dim cx As Single
    cx = 6 + (w - 18) / 2
    Set btnObjEje = NuevoBotonModo(fra, "btnObjEje", 6, "Eje: horizontal / vertical")
    Set btnObjReset = NuevoBotonModo(fra, "btnObjReset", cx - 30, "Reiniciar SOLO el modo actual (objetos marcados)")
    Set btnObjResetTodo = NuevoBotonModo(fra, "btnObjResetTodo", cx + 2, "Reiniciar TODOS los modos (todos los objetos)")
    Set btnObjTipo = NuevoBotonModo(fra, "btnObjTipo", w - 40, "S = separacion, P = posicion")
    btnObjReset.Caption = ChrW(&H21BA)
    btnObjResetTodo.Caption = ChrW(&H23EE)
    Set btnObjSentido = fra.Controls.Add("Forms.CommandButton.1", "btnObjSentido", True)
    With btnObjSentido
        .Left = 6: .Top = 176: .Width = w - 18: .Height = 18
        .Caption = "Separar parejo"
        .ControlTipText = "Con varios marcados: separarlos en partes iguales o moverlos juntos"
    End With

    Set chkObjVarios = fra.Controls.Add("Forms.CheckBox.1", "chkObjVarios", True)
    With chkObjVarios
        .Left = 6: .Top = 198: .Width = (w - 18) / 2: .Height = 16
        .Caption = "Seleccionar varios"
    End With
    Set chkObjVivo = fra.Controls.Add("Forms.CheckBox.1", "chkObjVivo", True)
    With chkObjVivo
        .Left = 6 + (w - 18) / 2: .Top = 198: .Width = (w - 18) / 2: .Height = 16
        .Caption = "Vista en vivo"
    End With

    On Error Resume Next
    padre.ScrollBars = 2
    padre.ScrollHeight = fra.Top + fra.Height + 10
    On Error GoTo 0
    MostrarEstiloObj
    Exit Sub

mal:
    MsgBox "No pude crear la lista de objetos del patron: " & Err.Description
End Sub

Private Function NuevoBotonModo(ByVal fra As Object, ByVal nombre As String, ByVal x As Single, _
                                ByVal tip As String) As MSForms.CommandButton
    Dim b As MSForms.CommandButton

    Set b = fra.Controls.Add("Forms.CommandButton.1", nombre, True)
    With b
        .Left = x: .Top = 136: .Width = 28: .Height = 19
        .Font.Name = FUENTE_SIMB
        .Font.Size = 10
        .ControlTipText = tip
        .TakeFocusOnClick = False
    End With
    Set NuevoBotonModo = b
End Function

Private Sub AgregarTituloObj(ByVal fra As Object, ByVal nombre As String, ByVal x As Single, ByVal ancho As Single, ByVal texto As String)
    Dim lbl As MSForms.Label

    Set lbl = fra.Controls.Add("Forms.Label.1", nombre, True)
    With lbl
        .Left = x: .Top = 80: .Width = ancho: .Height = 12
        .Caption = texto
        .Font.Size = 7
        .Font.Bold = True
        .TextAlign = fmTextAlignCenter
    End With
End Sub

' Devuelve los objetos que hay dentro de un patron (grupo o PowerClip). Si hay contenedores
' (Contenedor_I, Contenedor_D...), entra en ellos y devuelve lo que tienen adentro.
Private Function HijosDe(ByVal pat As Shape) As Collection
    Dim r As Collection

    Set r = New Collection
    AgregarHijos pat, r
    Set HijosDe = r
End Function

Private Function EsContenedor(ByVal s As Shape) As Boolean
    EsContenedor = (Left$(LCase$(Trim$(s.Name)), 11) = "contenedor_")
End Function

Private Sub AgregarHijos(ByVal s As Shape, r As Collection)
    Dim h As Shape
    Dim pc As Object

    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            If EsContenedor(h) Then AgregarHijos h, r Else r.Add h
        Next h
    Else
        On Error Resume Next
        Set pc = Nothing
        Set pc = s.PowerClip
        If Not pc Is Nothing Then
            For Each h In pc.Shapes
                If EsContenedor(h) Then AgregarHijos h, r Else r.Add h
            Next h
        End If
        On Error GoTo 0
    End If
End Sub

' Lee los patrones que hay en el documento y arma la lista con los nombres de sus objetos
' (la misma lista sirve para las 4 vistas: se agrupa por nombre).
Private Sub RefrescarObjetosPatron()
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim claves As Collection
    Dim hijos As Collection
    Dim h As Shape
    Dim i As Long
    Dim idx As Long
    Dim nPat As Long
    Dim nom As String
    Dim ck As String
    Dim fk As String
    Dim selNomPrev As String
    Dim m As Long

    If objSelIdx >= 1 And objSelIdx <= nObjP Then selNomPrev = objNom(objSelIdx)
    nObjP = 0
    objNPat = 0
    If fraLstObj Is Nothing Then Exit Sub

    llenandoObj = True
    GanchoOcupado = True
    On Error GoTo fin
    LimpiarFilasObj

    If Documents.Count > 0 Then
        Set cuerpo = ActivePage.FindShape("BaseActual")
        If Not cuerpo Is Nothing Then
            Set res = New Collection
            Set rutas = New Collection
            Set claves = New Collection
            JuntarPorPrefijo cuerpo, NOM_PATRON & "_", New Collection, res, rutas

            For i = 1 To res.Count
                If EsPatron(res(i).Name) Then
                    nPat = nPat + 1
                    Set hijos = HijosDe(res(i))
                    For Each h In hijos
                        nom = Trim$(h.Name)
                        If nom <> "" Then
                            idx = 0
                            On Error Resume Next
                            idx = claves(LCase$(nom))
                            On Error GoTo fin
                            If idx = 0 And nObjP < MAX_OBJP Then
                                nObjP = nObjP + 1
                                idx = nObjP
                                claves.Add idx, LCase$(nom)
                                objNom(idx) = nom
                                objVis(idx) = 0
                                objUlt(idx) = 0
                                LeerEstilo h, objCont(idx), objForma(idx), objGros(idx), ck, fk
                                objOcu(idx) = False
                                For m = 0 To 5
                                    objBarra(idx, m) = LeerBarra(h, m)
                                Next m
                                On Error Resume Next
                                objOcu(idx) = Not h.visible
                                On Error GoTo fin
                            End If
                            If idx > 0 Then
                                If objUlt(idx) = 0 Or UCase$(Right$(res(i).Name, 2)) = "_F" Then
                                    objPosX(idx) = h.CenterX - LeerSep(h, 1) / MM_POR_UNIDAD
                                    objPosY(idx) = h.CenterY - LeerSep(h, 2) / MM_POR_UNIDAD
                                End If
                                If objUlt(idx) <> nPat Then
                                    objUlt(idx) = nPat
                                    objVis(idx) = objVis(idx) + 1
                                End If
                            End If
                        End If
                    Next h
                End If
            Next i

            objNPat = nPat
        End If
    End If

    objSelIdx = 0
    For i = 1 To nObjP
        If StrComp(objNom(i), selNomPrev, vbTextCompare) = 0 Then objSelIdx = i
    Next i
    If objSelIdx = 0 And nObjP > 0 Then objSelIdx = 1
    Erase objMarc
    ConstruirFilasObj

fin:
    GanchoOcupado = False
    llenandoObj = False
    MostrarEstiloObj
End Sub

Private Function ObjSel() As Long
    ObjSel = 0
    If fraLstObj Is Nothing Then Exit Function
    If objSelIdx < 1 Or objSelIdx > nObjP Then Exit Function
    ObjSel = objSelIdx
End Function

Private Sub MostrarEstiloObj()
    Dim i As Long
    Dim k As Long

    If btnObjForma Is Nothing Then Exit Sub
    i = ObjSel()

    llenandoObj = True
    cboObjGros.Clear
    LlenarGrosores cboObjGros
    btnObjForma.Enabled = (i > 0)
    btnObjCont.Enabled = (i > 0)
    cboObjGros.Enabled = (i > 0)

    If i > 0 Then
        MostrarColorBoton btnObjForma, objForma(i)
        MostrarColorBoton btnObjCont, objCont(i)
        SeleccionarGrosor cboObjGros, objGros(i)
        For k = 1 To nObjP
            If objMarc(k) Then
                If objGros(k) <> objGros(i) Then
                    On Error Resume Next
                    cboObjGros.ListIndex = -1
                    cboObjGros.Value = ""
                    On Error GoTo 0
                    Exit For
                End If
            End If
        Next k
    Else
        MostrarColorBoton btnObjForma, -1
        MostrarColorBoton btnObjCont, -1
        cboObjGros.ListIndex = -1
    End If
    llenandoObj = False
    MostrarSep
End Sub

' ---------- Filas de la lista de objetos (nombre + ojo + flechas) ----------

Private Sub LimpiarFilasObj()
    Dim i As Long

    Set filasObj = New Collection        ' suelta los clsObjFila (y sus eventos)
    If fraLstObj Is Nothing Then Exit Sub
    For i = fraLstObj.Controls.Count - 1 To 0 Step -1
        fraLstObj.Controls.Remove fraLstObj.Controls(i).Name
    Next i
End Sub

Private Sub ConstruirFilasObj()
    Dim i As Long
    Dim y As Single
    Dim wl As Single
    Dim f As clsObjFila
    Dim lb As MSForms.Label

    If fraLstObj Is Nothing Then Exit Sub
    LimpiarFilasObj
    If nObjP * ALTO_OBJ > fraLstObj.InsideHeight Then
        fraLstObj.ScrollBars = fmScrollBarsVertical
        fraLstObj.ScrollHeight = nObjP * ALTO_OBJ
    Else
        fraLstObj.ScrollBars = fmScrollBarsNone
    End If
    fraLstObj.ScrollTop = 0
    wl = fraLstObj.InsideWidth - 3 * BTN_OBJ - 2

    For i = 1 To nObjP
        y = (i - 1) * ALTO_OBJ
        Set lb = fraLstObj.Controls.Add("Forms.Label.1", "lblOF" & i, True)
        With lb
            .Left = 0: .Top = y: .Width = wl: .Height = ALTO_OBJ
            .Font.Size = 8
            .TextAlign = fmTextAlignLeft
            .BackStyle = fmBackStyleOpaque
        End With

        Set f = New clsObjFila
        Set f.lblNom = lb
        Set f.btnOjo = NuevoBotonObj("btnOjo" & i, wl, y, SimbOjo(False), "Mostrar / ocultar este objeto (en las 4 vistas)")
        Set f.btnSube = NuevoBotonObj("btnSube" & i, wl + BTN_OBJ, y, SimbSube(), "Subir una capa")
        Set f.btnBaja = NuevoBotonObj("btnBaja" & i, wl + 2 * BTN_OBJ, y, SimbBaja(), "Bajar una capa")
        f.indice = i
        Set f.padre = Me
        filasObj.Add f
    Next i

    PintarFilasObj
End Sub

Private Function SimbOjo(ByVal oculto As Boolean) As String
    If oculto Then SimbOjo = ChrW(&H25CB) Else SimbOjo = ChrW(&H25C9)    ' circulo vacio / ojo
End Function

Private Function SimbSube() As String
    SimbSube = ChrW(&H25B2)
End Function

Private Function SimbBaja() As String
    SimbBaja = ChrW(&H25BC)
End Function

Private Function NuevoBotonObj(ByVal nombre As String, ByVal x As Single, ByVal y As Single, _
                               ByVal cap As String, ByVal tip As String) As MSForms.CommandButton
    Dim b As MSForms.CommandButton

    Set b = fraLstObj.Controls.Add("Forms.CommandButton.1", nombre, True)
    With b
        .Left = x: .Top = y: .Width = BTN_OBJ: .Height = ALTO_OBJ
        .Font.Name = FUENTE_SIMB
        .Font.Size = 8
        .Caption = cap
        .ControlTipText = tip
        .TakeFocusOnClick = False
    End With
    Set NuevoBotonObj = b
End Function

' Repinta nombre, seleccion, ojo y flechas de todas las filas (no crea ni borra controles).
Private Sub PintarFilasObj()
    Dim f As clsObjFila
    Dim i As Long

    If filasObj Is Nothing Then Exit Sub
    If objSelIdx >= 1 And objSelIdx <= nObjP Then
        If Not objMarc(objSelIdx) Then
            Erase objMarc
            objMarc(objSelIdx) = True
        End If
    End If
    For Each f In filasObj
        i = f.indice
        If i >= 1 And i <= nObjP Then
            With f.lblNom
                .Caption = IIf(objMarc(i), " " & ChrW(&H2713) & " ", "     ") & objNom(i) & "  [" & objVis(i) & "/" & objNPat & "]"
                If i = objSelIdx Or objMarc(i) Then
                    .BackColor = RGB(0, 120, 215)
                    .ForeColor = RGB(255, 255, 255)
                ElseIf objMarc(i) Then
                    .BackColor = RGB(204, 228, 247)
                    .ForeColor = RGB(0, 0, 0)
                Else
                    .BackColor = RGB(255, 255, 255)
                    If objOcu(i) Then .ForeColor = RGB(150, 150, 150) Else .ForeColor = RGB(0, 0, 0)
                End If
            End With
            f.btnOjo.Caption = SimbOjo(objOcu(i))
            If objOcu(i) Then
                f.btnOjo.ForeColor = RGB(150, 150, 150)
            Else
                f.btnOjo.ForeColor = RGB(0, 0, 0)
            End If
            If objMarc(i) Then
                f.btnSube.Enabled = (PrimerMarcado() > 1)
                f.btnBaja.Enabled = (UltimoMarcado() < nObjP)
            Else
                f.btnSube.Enabled = (i > 1)
                f.btnBaja.Enabled = (i < nObjP)
            End If
        End If
    Next f
End Sub

' Las llama clsObjFila
Public Sub ObjFilaClick(ByVal i As Long)
    Dim k As Long
    Dim varios As Boolean

    If i < 1 Or i > nObjP Then Exit Sub
    If Not chkObjVarios Is Nothing Then varios = chkObjVarios.Value
    If (GetKeyState(&H11) And &H8000) <> 0 Then varios = True
    If varios Then      ' casilla o Ctrl + clic: marcar / desmarcar
        If objMarc(i) Then
            For k = 1 To nObjP
                If k <> i And objMarc(k) Then
                    objMarc(i) = False
                    If objSelIdx = i Then objSelIdx = k
                    Exit For
                End If
            Next k
        Else
            objMarc(i) = True
            objSelIdx = i
        End If
    Else
        Erase objMarc
        objMarc(i) = True
        objSelIdx = i
    End If
    PintarFilasObj
    MostrarEstiloObj
End Sub

Public Sub ObjFilaOjo(ByVal i As Long)
    Dim k As Long
    Dim ocultar As Boolean

    If i < 1 Or i > nObjP Then Exit Sub
    AsegurarMarca i
    If Not HayBase() Then
        PintarFilasObj
        Exit Sub
    End If
    ocultar = Not objOcu(i)          ' todos quedan igual que el que se toco
    For k = 1 To nObjP
        If objMarc(k) Then objOcu(k) = ocultar
    Next k
    AplicarMarcados 4
    PintarFilasObj
    MostrarEstiloObj
End Sub

' dir = -1: sube en la lista; dir = 1: baja en la lista. Los marcados se mueven juntos.
Public Sub ObjFilaMover(ByVal i As Long, ByVal dir As Long)
    Dim k As Long
    Dim desde As Long, hasta As Long
    Dim selNom As String
    Dim msg As String

    If i < 1 Or i > nObjP Then Exit Sub
    AsegurarMarca i
    ' Si el bloque ya toca el borde, no se mueve ninguno
    If (dir < 0 And PrimerMarcado() = 1) Or (dir > 0 And UltimoMarcado() = nObjP) Then
        PintarFilasObj
        Exit Sub
    End If
    If Not HayBase() Then Exit Sub

    selNom = objNom(i)
    If dir < 0 Then
        desde = 2: hasta = nObjP
    Else
        desde = nObjP - 1: hasta = 1
    End If

    avisos = ""
    On Error GoTo fallo
    GanchoOcupado = True
    ActiveDocument.BeginCommandGroup "Cambiar capa de objetos"
    For k = desde To hasta Step -dir
        If objMarc(k) Then
            ordenOtro = objNom(k + dir)
            If (dir < 0) = OBJP_PRIMERO_ARRIBA Then
                AplicarObjetoPatron objNom(k), 5, 0     ' pasa por delante del vecino
            Else
                AplicarObjetoPatron objNom(k), 6, 0     ' pasa por detras del vecino
            End If
            IntercambiarObj k, k + dir
        End If
    Next k
    ActiveDocument.EndCommandGroup
    GanchoOcupado = False

    For k = 1 To nObjP
        If objNom(k) = selNom Then objSelIdx = k
    Next k
    PintarFilasObj
    MostrarEstiloObj
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    GanchoOcupado = False
    MsgBox "Error: " & msg
End Sub

Private Sub IntercambiarObj(ByVal a As Long, ByVal b As Long)
    Dim s As String
    Dim l As Long
    Dim d As Double
    Dim o As Boolean

    s = objNom(a): objNom(a) = objNom(b): objNom(b) = s
    l = objVis(a): objVis(a) = objVis(b): objVis(b) = l
    l = objUlt(a): objUlt(a) = objUlt(b): objUlt(b) = l
    l = objForma(a): objForma(a) = objForma(b): objForma(b) = l
    l = objCont(a): objCont(a) = objCont(b): objCont(b) = l
    d = objGros(a): objGros(a) = objGros(b): objGros(b) = d
    o = objOcu(a): objOcu(a) = objOcu(b): objOcu(b) = o
    For l = 0 To 5
        d = objBarra(a, l): objBarra(a, l) = objBarra(b, l): objBarra(b, l) = d
    Next l
    d = objPosX(a): objPosX(a) = objPosX(b): objPosX(b) = d
    d = objPosY(a): objPosY(a) = objPosY(b): objPosY(b) = d
    o = objMarc(a): objMarc(a) = objMarc(b): objMarc(b) = o
End Sub

' Reordena h respecto del objeto llamado ordenOtro que este en la misma lista (mismo grupo / PowerClip).
Private Sub OrdenarEnLista(ByVal h As Shape, ByVal lista As Object, ByVal modo As Long)
    Dim x As Shape
    Dim b As Shape

    For Each x In lista
        If StrComp(Trim$(x.Name), ordenOtro, vbTextCompare) = 0 Then
            Set b = x
            Exit For
        End If
    Next x

    On Error Resume Next
    If Not b Is Nothing Then
        If modo = 5 Then h.OrderFrontOf b Else h.OrderBackOf b
        If Err.Number = 0 Then Exit Sub
        Err.Clear
    End If
    ' Sin vecino en el mismo grupo: se mueve un lugar
    If modo = 5 Then h.OrderForwardOne Else h.OrderBackwardOne
End Sub

Private Function HayBase() As Boolean
    HayBase = False
    If Documents.Count = 0 Then Exit Function
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Function
    End If
    HayBase = True
End Function

Private Sub btnObjForma_Click()
    Dim i As Long
    Dim c As Long

    i = ObjSel()
    If i = 0 Then Exit Sub
    If Not HayBase() Then Exit Sub

    c = ElegirColor(objForma(i))
    If c < 0 Then Exit Sub
    For i = 1 To nObjP
        If objMarc(i) Then objForma(i) = c
    Next i
    AplicarMarcados 1
    MostrarEstiloObj
End Sub

Private Sub btnObjCont_Click()
    Dim i As Long
    Dim c As Long

    i = ObjSel()
    If i = 0 Then Exit Sub
    If Not HayBase() Then Exit Sub

    c = ElegirColor(objCont(i))
    If c < 0 Then Exit Sub
    For i = 1 To nObjP
        If objMarc(i) Then
            objCont(i) = c
            If objGros(i) <= 0 Then objGros(i) = GROSOR_DEF_MM
        End If
    Next i
    AplicarMarcados 2
    MostrarEstiloObj
End Sub

Private Sub cboObjGros_Change()
    Dim i As Long
    Dim w As Double

    If llenandoObj Then Exit Sub
    i = ObjSel()
    If i = 0 Then Exit Sub

    w = Val(Replace(cboObjGros.Text, ",", "."))
    If w <= 0 Then Exit Sub
    If Not HayBase() Then Exit Sub

    For i = 1 To nObjP
        If objMarc(i) Then objGros(i) = w
    Next i
    AplicarMarcados 3
End Sub

' Aplica el cambio a TODOS los marcados (un solo Ctrl+Z)
Private Sub AplicarMarcados(ByVal modo As Long)
    Dim k As Long
    Dim valor As Double
    Dim msg As String

    avisos = ""
    On Error GoTo fallo
    GanchoOcupado = True
    ActiveDocument.BeginCommandGroup IIf(modo = 4, "Mostrar / ocultar objetos", "Estilo de objetos")
    For k = 1 To nObjP
        If objMarc(k) Then
            Select Case modo
                Case 1: valor = objForma(k)
                Case 2: valor = objCont(k)
                Case 3: valor = objGros(k)
                Case 4: If objOcu(k) Then valor = 0 Else valor = 1
            End Select
            AplicarObjetoPatron objNom(k), modo, valor
        End If
    Next k
    ActiveDocument.EndCommandGroup
    GanchoOcupado = False
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    GanchoOcupado = False
    MsgBox "Error: " & msg
End Sub

' Si la fila no esta marcada, pasa a ser la unica marcada
Private Sub AsegurarMarca(ByVal i As Long)
    If Not objMarc(i) Then
        Erase objMarc
        objMarc(i) = True
    End If
    objSelIdx = i
End Sub

Private Function PrimerMarcado() As Long
    Dim k As Long
    For k = 1 To nObjP
        If objMarc(k) Then PrimerMarcado = k: Exit Function
    Next k
End Function

Private Function UltimoMarcado() As Long
    Dim k As Long
    For k = nObjP To 1 Step -1
        If objMarc(k) Then UltimoMarcado = k: Exit Function
    Next k
End Function

' modo 1 = forma, 2 = contorno, 3 = grosor. Se aplica al objeto con ese nombre en cada vista.
Private Sub AplicarObjetoPatron(ByVal nombre As String, ByVal modo As Long, ByVal valor As Double)
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    Set res = New Collection
    Set rutas = New Collection
    JuntarPorPrefijo cuerpo, NOM_PATRON & "_", New Collection, res, rutas

    For i = 1 To res.Count
        If EsPatron(res(i).Name) Then AplicarEnPatron res(i), rutas(i), nombre, modo, valor
    Next i
End Sub

Private Sub AplicarEnPatron(ByVal pat As Shape, ByVal ruta As Collection, ByVal nombre As String, _
                            ByVal modo As Long, ByVal valor As Double)
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim entrados As Long

    On Error GoTo mal
    For i = 1 To ruta.Count
        Set o = ruta(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i

    Set d = pat
    If ruta.Count > 0 Then
        Set d = ActiveLayer.FindShape(Name:=pat.Name, Recursive:=True)
        If d Is Nothing Then Set d = pat
    End If

    ' Frente normal, dorso espejado, perfiles aparte
    sepPerfil = False
    ladoPerf = 0
    hayCentro = (ruta.Count > 0)
    If hayCentro Then
        Set o = ruta(ruta.Count)          ' el Chomba_x que contiene al patron
        centroPerf = o.CenterX
    End If
    Select Case UCase$(Mid$(pat.Name, Len(NOM_PATRON) + 1))
        Case "_F": sepFactorX = 1
        Case "_D": sepFactorX = -1
        Case "_PI": sepFactorX = 1: sepPerfil = True
        Case "_PD": sepFactorX = -1: sepPerfil = True
        Case Else: sepFactorX = 0
    End Select
    AplicarEnHijos d, nombre, modo, valor

    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
    Exit Sub

mal:
    avisos = avisos & "No pude cambiar " & nombre & " en " & pat.Name & ": " & Err.Description & vbCrLf
    On Error Resume Next
    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
End Sub

' Aplica el estilo a los objetos con ese nombre dentro de cont (grupo o PowerClip), entrando en los Contenedor_x.
Private Sub AplicarEnHijos(ByVal cont As Shape, ByVal nombre As String, ByVal modo As Long, ByVal valor As Double)
    Dim pc As Object
    Dim entro As Boolean

    If cont.Type = cdrGroupShape Then
        AplicarEnLista cont.Shapes, nombre, modo, valor
        Exit Sub
    End If

    Set pc = Nothing
    On Error Resume Next
    Set pc = cont.PowerClip
    On Error GoTo mal
    If pc Is Nothing Then Exit Sub

    cont.PowerClip.EnterEditMode
    entro = True
    AplicarEnLista ActiveLayer.Shapes, nombre, modo, valor
    cont.PowerClip.LeaveEditMode
    entro = False
    Exit Sub

mal:
    avisos = avisos & "No pude cambiar " & nombre & " en " & cont.Name & ": " & Err.Description & vbCrLf
    On Error Resume Next
    If entro Then cont.PowerClip.LeaveEditMode
End Sub

Private Sub AplicarEnLista(ByVal lista As Object, ByVal nombre As String, ByVal modo As Long, ByVal valor As Double)
    Dim h As Shape
    Dim cola As Collection
    Dim guardaVal As Double
    Dim guardaLado As Double

    Set cola = New Collection
    For Each h In lista
        cola.Add h
    Next h

    ' En los perfiles el reparto se calcula con las posiciones de esa misma vista
    guardaVal = sepVal
    If modo = 7 And sepPerfil And repartirY Then sepVal = DestinoEnVista(nombre, lista, guardaVal)

    For Each h In cola
        If StrComp(Trim$(h.Name), nombre, vbTextCompare) = 0 Then
            If modo = 5 Or modo = 6 Then OrdenarEnLista h, lista, modo Else AplicarModoObj h, modo, valor
        ElseIf EsContenedor(h) Then
            guardaLado = ladoPerf
            ' Izquierdo o derecho segun donde este respecto del centro del perfil (aunque haya uno solo)
            If hayCentro Then
                If h.CenterX < centroPerf Then ladoPerf = -1 Else ladoPerf = 1
            End If
            AplicarEnHijos h, nombre, modo, valor
            ladoPerf = guardaLado
        End If
    Next h

    sepVal = guardaVal
End Sub

Private Sub AplicarModoObj(ByVal h As Shape, ByVal modo As Long, ByVal valor As Double)
    Select Case modo
        Case 1: AplicarColor h, CLng(valor), False
        Case 2: AplicarColor h, CLng(valor), True
        Case 3: GrosorRec h, valor
        Case 4: h.visible = (valor <> 0)
        Case 7: SepararObj h
    End Select
End Sub

'' ---------- Separacion ----------

Private Function LeerSep(ByVal h As Shape, ByVal eje As Long) As Double
    On Error Resume Next
    LeerSep = CDbl(h.Properties("ChombasSep", eje))
End Function

' Componente de cada modo guardado en el objeto (11 a 14). La marca 17 indica formato nuevo;
' si no esta, se toma lo que habia movido la version anterior.
Private Function LeerComp(ByVal h As Shape, ByVal m As Long) As Double
    If m >= 4 Then                      ' mover juntas: 18 = horizontal, 19 = vertical
        LeerComp = LeerSep(h, 14 + m)
    ElseIf LeerSep(h, 17) = 1 Then
        LeerComp = LeerSep(h, 11 + m)
    ElseIf m = 0 Then
        LeerComp = LeerSep(h, 3)
    ElseIf m = 1 Then
        LeerComp = LeerSep(h, 2) - LeerSep(h, 4) * PERF_SUBE
    End If
End Function

' Valor de la barra para cada modo (en separacion se guarda aparte, en 15 y 16)
Private Function LeerBarra(ByVal h As Shape, ByVal m As Long) As Double
    If m >= 2 Then
        LeerBarra = LeerComp(h, m)
    ElseIf LeerSep(h, 17) = 1 Then
        LeerBarra = LeerSep(h, 15 + m)
    ElseIf m = 0 And LeerSep(h, 4) <> 0 Then
        LeerBarra = LeerSep(h, 4)
    Else
        LeerBarra = LeerComp(h, m)
    End If
End Function

' Cambia solo el componente del modo actual y mueve el objeto a la suma de los 4
Private Sub SepararObj(ByVal h As Shape)
    Dim c(0 To 5) As Double
    Dim b(0 To 1) As Double
    Dim m As Long
    Dim abre As Double
    Dim destX As Double
    Dim destY As Double

    For m = 0 To 5
        c(m) = LeerComp(h, m)
    Next m
    b(0) = LeerBarra(h, 0)
    b(1) = LeerBarra(h, 1)

    If sepAccion < 0 Then
        Erase c
        Erase b
    Else
        c(sepAccion) = sepVal
        If sepAccion < 2 Then b(sepAccion) = sepBarra
    End If

    destY = c(1) + c(3) + c(5)
    If sepPerfil Then
        abre = b(0) + c(4)
        If PERFIL_POS_ABRE Then abre = abre + c(2)
        If ladoPerf <> 0 Then destX = abre * ladoPerf Else destX = -abre * sepFactorX
        destY = destY + abre * PERF_SUBE
        EscalarPerfil h, 1 + abre * PERF_LARGO, 1 + abre * PERF_ALTO
    Else
        destX = (c(0) + c(2) + c(4)) * sepFactorX
    End If
    h.Move (destX - LeerSep(h, 1)) / MM_POR_UNIDAD, (destY - LeerSep(h, 2)) / MM_POR_UNIDAD

    h.Properties("ChombasSep", 1) = destX
    h.Properties("ChombasSep", 2) = destY
    For m = 0 To 3
        h.Properties("ChombasSep", 11 + m) = c(m)
    Next m
    h.Properties("ChombasSep", 15) = b(0)
    h.Properties("ChombasSep", 16) = b(1)
    h.Properties("ChombasSep", 17) = 1
    h.Properties("ChombasSep", 18) = c(4)
    h.Properties("ChombasSep", 19) = c(5)
End Sub

' Deja el objeto en la escala pedida respecto del original, sin moverle el centro
Private Sub EscalarPerfil(ByVal h As Shape, ByVal fx As Double, ByVal fy As Double)
    Dim antX As Double
    Dim antY As Double
    Dim cx As Double
    Dim cy As Double

    If fx < 0.5 Then fx = 0.5
    If fy < 0.5 Then fy = 0.5
    antX = LeerSep(h, 5)
    If antX <= 0 Then antX = 1
    antY = LeerSep(h, 6)
    If antY <= 0 Then antY = 1
    If Abs(fx - antX) < 0.000001 And Abs(fy - antY) < 0.000001 Then Exit Sub

    cx = h.CenterX
    cy = h.CenterY
    h.Stretch fx / antX, fy / antY
    h.CenterX = cx
    h.CenterY = cy
    h.Properties("ChombasSep", 5) = fx
    h.Properties("ChombasSep", 6) = fy
End Sub

Private Function ModoActual() As Long
    ' 0/1 = separar parejo H/V, 2/3 = posicion H/V, 4/5 = mover juntas H/V
    If modoPos Then
        ModoActual = IIf(ejeH, 2, 3)
    ElseIf sepModo = 1 Then
        ModoActual = IIf(ejeH, 4, 5)
    Else
        ModoActual = IIf(ejeH, 0, 1)
    End If
End Function

Private Function TextoSep(ByVal mm As Double) As String
    TextoSep = IIf(modoPos, "Posicion ", IIf(sepModo = 1, "Juntas ", "Separacion ")) & IIf(ejeH, "horizontal: ", "vertical: ") & Format(mm, "0.0") & " mm"
End Function

Private Sub MostrarSep()
    Dim k As Long
    Dim mm As Double

    If scrObjSep Is Nothing Or btnObjEje Is Nothing Then Exit Sub
    For k = 1 To nObjP
        If objMarc(k) Then
            mm = objBarra(k, ModoActual())
            Exit For
        End If
    Next k
    If mm > 50 Then mm = 50
    If mm < -50 Then mm = -50

    llenandoObj = True
    btnObjEje.Caption = ChrW(IIf(ejeH, &H2194, &H2195))
    btnObjTipo.Caption = IIf(modoPos, "P", "S")
    btnObjSentido.Enabled = Not modoPos
    scrObjSep.Value = CLng(mm * 2)
    scrObjSep.Enabled = (nObjP > 0)
    lblObjSep.Caption = TextoSep(mm)
    llenandoObj = False
End Sub

' accion: 0 = mover con la barra, 1 = reiniciar el modo actual, 2 = reiniciar todo
Private Sub AplicarSepUI(Optional ByVal accion As Long = 0)
    Dim k As Long
    Dim m As Long
    Dim mm As Double
    Dim reparte As Boolean
    Dim msg As String

    If cargando Or llenandoObj Then Exit Sub
    If Not HayBase() Then Exit Sub

    avisos = ""
    If accion = 0 Then mm = scrObjSep.Value / 2
    sepAccion = ModoActual()
    If accion = 2 Then sepAccion = -1
    reparte = (accion = 0 And Not modoPos And EsReparto())
    repartirY = reparte And Not ejeH
    If repartirY Then pasoY = PasoMarcados() + mm
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup IIf(accion = 0, "Mover objetos", "Reiniciar objetos")
    For k = 1 To nObjP
        If objMarc(k) Or accion = 2 Then
            sepBarra = mm
            sepVal = mm
            If reparte Then sepVal = DestinoIgual(k, mm)
            AplicarObjetoPatron objNom(k), 7, 0
            If accion = 2 Then
                For m = 0 To 5
                    objBarra(k, m) = 0
                Next m
            Else
                objBarra(k, sepAccion) = mm
            End If
        End If
    Next k
    ActiveDocument.EndCommandGroup
    If accion = 0 Then lblObjSep.Caption = TextoSep(mm) Else MostrarSep
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

Private Sub scrObjSep_Scroll()
    Dim inicio As Single

    lblObjSep.Caption = TextoSep(scrObjSep.Value / 2)
    If chkObjVivo Is Nothing Then Exit Sub
    If Not chkObjVivo.Value Then Exit Sub
    ' Deja libre el doble de lo que tardo la ultima actualizacion
    If Timer >= vivoFin And Timer - vivoFin < vivoDura * 2 Then Exit Sub

    inicio = Timer
    AplicarSepUI
    vivoFin = Timer
    vivoDura = vivoFin - inicio
End Sub

Private Sub scrObjSep_Change()
    AplicarSepUI
End Sub

' Lugar del objeto entre los marcados, centrado en 0 (ej. con 3: -1, 0, 1)
Private Function LugarParejo(ByVal k As Long) As Double
    Dim j As Long
    Dim total As Long
    Dim antes As Long
    Dim dif As Double

    For j = 1 To nObjP
        If objMarc(j) Then
            total = total + 1
            If ejeH Then dif = objPosX(j) - objPosX(k) Else dif = objPosY(j) - objPosY(k)
            If dif < 0 Or (dif = 0 And j < k) Then antes = antes + 1
        End If
    Next j
    LugarParejo = antes - (total - 1) / 2
End Function

'' Con dos o mas marcados, salvo que se pida moverlos juntos, se separan en partes iguales
Private Function EsReparto() As Boolean
    Dim j As Long
    Dim total As Long

    For j = 1 To nObjP
        If objMarc(j) Then total = total + 1
    Next j
    EsReparto = (sepModo = 0 And total > 1)
End Function

' Posicion original (mm) del objeto k en el eje elegido
Private Function PosMM(ByVal k As Long) As Double
    If ejeH Then PosMM = objPosX(k) * MM_POR_UNIDAD Else PosMM = objPosY(k) * MM_POR_UNIDAD
End Function

' Distancia media original entre centros de los objetos marcados
Private Function PasoMarcados() As Double
    Dim j As Long
    Dim total As Long
    Dim p As Double, menor As Double, mayor As Double

    For j = 1 To nObjP
        If objMarc(j) Then
            p = PosMM(j)
            If total = 0 Or p < menor Then menor = p
            If total = 0 Or p > mayor Then mayor = p
            total = total + 1
        End If
    Next j
    If total > 1 Then PasoMarcados = (mayor - menor) / (total - 1)
End Function

' Cuanto hay que mover el objeto k para que todos queden a la misma distancia
Private Function DestinoIgual(ByVal k As Long, ByVal extra As Double) As Double
    Dim j As Long
    Dim total As Long
    Dim suma As Double

    For j = 1 To nObjP
        If objMarc(j) Then
            suma = suma + PosMM(j)
            total = total + 1
        End If
    Next j
    If total < 2 Then Exit Function
    DestinoIgual = suma / total + LugarParejo(k) * (PasoMarcados() + extra) - PosMM(k)
End Function

' Igual que DestinoIgual (vertical), pero con los objetos marcados que hay en esta lista
Private Function DestinoEnVista(ByVal nombre As String, ByVal lista As Object, ByVal porDefecto As Double) As Double
    Dim h As Shape
    Dim j As Long
    Dim yo As Long
    Dim total As Long
    Dim antes As Long
    Dim suma As Double
    Dim p(1 To MAX_OBJP) As Double
    Dim cant(1 To MAX_OBJP) As Long

    DestinoEnVista = porDefecto

    For Each h In lista
        For j = 1 To nObjP
            If objMarc(j) Then
                If StrComp(Trim$(h.Name), objNom(j), vbTextCompare) = 0 Then
                    p(j) = p(j) + h.CenterY * MM_POR_UNIDAD - LeerSep(h, 2)
                    cant(j) = cant(j) + 1
                End If
            End If
        Next j
    Next h

    For j = 1 To nObjP
        If cant(j) > 0 Then
            p(j) = p(j) / cant(j)
            suma = suma + p(j)
            total = total + 1
            If StrComp(objNom(j), nombre, vbTextCompare) = 0 Then yo = j
        End If
    Next j
    If yo = 0 Or total < 2 Then Exit Function

    For j = 1 To nObjP
        If cant(j) > 0 Then
            If p(j) < p(yo) Or (p(j) = p(yo) And j < yo) Then antes = antes + 1
        End If
    Next j

    DestinoEnVista = suma / total + (antes - (total - 1) / 2) * pasoY - p(yo)
End Function

Private Sub btnObjEje_Click()
    ejeH = Not ejeH
    MostrarSep
End Sub

Private Sub btnObjTipo_Click()
    modoPos = Not modoPos
    MostrarSep
End Sub

Private Sub btnObjReset_Click()
    AplicarSepUI 1
End Sub

Private Sub btnObjResetTodo_Click()
    AplicarSepUI 2
End Sub

Private Sub btnObjSentido_Click()
    sepModo = 1 - sepModo
    btnObjSentido.Caption = IIf(sepModo = 1, "Mover juntas", "Separar parejo")
    MostrarSep
End Sub

' ---------- Rueda del mouse (pestana Pecho) ----------

Private Sub fraGaleriaP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    zonaRueda = 1
End Sub

Private Sub mpW_MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    zonaRueda = 0
End Sub

' La llama modRueda. delta > 0 = rueda hacia arriba.
Public Sub RuedaMouse(ByVal delta As Long)
    Dim fr As Object
    Dim nuevo As Single
    Dim maxT As Single

    On Error GoTo fin
    If mpW.Value <> 1 Then Exit Sub
    If zonaRueda = 1 Then
        Set fr = Me.Controls("fraGaleriaP")
        If Not fr.visible Then Exit Sub
    Else
        Set fr = Me.Controls("fraObjPatron").Parent
    End If

    maxT = fr.ScrollHeight - fr.InsideHeight
    If maxT <= 0 Then Exit Sub
    nuevo = fr.ScrollTop - Sgn(delta) * 36
    If nuevo < 0 Then nuevo = 0
    If nuevo > maxT Then nuevo = maxT
    fr.ScrollTop = nuevo
fin:
End Sub

Private Sub cboCategoriaP_Change()
    If cargando Then Exit Sub
    CargarGaleria G_PATRON, cboCategoriaP.Value
End Sub

' La llama cada miniatura al hacer clic.
Public Sub ElegirManga(ByVal rel As String)
    If Left$(rel, 2) = "P|" Then rel = Mid$(rel, 3)

    selG(G_PATRON) = rel
    ResaltarTiles G_PATRON
    If cargando Then Exit Sub

    If tipoActual <> "" Then
        If Not UsaCat("Patrones") Then Exit Sub
    End If
    PonerPatron
End Sub

Private Sub UserForm_Terminate()
    QuitarGanchoRueda
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    QuitarGanchoRueda
    Set tilesG(G_MANGA) = New Collection
    Set tilesG(G_PATRON) = New Collection
    Set filasUI = New Collection
    Set filasUIC = New Collection
    Set filasObj = New Collection
End Sub

Private Sub cboLineas_Change()
    If cargando Then Exit Sub
    If cboLineas.ListIndex < 0 Then Exit Sub
    AplicarCantidad
End Sub

Private Sub cboLineas_AfterUpdate()
    AplicarCantidad
End Sub

Private Sub cboLineas_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        AplicarCantidad
    End If
End Sub

Private Sub AplicarCantidad()
    Dim t As String
    Dim x As Double

    If cargando Then Exit Sub
    t = Trim$(cboLineas.Text)
    If t = "" Then Exit Sub

    If t Like "*[!0-9]*" Then
        MsgBox "La cantidad de lineas tiene que ser un numero entero."
        MostrarCantidad
        Exit Sub
    End If

    x = Val(t)
    If x > MAX_LINEAS Then
        MsgBox "El maximo es " & MAX_LINEAS & " lineas."
        MostrarCantidad
        Exit Sub
    End If
    If CLng(x) = nLineas Then Exit Sub

    nLineas = CLng(x)
    PonerLineas
End Sub

Private Sub MostrarCantidad()
    Dim antes As Boolean

    antes = cargando
    cargando = True
    cboLineas.Text = CStr(nLineas)
    cargando = antes
End Sub

Private Sub scrSep_Scroll()
    lblSep.Caption = "Separacion: " & scrSep.Value
End Sub

Private Sub scrSep_Change()
    ActualizarSep
End Sub

Private Sub ActualizarSep()
    Dim msg As String

    If cargando Then Exit Sub
    lblSep.Caption = "Separacion: " & scrSep.Value
    If Documents.Count = 0 Then Exit Sub
    If scrSep.Value = sepG(G_MANGA) Then Exit Sub

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Mover lineas"
    AplicarSeparacion
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

Private Sub scrEsp_Scroll()
    lblEsp.Caption = "Espaciado: " & Format(scrEsp.Value * PASO_ESP_MM, "0.00") & " mm"
End Sub

Private Sub scrEsp_Change()
    ActualizarEsp
End Sub

Private Sub ActualizarEsp()
    If cargando Then Exit Sub
    lblEsp.Caption = "Espaciado: " & Format(scrEsp.Value * PASO_ESP_MM, "0.00") & " mm"
    If Documents.Count = 0 Then Exit Sub
    If scrEsp.Value = espLin Then Exit Sub

    espLin = scrEsp.Value
    If nLineas >= 2 Then PonerLineas Else GuardarEstado
End Sub

' ---------- Color de puno (ContX) y manga (MangX), cada lado por separado ----------
' btnColor1 = puno izquierdo, btnColor1D = puno derecho
' btnColor2 = manga izquierda, btnColor2D = manga derecha

Private Sub CrearBotonesDerecha()
    Set btnColor1D = CrearBotonDer(btnColor1, "btnColor1D")
    Set btnColor2D = CrearBotonDer(btnColor2, "btnColor2D")

    btnColor1.ControlTipText = "Color del pu" & ChrW(241) & "o izquierdo"
    btnColor1D.ControlTipText = "Color del pu" & ChrW(241) & "o derecho"
    btnColor2.ControlTipText = "Color de la manga izquierda"
    btnColor2D.ControlTipText = "Color de la manga derecha"
End Sub

' Acomoda el boton original (Izq) y crea a su lado el de la derecha (Der)
Private Function CrearBotonDer(ByVal izq As Object, ByVal nombre As String) As MSForms.CommandButton
    Dim b As MSForms.CommandButton

    izq.Width = 24
    izq.Caption = "Izq"
    izq.Font.Size = 7

    Set b = izq.Parent.Controls.Add("Forms.CommandButton.1", nombre, True)
    With b
        .Left = izq.Left + izq.Width + 4
        .Top = izq.Top
        .Width = izq.Width
        .Height = izq.Height
        .Caption = "Der"
        .Font.Size = 7
    End With
    Set CrearBotonDer = b
End Function

Private Sub btnColor1_Click()
    CambiarForma True, False
End Sub

Private Sub btnColor1D_Click()
    CambiarForma True, True
End Sub

Private Sub btnColor2_Click()
    CambiarForma False, False
End Sub

Private Sub btnColor2D_Click()
    CambiarForma False, True
End Sub

Private Sub CambiarForma(ByVal esCont As Boolean, ByVal esDer As Boolean)
    Dim c As Long
    Dim actual As Long

    If Documents.Count = 0 Then Exit Sub
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    If esCont Then
        If esDer Then actual = colContD Else actual = colCont
    Else
        If esDer Then actual = colMangD Else actual = colMang
    End If

    c = ElegirColor(actual)
    If c < 0 Then Exit Sub

    If esCont Then
        If esDer Then colContD = c Else colCont = c
    Else
        If esDer Then colMangD = c Else colMang = c
    End If
    MostrarColoresManga
    AplicarFormasUI
End Sub

Private Sub btnQuitar1_Click()
    QuitarForma True
End Sub

Private Sub btnQuitar2_Click()
    QuitarForma False
End Sub

' Quitar color actua sobre los dos lados
Private Sub QuitarForma(ByVal esCont As Boolean)
    If Documents.Count = 0 Then Exit Sub
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    If esCont Then
        colCont = SIN_COLOR
        colContD = SIN_COLOR
    Else
        colMang = SIN_COLOR
        colMangD = SIN_COLOR
    End If
    MostrarColoresManga
    AplicarFormasUI
End Sub

Private Sub MostrarColoresManga()
    PintarBotonManga btnColor1, colCont
    PintarBotonManga btnColor1D, colContD
    PintarBotonManga btnColor2, colMang
    PintarBotonManga btnColor2D, colMangD
End Sub

' Fondo con el color elegido; texto blanco si el color es oscuro
Private Sub PintarBotonManga(b As Object, ByVal col As Long)
    Dim luz As Double

    MostrarColorBoton b, col
    b.ForeColor = &H80000012
    If col >= 0 Then
        luz = 0.299 * (col And &HFF) + 0.587 * ((col \ &H100) And &HFF) + 0.114 * ((col \ &H10000) And &HFF)
        If luz < 128 Then b.ForeColor = RGB(255, 255, 255) Else b.ForeColor = RGB(0, 0, 0)
    End If
End Sub

Private Sub MostrarColorBoton(b As Object, ByVal col As Long)
    If col >= 0 Then
        b.BackColor = col
    Else
        b.BackColor = &H8000000F
    End If
End Sub

Private Sub AplicarFormasUI()
    Dim msg As String

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Color de la manga"
    AplicarFormas
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

' Pinta cada manga con el color de su lado, en todas las vistas.
Private Sub AplicarFormas()
    Dim v As Variant

    For Each v In Lados()
        PintarForma CStr(v)
    Next v
End Sub

' MangLado esta en la plantilla; ContLado esta dentro de su PowerClip.
' ============================================================
' REEMPLAZA la Sub PintarForma completa (la que empieza en
' "Private Sub PintarForma(ByVal lado As String)") por estas dos.
' ============================================================

' MangLado esta en la plantilla; ContLado esta dentro de su PowerClip (o anidado en los perfiles).
Private Sub PintarForma(ByVal lado As String)
    Dim esDer As Boolean
    Dim cMang As Long
    Dim cCont As Long

    If ActivePage.FindShape("BaseActual") Is Nothing Then Exit Sub

    esDer = (Left$(lado, 3) = "Der")
    If InStr("," & CRUZAR_COLOR & ",", "," & lado & ",") > 0 Then esDer = Not esDer
    If esDer Then
        cMang = colMangD: cCont = colContD
    Else
        cMang = colMang: cCont = colCont
    End If

    If cMang <> -1 Then PintarObjetoPorRuta NMarco(lado), cMang
    If cCont <> -1 Then PintarObjetoPorRuta NCont(lado), cCont
End Sub

' Busca el objeto por nombre exacto, abre los PowerClips que lo contienen
' (la ruta se calcula para ESE objeto, sin asumir que Mang es su due o directo) y lo pinta.
Private Sub PintarObjetoPorRuta(ByVal nombre As String, ByVal col As Long)
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim ruta As Collection
    Dim s As Shape
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim idx As Long
    Dim entrados As Long
    Dim paso As String

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    Set res = New Collection
    Set rutas = New Collection
    JuntarPorPrefijo cuerpo, nombre, New Collection, res, rutas
    For i = 1 To res.Count
        If StrComp(Trim$(res(i).Name), nombre, vbTextCompare) = 0 Then
            idx = i
            Exit For
        End If
    Next i
    If idx = 0 Then
        avisos = avisos & "No encontre el objeto " & nombre & " en la plantilla." & vbCrLf
        Exit Sub
    End If
    Set s = res(idx)
    Set ruta = rutas(idx)

    On Error GoTo mal
    paso = "entrar a los PowerClips que contienen a " & nombre
    For i = 1 To ruta.Count
        Set o = ruta(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i

    paso = "pintar " & nombre
    Set d = s
    If ruta.Count > 0 Then
        Set d = ActiveLayer.FindShape(Name:=nombre, Recursive:=True)
        If d Is Nothing Then Set d = s
    End If
    AplicarColor d, col, False

    On Error Resume Next
    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
    Exit Sub

mal:
    avisos = avisos & "No pude pintar " & nombre & " (" & paso & "): " & Err.Description & vbCrLf
    On Error Resume Next
    For i = entrados To 1 Step -1
        Set o = ruta(i)
        o.PowerClip.LeaveEditMode
    Next i
End Sub

Private Function ElegirColor(ByVal inicial As Long) As Long
    ' Selector de Windows con boton Cuentagotas (modCuentagotas). Devuelve -1 si se cancela.
    ElegirColor = ElegirColorConGotero(GetForegroundWindow(), inicial, coloresProp)
End Function

Private Function NormNomC(ByVal n As String) As String
    n = LCase$(Trim$(n))
    n = Replace(n, " ", "")
    n = Replace(n, "_", "")
    n = Replace(n, "-", "")
    NormNomC = n
End Function

' Junta todos los objetos cuyo nombre empieza con "patron" (ya normalizado), buscando dentro de grupos y PowerClips.
Private Sub JuntarPorNombreC(ByVal s As Shape, ByVal patron As String, res As Collection)
    Dim h As Shape
    Dim pc As Object

    If Left$(NormNomC(s.Name), Len(patron)) = patron Then
        res.Add s
        Exit Sub
    End If

    On Error Resume Next
    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            JuntarPorNombreC h, patron, res
        Next h
    End If

    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        For Each h In pc.Shapes
            JuntarPorNombreC h, patron, res
        Next h
    End If
End Sub

' El objeto "perfil detras" lleva el mismo color general que ContCuello (solo existe en los perfiles).
Private Sub PintarPerfilDetrasC()
    Dim cuerpo As Shape
    Dim res As Collection
    Dim s As Shape

    If colContC = -1 Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    Set res = New Collection
    JuntarPorNombreC cuerpo, PREFIJO_PERFIL_DET_C, res
    For Each s In res
        AplicarColor s, colContC, False
    Next s
End Sub

' ---------- Panel desplegable: lista de lineas ----------

Private Sub btnPanelLineas_Click()
    panelAbierto = Not panelAbierto
    MostrarPanel
End Sub

' En el disenador el formulario tiene que estar armado con la lista ABIERTA.
Private Sub GuardarPosiciones()
    Dim c As Object

    nAbajo = 0
    ReDim ctlAbajo(1 To Me.Controls.Count)
    ReDim topAbajo(1 To Me.Controls.Count)

    For Each c In Me.Controls
        If c.Parent.Name = fraItems.Parent.Name Then
            If c.Top >= fraItems.Top + fraItems.Height - 3 Then
                nAbajo = nAbajo + 1
                Set ctlAbajo(nAbajo) = c
                topAbajo(nAbajo) = c.Top
            End If
        End If
    Next c
End Sub

Private Sub MostrarPanel()
    Dim i As Long
    Dim salto As Single

    fraItems.visible = panelAbierto
    If panelAbierto Then
        btnPanelLineas.Caption = "v  Lineas"
        salto = 0
    Else
        btnPanelLineas.Caption = ">  Lineas"
        salto = fraItems.Height
    End If

    For i = 1 To nAbajo
        ctlAbajo(i).Top = topAbajo(i) - salto
    Next i
End Sub

Private Sub LimpiarFilas()
    Dim i As Long

    Set filasUI = New Collection
    For i = fraItems.Controls.Count - 1 To 0 Step -1
        fraItems.Controls.Remove fraItems.Controls(i).Name
    Next i
End Sub

Private Sub ReconstruirPanel()
    Dim i As Long

    If filasUI.Count = nLineas Then
        RefrescarFilas
        Exit Sub
    End If

    LimpiarFilas
    If nLineas > 0 Then AgregarEncabezado
    For i = 1 To nLineas
        AgregarFila i
    Next i

    fraItems.ScrollBars = fmScrollBarsVertical
    fraItems.ScrollHeight = ALTO_FILA * (nLineas + 1) + gap
    fraItems.ScrollTop = 0
    RefrescarFilas
End Sub

Private Sub AgregarTitulo(ByVal nombre As String, ByVal x As Single, ByVal ancho As Single, ByVal texto As String)
    Dim lbl As MSForms.Label

    Set lbl = fraItems.Controls.Add("Forms.Label.1", nombre, True)
    With lbl
        .Left = x
        .Top = 4
        .Width = ancho
        .Height = 14
        .Caption = texto
        .Font.Size = 7
        .Font.Bold = True
        .TextAlign = fmTextAlignCenter
    End With
End Sub

Private Sub AgregarEncabezado()
    AgregarTitulo "hdrContorno", 40, 43, "Contorno"
    AgregarTitulo "hdrForma", 86, 43, "Forma"
    AgregarTitulo "hdrGrosor", 132, 48, "Grosor mm"
End Sub

Private Sub AgregarFila(ByVal i As Long)
    Dim y As Single
    Dim lbl As MSForms.Label
    Dim bC As MSForms.CommandButton
    Dim bF As MSForms.CommandButton
    Dim cG As MSForms.ComboBox
    Dim f As clsFila

    y = ALTO_FILA * i + 2

    Set lbl = fraItems.Controls.Add("Forms.Label.1", "lblL" & i, True)
    With lbl
        .Left = 2
        .Top = y + 4
        .Width = 36
        .Height = 14
        .Caption = "Linea " & i
        .Font.Size = 8
    End With

    Set bC = fraItems.Controls.Add("Forms.CommandButton.1", "btnC" & i, True)
    With bC
        .Left = 40
        .Top = y
        .Width = 28
        .Height = 20
    End With

    Set bF = fraItems.Controls.Add("Forms.CommandButton.1", "btnF" & i, True)
    With bF
        .Left = 86
        .Top = y
        .Width = 28
        .Height = 20
    End With

    Set cG = fraItems.Controls.Add("Forms.ComboBox.1", "cboG" & i, True)
    With cG
        .Left = 132
        .Top = y
        .Width = 48
        .Height = 20
        .Style = fmStyleDropDownList
    End With
    LlenarGrosores cG

    Set f = New clsFila
    Set f.btnXC = CrearQuitar("btnXC" & i, 69, y)
    Set f.btnXF = CrearQuitar("btnXF" & i, 115, y)
    Set f.btnC = bC
    Set f.cboG = cG
    Set f.btnF = bF
    f.indice = i
    Set f.padre = Me
    filasUI.Add f
End Sub

Private Function CrearQuitar(ByVal nombre As String, ByVal x As Single, ByVal y As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton

    Set b = fraItems.Controls.Add("Forms.CommandButton.1", nombre, True)
    With b
        .Left = x
        .Top = y
        .Width = 14
        .Height = 20
        .Caption = "X"
        .Font.Size = 7
        .ControlTipText = "Quitar color (transparente)"
    End With
    Set CrearQuitar = b
End Function

Private Sub LlenarGrosores(cbo As Object)
    Dim v As Variant

    For Each v In Array("0.1", "0.15", "0.2", "0.25", "0.3", "0.4", "0.5", "0.75", "1")
        cbo.AddItem v
    Next v
End Sub

Private Sub SeleccionarGrosor(cbo As Object, ByVal w As Double)
    Dim i As Long

    If w <= 0 Then
        cbo.ListIndex = -1
        Exit Sub
    End If

    For i = 0 To cbo.ListCount - 1
        If Abs(Val(cbo.List(i)) - w) < 0.000001 Then
            cbo.ListIndex = i
            Exit Sub
        End If
    Next i

    cbo.AddItem NumTxt(w)
    cbo.ListIndex = cbo.ListCount - 1
End Sub

Private Sub RefrescarFilas()
    Dim i As Long

    On Error Resume Next
    For i = 1 To filasUI.Count
        PintarBoton fraItems.Controls("btnC" & i), lnCont(i)
        PintarBoton fraItems.Controls("btnF" & i), lnForma(i)
        SeleccionarGrosor fraItems.Controls("cboG" & i), lnGros(i)
    Next i
    On Error GoTo 0
End Sub

Private Sub PintarBoton(b As Object, ByVal col As Long)
    If col >= 0 Then
        b.BackColor = col
        b.Caption = ""
    Else
        b.BackColor = &H8000000F
        b.Font.Size = 7
        If col = SIN_COLOR Then b.Caption = "sin" Else b.Caption = "-"
    End If
End Sub

' tipo 1 = contorno, 2 = forma
Public Sub FilaColor(ByVal idx As Long, ByVal tipo As Long)
    Dim c As Long

    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    If tipo = 1 Then c = ElegirColor(lnCont(idx)) Else c = ElegirColor(lnForma(idx))
    If c < 0 Then Exit Sub

    If tipo = 1 Then lnCont(idx) = c Else lnForma(idx) = c
    RefrescarFilas
    AplicarEstiloUI "Color de la linea"
End Sub

Public Sub FilaGrosor(ByVal idx As Long, ByVal texto As String)
    Dim w As Double

    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    w = Val(Replace(texto, ",", "."))
    If w <= 0 Then Exit Sub
    If w = lnGros(idx) Then Exit Sub

    lnGros(idx) = w
    AplicarEstiloUI "Grosor de la linea"
End Sub

Public Sub FilaQuitar(ByVal idx As Long, ByVal tipo As Long)
    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    If tipo = 1 Then lnCont(idx) = SIN_COLOR Else lnForma(idx) = SIN_COLOR
    RefrescarFilas
    AplicarEstiloUI "Quitar color de la linea"
End Sub

Private Sub AplicarEstiloUI(ByVal titulo As String)
    Dim msg As String

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup titulo
    AplicarEstilo
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

' contorno,grosor,forma;contorno,grosor,forma;...
Private Function EstiloTxt() As String
    Dim i As Long
    Dim r As String

    For i = 1 To MAX_LINEAS
        If i > 1 Then r = r & ";"
        r = r & lnCont(i) & "," & NumTxt(lnGros(i)) & "," & lnForma(i)
    Next i
    EstiloTxt = r
End Function

Private Sub CargarEstiloLineas(ByVal txt As String)
    Dim a() As String
    Dim b() As String
    Dim i As Long

    a = Split(txt, ";")
    For i = 0 To UBound(a)
        If i + 1 > MAX_LINEAS Then Exit For
        b = Split(a(i), ",")
        If UBound(b) >= 2 Then
            lnCont(i + 1) = CLng(Val(b(0)))
            lnGros(i + 1) = Val(b(1))
            lnForma(i + 1) = CLng(Val(b(2)))
        End If
    Next i
End Sub

' ---------- Cuello, capucha y centro ----------

Private Sub PonerComponente(CARPETA As String, nombre As String, archivo As String)
    Dim cuerpo As Shape
    Dim pieza As Shape
    Dim msg As String

    If Documents.Count = 0 Then Exit Sub

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Cambiar " & nombre

    BorrarPieza nombre
    Set pieza = ImportarPieza(CARPETA, archivo, nombre, cuerpo)

    ActiveDocument.EndCommandGroup
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error con " & nombre & ": " & msg
End Sub

' ---------- Patron del pecho ----------

Private Sub PonerPatron()
    Dim cuerpo As Shape
    Dim chomba As Shape
    Dim msg As String
    Dim v As Variant
    Dim hay As Long

    If Documents.Count = 0 Then Exit Sub

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    avisos = ""

    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Cambiar patron"

    For Each v In Split(VISTAS_PATRON, ",")
        Set chomba = Buscar(cuerpo, NOM_CHOMBA & v)
        If Not chomba Is Nothing Then hay = hay + 1
    Next v

    ' Antes de poner el nuevo, se borran TODOS los patrones que haya cargados (esten donde esten)
    BorrarPatronesViejos cuerpo

    If hay = 0 Then
        avisos = "No encontre contenedores " & NOM_CHOMBA & "_F, " & NOM_CHOMBA & "_D, " & _
                 NOM_CHOMBA & "_PI, " & NOM_CHOMBA & "_PD en la plantilla."
    ElseIf selG(G_PATRON) <> "(Ninguno)" And selG(G_PATRON) <> "" Then
        InsertarPatron cuerpo
        ' El fondo de Contenedor_I toma el color que tiene el pecho en este momento
        PintarContenedorIPatron
    End If

    GuardarEstado
    ActiveDocument.EndCommandGroup

    RefrescarObjetosPatron
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error con el patron: " & msg
End Sub

' Pinta el fondo de TODOS los "Contenedor_I" (en F, D, PI, PD, esten donde esten, incluso anidados)
' con el color del pecho. Busca en toda la plantilla y abre los PowerClips que haga falta.
Private Sub PintarContenedorIPatron()
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long

    If colPecho = -1 Then Exit Sub
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    Set res = New Collection
    Set rutas = New Collection
    JuntarPorPrefijo cuerpo, "Contenedor_I", New Collection, res, rutas
    For i = 1 To res.Count
        If StrComp(Trim$(res(i).Name), "Contenedor_I", vbTextCompare) = 0 Then
            PintarConRutaC res(i), rutas(i), colPecho
        End If
    Next i
End Sub

' Borra todos los Patron_F / Patron_D / Patron_PI / Patron_PD de la plantilla, incluso los que estan
' dentro de PowerClips anidados o repetidos. Repite hasta que no quede ninguno (o no se pueda borrar mas).
Private Sub BorrarPatronesViejos(ByVal cuerpo As Shape)
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long
    Dim idx As Long
    Dim vuelta As Long
    Dim BASE As Shape

    ' Cada vuelta vuelve a buscar todo desde cero y borra UN solo patron: asi no se usan
    ' referencias que quedaron viejas despues de borrar o de entrar/salir de un PowerClip.
    For vuelta = 1 To 40
        Set BASE = ActivePage.FindShape("BaseActual")
        If BASE Is Nothing Then Exit Sub

        Set res = New Collection
        Set rutas = New Collection
        JuntarPorPrefijo BASE, NOM_PATRON & "_", New Collection, res, rutas

        idx = 0
        For i = 1 To res.Count
            If EsPatron(Trim$(res(i).Name)) Then
                idx = i
                Exit For
            End If
        Next i

        If idx = 0 Then Exit Sub
        If Not BorrarUnPatron(res(idx), rutas(idx)) Then
            avisos = avisos & "No pude borrar el patron anterior." & vbCrLf
            Exit Sub
        End If
    Next vuelta
End Sub

Private Function BorrarUnPatron(ByVal s As Shape, ByVal rt As Collection) As Boolean
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim entrados As Long
    Dim nombre As String
    Dim pc As Object

    BorrarUnPatron = False
    nombre = s.Name

    If rt.Count = 0 Then
        On Error GoTo malDirecto
        s.Delete
        BorrarUnPatron = True
        Exit Function
    End If

    On Error GoTo mal
    For i = 1 To rt.Count
        Set o = rt(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i

    Set d = ActiveLayer.FindShape(Name:=nombre, Recursive:=True)
    If Not d Is Nothing Then
        d.Delete
        BorrarUnPatron = True
    End If

    SalirDeRuta rt, entrados
    Exit Function

malDirecto:
    avisos = avisos & "No pude borrar " & nombre & ": " & Err.Description & vbCrLf
    Exit Function

mal:
    avisos = avisos & "No pude borrar " & nombre & ": " & Err.Description & vbCrLf
    SalirDeRuta rt, entrados
End Function

' Sale de los PowerClips abiertos (de adentro hacia afuera) sin fallar si alguno ya no existe.
Private Sub SalirDeRuta(ByVal rt As Collection, ByVal entrados As Long)
    Dim i As Long
    Dim o As Shape
    Dim pc As Object

    For i = entrados To 1 Step -1
        Set o = Nothing
        Set pc = Nothing
        On Error Resume Next
        Set o = rt(i)
        If Not o Is Nothing Then Set pc = o.PowerClip
        If Not pc Is Nothing Then pc.LeaveEditMode
        On Error GoTo 0
    Next i
End Sub

Private Sub InsertarPatron(ByVal cuerpo As Shape)
    Dim piezas As New Collection
    Dim s As Shape
    Dim puestos As Long

    ActiveLayer.Import ruta & "Patrones\" & selG(G_PATRON)

    If ActiveSelection.Shapes.Count = 1 Then
        Set s = ActiveSelection.Shapes(1)
        If s.Type = cdrGroupShape And Not EsPatron(s.Name) Then
            ActiveSelection.Ungroup
        End If
    End If

    For Each s In ActiveSelection.Shapes
        piezas.Add s
    Next s

    For Each s In piezas
        If EsPatron(s.Name) Then
            If MeterPatron(s, cuerpo) Then puestos = puestos + 1
        ElseIf s.Name = "Ancla" Or s.Name = "Icono" Then
            s.Delete
        Else
            avisos = avisos & "Quedo en la hoja un objeto que no es un patron: " & s.Name & vbCrLf
        End If
    Next s

    If puestos = 0 Then
        avisos = avisos & "El archivo no tiene objetos " & NOM_PATRON & "_F, " & NOM_PATRON & "_D, " & _
                 NOM_PATRON & "_PI ni " & NOM_PATRON & "_PD." & vbCrLf
    End If
End Sub

Private Function EsPatron(ByVal nombre As String) As Boolean
    Dim v As Variant

    For Each v In Split(VISTAS_PATRON, ",")
        If nombre = NOM_PATRON & v Then
            EsPatron = True
            Exit Function
        End If
    Next v
End Function

Private Function MeterPatron(ByVal s As Shape, ByVal cuerpo As Shape) As Boolean
    Dim chomba As Shape
    Dim vista As String
    Dim nombre As String

    nombre = s.Name
    vista = Mid$(nombre, Len(NOM_PATRON) + 1)
    Set chomba = Buscar(cuerpo, NOM_CHOMBA & vista)
    If chomba Is Nothing Then
        avisos = avisos & "No encontre " & NOM_CHOMBA & vista & " en la plantilla." & vbCrLf
        s.Delete
        Exit Function
    End If

    On Error GoTo mal
    s.AddToPowerClip chomba
    AlFondo chomba, nombre
    MeterPatron = True
    Exit Function

mal:
    avisos = avisos & "Error al colocar el patron en " & NOM_CHOMBA & vista & ": " & Err.Description & vbCrLf
End Function

Private Sub AlFondo(ByVal chomba As Shape, ByVal nombre As String)
    Dim p As Shape

    chomba.PowerClip.EnterEditMode
    Set p = ActiveLayer.FindShape(Name:=nombre, Recursive:=True)
    If Not p Is Nothing Then p.OrderToBack
    chomba.PowerClip.LeaveEditMode
End Sub

' ---------- Voltear el patron colocado (en las 4 vistas) ----------

Private Sub CrearBotonesVoltear(ByVal padre As Object, ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim wb As Single

    wb = (w - 6) / 2
    Set btnVoltearH = padre.Controls.Add("Forms.CommandButton.1", "btnVoltearH", True)
    With btnVoltearH
        .Left = x: .Top = y: .Width = wb: .Height = 22
        .Caption = "Voltear horizontal"
        .ControlTipText = "Espeja el patron de izquierda a derecha"
        .TakeFocusOnClick = False
    End With
    Set btnVoltearV = padre.Controls.Add("Forms.CommandButton.1", "btnVoltearV", True)
    With btnVoltearV
        .Left = x + wb + 6: .Top = y: .Width = wb: .Height = 22
        .Caption = "Voltear vertical"
        .ControlTipText = "Espeja el patron de arriba hacia abajo"
        .TakeFocusOnClick = False
    End With
End Sub

Private Sub btnVoltearH_Click()
    VoltearPatron cdrFlipHorizontal
End Sub

Private Sub btnVoltearV_Click()
    VoltearPatron cdrFlipVertical
End Sub

Private Sub VoltearPatron(ByVal eje As cdrFlipAxes)
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long
    Dim n As Long
    Dim msg As String

    If Not HayBase() Then Exit Sub
    Set cuerpo = ActivePage.FindShape("BaseActual")

    avisos = ""
    On Error GoTo fallo
    GanchoOcupado = True
    ActiveDocument.BeginCommandGroup "Voltear patron"

    Set res = New Collection
    Set rutas = New Collection
    JuntarPorPrefijo cuerpo, NOM_PATRON & "_", New Collection, res, rutas
    For i = 1 To res.Count
        If EsPatron(res(i).Name) Then
            n = n + 1
            VoltearUno res(i), rutas(i), eje
        End If
    Next i

    ActiveDocument.EndCommandGroup
    GanchoOcupado = False
    RefrescarObjetosPatron
    If n = 0 Then avisos = "No hay ningun patron colocado."
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    GanchoOcupado = False
    MsgBox "Error al voltear: " & msg
End Sub

Private Sub VoltearUno(ByVal pat As Shape, ByVal ruta As Collection, ByVal eje As cdrFlipAxes)
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim entrados As Long
    Dim cx As Double
    Dim cy As Double

    On Error GoTo mal
    For i = 1 To ruta.Count
        Set o = ruta(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i

    Set d = pat
    If ruta.Count > 0 Then
        Set d = ActiveLayer.FindShape(Name:=pat.Name, Recursive:=True)
        If d Is Nothing Then Set d = pat
    End If

    ' Se quita la separacion, se voltea y se vuelve a poner: asi los ajustes
    ' de separacion / posicion se conservan y el boton de reiniciar sigue andando
    CorrerAjustes d, -1
    cx = d.CenterX
    cy = d.CenterY
    d.Flip eje
    d.CenterX = cx
    d.CenterY = cy
    CorrerAjustes d, 1

    SalirDeRuta ruta, entrados
    Exit Sub

mal:
    avisos = avisos & "No pude voltear " & pat.Name & ": " & Err.Description & vbCrLf
    SalirDeRuta ruta, entrados
End Sub

' Mueve cada objeto del patron lo que tiene guardado de separacion (signo -1 = quitar, 1 = reponer)
Private Sub CorrerAjustes(ByVal cont As Shape, ByVal signo As Long)
    Dim pc As Object
    Dim h As Shape

    If cont.Type = cdrGroupShape Then
        For Each h In cont.Shapes
            CorrerUno h, signo
        Next h
        Exit Sub
    End If

    On Error Resume Next
    Set pc = cont.PowerClip
    On Error GoTo 0
    If pc Is Nothing Then Exit Sub

    pc.EnterEditMode
    For Each h In ActiveLayer.Shapes
        CorrerUno h, signo
    Next h
    pc.LeaveEditMode
End Sub

Private Sub CorrerUno(ByVal h As Shape, ByVal signo As Long)
    Dim dx As Double
    Dim dy As Double

    If EsContenedor(h) Then
        CorrerAjustes h, signo
        Exit Sub
    End If
    dx = LeerSep(h, 1)
    dy = LeerSep(h, 2)
    If dx <> 0 Or dy <> 0 Then h.Move signo * dx / MM_POR_UNIDAD, signo * dy / MM_POR_UNIDAD
End Sub

' ---------- Lineas de las mangas: MangLado > ContLado > LineaLado ----------

Private Sub PonerLineas()
    Dim cuerpo As Shape
    Dim msg As String

    If Documents.Count = 0 Then Exit Sub

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Lineas de manga"

    Reconstruir
    ReconstruirPanel
    GuardarEstado

    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error con las lineas: " & msg
End Sub

Private Sub Reconstruir()
    Dim v As Variant
    Dim falta As Boolean

    If nLineas > 0 Then
        For Each v In Lados()
            If FaltaBase(CStr(v)) Then falta = True
        Next v
        If falta Then ImportarLineas
    End If

    For Each v In Lados()
        If nLineas > 0 Or Not FaltaBase(CStr(v)) Then AjustarLado CStr(v)
    Next v
End Sub

Private Function FaltaBase(lado As String) As Boolean
    Dim mang As Shape
    Dim cont As Shape

    FaltaBase = False
    Set mang = BuscarMang(lado)
    If mang Is Nothing Then Exit Function
    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then Exit Function
    FaltaBase = (Buscar(cont, NBase(lado)) Is Nothing)
End Function

Private Function esLinea(ByVal nombre As String) As Boolean
    Dim v As Variant

    For Each v In Split(VISTAS_MANGA & ",Izq,Der", ",")
        If nombre = NOM_LINEA & v Then
            esLinea = True
            Exit Function
        End If
    Next v
End Function

Private Sub ImportarLineas()
    Dim piezas As New Collection
    Dim s As Shape
    Dim archivo As String
    Dim lado As String

    hayOri = False
    archivo = ruta & ARCHIVO_LINEA
    ' Buzo / campera usa su propio objeto; si todavia no existe, sigue con el de chomba
    If tipoActual = "Buzo" Then
        If Len(dir(ruta & ARCHIVO_LINEA_BUZO)) > 0 Then archivo = ruta & ARCHIVO_LINEA_BUZO
    End If
    If Len(dir(archivo)) = 0 Then
        avisos = avisos & "No encontre " & archivo & vbCrLf
        Exit Sub
    End If

    ActiveLayer.Import archivo

    If ActiveSelection.Shapes.Count = 1 Then
        Set s = ActiveSelection.Shapes(1)
        If s.Type = cdrGroupShape And Not esLinea(s.Name) Then
            ActiveSelection.Ungroup
        End If
    End If

    For Each s In ActiveSelection.Shapes
        piezas.Add s
    Next s

    For Each s In piezas
        If esLinea(s.Name) Then
            lado = Mid$(s.Name, Len(NOM_LINEA) + 1)
            If FaltaBase(lado) Then
                If Not hayOri Then LeerOriginal s
                Colocar s, lado
                MoverSep lado, sepG(G_MANGA)
            Else
                s.Delete
            End If
        ElseIf s.Name = "Ancla" Or s.Name = "Icono" Then
            s.Delete
        Else
            avisos = avisos & "Quedo en la hoja un objeto que no es una linea: " & s.Name & vbCrLf
        End If
    Next s
End Sub

Private Sub Colocar(ByVal s As Shape, lado As String)
    Dim mang As Shape
    Dim cont As Shape
    Dim d As Shape
    Dim tmp As Shape

    Set mang = BuscarMang(lado)
    If mang Is Nothing Then
        s.Delete
        avisos = avisos & "No encontre el objeto " & NMarco(lado) & " en la plantilla." & vbCrLf
        Exit Sub
    End If

    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then
        s.Delete
        avisos = avisos & "No encontre " & NCont(lado) & " dentro de " & NMarco(lado) & "." & vbCrLf
        Exit Sub
    End If

    s.AddToPowerClip mang

    On Error GoTo mal
    mang.PowerClip.EnterEditMode

    Set d = s
    Set tmp = ActiveLayer.FindShape(Name:=NBase(lado), Recursive:=True)
    If Not tmp Is Nothing Then Set d = tmp

    Set tmp = ActiveLayer.FindShape(Name:=NCont(lado), Recursive:=True)
    If Not tmp Is Nothing Then Set cont = tmp

    d.AddToPowerClip cont
    If cont.PowerClip Is Nothing Then
        avisos = avisos & NCont(lado) & " no quedo como PowerClip: la linea no entro." & vbCrLf
    End If
    mang.PowerClip.LeaveEditMode
    On Error GoTo 0
    Exit Sub

mal:
    avisos = avisos & "Error al colocar " & NBase(lado) & ": " & Err.Description & vbCrLf
    On Error Resume Next
    mang.PowerClip.LeaveEditMode
    On Error GoTo 0
End Sub

' ---------- Separacion ----------

Private Sub AplicarSeparacion()
    Dim v As Variant
    Dim delta As Double

    delta = scrSep.Value - sepG(G_MANGA)
    If delta = 0 Then Exit Sub

    For Each v In Lados()
        MoverSep CStr(v), delta
    Next v

    sepG(G_MANGA) = scrSep.Value
End Sub

Private Sub MoverSep(lado As String, ByVal unidades As Double)
    If unidades = 0 Then Exit Sub
    MoverLineas lado, unidades * paso
End Sub

' Mueve las lineas "dist" perpendicular a si mismas, igual en todas las vistas.
Private Sub MoverLineas(lado As String, ByVal dist As Double)
    Dim mang As Shape
    Dim cont As Shape
    Dim s As Shape
    Dim dx As Double
    Dim dy As Double

    Set mang = BuscarMang(lado)
    If mang Is Nothing Then Exit Sub
    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then Exit Sub
    If Buscar(cont, NBase(lado)) Is Nothing Then Exit Sub

    On Error GoTo falla
    If Entrar(mang, cont) Then
        For Each s In ListarLineas(lado)
            VectorLinea lado, dist, ANGULO, s, dx, dy
            s.Move dx, dy
        Next s
    End If
    Salir mang, cont
    Exit Sub

falla:
    avisos = avisos & "Error en MoverLineas (" & lado & "): " & Err.Description & vbCrLf
    Salir mang, cont
End Sub

' ---------- Cantidad y espaciado ----------

Private Sub AjustarLado(lado As String)
    Dim mang As Shape
    Dim cont As Shape
    Dim s As Shape
    Dim c As Shape
    Dim lin1 As Shape
    Dim k As Long
    Dim dx As Double
    Dim dy As Double

    Set mang = BuscarMang(lado)
    If mang Is Nothing Then
        avisos = avisos & "No encontre el objeto " & NMarco(lado) & " en la plantilla." & vbCrLf
        Exit Sub
    End If
    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then
        avisos = avisos & "No encontre " & NCont(lado) & " dentro de " & NMarco(lado) & "." & vbCrLf
        Exit Sub
    End If

    On Error GoTo falla
    If Entrar(mang, cont) Then
        Set lin1 = Nothing
        For Each s In ListarLineas(lado)
            If s.Name = NBase(lado) Then
                Set lin1 = s
            Else
                s.Delete
            End If
        Next s

        If Not lin1 Is Nothing Then
            ' Espaciado perpendicular a la linea, igual en todas las vistas
            VectorLinea lado, espLin * PASO_ESP_MM / MM_POR_UNIDAD, ANGULO_LINEAS, lin1, dx, dy
            If Not hayOri Then LeerOriginal lin1
            CompletarFilas
            If nLineas = 0 Then
                lin1.Delete
            Else
                For k = 2 To nLineas
                    Set c = lin1.Duplicate(dx * (k - 1), dy * (k - 1))
                    c.Name = NBase(lado) & "_" & k
                Next k
            End If
        End If

        EstiloLineas lado
    End If
    Salir mang, cont
    Exit Sub

falla:
    avisos = avisos & "Error en AjustarLado (" & lado & "): " & Err.Description & vbCrLf
    Salir mang, cont
End Sub

' ---------- Estilo original de la linea ----------

Private Function Hoja(ByVal s As Shape) As Shape
    Dim c As Shape

    If s.Type <> cdrGroupShape Then
        Set Hoja = s
        Exit Function
    End If
    For Each c In s.Shapes
        Set Hoja = Hoja(c)
        If Not Hoja Is Nothing Then Exit Function
    Next c
End Function

Private Sub LeerEstilo(ByVal s As Shape, cont As Long, forma As Long, gros As Double, _
                       contCMYK As String, formaCMYK As String)
    Dim h As Shape

    cont = -1
    forma = -1
    gros = -1
    contCMYK = ""
    formaCMYK = ""

    On Error Resume Next
    Set h = Hoja(s)
    If h Is Nothing Then Exit Sub

    If h.Outline.Type = cdrNoOutline Then
        cont = SIN_COLOR
    Else
        cont = ColorRGB(h.Outline.Color, contCMYK)
        gros = Round(h.Outline.Width * MM_POR_UNIDAD, 3)
    End If

    If h.Fill.Type = cdrNoFill Then
        forma = SIN_COLOR
    ElseIf h.Fill.Type = cdrUniformFill Then
        forma = ColorRGB(h.Fill.UniformColor, formaCMYK)
    End If
End Sub

Private Function ColorRGB(ByVal origen As Color, cmyk As String) As Long
    Dim c As Color

    If origen.Type = cdrColorCMYK Then
        cmyk = origen.CMYKCyan & "," & origen.CMYKMagenta & "," & _
               origen.CMYKYellow & "," & origen.CMYKBlack
    End If

    Set c = CreateColor
    c.CopyAssign origen
    c.ConvertToRGB
    ColorRGB = RGB(c.RGBRed, c.RGBGreen, c.RGBBlue)
End Function

Private Sub LeerOriginal(ByVal s As Shape)
    LeerEstilo s, oriCont, oriForma, oriGros, oriContCMYK, oriFormaCMYK
    hayOri = True
End Sub

Private Sub CompletarFilas()
    Dim k As Long

    For k = 1 To nLineas
        If lnCont(k) = -1 Then lnCont(k) = oriCont
        If lnForma(k) = -1 Then lnForma(k) = oriForma
        If lnGros(k) <= 0 Then lnGros(k) = oriGros
    Next k
End Sub

Private Sub LeerFilasDelDocumento()
    Dim mang As Shape
    Dim cont As Shape
    Dim s As Shape
    Dim k As Long
    Dim c As Long
    Dim f As Long
    Dim g As Double
    Dim x1 As String
    Dim x2 As String
    Dim faltan As Boolean
    Dim lado As String

    If nLineas = 0 Or Documents.Count = 0 Then Exit Sub
    For k = 1 To nLineas
        If lnCont(k) = -1 Or lnForma(k) = -1 Or lnGros(k) <= 0 Then faltan = True
    Next k
    If Not faltan Then Exit Sub

    lado = CStr(Lados()(0))
    Set mang = BuscarMang(lado)
    If mang Is Nothing Then Exit Sub
    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then Exit Sub

    If Entrar(mang, cont) Then
        For Each s In ListarLineas(lado)
            k = NumLinea(s.Name, lado)
            If k >= 1 And k <= MAX_LINEAS Then
                If k = 1 And Not hayOri Then LeerOriginal s
                LeerEstilo s, c, f, g, x1, x2
                If lnCont(k) = -1 Then lnCont(k) = c
                If lnForma(k) = -1 Then lnForma(k) = f
                If lnGros(k) <= 0 Then lnGros(k) = g
            End If
        Next s
    End If
    Salir mang, cont
End Sub

Private Function ListarLineas(lado As String) As Collection
    Dim r As New Collection
    Dim s As Shape
    Dim pre As String

    pre = NBase(lado)
    For Each s In ActiveLayer.Shapes
        If Left$(s.Name, Len(pre)) = pre Then r.Add s
    Next s
    Set ListarLineas = r
End Function

Private Function NumLinea(ByVal nombre As String, lado As String) As Long
    If nombre = NBase(lado) Then
        NumLinea = 1
    Else
        NumLinea = CLng(Val(Mid$(nombre, Len(NBase(lado)) + 2)))
    End If
End Function

Private Function EstiloLineas(lado As String) As Long
    Dim s As Shape
    Dim k As Long
    Dim n As Long

    n = 0
    For Each s In ListarLineas(lado)
        k = NumLinea(s.Name, lado)
        If k >= 1 And k <= MAX_LINEAS Then
            If lnCont(k) <> -1 Then AplicarColor s, lnCont(k), True, True
            If lnForma(k) <> -1 Then AplicarColor s, lnForma(k), False, True
            If lnGros(k) > 0 Then GrosorRec s, lnGros(k)
        End If
        n = n + 1
    Next s
    EstiloLineas = n
End Function

Private Function AplicarEstilo() As Long
    Dim v As Variant

    For Each v In Lados()
        AplicarEstilo = AplicarEstilo + EstiloLado(CStr(v))
    Next v
End Function

Private Function EstiloLado(lado As String) As Long
    Dim mang As Shape
    Dim cont As Shape

    EstiloLado = 0
    Set mang = BuscarMang(lado)
    If mang Is Nothing Then Exit Function
    Set cont = Buscar(mang, NCont(lado))
    If cont Is Nothing Then Exit Function

    If Entrar(mang, cont) Then EstiloLado = EstiloLineas(lado)
    Salir mang, cont
End Function

Private Sub AplicarColor(ByVal s As Shape, ByVal col As Long, ByVal contorno As Boolean, _
                         Optional ByVal esLinea As Boolean = False, Optional ByVal zona As Long = 0)
    Dim cmyk As String
    Dim vOC As Long
    Dim vOF As Long
    Dim vOCK As String
    Dim vOFK As String

    If zona = 1 Then
        vOC = oriContC: vOF = oriFormaC: vOCK = oriContCMYKC: vOFK = oriFormaCMYKC
    Else
        vOC = oriCont: vOF = oriForma: vOCK = oriContCMYK: vOFK = oriFormaCMYK
    End If

    If esLinea Then
        If contorno Then
            If col = vOC Then cmyk = vOCK
        Else
            If col = vOF Then cmyk = vOFK
        End If
    End If

    If col = SIN_COLOR Then
        QuitarRec s, contorno
    ElseIf cmyk <> "" Then
        CMYKRec s, cmyk, contorno
    ElseIf col >= 0 Then
        PintarRec s, col And &HFF, (col \ &H100) And &HFF, (col \ &H10000) And &HFF, contorno
    End If
End Sub

Private Sub PintarRec(ByVal s As Shape, ByVal rojo As Long, ByVal verde As Long, _
                      ByVal azul As Long, ByVal contorno As Boolean)
    Dim c As Shape

    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            PintarRec c, rojo, verde, azul, contorno
        Next c
    ElseIf contorno Then
        If s.Outline.Type = cdrNoOutline Then s.Outline.Width = GROSOR_DEF_MM / MM_POR_UNIDAD
        s.Outline.Color.RGBAssign rojo, verde, azul
    Else
        s.Fill.ApplyUniformFill CreateRGBColor(rojo, verde, azul)
    End If
End Sub

Private Sub CMYKRec(ByVal s As Shape, ByVal cmyk As String, ByVal contorno As Boolean)
    Dim c As Shape
    Dim v() As String

    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            CMYKRec c, cmyk, contorno
        Next c
        Exit Sub
    End If

    v = Split(cmyk, ",")
    If contorno Then
        If s.Outline.Type = cdrNoOutline Then s.Outline.Width = GROSOR_DEF_MM / MM_POR_UNIDAD
        s.Outline.Color.CMYKAssign CLng(v(0)), CLng(v(1)), CLng(v(2)), CLng(v(3))
    Else
        s.Fill.ApplyUniformFill CreateCMYKColor(CLng(v(0)), CLng(v(1)), CLng(v(2)), CLng(v(3)))
    End If
End Sub

Private Sub QuitarRec(ByVal s As Shape, ByVal contorno As Boolean)
    Dim c As Shape

    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            QuitarRec c, contorno
        Next c
    ElseIf contorno Then
        s.Outline.SetNoOutline
    Else
        s.Fill.ApplyNoFill
    End If
End Sub

Private Sub GrosorRec(ByVal s As Shape, ByVal w As Double)
    Dim c As Shape

    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            GrosorRec c, w
        Next c
    Else
        On Error Resume Next
        If s.Outline.Type <> cdrNoOutline Then s.Outline.Width = w / MM_POR_UNIDAD
        On Error GoTo 0
    End If
End Sub

' ---------- Entrar y salir de los dos PowerClips ----------

Private Function Entrar(mang As Shape, cont As Shape) As Boolean
    Entrar = False
    On Error GoTo mal
    mang.PowerClip.EnterEditMode
    cont.PowerClip.EnterEditMode
    Entrar = True
    Exit Function

mal:
    avisos = avisos & "No pude entrar al PowerClip: " & Err.Description & vbCrLf
End Function

Private Sub Salir(mang As Shape, cont As Shape)
    On Error Resume Next
    cont.PowerClip.LeaveEditMode
    mang.PowerClip.LeaveEditMode
    On Error GoTo 0
End Sub

' ---------- Busquedas ----------

Private Function BuscarMang(lado As String) As Shape
    Dim cuerpo As Shape

    Set BuscarMang = Nothing
    If Documents.Count = 0 Then Exit Function
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Function
    Set BuscarMang = Buscar(cuerpo, NMarco(lado))
End Function

Private Function Buscar(ByVal s As Shape, nombre As String) As Shape
    Dim h As Shape
    Dim r As Shape
    Dim pc As Object

    Set Buscar = Nothing

    If StrComp(Trim$(s.Name), Trim$(nombre), vbTextCompare) = 0 Then
        Set Buscar = s
        Exit Function
    End If

    On Error Resume Next

    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            Set r = Nothing
            Set r = Buscar(h, nombre)
            If Not r Is Nothing Then
                Set Buscar = r
                Exit Function
            End If
        Next h
    End If

    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        For Each h In pc.Shapes
            Set r = Nothing
            Set r = Buscar(h, nombre)
            If Not r Is Nothing Then
                Set Buscar = r
                Exit Function
            End If
        Next h
    End If

    On Error GoTo 0
End Function

' ---------- Utilidades ----------

Private Sub BorrarPieza(nombre As String)
    Dim s As Shape

    If Documents.Count = 0 Then Exit Sub

    Set s = ActivePage.FindShape(nombre)
    If Not s Is Nothing Then s.Delete
End Sub

Private Function ImportarPieza(CARPETA As String, archivo As String, nombre As String, cuerpo As Shape) As Shape
    Dim pieza As Shape

    Set ImportarPieza = Nothing
    If archivo = "(Ninguno)" Or archivo = "" Then Exit Function

    ActiveLayer.Import ruta & CARPETA & "\" & archivo

    If ActiveSelection.Shapes.Count > 1 Then
        Set pieza = ActiveSelection.Group
    Else
        Set pieza = ActiveSelection.Shapes(1)
    End If
    pieza.Name = nombre
    On Error Resume Next
    pieza.ObjectData("Comments").Value = archivo
    On Error GoTo 0

    Set ImportarPieza = pieza
End Function

' ---------- Guardar / restaurar estado ----------

Private Sub GuardarEstado()
    Dim cuerpo As Shape

    If Documents.Count = 0 Then Exit Sub
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    On Error Resume Next
    cuerpo.ObjectData("Comments").Value = tipoActual & "|" & nLineas & "|" & _
        sepG(G_MANGA) & "|-1|-1|-1||" & selG(G_PATRON) & "|" & _
        sepG(G_PATRON) & "|-1|-1|-1|" & espLin & "|" & EstiloTxt() & "|" & _
        colCont & "|" & colMang & "|" & IIf(hayOri, 1, 0) & "|" & oriCont & "|" & _
        oriForma & "|" & NumTxt(oriGros) & "|" & oriContCMYK & "|" & oriFormaCMYK & _
        "|" & nLineasC & "|" & sepC & "|" & espLinC & "|" & EstiloTxtC() & "|" & _
        colContC & "|-1|" & IIf(hayOriC, 1, 0) & "|" & oriContC & "|" & _
        oriFormaC & "|" & NumTxt(oriGrosC) & "|" & oriContCMYKC & "|" & oriFormaCMYKC & _
        "|" & colPecho & "|" & colDetalleC & _
        "|" & colContD & "|" & colMangD
    On Error GoTo 0
End Sub

Private Function NumTxt(ByVal x As Double) As String
    NumTxt = Replace(CStr(x), ",", ".")
End Function

Private Function LeerTag(ByVal s As Shape) As String
    Dim t As String

    LeerTag = ""
    On Error Resume Next
    t = s.ObjectData("Comments").Value
    On Error GoTo 0
    LeerTag = t
End Function

Private Sub SeleccionarEnLista(cbo As Object, valor As String)
    Dim i As Long

    For i = 0 To cbo.ListCount - 1
        If cbo.List(i) = valor Then
            cbo.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Sub RestaurarEstado()
    Dim cuerpo As Shape
    Dim s As Shape
    Dim p() As String

    If Documents.Count = 0 Then Exit Sub

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Sub

    p = Split(LeerTag(cuerpo), "|")

    tipoActual = "Chomba"
    If UBound(p) >= 0 Then
        If p(0) = "Buzo" Or p(0) = "Bandera" Then tipoActual = p(0)
    End If
    If UBound(p) >= 6 Then
        If p(6) = "Camperas / Buzos" Then tipoActual = "Buzo"
        If p(6) = "Banderas" Then tipoActual = "Bandera"
    End If

    RestaurarMangas p
    RestaurarPatron p
    RestaurarCuello p

    If UBound(p) >= 34 Then
        colPecho = CLng(Val(p(34)))
        If Not btnColorPecho Is Nothing Then MostrarColorBoton btnColorPecho, colPecho
    End If

    If UBound(p) >= 35 Then
        colDetalleC = CLng(Val(p(35)))
        If Not btnDetC Is Nothing Then MostrarColorBoton btnDetC, colDetalleC
    End If

    Set s = ActivePage.FindShape("Comp_Capucha")
    If Not s Is Nothing Then SeleccionarEnLista cboCapucha, LeerTag(s)
End Sub

Private Sub RestaurarMangas(p() As String)
    Dim v As Long
    Dim c1 As Long
    Dim c2 As Long
    Dim w As Double

    If UBound(p) >= 1 Then
        If IsNumeric(p(1)) Then
            v = CLng(Val(p(1)))
            If v < 0 Then v = 0
            If v > MAX_LINEAS Then v = MAX_LINEAS
            nLineas = v
            cboLineas.Text = CStr(v)
        End If
    End If

    If UBound(p) >= 2 Then
        v = CLng(Val(p(2)))
        If v < scrSep.Min Then v = scrSep.Min
        If v > scrSep.Max Then v = scrSep.Max
        scrSep.Value = v
        sepG(G_MANGA) = v
        lblSep.Caption = "Separacion: " & v
    End If

    If UBound(p) >= 12 Then
        If IsNumeric(p(12)) Then
            v = CLng(Val(p(12)))
            If v < scrEsp.Min Then v = scrEsp.Min
            If v > scrEsp.Max Then v = scrEsp.Max
            scrEsp.Value = v
            espLin = v
            lblEsp.Caption = "Espaciado: " & Format(v * PASO_ESP_MM, "0.00") & " mm"
        End If
    End If

    If UBound(p) >= 13 Then
        CargarEstiloLineas p(13)
    Else
        c1 = -1
        c2 = -1
        w = -1
        If UBound(p) >= 3 Then c1 = CLng(Val(p(3)))
        If UBound(p) >= 4 Then c2 = CLng(Val(p(4)))
        If UBound(p) >= 5 Then
            If Val(p(5)) > 0 Then w = Val(p(5))
        End If
        For v = 1 To MAX_LINEAS
            If v Mod 2 = 1 Then lnCont(v) = c1 Else lnCont(v) = c2
            lnGros(v) = w
        Next v
    End If

    If UBound(p) >= 21 Then
        hayOri = (p(16) = "1")
        oriCont = CLng(Val(p(17)))
        oriForma = CLng(Val(p(18)))
        oriGros = Val(p(19))
        oriContCMYK = p(20)
        oriFormaCMYK = p(21)
    End If

    If UBound(p) >= 15 Then
        colCont = CLng(Val(p(14)))
        colMang = CLng(Val(p(15)))
        ' Documentos guardados antes: los dos lados tenian el mismo color
        colContD = colCont
        colMangD = colMang
        If UBound(p) >= 37 Then
            colContD = CLng(Val(p(36)))
            colMangD = CLng(Val(p(37)))
        End If
        MostrarColoresManga
    End If
End Sub

Private Sub RestaurarPatron(p() As String)
    If UBound(p) >= 7 Then
        If p(7) <> "" Then
            selG(G_PATRON) = p(7)
            MostrarCategoriaDe G_PATRON, selG(G_PATRON)
        End If
    End If
End Sub

' ---------- Galeria (solo Patrones) ----------

Private Sub LlenarCategorias(ByVal g As Long)
    Dim nombres As New Collection
    Dim f As String
    Dim v As Variant
    Dim cbo As Object
    Dim BASE As String

    Set cbo = Ctl("cboCategoria", g)
    BASE = ruta & Carp(g) & "\"
    cbo.Clear

    f = ""
    On Error Resume Next
    f = dir(BASE & "*.cdr")
    On Error GoTo 0
    If f <> "" Then cbo.AddItem CAT_GENERAL

    f = ""
    On Error Resume Next
    f = dir(BASE & "*", vbDirectory)
    On Error GoTo 0
    Do While f <> ""
        If f <> "." And f <> ".." Then
            If (GetAttr(BASE & f) And vbDirectory) <> 0 Then nombres.Add f
        End If
        f = dir()
    Loop

    For Each v In nombres
        cbo.AddItem CStr(v)
    Next v

    If cbo.ListCount > 0 Then cbo.ListIndex = 0
End Sub

Private Sub LimpiarGaleria(ByVal g As Long)
    Dim i As Long
    Dim fra As Object

    Set tilesG(g) = New Collection
    Set fra = Ctl("fraGaleria", g)
    For i = fra.Controls.Count - 1 To 0 Step -1
        fra.Controls.Remove fra.Controls(i).Name
    Next i
End Sub

Private Sub CargarGaleria(ByVal g As Long, ByVal cat As String)
    Dim CARPETA As String
    Dim nombres As New Collection
    Dim f As String
    Dim v As Variant
    Dim rel As String
    Dim cols As Long
    Dim i As Long
    Dim filas As Long
    Dim fra As Object

    LimpiarGaleria g
    Set fra = Ctl("fraGaleria", g)

    cols = Int((fra.Width - 25 - gap) / (TAM + gap))
    If cols < 1 Then cols = 1

    If cat <> "" Then
        If cat = CAT_GENERAL Then
            CARPETA = ruta & Carp(g) & "\"
        Else
            CARPETA = ruta & Carp(g) & "\" & cat & "\"
        End If
        f = ""
        On Error Resume Next
        f = dir(CARPETA & "*.cdr")
        On Error GoTo 0
        Do While f <> ""
            nombres.Add f
            f = dir()
        Loop
    End If

    AgregarTile g, 0, cols, "(Ninguno)", "(Ninguno)", ""

    i = 1
    For Each v In nombres
        f = CStr(v)
        If cat = CAT_GENERAL Or cat = "" Then rel = f Else rel = cat & "\" & f
        AgregarTile g, i, cols, rel, Left$(f, Len(f) - 4), CARPETA & Left$(f, Len(f) - 4) & ".jpg"
        i = i + 1
    Next v

    filas = (i - 1) \ cols + 1
    fra.ScrollBars = fmScrollBarsVertical
    fra.ScrollHeight = gap + filas * (TAM + ETIQ + gap)
    fra.ScrollTop = 0

    ResaltarTiles g
End Sub

Private Sub AgregarTile(ByVal g As Long, ByVal idx As Long, ByVal cols As Long, ByVal rel As String, _
                        ByVal texto As String, ByVal jpg As String)
    Dim img As MSForms.Image
    Dim lbl As MSForms.Label
    Dim t As clsMiniatura
    Dim x As Single
    Dim y As Single
    Dim fra As Object

    Set fra = Ctl("fraGaleria", g)
    x = gap + (idx Mod cols) * (TAM + gap)
    y = gap + (idx \ cols) * (TAM + ETIQ + gap)

    Set img = fra.Controls.Add("Forms.Image.1", "img" & Suf(g) & idx, True)
    With img
        .Left = x
        .Top = y
        .Width = TAM
        .Height = TAM
        .PictureSizeMode = fmPictureSizeModeZoom
        .BackColor = RGB(235, 235, 235)
    End With

    If jpg <> "" Then
        If Len(dir(jpg)) > 0 Then
            On Error Resume Next
            img.Picture = LoadPicture(jpg)
            On Error GoTo 0
        End If
    End If

    Set lbl = fra.Controls.Add("Forms.Label.1", "lbl" & Suf(g) & idx, True)
    With lbl
        .Left = x
        .Top = y + TAM
        .Width = TAM
        .Height = ETIQ
        .Caption = texto
        .WordWrap = True
        .TextAlign = fmTextAlignCenter
        .Font.Size = 7
    End With

    Set t = New clsMiniatura
    Set t.img = img
    Set t.lbl = lbl
    t.ruta = Pref(g) & rel
    Set t.padre = Me
    tilesG(g).Add t
End Sub

Private Sub ResaltarTiles(ByVal g As Long)
    Dim t As clsMiniatura

    For Each t In tilesG(g)
        t.Resaltar CBool(t.ruta = Pref(g) & selG(g))
    Next t
End Sub

Private Sub MostrarCategoriaDe(ByVal g As Long, ByVal rel As String)
    Dim k As Long
    Dim cbo As Object

    Set cbo = Ctl("cboCategoria", g)
    If rel <> "(Ninguno)" Then
        k = InStrRev(rel, "\")
        If k > 0 Then
            SeleccionarEnLista cbo, Left$(rel, k - 1)
        Else
            SeleccionarEnLista cbo, CAT_GENERAL
        End If
    End If
    CargarGaleria g, cbo.Value
End Sub

' ---------- Categorias segun el tipo ----------

Private Function UsaCat(ByVal cat As String) As Boolean
    Select Case tipoActual
        Case "Chomba"
            UsaCat = (cat = "Pecho" Or cat = "Mangas" Or cat = "Cuello" Or cat = "Patrones")
        Case "Buzo"
            UsaCat = (cat = "Pecho" Or cat = "Mangas" Or cat = "Capucha" Or cat = "Patrones")
        Case Else
            UsaCat = False
    End Select
End Function

Private Function BuscarMultiPage() As Object
    Dim c As Object

    Set BuscarMultiPage = Nothing
    For Each c In Me.Controls
        If TypeName(c) = "MultiPage" Then
            Set BuscarMultiPage = c
            Exit Function
        End If
    Next c
End Function

' Pestanas: 0 Plantilla, 1 Pecho, 2 Mangas, 3 Cuello, 4 Capucha, 5 Categoria vacia.
Private Sub MostrarCategorias()
    Dim mp As Object

    Set mp = BuscarMultiPage()
    If mp Is Nothing Then
        MsgBox "No encontre el MultiPage en el formulario."
        Exit Sub
    End If

    On Error GoTo fallo
    mp.Value = 0
    MostrarPagina mp, 1, "Pecho", UsaCat("Pecho")
    MostrarPagina mp, 2, "Mangas", UsaCat("Mangas")
    MostrarPagina mp, 3, "Cuello", UsaCat("Cuello")
    MostrarPagina mp, 4, "Capucha", UsaCat("Capucha")
    MostrarPagina mp, 5, "Categoria", (tipoActual = "Bandera")
    MostrarPatrones
    Exit Sub

fallo:
    MsgBox "Error al mostrar las pestanas: " & Err.Description
End Sub

Private Sub MostrarPatrones()
    On Error Resume Next
    Me.Controls("fraPatrones").visible = UsaCat("Patrones")
    Me.Controls("fraObjPatron").visible = UsaCat("Patrones")
    On Error GoTo 0
End Sub

Private Sub MostrarPagina(mp As Object, ByVal indice As Long, ByVal titulo As String, ByVal visible As Boolean)
    With mp.Pages(indice)
        .Caption = titulo
        .visible = visible
    End With
End Sub

Private Sub ActualizarComponente(ByVal aplica As Boolean, ByVal CARPETA As String, _
                                 ByVal nombre As String, ByVal archivo As String)
    If aplica Then
        PonerComponente CARPETA, nombre, archivo
    Else
        BorrarPieza nombre
    End If
End Sub

' =====================================================================
' CUELLO: lineas, separacion, espaciado y colores
' =====================================================================

' ---------- Inicio ----------

Private Sub IniciarCuello()
    Dim i As Long

    sepC = 0
    nLineasC = 0
    cboLineasC.Clear
    For i = 0 To MAX_DESPLEGABLE
        cboLineasC.AddItem CStr(i)
    Next i
    cboLineasC.Style = fmStyleDropDownCombo
    cboLineasC.MatchEntry = fmMatchEntryNone
    cboLineasC.ListIndex = 0

    scrSepC.Min = -100
    scrSepC.Max = 100
    scrSepC.SmallChange = 1
    scrSepC.LargeChange = 5
    scrSepC.Value = 0
    lblSepC.Caption = "Separacion: 0"

    scrEspC.Min = 0
    scrEspC.Max = 30
    scrEspC.SmallChange = 1
    scrEspC.LargeChange = 3
    scrEspC.Value = 10
    espLinC = 10
    lblEspC.Caption = "Espaciado: " & Format(10 * PASO_ESP_MM_C, "0.00") & " mm"

    btnColor1C.ControlTipText = "Color de forma de ContCuello"

    colContC = -1
    hayOriC = False
    oriContC = -1
    oriFormaC = -1
    oriGrosC = -1
    oriContCMYKC = ""
    oriFormaCMYKC = ""
    For i = 1 To MAX_LINEAS
        lnContC(i) = -1
        lnFormaC(i) = -1
        lnGrosC(i) = -1
    Next i
    Set filasUIC = New Collection
    panelAbiertoC = False

    colDetalleC = -1
    CrearBotonDetalleC
End Sub

' Se llama cuando cambia el cuello o la plantilla: vuelve a poner lineas y colores.
Private Sub ReaplicarCuello()
    If Documents.Count = 0 Then Exit Sub
    If Not UsaCat("Cuello") Then Exit Sub
    If ActivePage.FindShape("BaseActual") Is Nothing Then Exit Sub

    PonerLineasC
    If colContC <> -1 Then AplicarFormasUIC
    If colDetalleC <> -1 Then AplicarDetalleUIC
End Sub

' ---------- Boton "Detalle" (color de relleno de los objetos llamados Detalle) ----------

Private Sub CrearBotonDetalleC()
    On Error GoTo mal
    Set btnDetC = btnColor1C.Parent.Controls.Add("Forms.CommandButton.1", "btnDetalleC", True)
    With btnDetC
        .Left = btnColor1C.Left
        .Top = btnColor1C.Top + btnColor1C.Height + 4
        .Width = btnColor1C.Width
        .Height = btnColor1C.Height
        .Caption = "Detalle"
        .ControlTipText = "Color de relleno de Detalle"
    End With
    Exit Sub
mal:
    MsgBox "No pude crear el boton Detalle: " & Err.Description
End Sub

Private Sub btnDetC_Click()
    Dim c As Long

    If Not HayCuello() Then Exit Sub
    c = ElegirColor(colDetalleC)
    If c < 0 Then Exit Sub
    colDetalleC = c
    MostrarColorBoton btnDetC, c
    AplicarDetalleUIC
End Sub

Private Sub AplicarDetalleUIC()
    Dim msg As String
    Dim cuerpo As Shape
    Dim res As Collection
    Dim rutas As Collection
    Dim i As Long

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Color de Detalle"
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If Not cuerpo Is Nothing Then
        Set res = New Collection
        Set rutas = New Collection
        JuntarPorPrefijo cuerpo, "Detalle", New Collection, res, rutas
        For i = 1 To res.Count
            PintarConRutaC res(i), rutas(i), colDetalleC
        Next i
        If res.Count = 0 Then avisos = "No encontre ningun objeto llamado Detalle."
    End If
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

Private Sub PintarConRutaC(ByVal s As Shape, ByVal rt As Collection, ByVal col As Long)
    Dim d As Shape
    Dim o As Shape
    Dim i As Long
    Dim entrados As Long

    If rt.Count = 0 Then
        On Error GoTo mal0
        AplicarColor s, col, False
        Exit Sub
    End If

    On Error GoTo mal
    For i = 1 To rt.Count
        Set o = rt(i)
        o.PowerClip.EnterEditMode
        entrados = entrados + 1
    Next i
    Set d = ActiveLayer.FindShape(Name:=s.Name, Recursive:=True)
    If d Is Nothing Then Set d = s
    AplicarColor d, col, False
    For i = entrados To 1 Step -1
        Set o = rt(i)
        o.PowerClip.LeaveEditMode
    Next i
    Exit Sub

mal0:
    avisos = avisos & "No pude pintar " & s.Name & ": " & Err.Description & vbCrLf
    Exit Sub
mal:
    avisos = avisos & "No pude pintar " & s.Name & ": " & Err.Description & vbCrLf
    On Error Resume Next
    For i = entrados To 1 Step -1
        Set o = rt(i)
        o.PowerClip.LeaveEditMode
    Next i
End Sub

' ---------- Nombres y busquedas ----------

Private Function LadosC() As Variant
    If Len(VISTAS_CUELLO) = 0 Then
        LadosC = Array("")
    Else
        LadosC = Split(VISTAS_CUELLO, ",")
    End If
End Function

Private Function NContC(lado As String) As String
    NContC = NOM_CONT_C & lado
End Function

Private Function NBaseC(lado As String) As String
    NBaseC = NOM_LINEA_C & lado
End Function

Private Function BuscarContC(lado As String) As Shape
    Dim cuerpo As Shape

    Set BuscarContC = Nothing
    If Documents.Count = 0 Then Exit Function
    Set cuerpo = ActivePage.FindShape("BaseActual")
    If cuerpo Is Nothing Then Exit Function
    Set BuscarContC = Buscar(cuerpo, NContC(lado))
End Function

' Arma la lista de PowerClips que hay que abrir para llegar a "nombre" (sin incluirlo).
Private Function RutaA(ByVal s As Shape, ByVal nombre As String, ruta As Collection) As Boolean
    Dim h As Shape
    Dim pc As Object

    If StrComp(Trim$(s.Name), Trim$(nombre), vbTextCompare) = 0 Then
        RutaA = True
        Exit Function
    End If

    On Error Resume Next
    If s.Type = cdrGroupShape Then
        For Each h In s.Shapes
            If RutaA(h, nombre, ruta) Then
                RutaA = True
                Exit Function
            End If
        Next h
    End If

    Set pc = Nothing
    Set pc = s.PowerClip
    If Not pc Is Nothing Then
        ruta.Add s
        For Each h In pc.Shapes
            If RutaA(h, nombre, ruta) Then
                RutaA = True
                Exit Function
            End If
        Next h
        ruta.Remove ruta.Count
    End If
    On Error GoTo 0
End Function

Private Function AncestrosC(cont As Shape) As Collection
    Dim cuerpo As Shape
    Dim r As New Collection

    Set cuerpo = ActivePage.FindShape("BaseActual")
    If Not cuerpo Is Nothing Then RutaA cuerpo, cont.Name, r
    Set AncestrosC = r
End Function

Private Function EntrarC(cont As Shape) As Boolean
    Dim a As Shape
    Dim ruta As Collection

    EntrarC = False
    dentroC = False
    Set rutaEntC = New Collection
    On Error GoTo mal
    Set ruta = AncestrosC(cont)
    For Each a In ruta
        a.PowerClip.EnterEditMode
        rutaEntC.Add a
    Next a
    cont.PowerClip.EnterEditMode
    dentroC = True
    EntrarC = True
    Exit Function

mal:
    avisos = avisos & "No pude entrar al PowerClip de " & cont.Name & ": " & Err.Description & vbCrLf
End Function

Private Sub SalirC(cont As Shape)
    Dim i As Long

    On Error Resume Next
    If dentroC Then cont.PowerClip.LeaveEditMode
    dentroC = False
    If Not rutaEntC Is Nothing Then
        For i = rutaEntC.Count To 1 Step -1
            rutaEntC(i).PowerClip.LeaveEditMode
        Next i
    End If
    Set rutaEntC = New Collection
    On Error GoTo 0
End Sub

Private Function esLineaC(ByVal nombre As String) As Boolean
    Dim v As Variant

    For Each v In LadosC()
        If nombre = NOM_LINEA_C & CStr(v) Then
            esLineaC = True
            Exit Function
        End If
    Next v
End Function

Private Function ListarLineasC(lado As String) As Collection
    Dim r As New Collection
    Dim s As Shape
    Dim pre As String

    pre = NBaseC(lado)
    For Each s In ActiveLayer.Shapes
        If Left$(s.Name, Len(pre)) = pre Then r.Add s
    Next s
    Set ListarLineasC = r
End Function

Private Function NumLineaC(ByVal nombre As String, lado As String) As Long
    If nombre = NBaseC(lado) Then
        NumLineaC = 1
    Else
        NumLineaC = CLng(Val(Mid$(nombre, Len(NBaseC(lado)) + 2)))
    End If
End Function

' Desplazamiento de "dist" perpendicular a la linea s.
Private Function AnguloSepC(ByVal lado As String) As Double
    Dim v As Variant
    Dim kv() As String

    AnguloSepC = ANGULO_C
    For Each v In Split(ANGULOS_SEP_CV, ";")
        kv = Split(CStr(v), "=")
        If UBound(kv) = 1 Then
            If StrComp(Trim$(kv(0)), lado, vbTextCompare) = 0 Then
                AnguloSepC = Val(kv(1))
                Exit Function
            End If
        End If
    Next v
End Function

' Separacion: desplazamiento "dist" exactamente en el angulo elegido para la vista.
Private Sub DireccionSepC(ByVal lado As String, ByVal dist As Double, dx As Double, dy As Double)
    Dim rad As Double

    rad = AnguloSepC(lado) * 3.14159265358979 / 180
    dx = Cos(rad) * dist
    dy = Sin(rad) * dist
    If InStr("," & INVERTIR_CV & ",", "," & lado & ",") > 0 Then
        dx = -dx
        dy = -dy
    End If
End Sub

Private Function EscalaVistaC(ByVal lado As String) As Double
    Dim v As Variant
    Dim kv() As String

    EscalaVistaC = 0
    For Each v In Split(ESCALA_CV, ";")
        kv = Split(CStr(v), "=")
        If UBound(kv) = 1 Then
            If StrComp(Trim$(kv(0)), lado, vbTextCompare) = 0 Then
                EscalaVistaC = Val(Replace(kv(1), ",", "."))
                Exit Function
            End If
        End If
    Next v
End Function

' Agranda o achica la linea segun cuanto se desplazo "dist" (unidades del documento, con signo).
' Es reversible: ir +d y despues -d deja la linea como estaba.
Private Sub EscalarLineaC(ByVal s As Shape, ByVal lado As String, ByVal dist As Double)
    Dim k As Double
    Dim f As Double
    Dim cx As Double
    Dim cy As Double

    k = EscalaVistaC(lado)
    If k = 0 Or dist = 0 Then Exit Sub

    f = Exp(k / 100 * dist * MM_POR_UNIDAD)
    cx = s.CenterX
    cy = s.CenterY
    s.Stretch f, f
    s.CenterX = cx
    s.CenterY = cy
End Sub

' Distancia de un punto a un segmento.
Private Function DistPtSegC(ByVal px As Double, ByVal py As Double, _
                            ByVal x1 As Double, ByVal y1 As Double, _
                            ByVal x2 As Double, ByVal y2 As Double) As Double
    Dim vx As Double
    Dim vy As Double
    Dim w As Double
    Dim u As Double
    Dim qx As Double
    Dim qy As Double

    vx = x2 - x1
    vy = y2 - y1
    w = vx * vx + vy * vy
    If w <= 0 Then
        u = 0
    Else
        u = ((px - x1) * vx + (py - y1) * vy) / w
        If u < 0 Then u = 0
        If u > 1 Then u = 1
    End If
    qx = x1 + u * vx
    qy = y1 + u * vy
    DistPtSegC = Sqr((px - qx) * (px - qx) + (py - qy) * (py - qy))
End Function

' Desplazamiento (en el angulo de la vista) que hace falta para que la distancia REAL entre una linea
' y la siguiente sea "gap". Se mide sobre la forma completa de la linea (no sobre un solo tramo),
' y tiene en cuenta el angulo de la vista, su inversion y la escala. Asi todas las vistas quedan igual.
Private Sub EspVectorC(ByVal lado As String, ByVal s As Shape, ByVal gap As Double, _
                       dx As Double, dy As Double, dsp As Double)
    Const NQ As Long = 60
    Dim h As Shape
    Dim sp As Object
    Dim nn As Long
    Dim i As Long
    Dim j As Long
    Dim it As Long
    Dim ax() As Double
    Dim ay() As Double
    Dim cum() As Double
    Dim qx(1 To NQ) As Double
    Dim qy(1 To NQ) As Double
    Dim tot As Double
    Dim objetivo As Double
    Dim fr As Double
    Dim ux As Double
    Dim uy As Double
    Dim cx As Double
    Dim cy As Double
    Dim k As Double
    Dim f As Double
    Dim tt As Double
    Dim tx As Double
    Dim ty As Double
    Dim px As Double
    Dim py As Double
    Dim d As Double
    Dim dm As Double
    Dim suma As Double
    Dim cuenta As Long
    Dim g As Double
    Dim vx As Double
    Dim vy As Double
    Dim nx As Double
    Dim ny As Double

    ' Valores de respaldo: angulo configurado, sin compensar
    DireccionSepC lado, gap, dx, dy
    dsp = gap
    On Error GoTo fin
    If gap <= 0 Then Exit Sub
    Set h = Hoja(s)
    If h Is Nothing Then Exit Sub
    Set sp = h.Curve.SubPaths(1)
    nn = sp.Nodes.Count
    If nn < 2 Then Exit Sub
    If sp.Closed Then nn = nn + 1

    ReDim ax(1 To nn)
    ReDim ay(1 To nn)
    ReDim cum(1 To nn)
    For i = 1 To nn
        j = i
        If j > sp.Nodes.Count Then j = 1
        ax(i) = sp.Nodes(j).PositionX
        ay(i) = sp.Nodes(j).PositionY
        If i > 1 Then
            cum(i) = cum(i - 1) + Sqr((ax(i) - ax(i - 1)) ^ 2 + (ay(i) - ay(i - 1)) ^ 2)
        End If
    Next i
    tot = cum(nn)
    If tot <= 0 Then Exit Sub

    ' Puntos repartidos parejo a lo largo de la linea
    j = 1
    For i = 1 To NQ
        objetivo = tot * (i - 1) / (NQ - 1)
        Do While j < nn - 1 And cum(j + 1) < objetivo
            j = j + 1
        Loop
        If cum(j + 1) - cum(j) > 0 Then
            fr = (objetivo - cum(j)) / (cum(j + 1) - cum(j))
        Else
            fr = 0
        End If
        qx(i) = ax(j) + fr * (ax(j + 1) - ax(j))
        qy(i) = ay(j) + fr * (ay(j + 1) - ay(j))
    Next i

    DireccionSepC lado, 1, ux, uy
    If ESPACIADO_PERPENDICULAR Then
        ' Direccion = perpendicular a la linea completa (de punta a punta), en el sentido del angulo de la vista.
        ' Asi los perfiles izquierdo y derecho (espejados) usan direcciones espejadas.
        vx = qx(NQ) - qx(1)
        vy = qy(NQ) - qy(1)
        d = Sqr(vx * vx + vy * vy)
        If d > 0 Then
            nx = -vy / d
            ny = vx / d
            If nx * ux + ny * uy < 0 Then
                nx = -nx
                ny = -ny
            End If
            ux = nx
            uy = ny
        End If
    End If
    k = EscalaVistaC(lado)
    cx = s.CenterX
    cy = s.CenterY

    tt = gap
    For it = 1 To 10
        f = Exp(k / 100 * tt * MM_POR_UNIDAD)
        tx = cx + tt * ux
        ty = cy + tt * uy
        suma = 0
        cuenta = 0
        ' Solo el tramo central (20% a 80%): los extremos no sirven porque la copia queda corrida
        For i = CLng(NQ * 0.2) To CLng(NQ * 0.8)
            px = tx + f * (qx(i) - cx)
            py = ty + f * (qy(i) - cy)
            dm = 1E+30
            For j = 1 To nn - 1
                d = DistPtSegC(px, py, ax(j), ay(j), ax(j + 1), ay(j + 1))
                If d < dm Then dm = d
            Next j
            suma = suma + dm
            cuenta = cuenta + 1
        Next i
        If cuenta = 0 Then Exit For
        g = suma / cuenta
        If g < 0.000000001 Then Exit For
        tt = tt * gap / g
        If tt > gap * 8 Then
            tt = gap * 8
            Exit For
        End If
    Next it
    dsp = tt
    dx = tt * ux
    dy = tt * uy
fin:
End Sub

Private Function AnguloVistaC(ByVal lado As String) As Double
    Dim v As Variant
    Dim kv() As String

    AnguloVistaC = ANGULO_C
    For Each v In Split(ANGULOS_CV, ";")
        kv = Split(CStr(v), "=")
        If UBound(kv) = 1 Then
            If StrComp(Trim$(kv(0)), lado, vbTextCompare) = 0 Then
                AnguloVistaC = Val(kv(1))
                Exit Function
            End If
        End If
    Next v
End Function

Private Sub VectorLineaC(ByVal lado As String, ByVal dist As Double, ByVal s As Shape, dx As Double, dy As Double)
    Dim rx As Double
    Dim ry As Double
    Dim nx As Double
    Dim ny As Double
    Dim rad As Double

    rad = AnguloVistaC(lado) * 3.14159265358979 / 180
    rx = Cos(rad)
    ry = Sin(rad)
    If INVERTIR_C Then
        rx = -rx
        ry = -ry
    End If
    If Not NormalDe(s, nx, ny) Then
        dx = rx * dist
        dy = ry * dist
        If InStr("," & INVERTIR_CV & ",", "," & lado & ",") > 0 Then
            dx = -dx
            dy = -dy
        End If
        Exit Sub
    End If

    If rx * nx + ry * ny < 0 Then
        nx = -nx
        ny = -ny
    End If

    ' Inversion forzada de la vista: da vuelta el sentido final, sin depender del angulo.
    If InStr("," & INVERTIR_CV & ",", "," & lado & ",") > 0 Then
        nx = -nx
        ny = -ny
    End If
    dx = nx * dist
    dy = ny * dist
End Sub

' ---------- Cantidad de lineas ----------

Private Sub cboLineasC_Change()
    If cargando Then Exit Sub
    If cboLineasC.ListIndex < 0 Then Exit Sub
    AplicarCantidadC
End Sub

Private Sub cboLineasC_AfterUpdate()
    AplicarCantidadC
End Sub

Private Sub cboLineasC_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        AplicarCantidadC
    End If
End Sub

Private Sub AplicarCantidadC()
    Dim t As String
    Dim x As Double

    If cargando Then Exit Sub
    t = Trim$(cboLineasC.Text)
    If t = "" Then Exit Sub

    If t Like "*[!0-9]*" Then
        MsgBox "La cantidad de lineas tiene que ser un numero entero."
        MostrarCantidadC
        Exit Sub
    End If

    x = Val(t)
    If x > MAX_LINEAS Then
        MsgBox "El maximo es " & MAX_LINEAS & " lineas."
        MostrarCantidadC
        Exit Sub
    End If
    If CLng(x) = nLineasC Then Exit Sub

    nLineasC = CLng(x)
    PonerLineasC
End Sub

Private Sub MostrarCantidadC()
    Dim antes As Boolean

    antes = cargando
    cargando = True
    cboLineasC.Text = CStr(nLineasC)
    cargando = antes
End Sub

' ---------- Barras: separacion y espaciado ----------

Private Sub scrSepC_Scroll()
    lblSepC.Caption = "Separacion: " & scrSepC.Value
End Sub

Private Sub scrSepC_Change()
    ActualizarSepC
End Sub

Private Sub ActualizarSepC()
    Dim msg As String

    If cargando Then Exit Sub
    lblSepC.Caption = "Separacion: " & scrSepC.Value
    If Documents.Count = 0 Then Exit Sub
    If scrSepC.Value = sepC Then Exit Sub

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Mover lineas cuello"
    AplicarSeparacionC
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

Private Sub scrEspC_Scroll()
    lblEspC.Caption = "Espaciado: " & Format(scrEspC.Value * PASO_ESP_MM_C, "0.00") & " mm"
End Sub

Private Sub scrEspC_Change()
    ActualizarEspC
End Sub

Private Sub ActualizarEspC()
    If cargando Then Exit Sub
    lblEspC.Caption = "Espaciado: " & Format(scrEspC.Value * PASO_ESP_MM_C, "0.00") & " mm"
    If Documents.Count = 0 Then Exit Sub
    If scrEspC.Value = espLinC Then Exit Sub

    espLinC = scrEspC.Value
    If nLineasC >= 2 Then PonerLineasC Else GuardarEstado
End Sub

' ---------- Color de forma de ContCuello (btnColor1C) ----------

Private Sub btnColor1C_Click()
    CambiarFormaC
End Sub

Private Function HayCuello() As Boolean
    HayCuello = False
    If Documents.Count = 0 Then Exit Function
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Function
    End If
    HayCuello = True
End Function

Private Sub CambiarFormaC()
    Dim c As Long

    If Not HayCuello() Then Exit Sub
    c = ElegirColor(colContC)
    If c < 0 Then Exit Sub
    PonerColorFormaC c
End Sub

Private Sub PonerColorFormaC(ByVal c As Long)
    colContC = c
    MostrarColorBoton btnColor1C, c
    AplicarFormasUIC
End Sub

Private Sub AplicarFormasUIC()
    Dim msg As String

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Color del cuello"
    AplicarFormasC
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

Private Sub AplicarFormasC()
    Dim v As Variant

    For Each v In LadosC()
        PintarFormaC CStr(v)
    Next v
    PintarPerfilDetrasC
End Sub

' ContCuello_X esta suelto en la plantilla; se pinta su forma directamente.
Private Sub PintarFormaC(ByVal lado As String)
    Dim cont As Shape

    If colContC = -1 Then Exit Sub
    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Sub
    AplicarColor cont, colContC, False
End Sub

' ---------- Panel desplegable: lista de lineas ----------

Private Sub btnPanelLineasC_Click()
    panelAbiertoC = Not panelAbiertoC
    MostrarPanelC
End Sub

' En el disenador el panel tiene que estar armado con la lista ABIERTA.
Private Sub GuardarPosicionesC()
    Dim c As Object

    nAbajoC = 0
    ReDim ctlAbajoC(1 To Me.Controls.Count)
    ReDim topAbajoC(1 To Me.Controls.Count)

    For Each c In Me.Controls
        If c.Parent.Name = fraItemsC.Parent.Name Then
            If c.Top >= fraItemsC.Top + fraItemsC.Height - 3 Then
                nAbajoC = nAbajoC + 1
                Set ctlAbajoC(nAbajoC) = c
                topAbajoC(nAbajoC) = c.Top
            End If
        End If
    Next c
End Sub

Private Sub MostrarPanelC()
    Dim i As Long
    Dim salto As Single

    fraItemsC.visible = panelAbiertoC
    If panelAbiertoC Then
        btnPanelLineasC.Caption = "v  Lineas"
        salto = 0
    Else
        btnPanelLineasC.Caption = ">  Lineas"
        salto = fraItemsC.Height
    End If

    For i = 1 To nAbajoC
        ctlAbajoC(i).Top = topAbajoC(i) - salto
    Next i
End Sub

Private Sub LimpiarFilasC()
    Dim i As Long

    Set filasUIC = New Collection
    For i = fraItemsC.Controls.Count - 1 To 0 Step -1
        fraItemsC.Controls.Remove fraItemsC.Controls(i).Name
    Next i
End Sub

Private Sub ReconstruirPanelC()
    Dim i As Long

    If filasUIC.Count = nLineasC Then
        RefrescarFilasC
        Exit Sub
    End If

    LimpiarFilasC
    If nLineasC > 0 Then AgregarEncabezadoC
    For i = 1 To nLineasC
        AgregarFilaC i
    Next i

    fraItemsC.ScrollBars = fmScrollBarsVertical
    fraItemsC.ScrollHeight = ALTO_FILA * (nLineasC + 1) + gap
    fraItemsC.ScrollTop = 0
    RefrescarFilasC
End Sub

Private Sub AgregarTituloC(ByVal nombre As String, ByVal x As Single, ByVal ancho As Single, ByVal texto As String)
    Dim lbl As MSForms.Label

    Set lbl = fraItemsC.Controls.Add("Forms.Label.1", nombre, True)
    With lbl
        .Left = x
        .Top = 4
        .Width = ancho
        .Height = 14
        .Caption = texto
        .Font.Size = 7
        .Font.Bold = True
        .TextAlign = fmTextAlignCenter
    End With
End Sub

Private Sub AgregarEncabezadoC()
    AgregarTituloC "hdrContornoC", 40, 43, "Contorno"
    AgregarTituloC "hdrFormaC", 86, 43, "Forma"
    AgregarTituloC "hdrGrosorC", 132, 48, "Grosor mm"
End Sub

Private Sub AgregarFilaC(ByVal i As Long)
    Dim y As Single
    Dim lbl As MSForms.Label
    Dim bC As MSForms.CommandButton
    Dim bF As MSForms.CommandButton
    Dim cG As MSForms.ComboBox
    Dim f As clsFilaC

    y = ALTO_FILA * i + 2

    Set lbl = fraItemsC.Controls.Add("Forms.Label.1", "lblLC" & i, True)
    With lbl
        .Left = 2
        .Top = y + 4
        .Width = 36
        .Height = 14
        .Caption = "Linea " & i
        .Font.Size = 8
    End With

    Set bC = fraItemsC.Controls.Add("Forms.CommandButton.1", "btnCC" & i, True)
    With bC
        .Left = 40
        .Top = y
        .Width = 28
        .Height = 20
    End With

    Set bF = fraItemsC.Controls.Add("Forms.CommandButton.1", "btnFC" & i, True)
    With bF
        .Left = 86
        .Top = y
        .Width = 28
        .Height = 20
    End With

    Set cG = fraItemsC.Controls.Add("Forms.ComboBox.1", "cboGC" & i, True)
    With cG
        .Left = 132
        .Top = y
        .Width = 48
        .Height = 20
        .Style = fmStyleDropDownList
    End With
    LlenarGrosores cG

    Set f = New clsFilaC
    Set f.btnXC = CrearQuitarC("btnXCC" & i, 69, y)
    Set f.btnXF = CrearQuitarC("btnXFC" & i, 115, y)
    Set f.btnC = bC
    Set f.cboG = cG
    Set f.btnF = bF
    f.indice = i
    Set f.padre = Me
    filasUIC.Add f
End Sub

Private Function CrearQuitarC(ByVal nombre As String, ByVal x As Single, ByVal y As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton

    Set b = fraItemsC.Controls.Add("Forms.CommandButton.1", nombre, True)
    With b
        .Left = x
        .Top = y
        .Width = 14
        .Height = 20
        .Caption = "X"
        .Font.Size = 7
        .ControlTipText = "Quitar color (transparente)"
    End With
    Set CrearQuitarC = b
End Function

Private Sub RefrescarFilasC()
    Dim i As Long

    On Error Resume Next
    For i = 1 To filasUIC.Count
        PintarBoton fraItemsC.Controls("btnCC" & i), lnContC(i)
        PintarBoton fraItemsC.Controls("btnFC" & i), lnFormaC(i)
        SeleccionarGrosor fraItemsC.Controls("cboGC" & i), lnGrosC(i)
    Next i
    On Error GoTo 0
End Sub

' tipo 1 = contorno, 2 = forma  (las llama clsFilaC)
Public Sub FilaColorC(ByVal idx As Long, ByVal tipo As Long)
    Dim c As Long

    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    If tipo = 1 Then c = ElegirColor(lnContC(idx)) Else c = ElegirColor(lnFormaC(idx))
    If c < 0 Then Exit Sub

    If tipo = 1 Then lnContC(idx) = c Else lnFormaC(idx) = c
    RefrescarFilasC
    AplicarEstiloUIC "Color de la linea (cuello)"
End Sub

Public Sub FilaGrosorC(ByVal idx As Long, ByVal texto As String)
    Dim w As Double

    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    w = Val(Replace(texto, ",", "."))
    If w <= 0 Then Exit Sub
    If w = lnGrosC(idx) Then Exit Sub

    lnGrosC(idx) = w
    AplicarEstiloUIC "Grosor de la linea (cuello)"
End Sub

Public Sub FilaQuitarC(ByVal idx As Long, ByVal tipo As Long)
    If cargando Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    If idx < 1 Or idx > MAX_LINEAS Then Exit Sub

    If tipo = 1 Then lnContC(idx) = SIN_COLOR Else lnFormaC(idx) = SIN_COLOR
    RefrescarFilasC
    AplicarEstiloUIC "Quitar color de la linea (cuello)"
End Sub

Private Sub AplicarEstiloUIC(ByVal titulo As String)
    Dim msg As String

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup titulo
    AplicarEstiloC
    GuardarEstado
    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error: " & msg
End Sub

' contorno,grosor,forma;contorno,grosor,forma;...
Private Function EstiloTxtC() As String
    Dim i As Long
    Dim r As String

    For i = 1 To MAX_LINEAS
        If i > 1 Then r = r & ";"
        r = r & lnContC(i) & "," & NumTxt(lnGrosC(i)) & "," & lnFormaC(i)
    Next i
    EstiloTxtC = r
End Function

Private Sub CargarEstiloLineasC(ByVal txt As String)
    Dim a() As String
    Dim b() As String
    Dim i As Long

    a = Split(txt, ";")
    For i = 0 To UBound(a)
        If i + 1 > MAX_LINEAS Then Exit For
        b = Split(a(i), ",")
        If UBound(b) >= 2 Then
            lnContC(i + 1) = CLng(Val(b(0)))
            lnGrosC(i + 1) = Val(b(1))
            lnFormaC(i + 1) = CLng(Val(b(2)))
        End If
    Next i
End Sub

' ---------- Lineas del cuello: ContCuello_X > LineaCuello_X ----------

Private Sub PonerLineasC()
    Dim msg As String

    If Documents.Count = 0 Then Exit Sub
    If ActivePage.FindShape("BaseActual") Is Nothing Then
        MsgBox "Primero elegi una plantilla."
        Exit Sub
    End If

    avisos = ""
    On Error GoTo fallo
    ActiveDocument.BeginCommandGroup "Lineas de cuello"

    ReconstruirC
    ReconstruirPanelC
    GuardarEstado

    ActiveDocument.EndCommandGroup
    If avisos <> "" Then MsgBox avisos
    Exit Sub

fallo:
    msg = Err.Description
    ActiveDocument.EndCommandGroup
    MsgBox "Error con las lineas del cuello: " & msg
End Sub

Private Sub ReconstruirC()
    Dim v As Variant
    Dim falta As Boolean
    Dim hay As Long

    If nLineasC > 0 Then
        For Each v In LadosC()
            If FaltaBaseC(CStr(v)) Then falta = True
        Next v
        If falta Then ImportarLineasC
    End If

    For Each v In LadosC()
        If Not BuscarContC(CStr(v)) Is Nothing Then
            hay = hay + 1
            If nLineasC > 0 Or Not FaltaBaseC(CStr(v)) Then AjustarLadoC CStr(v)
        End If
    Next v

    If hay = 0 Then avisos = avisos & "No encontre " & NOM_CONT_C & " en la plantilla." & vbCrLf
End Sub

Private Function FaltaBaseC(lado As String) As Boolean
    Dim cont As Shape

    FaltaBaseC = False
    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Function
    FaltaBaseC = (Buscar(cont, NBaseC(lado)) Is Nothing)
End Function

Private Sub ImportarLineasC()
    Dim piezas As New Collection
    Dim s As Shape
    Dim v As Variant
    Dim archivo As String
    Dim lado As String
    Dim nom As String

    hayOriC = False
    archivo = ruta & ARCHIVO_LINEA_C
    If Len(dir(archivo)) = 0 Then
        avisos = avisos & "No encontre " & archivo & vbCrLf
        Exit Sub
    End If

    ActiveLayer.Import archivo

    If ActiveSelection.Shapes.Count = 1 Then
        Set s = ActiveSelection.Shapes(1)
        If s.Type = cdrGroupShape And Not esLineaC(Trim$(s.Name)) Then
            ActiveSelection.Ungroup
        End If
    End If

    For Each s In ActiveSelection.Shapes
        piezas.Add s
    Next s

    For Each s In piezas
        nom = Trim$(s.Name)
        lado = ""
        For Each v In LadosC()
            If StrComp(nom, NOM_LINEA_C & CStr(v), vbTextCompare) = 0 Then lado = CStr(v)
        Next v

        If lado <> "" Then
            ' Nombre exacto, por si venia con espacios o distinta mayuscula
            If s.Name <> NOM_LINEA_C & lado Then s.Name = NOM_LINEA_C & lado
            If BuscarContC(lado) Is Nothing Then
                avisos = avisos & "No encontre " & NContC(lado) & " en la plantilla. Se descarta " & NBaseC(lado) & "." & vbCrLf
                s.Delete
            ElseIf FaltaBaseC(lado) Then
                If Not hayOriC Then LeerOriginalC s
                ColocarC s, lado
                MoverSepC lado, sepC
            Else
                s.Delete
            End If
        ElseIf nom = "Ancla" Or nom = "Icono" Then
            s.Delete
        Else
            avisos = avisos & "Quedo en la hoja un objeto que no es una linea de cuello: [" & s.Name & "] (" & Len(s.Name) & " caracteres)" & vbCrLf
        End If
    Next s
End Sub

Private Sub ColocarC(ByVal s As Shape, lado As String)
    Dim cont As Shape
    Dim ruta As Collection
    Dim cur As Shape
    Dim sig As Shape
    Dim d As Shape
    Dim tmp As Shape
    Dim i As Long
    Dim entrados As Long

    Set cont = BuscarContC(lado)
    If cont Is Nothing Then
        s.Delete
        avisos = avisos & "No encontre " & NContC(lado) & " en la plantilla." & vbCrLf
        Exit Sub
    End If

    Set ruta = AncestrosC(cont)

    On Error GoTo mal
    If ruta.Count = 0 Then
        s.AddToPowerClip cont
        If cont.PowerClip Is Nothing Then
            avisos = avisos & NContC(lado) & " no quedo como PowerClip: la linea no entro." & vbCrLf
        End If
        Exit Sub
    End If

    ' Contenedor anidado: se pasa la linea de un nivel al siguiente, como en mangas.
    Set cur = ruta(1)
    s.AddToPowerClip cur
    For i = 1 To ruta.Count
        cur.PowerClip.EnterEditMode
        entrados = entrados + 1

        Set d = ActiveLayer.FindShape(Name:=NBaseC(lado), Recursive:=True)
        If d Is Nothing Then Err.Raise vbObjectError + 513, , "No encontre " & NBaseC(lado) & " dentro de " & cur.Name

        If i < ruta.Count Then Set sig = ruta(i + 1) Else Set sig = cont
        If sig.Name <> "" Then
            Set tmp = ActiveLayer.FindShape(Name:=sig.Name, Recursive:=True)
            If Not tmp Is Nothing Then Set sig = tmp
        End If

        d.AddToPowerClip sig
        Set cur = sig
    Next i

    If cur.PowerClip Is Nothing Then
        avisos = avisos & NContC(lado) & " no quedo como PowerClip: la linea no entro." & vbCrLf
    End If

    For i = entrados To 1 Step -1
        ruta(i).PowerClip.LeaveEditMode
    Next i
    Exit Sub

mal:
    avisos = avisos & "Error al colocar " & NBaseC(lado) & ": " & Err.Description & vbCrLf
    On Error Resume Next
    For i = entrados To 1 Step -1
        ruta(i).PowerClip.LeaveEditMode
    Next i
    On Error GoTo 0
End Sub

' ---------- Separacion ----------

Private Sub AplicarSeparacionC()
    Dim v As Variant
    Dim delta As Double

    delta = scrSepC.Value - sepC
    If delta = 0 Then Exit Sub

    For Each v In LadosC()
        MoverSepC CStr(v), delta
    Next v

    sepC = scrSepC.Value
End Sub

Private Sub MoverSepC(lado As String, ByVal unidades As Double)
    If unidades = 0 Then Exit Sub
    MoverLineasC lado, unidades * PASO_C
End Sub

Private Sub MoverLineasC(lado As String, ByVal dist As Double)
    Dim cont As Shape
    Dim s As Shape
    Dim dx As Double
    Dim dy As Double

    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Sub
    If Buscar(cont, NBaseC(lado)) Is Nothing Then Exit Sub

    On Error GoTo falla
    If EntrarC(cont) Then
        For Each s In ListarLineasC(lado)
            DireccionSepC lado, dist, dx, dy
            s.Move dx, dy
            EscalarLineaC s, lado, dist
        Next s
    End If
    SalirC cont
    Exit Sub

falla:
    avisos = avisos & "Error en MoverLineasC (" & lado & "): " & Err.Description & vbCrLf
    SalirC cont
End Sub

' ---------- Cantidad y espaciado ----------

Private Sub AjustarLadoC(lado As String)
    Dim cont As Shape
    Dim s As Shape
    Dim c As Shape
    Dim lin1 As Shape
    Dim k As Long
    Dim dx As Double
    Dim dy As Double

    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Sub

    On Error GoTo falla
    If EntrarC(cont) Then
        Set lin1 = Nothing
        For Each s In ListarLineasC(lado)
            If s.Name = NBaseC(lado) Then
                Set lin1 = s
            Else
                s.Delete
            End If
        Next s

        If Not lin1 Is Nothing Then
            Dim de As Double
            de = espLinC * PASO_ESP_MM_C / MM_POR_UNIDAD
            ' La distancia real entre lineas se mide sobre toda la forma, igual en todas las vistas
            EspVectorC lado, lin1, de, dx, dy, de
            If Not hayOriC Then LeerOriginalC lin1
            CompletarFilasC
            If nLineasC = 0 Then
                lin1.Delete
            Else
                For k = 2 To nLineasC
                    Set c = lin1.Duplicate(dx * (k - 1), dy * (k - 1))
                    c.Name = NBaseC(lado) & "_" & k
                    EscalarLineaC c, lado, de * (k - 1)
                Next k
            End If
        End If

        EstiloLineasC lado
    End If
    SalirC cont
    Exit Sub

falla:
    avisos = avisos & "Error en AjustarLadoC (" & lado & "): " & Err.Description & vbCrLf
    SalirC cont
End Sub

' ---------- Estilo ----------

Private Sub LeerOriginalC(ByVal s As Shape)
    LeerEstilo s, oriContC, oriFormaC, oriGrosC, oriContCMYKC, oriFormaCMYKC
    hayOriC = True
End Sub

Private Sub CompletarFilasC()
    Dim k As Long

    For k = 1 To nLineasC
        If lnContC(k) = -1 Then lnContC(k) = oriContC
        If lnFormaC(k) = -1 Then lnFormaC(k) = oriFormaC
        If lnGrosC(k) <= 0 Then lnGrosC(k) = oriGrosC
    Next k
End Sub

Private Sub LeerFilasDelDocumentoC()
    Dim cont As Shape
    Dim s As Shape
    Dim k As Long
    Dim c As Long
    Dim f As Long
    Dim g As Double
    Dim x1 As String
    Dim x2 As String
    Dim faltan As Boolean
    Dim lado As String

    If nLineasC = 0 Or Documents.Count = 0 Then Exit Sub
    For k = 1 To nLineasC
        If lnContC(k) = -1 Or lnFormaC(k) = -1 Or lnGrosC(k) <= 0 Then faltan = True
    Next k
    If Not faltan Then Exit Sub

    lado = CStr(LadosC()(0))
    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Sub

    If EntrarC(cont) Then
        For Each s In ListarLineasC(lado)
            k = NumLineaC(s.Name, lado)
            If k >= 1 And k <= MAX_LINEAS Then
                If k = 1 And Not hayOriC Then LeerOriginalC s
                LeerEstilo s, c, f, g, x1, x2
                If lnContC(k) = -1 Then lnContC(k) = c
                If lnFormaC(k) = -1 Then lnFormaC(k) = f
                If lnGrosC(k) <= 0 Then lnGrosC(k) = g
            End If
        Next s
    End If
    SalirC cont
End Sub

Private Function EstiloLineasC(lado As String) As Long
    Dim s As Shape
    Dim k As Long
    Dim n As Long

    n = 0
    For Each s In ListarLineasC(lado)
        k = NumLineaC(s.Name, lado)
        If k >= 1 And k <= MAX_LINEAS Then
            If lnContC(k) <> -1 Then AplicarColor s, lnContC(k), True, True, 1
            If lnFormaC(k) <> -1 Then AplicarColor s, lnFormaC(k), False, True, 1
            If lnGrosC(k) > 0 Then GrosorRec s, lnGrosC(k)
        End If
        n = n + 1
    Next s
    EstiloLineasC = n
End Function

Private Function AplicarEstiloC() As Long
    Dim v As Variant

    For Each v In LadosC()
        AplicarEstiloC = AplicarEstiloC + EstiloLadoC(CStr(v))
    Next v
End Function

Private Function EstiloLadoC(lado As String) As Long
    Dim cont As Shape

    EstiloLadoC = 0
    Set cont = BuscarContC(lado)
    If cont Is Nothing Then Exit Function

    If EntrarC(cont) Then EstiloLadoC = EstiloLineasC(lado)
    SalirC cont
End Function

' ---------- Restaurar desde el documento ----------

Private Sub RestaurarCuello(p() As String)
    Dim v As Long

    If UBound(p) >= 22 Then
        If IsNumeric(p(22)) Then
            v = CLng(Val(p(22)))
            If v < 0 Then v = 0
            If v > MAX_LINEAS Then v = MAX_LINEAS
            nLineasC = v
            cboLineasC.Text = CStr(v)
        End If
    End If

    If UBound(p) >= 23 Then
        v = CLng(Val(p(23)))
        If v < scrSepC.Min Then v = scrSepC.Min
        If v > scrSepC.Max Then v = scrSepC.Max
        scrSepC.Value = v
        sepC = v
        lblSepC.Caption = "Separacion: " & v
    End If

    If UBound(p) >= 24 Then
        If IsNumeric(p(24)) Then
            v = CLng(Val(p(24)))
            If v < scrEspC.Min Then v = scrEspC.Min
            If v > scrEspC.Max Then v = scrEspC.Max
            scrEspC.Value = v
            espLinC = v
            lblEspC.Caption = "Espaciado: " & Format(v * PASO_ESP_MM_C, "0.00") & " mm"
        End If
    End If

    If UBound(p) >= 25 Then CargarEstiloLineasC p(25)

    If UBound(p) >= 26 Then
        colContC = CLng(Val(p(26)))
        MostrarColorBoton btnColor1C, colContC
    End If

    If UBound(p) >= 33 Then
        hayOriC = (p(28) = "1")
        oriContC = CLng(Val(p(29)))
        oriFormaC = CLng(Val(p(30)))
        oriGrosC = Val(p(31))
        oriContCMYKC = p(32)
        oriFormaCMYKC = p(33)
    End If
End Sub

