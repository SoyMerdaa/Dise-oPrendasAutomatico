Attribute VB_Name = "modCuentagotas"

Option Explicit

' Selector de color de Windows con boton "Cuentagotas".
' Se usa desde el formulario: ElegirColorConGotero(hwndOwner, colorInicial, arregloColoresPersonalizados)
' Solo VBA7 de 64 bits (CorelDRAW 2026).

Private Type CHOOSECOLOR_G
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    rgbResult As Long
    lpCustColors As LongPtr
    Flags As Long
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
End Type

Private Type POINT_G
    x As Long
    y As Long
End Type

Private Type RECT_G
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare PtrSafe Function ChooseColorG Lib "comdlg32.dll" Alias "ChooseColorA" (pChoosecolor As CHOOSECOLOR_G) As Long
Private Declare PtrSafe Function RegisterWindowMessageA Lib "user32" (ByVal lpString As String) As Long
Private Declare PtrSafe Function SendMessageA Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, lpRect As RECT_G) As Long
Private Declare PtrSafe Function ScreenToClient Lib "user32" (ByVal hWnd As LongPtr, lpPoint As POINT_G) As Long
Private Declare PtrSafe Function CreateWindowExA Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function SetCapture Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseCapture Lib "user32" () As Long
Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINT_G) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Function LoadCursorA Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As LongPtr) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr

Private Const CC_RGBINIT As Long = &H1
Private Const CC_FULLOPEN As Long = &H2
Private Const CC_ENABLEHOOK As Long = &H10

Private Const WM_INITDIALOG As Long = &H110
Private Const WM_COMMAND As Long = &H111
Private Const WM_SETCURSOR As Long = &H20
Private Const WM_SETFONT As Long = &H30
Private Const WM_GETFONT As Long = &H31
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_CAPTURECHANGED As Long = &H215

Private Const WS_CHILD As Long = &H40000000
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_TABSTOP As Long = &H10000

Private Const IDCANCEL As Long = 2
Private Const ID_COLOR_ADD As Long = 712     ' boton "Agregar a los colores personalizados"
Private Const ID_GOTERO As Long = 9001
Private Const IDC_CROSS As Long = 32515
Private Const DWLP_MSGRESULT As Long = 0

Private m_capturando As Boolean
Private m_msgSetRGB As Long

' AddressOf solo es 100% valido como argumento de una funcion; este paso lo convierte en un numero.
Private Function PunteroA(ByVal p As LongPtr) As LongPtr
    PunteroA = p
End Function

Public Function ElegirColorConGotero(ByVal hwndOwner As LongPtr, ByVal inicial As Long, ByRef custom() As Long) As Long
    Dim cc As CHOOSECOLOR_G

    If inicial < 0 Then inicial = &HFFFFFF

    m_msgSetRGB = RegisterWindowMessageA("commdlg_SetRGBColor")
    m_capturando = False

    cc.lStructSize = LenB(cc)
    cc.hwndOwner = hwndOwner
    cc.rgbResult = inicial
    cc.lpCustColors = VarPtr(custom(0))
    cc.Flags = CC_RGBINIT Or CC_FULLOPEN Or CC_ENABLEHOOK
    cc.lpfnHook = PunteroA(AddressOf ColorHookProc)

    If ChooseColorG(cc) <> 0 Then
        ElegirColorConGotero = cc.rgbResult
    Else
        ElegirColorConGotero = -1
    End If
End Function

' Procedimiento del dialogo (tiene que ser Public y estar en un modulo estandar).
' NO uses Stop/Pausa del editor mientras el dialogo esta abierto.
Public Function ColorHookProc(ByVal hDlg As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim pt As POINT_G
    Dim hdc As LongPtr
    Dim c As Long

    On Error Resume Next
    ColorHookProc = 0

    Select Case uMsg
        Case WM_INITDIALOG
            CrearBotonGotero hDlg
            ColorHookProc = 1

        Case WM_COMMAND
            If CLng(wParam And &HFFFF&) = ID_GOTERO Then
                m_capturando = True
                SetCapture hDlg
                SetCursor LoadCursorA(0, IDC_CROSS)
                ColorHookProc = 1
            End If

        Case WM_SETCURSOR
            If m_capturando Then
                SetCursor LoadCursorA(0, IDC_CROSS)
                SetWindowLongPtrA hDlg, DWLP_MSGRESULT, 1
                ColorHookProc = 1
            End If

        Case WM_LBUTTONDOWN
            If m_capturando Then
                GetCursorPos pt
                hdc = GetDC(0)
                c = GetPixel(hdc, pt.x, pt.y)
                ReleaseDC 0, hdc
                m_capturando = False
                ReleaseCapture
                If c <> -1 Then SendMessageA hDlg, m_msgSetRGB, 0, c
                ColorHookProc = 1
            End If

        Case WM_RBUTTONDOWN
            If m_capturando Then
                m_capturando = False
                ReleaseCapture
                ColorHookProc = 1
            End If

        Case WM_CAPTURECHANGED
            m_capturando = False
    End Select
End Function

' Pone el boton "Cuentagotas" a la derecha de "Cancelar".
Private Sub CrearBotonGotero(ByVal hDlg As LongPtr)
    Dim hCancel As LongPtr
    Dim hAdd As LongPtr
    Dim hBtn As LongPtr
    Dim rc As RECT_G
    Dim rcAdd As RECT_G
    Dim p1 As POINT_G
    Dim p2 As POINT_G
    Dim x As Long, y As Long, w As Long, h As Long

    hCancel = GetDlgItem(hDlg, IDCANCEL)
    If hCancel = 0 Then Exit Sub

    GetWindowRect hCancel, rc
    p1.x = rc.Left: p1.y = rc.Top
    p2.x = rc.Right: p2.y = rc.Bottom
    ScreenToClient hDlg, p1
    ScreenToClient hDlg, p2

    y = p1.y
    h = p2.y - p1.y
    x = p2.x + 8
    w = (p2.x - p1.x) + 20

    hAdd = GetDlgItem(hDlg, ID_COLOR_ADD)
    If hAdd <> 0 Then
        GetWindowRect hAdd, rcAdd
        p1.x = rcAdd.Left: p1.y = rcAdd.Top
        ScreenToClient hDlg, p1
        If p1.x - 8 - x >= 60 Then w = p1.x - 8 - x
    End If

    hBtn = CreateWindowExA(0, "BUTTON", "Cuentagotas", WS_CHILD Or WS_VISIBLE Or WS_TABSTOP, _
                           x, y, w, h, hDlg, ID_GOTERO, 0, 0)
    If hBtn <> 0 Then
        SendMessageA hBtn, WM_SETFONT, SendMessageA(hCancel, WM_GETFONT, 0, 0), 1
    End If
End Sub



