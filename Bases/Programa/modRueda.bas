Attribute VB_Name = "modRueda"
Option Explicit

' Rueda del mouse para frames/paginas con scroll del formulario (MSForms no la trae).
#If VBA7 Then
Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)
Private hGancho As LongPtr
#Else
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private hGancho As Long
#End If

Private Const WH_MOUSE_LL As Long = 14
Private Const WM_MOUSEWHEEL As Long = &H20A

Private frmRef As Object
Private enProc As Boolean            ' evita que el gancho se ejecute dentro de si mismo
Public GanchoOcupado As Boolean      ' True = el formulario esta armando controles: el gancho no toca nada

Public Sub PonerGanchoRueda(ByVal f As Object)
    If hGancho <> 0 Then Exit Sub
    Set frmRef = f
    enProc = False
    GanchoOcupado = False
    hGancho = SetWindowsHookEx(WH_MOUSE_LL, AddressOf ProcRueda, GetModuleHandle(vbNullString), 0)
End Sub

Public Sub QuitarGanchoRueda()
    If hGancho <> 0 Then
        UnhookWindowsHookEx hGancho
        hGancho = 0
    End If
    Set frmRef = Nothing
End Sub

#If VBA7 Then
Private Function ProcRueda(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim hw As LongPtr
#Else
Private Function ProcRueda(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim hw As Long
#End If
    Dim datos As Long
    Dim delta As Long
    Dim cap As String

    On Error Resume Next
    If nCode >= 0 Then
        If wParam = WM_MOUSEWHEEL Then
            If Not enProc Then
                If Not GanchoOcupado Then
                    If Not frmRef Is Nothing Then
                        enProc = True
                        cap = frmRef.Caption
                        If Len(cap) = 0 Then
                            hw = FindWindow("ThunderDFrame", vbNullString)
                        Else
                            hw = FindWindow("ThunderDFrame", cap)
                        End If
                        If hw = GetForegroundWindow() Then
                            CopyMemory datos, ByVal (lParam + 8), 4
                            delta = (datos And &HFFFF0000) \ &H10000
                            If delta <> 0 Then frmRef.RuedaMouse delta
                        End If
                        enProc = False
                    End If
                End If
            End If
        End If
    End If
    ProcRueda = CallNextHookEx(hGancho, nCode, wParam, lParam)
End Function
