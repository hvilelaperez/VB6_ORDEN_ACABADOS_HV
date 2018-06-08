Attribute VB_Name = "clsIpHost"

Option Explicit


'Declaración de las Api Winsock
'******************************************************

'Constantes
 Const MIN_SOCKETS_REQD As Long = 1
 Const WS_VERSION_MAJOR As Long = &H101 \ &H100 And &HFF&
 Const WS_VERSION_MINOR As Long = &H101 And &HFF&
 Const SOCKET_ERROR As Long = -1
 Const WSADESCRIPTION_LEN = 257
 Const WSASYS_STATUS_LEN = 129
 Const MAX_WSADescription = 256
 Const MAX_WSASYSStatus = 128
 Const ERR_SUCCEEDED As Long = &H0


'Estructuras
Private Type WSAData
    wVersion As Integer
    wHighVersion As Integer
    szDescription(0 To MAX_WSADescription) As Byte
    szSystemStatus(0 To MAX_WSASYSStatus) As Byte
    wMaxSockets As Integer
    wMaxUDPDG As Integer
    dwVendorInfo As Long
End Type
Private Type WSADataInfo
    wVersion As Integer
    wHighVersion As Integer
    szDescription As String * WSADESCRIPTION_LEN
    szSystemStatus As String * WSASYS_STATUS_LEN
    iMaxSockets As Integer
    iMaxUdpDg As Integer
    lpVendorInfo As String
End Type
Private Type HOSTENT
    hName As Long
    hAliases As Long
    hAddrType As Integer
    hLen As Integer
    hAddrList As Long
End Type


Private Declare Function WSAStartup Lib "wsock32.dll" ( _
    ByVal VersionReq As Long, _
    WSADataReturn As WSAData) As Long
Private Declare Function WSACleanup Lib "wsock32.dll" () As Long
Private Declare Function inet_addr Lib "wsock32.dll" (ByVal s As String) As Long

Private Declare Function gethostbyaddr Lib "wsock32.dll" ( _
    haddr As Long, _
    ByVal hnlen As Long, _
    ByVal addrtype As Long) As Long

Private Declare Function gethostbyname Lib "WSOCK32" (ByVal szHost As String) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    xDest As Any, _
    xSource As Any, _
    ByVal nb As Long)

Private Declare Sub CopyMemoryIP Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, _
                                ByVal hpvSource As Long, ByVal cbCopy As Long)

Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenA" (lpString As Any) As Long

Public Function recuperar_Nombre_Host(ByVal direccion_IP As String) As String
Dim PH As Long, hDir As Long, nb As Long

If inicializar_socket() Then

hDir = inet_addr(direccion_IP)

'Si devuelve -1 dió error
If hDir <> -1 Then
   
   PH = gethostbyaddr(hDir, 4, 2)
   If PH <> 0 Then
      CopyMemory PH, ByVal PH, 4
      nb = lstrlen(ByVal PH)
   If nb > 0 Then
      direccion_IP = Space$(nb)
      CopyMemory ByVal direccion_IP, ByVal PH, nb
      recuperar_Nombre_Host = direccion_IP
   End If
   Else
       MsgBox "Error."
   End If
       Remover_Socket
   Else
       MsgBox "La dirección Ip no es válida."
   End If
Else
   MsgBox "Error"
End If

End Function



'Función que obtiene la dirección IP
'####################################
Public Function recuperar_IP(ByVal Nombre_Host As String) As String
    
    Dim lHost As Long, T_Host As HOSTENT, ipDir As Long
    Dim tIP() As Byte, I As Integer, sIP As String
    
    If Not inicializar_socket() Then
        recuperar_IP = ""
        Exit Function
    End If


    Nombre_Host = Trim$(Nombre_Host)
    
    lHost = gethostbyname(Nombre_Host)
    
    If lHost = 0 Then
        recuperar_IP = ""
        MsgBox "Error"
        Remover_Socket
        Exit Function
    End If
    
    CopyMemoryIP T_Host, lHost, Len(T_Host)
    CopyMemoryIP ipDir, T_Host.hAddrList, 4
    ReDim tIP(1 To T_Host.hLen)
    CopyMemoryIP tIP(1), ipDir, T_Host.hLen
    
    For I = 1 To T_Host.hLen
        sIP = sIP & tIP(I) & "."
    Next
    
    recuperar_IP = Mid$(sIP, 1, Len(sIP) - 1)
    
    Remover_Socket

End Function


Private Function inicializar_socket() As Boolean
    Dim w As WSAData, slb As String, shb As String
    
    If WSAStartup(&H101, w) <> ERR_SUCCEEDED Then
        MsgBox "Error"
        inicializar_socket = False
        Exit Function
    End If
    If w.wMaxSockets < MIN_SOCKETS_REQD Then
        MsgBox "Error"
        inicializar_socket = False
        Exit Function
    End If
    If LB(w.wVersion) < WS_VERSION_MAJOR Or (LB(w.wVersion) _
            = WS_VERSION_MAJOR And HB(w.wVersion) < WS_VERSION_MINOR) Then
        
        shb = CStr(HB(w.wVersion))
        slb = CStr(LB(w.wVersion))
        MsgBox "Error"
        inicializar_socket = False
        Exit Function
    End If
    
    inicializar_socket = True

End Function

Private Function HB(ByVal wParam As Integer)
    HB = wParam \ &H100 And &HFF&
End Function
Private Function LB(ByVal wParam As Integer)
    LB = wParam And &HFF&
End Function
Private Sub Remover_Socket()
    If WSACleanup() <> ERR_SUCCEEDED Then
        MsgBox "Socket error occurred in Cleanup."
    End If
End Sub
 





