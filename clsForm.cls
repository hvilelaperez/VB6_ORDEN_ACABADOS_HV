VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mConnect As String
Private Declare Function PutFocus Lib "user32" _
   Alias "SetFocus" _
  (ByVal hwnd As Long) As Long

Public Property Get Parent() As Object
    Set Parent = oMDIParent
End Property
Public Property Let Parent(ByVal vNewValue As Object)
    Set oMDIParent = vNewValue
End Property
Public Property Get Language() As Integer
    Language = iLanguage
End Property
Public Property Let Language(ByVal vNewValue As Integer)
    iLanguage = vNewValue
End Property
Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp = mCod_Empresa
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
    'gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
    'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
    'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vNewValue As String)
    'gsNomEmpresa = vnewvalue
End Property
Public Property Let Nom_Aplicacion(ByVal vNewValue As String)
    'gsNomAplicacion = vnewvalue
End Property
Public Property Let Nom_Opcion(ByVal vNewValue As String)
    vNomFor = vNewValue
End Property
Public Property Let UserName(ByVal vNewValue As String)
    vusu = vNewValue
End Property
Public Property Get UserName() As String
    UserName = vusu
End Property
Public Property Let ConnectEmpresa(ByVal vNewValue As String)
    mConnect = vNewValue
    cCONNECT = mConnect
End Property
Public Property Let ConnectSeguridad(ByVal vNewValue As String)
    cSEGURIDAD = vNewValue
End Property
Public Function GetForm(sFormName) As Object
sFormName = Trim(UCase(sFormName))
    Select Case sFormName
        Case "FRMSHOWCF_ORDPRO"
            Set GetForm = New frmShowCF_OrdPro
        Case "FRMACTUALIZACIONTICKETS"
            Set GetForm = New frmActualizacionTickets
        Case "FRMLECTURATICKETS"
            Set GetForm = New frmLecturaTickets
        Case "FRMRESUMENACTUALIZACION"
            Set GetForm = New frmResumenActualizacion
        Case "FRMLINEASPRODUCC"
            Set GetForm = New frmLineasProducc
        Case "FRMMANSECTORES"
            Set GetForm = New frmManSectores
        Case "FRMRPTSTOCKCORTE"
            Set GetForm = New frmRptStockCorte
        Case "FRMRPTSTOCKCOSTURANEW"
            Set GetForm = New frmRptStockCosturaNew
        Case "FRMLEETICKETSESPECMASIVA"
            Set GetForm = New frmLeeTicketsEspecMasiva
        Case "FRMSHOWCF_LOTETICKET"
            Set GetForm = New frmShowCF_LoteTicket
        Case "FRMOCPRENDAS"
            Set GetForm = New frmOAPrendas
        Case "FRMSHOWPRENDASPREINSPECCION"
            Set GetForm = New frmShowPrendasPreInspeccion
        Case "FRMSTOCKORDENACABADOS"
            Set GetForm = New frmStockOrdenAcabados
        Case "FRMSTOCKSENPREINSPECCION"
            Set GetForm = frmStocksEnPreInspeccion
        Case "FRMEMISIONPRODUCCIONCORTEDETALLAMODULO"
            Set GetForm = frmEmisionProduccionCorteDetallaModulo
        Case "FRMEMISIONHABILITADOCORTEDETALLAMODULO"
            Set GetForm = frmEmisionHabilitadoCorteDetallaModulo
        Case "FRMEMISIONDESPACHOCORTEDETALLAMODULO"
            Set GetForm = frmEmisionDespachoCorteDetallaModulo
        Case "FRMLECTURATICKETS2"
            Set GetForm = FrmLecturaTickets2
    End Select
End Function

Public Function OpenForm(ByVal strFormName As String, ByVal lngParentHwnd As Long) As Long

    Dim objForm As Form
    
    On Error GoTo eH

    'We don't want to allow creating multiple instances of the same form
    'so we return the existing form handle if it is in the Forms collection

    'Set objForm = GetFormVB6(strFormName)
    Set objForm = GetForm(strFormName)

    If objForm Is Nothing Then
        'Creates a new instance of the form
        Set objForm = VB.Forms.Add(strFormName)
        OpenForm = objForm.hwnd
    
    Else
        'If it is already open then return the handle
        OpenForm = objForm.hwnd
    
    End If
    
    Exit Function
    
eH:

    err.Clear
    OpenForm = 0 'Return Error
    
End Function

Public Function GetWindowBorderStyle(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowBorderStyle = -1
    Else
        GetWindowBorderStyle = objForm.BorderStyle
    End If

End Function

Public Sub SetWindowBorderStyle(ByVal lngHandle As Long, ByVal lngBorderStyle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If Not objForm Is Nothing Then
        ChangeFormBorder objForm, lngBorderStyle
    End If
 
End Sub

Public Function GetWindowTitle(ByVal lngHandle As Long) As String

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowTitle = ""
    Else
        GetWindowTitle = objForm.Caption
    End If

End Function

Public Function GetWindowWidth(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowWidth = 0
    Else
        GetWindowWidth = objForm.ScaleX(objForm.ScaleWidth, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowHeight(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowHeight = 0
    Else
        GetWindowHeight = objForm.ScaleX(objForm.ScaleHeight, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowState(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowState = 0
    Else
        GetWindowState = objForm.WindowState
    End If
    
End Function

Public Function GetStartUpPosition(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetStartUpPosition = 0
    Else
        GetStartUpPosition = objForm.StartUpPosition
    End If

End Function

Public Function ResizeForm(ByVal lngHandle As Long, ByVal lngAncho As Long, ByVal lngAlto As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then Exit Function

    On Error Resume Next
    
    objForm.Move 0, 0, objForm.ScaleX(lngAncho, vbPixels, vbTwips), objForm.ScaleY(lngAlto, vbPixels, vbTwips)

End Function

Public Function IsFormOpen(ByVal lngHandle As Long) As Boolean

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then
        IsFormOpen = False
    Else
        IsFormOpen = True
    End If

End Function

Public Function OpenFormCount() As Long

    OpenFormCount = VB.Forms.Count

End Function

Public Sub CloseForm(ByVal lngHandle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then Exit Sub
    
    Dim oform As Form
    Set oform = GetFormVB6("Frm_Toolbar")
    
    If Not oform Is Nothing Then
        Unload oform
    End If
    
    Unload objForm
End Sub

Public Function GetMessage(ByVal lngHandle As Long, ByRef strParameters As String) As String

    strParameters = gstrParameters
    GetMessage = gstrMessage

End Function

Public Sub DeleteMessage()

    gstrMessage = ""
    gstrParameters = ""

End Sub


'------------------------------------------------------------------------------
' Métodos privados
'------------------------------------------------------------------------------

Private Function GetFormVB6(ByVal strFormName As String) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.Name = strFormName Then
            Set GetFormVB6 = objForm
            Exit Function
        End If
    Next
    
    Set GetFormVB6 = Nothing

End Function

Private Function GetFormByHandle(ByVal lngHandle As Long) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.hwnd = lngHandle Then
            Set GetFormByHandle = objForm
            Exit Function
        End If
    Next
    
    Set GetFormByHandle = Nothing

End Function

'Public Function Showform(ByVal sform As String)
'    Main2 GetForm(sform)
'End Function

Public Sub PrintPreview(ByVal strFormName As String)
    Dim frm As Form
    Dim oGrx As GridEx
    Dim oControl As Control
    
    Set frm = GetFormVB6(strFormName)
    
    For Each oControl In frm.Controls
        If TypeOf oControl Is GridEX20.GridEx Then
            With oControl.PrinterProperties
                .RepeatHeaders = True
                .TranslateColors = True
                '.FooterString(jgexHFLeft) = Now
                'Right footer is set in the BeforePrintPage to indicate page number
            End With
            Load frmPreview
            frmPreview.Move frm.Left, frm.Top, frm.Width, frm.Height
            oControl.PrintPreview frmPreview.grPrev, False
            frmPreview.Show 1
            Set frmPreview = Nothing
            Exit For
        End If
    Next
    
End Sub

Public Sub GetControlFocus(ByVal lngHandle As Long)
On Error GoTo errx
    Dim Success As Long
    Dim SavedWnd As Long
    Dim moveLines As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

         
    'save the window handle of the control that currently has focus
    'If Not objForm.ActiveControl Is Nothing Then
       SavedWnd = objForm.ActiveControl.hwnd
    'End If
       
    'Restore the focus to the original control
    Call PutFocus(lngHandle)
    'If Not objForm.ActiveControl Is Nothing Then
        Call PutFocus(SavedWnd)
    'End If
errx:
    'err.Raise 12555, "Configuración", "Configurando Ventana"
    MsgBox "Configurando Ventana", vbInformation, "Configuración"
    'MsgBox ""
End Sub

Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vNewValue As String)
    sAnoPeriodoContableVigente = vNewValue
    sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)
End Property
