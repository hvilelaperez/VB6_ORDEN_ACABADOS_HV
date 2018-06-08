VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEmisionDespachoCorteDetallaModulo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Emisión Producción Despacho Corte"
   ClientHeight    =   915
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   915
   ScaleWidth      =   6810
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdImpResumido 
      Caption         =   "&Imprimir Resumido"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   4140
      TabIndex        =   7
      Top             =   210
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   30
      TabIndex        =   4
      Top             =   -60
      Width           =   6765
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   5340
         TabIndex        =   3
         Top             =   270
         Width           =   1245
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   2850
         TabIndex        =   2
         Top             =   270
         Width           =   1245
      End
      Begin MSComCtl2.DTPicker dtpFechaINI 
         Height          =   285
         Left            =   30
         TabIndex        =   0
         Top             =   480
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   503
         _Version        =   393216
         Format          =   88866817
         CurrentDate     =   39829
      End
      Begin MSComCtl2.DTPicker dtpFechaFIN 
         Height          =   285
         Left            =   1410
         TabIndex        =   1
         Top             =   480
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   503
         _Version        =   393216
         Format          =   88866817
         CurrentDate     =   39829
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "FECHA FIN"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   1410
         TabIndex        =   6
         Top             =   255
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "FECHA INICIO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   30
         TabIndex        =   5
         Top             =   255
         Width           =   1080
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmEmisionDespachoCorteDetallaModulo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private strSQL As String


Private Sub cmdImpResumido_Click()
    If dtpFechaFIN.Value - dtpFechaINI > 60 Then
        MsgBox "El rango de fechas seleccionado excede los 60 dias" & vbNewLine & _
               "permitidos para realizar la impresión......", vbExclamation, Me.Caption
        dtpFechaINI.SetFocus
        Exit Sub
    End If
    Dim sFechaINI As String
    Dim sFechaFIN As String
    
    sFechaINI = FormatDateTime(dtpFechaINI.Value, vbShortDate)
    sFechaFIN = FormatDateTime(dtpFechaFIN.Value, vbShortDate)
    
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '3'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    Dim oRsModulos As Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '2'"
    Set oRsModulos = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptEmisionDespachoCorteResumidoModulo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ " & sFechaINI & " - " & sFechaFIN & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub Form_Load()
    dtpFechaINI.Value = Date
    dtpFechaFIN.Value = Date
End Sub

Private Sub cmdImprimir_Click()
    If dtpFechaFIN.Value - dtpFechaINI > 60 Then
        MsgBox "El rango de fechas seleccionado excede los 60 dias" & vbNewLine & _
               "permitidos para realizar la impresión......", vbExclamation, Me.Caption
        dtpFechaINI.SetFocus
        Exit Sub
    End If
    Dim sFechaINI As String
    Dim sFechaFIN As String
    
    sFechaINI = FormatDateTime(dtpFechaINI.Value, vbShortDate)
    sFechaFIN = FormatDateTime(dtpFechaFIN.Value, vbShortDate)
    
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '1'"
    
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    Dim oRsModulos As Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '2'"
    Set oRsModulos = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Dim oRsTemp As Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '4'"
    Set oRsTemp = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
    Dim oRsCliente As Recordset
    
    strSQL = "EXEC CO_EMISION_REPORTE_DESPACHO_CORTE '" & sFechaINI & "', '" & sFechaFIN & "', '5'"
    Set oRsCliente = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
        
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptEmisionDespachoCorteDetalleModulo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ " & sFechaINI & " - " & sFechaFIN & " ]"
    oo.Run "reporte", sRutaLogo, oRs, oRsModulos, oRsTemp, oRsCliente, sFechaINI, sFechaFIN, sTitulo
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Frame1_DragDrop(Source As Control, X As Single, Y As Single)

End Sub
