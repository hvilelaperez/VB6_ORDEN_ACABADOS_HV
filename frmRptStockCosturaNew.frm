VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptStockCosturaNew 
   Caption         =   "Reporte Stocks en Costura"
   ClientHeight    =   4650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6750
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   4650
   ScaleWidth      =   6750
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir con Imagen"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   1560
      TabIndex        =   19
      Top             =   3960
      Width           =   1455
   End
   Begin VB.Frame Frame4 
      Caption         =   "Solicitud de Datos"
      Height          =   2355
      Left            =   165
      TabIndex        =   16
      Top             =   90
      Width           =   3135
      Begin VB.TextBox txtDias 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1455
         TabIndex        =   1
         Text            =   "5"
         Top             =   1095
         Width           =   675
      End
      Begin MSComCtl2.DTPicker dtpFec_Inicial 
         Height          =   315
         Left            =   1455
         TabIndex        =   0
         Top             =   405
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   87359489
         CurrentDate     =   37565
      End
      Begin VB.Label Label1 
         Caption         =   "Paquetes atrazados con mas de n dias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   165
         TabIndex        =   18
         Top             =   975
         Width           =   1305
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Ingreso a Linea Desde el"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   165
         TabIndex        =   17
         Top             =   390
         Width           =   1305
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Nivel de Reporte"
      Height          =   1095
      Left            =   165
      TabIndex        =   13
      Top             =   2595
      Width           =   3135
      Begin VB.OptionButton optNivelNPColor 
         Caption         =   "N/P - O/Corte"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   420
         TabIndex        =   6
         Top             =   555
         Value           =   -1  'True
         Width           =   2175
      End
      Begin VB.OptionButton optNivelOP 
         Caption         =   "N/P"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   420
         TabIndex        =   5
         Top             =   240
         Width           =   2175
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo de Reporte"
      Height          =   2370
      Left            =   3435
      TabIndex        =   12
      Top             =   105
      Width           =   3135
      Begin VB.ListBox lstLineas 
         Enabled         =   0   'False
         Height          =   840
         ItemData        =   "frmRptStockCosturaNew.frx":0000
         Left            =   1050
         List            =   "frmRptStockCosturaNew.frx":0002
         TabIndex        =   15
         Top             =   1335
         Width           =   1695
      End
      Begin VB.TextBox txtDes_LinProDst 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1050
         TabIndex        =   14
         Top             =   975
         Width           =   1680
      End
      Begin VB.TextBox txtCod_LinProDst 
         Height          =   285
         Left            =   405
         MaxLength       =   3
         TabIndex        =   4
         Top             =   975
         Width           =   600
      End
      Begin VB.OptionButton optRelacionLineas 
         Caption         =   "Selección de Lineas Propias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   420
         TabIndex        =   3
         Top             =   615
         Width           =   2550
      End
      Begin VB.OptionButton optTodasLineasPropias 
         Caption         =   "Todas Lineas Propias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   420
         TabIndex        =   2
         Top             =   270
         Value           =   -1  'True
         Width           =   2550
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ordenado por :"
      Height          =   1095
      Left            =   3435
      TabIndex        =   11
      Top             =   2595
      Width           =   3135
      Begin VB.OptionButton optLinea 
         Caption         =   "Linea - O/P"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   420
         TabIndex        =   7
         Top             =   345
         Value           =   -1  'True
         Width           =   1230
      End
      Begin VB.OptionButton optOPLinea 
         Caption         =   "O/P -Linea"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   420
         TabIndex        =   8
         Top             =   705
         Width           =   1320
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   3360
      TabIndex        =   9
      Top             =   3960
      Width           =   1455
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   5160
      TabIndex        =   10
      Top             =   3960
      Width           =   1455
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   3960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptStockCosturaNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sTipoReporte As String
Public sNivelReporte As String
Public sOrderbyReporte As String
Public sRelacionLineas As String
Public Codigo As String
Public Descripcion As String

Private Sub cmdImprimir_Click()
    
    Dim EsOpen As Integer
    
    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
        Reporte
    Else
        ReporteOO
    End If
    
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Command1_Click()
Reporte2
End Sub

Private Sub Form_Load()
    dtpFec_Inicial.Value = DateAdd("D", -15, Date)
    sTipoReporte = "T"
    sNivelReporte = "C"
    sOrderbyReporte = "L"
End Sub

Private Sub Option1_Click()
    sTipoReporte = "P"
End Sub

Private Sub optLinea_Click()
    sOrderbyReporte = "L"
End Sub

Private Sub optNivelNPColor_Click()
    sNivelReporte = "C"
End Sub

Private Sub optNivelOP_Click()
    sNivelReporte = "O"
End Sub

Private Sub optOPLinea_Click()
    sOrderbyReporte = "O"
End Sub

Private Sub optRelacionLineas_Click()
    sTipoReporte = "P"

End Sub

Private Sub optTodasLineasPropias_Click()
    sTipoReporte = "T"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Dim sEmpresa As String
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    If optRelacionLineas.Value Then
       sRelacionLineas = lst_Lineas
       If sRelacionLineas = "" Then
          Exit Sub
       End If
    Else
       sRelacionLineas = ""
    End If

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockCosturaPropiaxLinea.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.run "reporte", Me.dtpFec_Inicial.Value, Me.txtDias.Text, sTipoReporte, sNivelReporte, sRelacionLineas, sOrderbyReporte, cCONNECT, sEmpresa
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"

End Sub

Sub ReporteOO()

On Error GoTo hand
    Dim oo As Object
    Dim Ruta As String
    Dim Logo As String
    Dim oConexOo As String
    Dim UsuOo  As String
    Dim PswOo  As String
    
    Dim sEmpresa As String
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    If optRelacionLineas.Value Then
    sRelacionLineas = lst_Lineas
    If sRelacionLineas = "" Then
       Exit Sub
    End If
    Else
    sRelacionLineas = ""
    End If

    Dim strSQL As String
    Logo = ""
    strSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    oConexOo = DevuelveCampo(strSQL, cSEGURIDAD)
    
    strSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    UsuOo = DevuelveCampo(strSQL, cSEGURIDAD)
    
    strSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    PswOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
    Ruta = vRuta & "\RptStockCosturaPropiaxLinea.ots"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run Me.dtpFec_Inicial.Value, Me.txtDias.Text, sTipoReporte, sNivelReporte, sRelacionLineas, sOrderbyReporte, sEmpresa, oConexOo, Logo, UsuOo, PswOo
    
    Set oo = Nothing
    
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
    
End Sub



Sub Reporte2()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sEmpresa As String
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    If optRelacionLineas.Value Then
       sRelacionLineas = lst_Lineas
       If sRelacionLineas = "" Then
          Exit Sub
       End If
    Else
       sRelacionLineas = ""
    End If

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockCosturaPropiaxLineaImagen.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.run "reporte", Me.dtpFec_Inicial.Value, Me.txtDias.Text, sTipoReporte, sNivelReporte, sRelacionLineas, sOrderbyReporte, cCONNECT, sEmpresa
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"

End Sub


Private Sub txtCod_LinProDst_KeyPress(KeyAscii As Integer)
On Error GoTo Errox
Dim iRet As String
Dim sRet As String
Dim mRS As ADODB.Recordset

Dim ssql As String
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset


    If KeyAscii = vbKeyReturn Then
          If RTrim(txtCod_LinProDst.Text) <> "" Then
                   Set mRS = GetDataSet(cCONNECT, "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS' ,'" & txtCod_LinProDst & "'")
                   If Not mRS.EOF Then
                        txtCod_LinProDst.Text = mRS!cod_LinPro
                        txtDes_LinProDst.Text = mRS!Descripcion
                        lstLineas.AddItem txtCod_LinProDst.Text
                        txtCod_LinProDst.Text = ""
                        txtCod_LinProDst.SetFocus
                   End If
                   mRS.Close
                   Set mRS = Nothing
          Else
              ssql = "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS',''"
              Set oTipo.oParent = Me
              oTipo.sQuery = ssql
              
              oTipo.Cargar_Datos
              oTipo.Show vbModal
              If Codigo <> "" Then
                  txtCod_LinProDst.Text = Trim(Codigo)
                  txtDes_LinProDst.Text = Trim(Descripcion)
                  lstLineas.AddItem txtCod_LinProDst.Text
                  txtCod_LinProDst.Text = ""
                  txtCod_LinProDst.SetFocus
              End If
              Set oTipo = Nothing
              Set rs = Nothing
              
          End If
    End If
    Exit Sub
Errox:
    errores err.Number
End Sub


Private Function lst_Lineas() As String
Dim sLineas As String
Dim i As Integer
    If lstLineas.ListCount <= 0 Then
        Aviso "Debe seleccionar al menos una Linea de Producción", 1
        Exit Function
    End If
     
    sLineas = ""
    For i = 0 To lstLineas.ListCount - 1
        lstLineas.ListIndex = i
        sLineas = sLineas & lstLineas.Text
        If i <> lstLineas.ListCount - 1 Then
            sLineas = sLineas & ","
        End If
    Next
lst_Lineas = sLineas
End Function

