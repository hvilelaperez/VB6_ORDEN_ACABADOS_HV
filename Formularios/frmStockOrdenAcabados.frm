VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmStockOrdenAcabados 
   Caption         =   "+"
   ClientHeight    =   2460
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8625
   LinkTopic       =   "Form1"
   ScaleHeight     =   2460
   ScaleWidth      =   8625
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2040
      Left            =   0
      TabIndex        =   0
      Top             =   -15
      Width           =   8625
      Begin VB.OptionButton optPaquetesEnProcesosPrendas 
         Caption         =   "Paquetes en Procesos - Prendas"
         Height          =   360
         Left            =   150
         TabIndex        =   11
         Top             =   1470
         Width           =   1710
      End
      Begin VB.OptionButton optlinea 
         Caption         =   "Por Linea"
         Height          =   195
         Left            =   165
         TabIndex        =   10
         Top             =   1155
         Width           =   1080
      End
      Begin VB.TextBox txtCod_LinProDst 
         Height          =   285
         Left            =   1980
         MaxLength       =   3
         TabIndex        =   9
         Top             =   1110
         Width           =   645
      End
      Begin VB.TextBox txtDes_LinProDst 
         Height          =   285
         Left            =   2625
         TabIndex        =   8
         Top             =   1110
         Width           =   5235
      End
      Begin VB.OptionButton opttotal 
         Caption         =   "Total"
         Height          =   195
         Left            =   165
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   900
      End
      Begin VB.TextBox txtDes_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2625
         TabIndex        =   4
         Top             =   705
         Width           =   2085
      End
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   285
         Left            =   1980
         TabIndex        =   3
         Top             =   705
         Width           =   645
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5895
         TabIndex        =   2
         Top             =   705
         Width           =   1965
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   5415
         TabIndex        =   1
         Top             =   705
         Width           =   480
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Por N/P"
         Height          =   195
         Left            =   165
         TabIndex        =   6
         Top             =   750
         Width           =   1440
      End
      Begin VB.Label lblFabrica 
         Caption         =   "F·brica"
         Height          =   195
         Left            =   4800
         TabIndex        =   7
         Top             =   780
         Width           =   630
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   420
      Left            =   2985
      TabIndex        =   12
      Top             =   2040
      Width           =   2670
      _ExtentX        =   4710
      _ExtentY        =   741
      Custom          =   $"frmStockOrdenAcabados.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   400
      ControlSeparator=   25
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   2310
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStockOrdenAcabados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sCod_Fabrica As String
Dim strSQL As String
Dim sOpcion As String

Public codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub Form_Load()
    Dim sSeguridad  As String
    
    sOpcion = "1"
    
    VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica
    '
    'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    'Me.FunctButt1.FunctionsUser = sSeguridad
    
    strSQL = "SELECT TIPO_ORDEN FROM TG_CONTROL"
    Option1.Caption = "POR " & DevuelveCampo(strSQL, cCONNECT)
End Sub

Private Sub Option1_Click()
    sOpcion = "2"
    Me.txtCod_OrdPro.SetFocus
End Sub

Private Sub optLinea_Click()
    sOpcion = "3"
    Me.txtCod_LinProDst.SetFocus
End Sub

Private Sub opttotal_Click()
    sOpcion = "1"
End Sub

Private Sub txtCod_OrdPro_GotFocus()
    SelectionText txtCod_OrdPro
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim ssql As String
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            Me.txtCod_OrdPro.Text = Format(Trim(Me.txtCod_OrdPro.Text), "00000")
            If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & sCod_Fabrica & "' AND cod_ordpro = '" & Me.txtCod_OrdPro.Text & "'", cCONNECT) > 0 Then
                'strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtCod_Fabrica.Text) & "'"
                Me.txtDes_OrdPro.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & sCod_Fabrica & "' AND a.Cod_OrdPro = '" & Me.txtCod_OrdPro.Text & "'", cCONNECT)
                Me.FunctButt1.SetFocus
            Else
                'MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
            End If
        End If
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If optPaquetesEnProcesosPrendas.Value = True Then
                sOpcion = Empty
                Call Reporte_PaqueteEnProcesosPrendas
            Else
                Call Reporte
            End If
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub Reporte()
Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockOrdenConf.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", sOpcion, txtAbr_Fabrica.Text, txtCod_OrdPro.Text, "CS", txtCod_LinProDst.Text, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte_PaqueteEnProcesosPrendas()
    Dim oo As Object
    Dim oRs As New Recordset
    Dim sRutaLogo As String

    strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
    strSQL = "cf_muestra_paquetes_stock_prendas"
    
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptPaquetesEnProcesosPrendas.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False

    oo.Run "reporte", sRutaLogo, oRs
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT ABr_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        sCod_Fabrica = DevuelveCampo(ssql, cCONNECT)

        'Desopt "A"
        'optOrdProd.Value = True
        
    End If
End Sub

Private Sub txtCod_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_LinProDst.Text) = "" Then
            Call Me.BuscaLinea(3)
        Else
            Call Me.BuscaLinea(1)
        End If
    End If
End Sub

Public Sub BuscaLinea(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM CF_Lineas_Produccion WHERE Cod_SecConf='CS' and"
    Me.txtCod_LinProDst = Trim(Me.txtCod_LinProDst)
    Me.txtDes_LinProDst = Trim(Me.txtDes_LinProDst)

    Select Case opcion
        Case 1: strSQL = strSQL & " Cod_LinPro   like '%" & Trim(Me.txtCod_LinProDst) & "%'  "
        Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(Me.txtDes_LinProDst) & "%' "
        Case 3: strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM CF_Lineas_Produccion  where  Cod_SecConf='CS'"
    End Select
    
    Me.txtCod_LinProDst = ""
    Me.txtDes_LinProDst = ""
    With frmBusqGeneralNew
        frmBusqGeneralNew.Ancho = 4000
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        frmBusqGeneralNew.DGridLista.Columns(2).Width = 1500
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If codigo <> "" Then
            Me.txtCod_LinProDst = RTrim(codigo)
            Me.txtDes_LinProDst = RTrim(Descripcion)
'            Me.GridEX1.SetFocus
        End If
        
            FunctButt1.SetFocus
    End With
    Unload frmBusqGeneralNew
    Set frmBusqGeneralNew = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtDes_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDes_LinProDst.Text) = "" Then
        Call Me.BuscaLinea(3)
      Else
         Call Me.BuscaLinea(2)
      End If
    End If
End Sub
