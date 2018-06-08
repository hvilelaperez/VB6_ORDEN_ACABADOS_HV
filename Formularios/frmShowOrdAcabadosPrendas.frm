VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmOAPrendas 
   Caption         =   "Orden de Acabados Prendas"
   ClientHeight    =   7755
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10935
   LinkTopic       =   "Form1"
   ScaleHeight     =   7755
   ScaleWidth      =   10935
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      Height          =   555
      Left            =   30
      TabIndex        =   11
      Top             =   7110
      Width           =   1305
   End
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
      Height          =   900
      Left            =   0
      TabIndex        =   1
      Top             =   -15
      Width           =   10935
      Begin VB.OptionButton optPendientes 
         Caption         =   "PENDIENTES"
         Height          =   195
         Left            =   165
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   1440
      End
      Begin VB.TextBox txtDes_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2025
         TabIndex        =   5
         Top             =   525
         Width           =   2925
      End
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   285
         Left            =   1380
         TabIndex        =   4
         Top             =   525
         Width           =   645
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6315
         TabIndex        =   3
         Top             =   525
         Width           =   2445
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   5835
         TabIndex        =   2
         Top             =   525
         Width           =   480
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   525
         Left            =   9525
         TabIndex        =   0
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Por N/P"
         Height          =   210
         Left            =   165
         TabIndex        =   7
         Top             =   555
         Width           =   1620
      End
      Begin VB.Label lblFabrica 
         AutoSize        =   -1  'True
         Caption         =   "FABRICA"
         Height          =   195
         Left            =   5100
         TabIndex        =   8
         Top             =   570
         Width           =   675
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5535
      Left            =   0
      TabIndex        =   9
      Top             =   900
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   9763
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowOrdAcabadosPrendas.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowOrdAcabadosPrendas.frx":0352
      Column(2)       =   "frmShowOrdAcabadosPrendas.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowOrdAcabadosPrendas.frx":04BE
      FormatStyle(2)  =   "frmShowOrdAcabadosPrendas.frx":05F6
      FormatStyle(3)  =   "frmShowOrdAcabadosPrendas.frx":06A6
      FormatStyle(4)  =   "frmShowOrdAcabadosPrendas.frx":075A
      FormatStyle(5)  =   "frmShowOrdAcabadosPrendas.frx":0832
      FormatStyle(6)  =   "frmShowOrdAcabadosPrendas.frx":08EA
      FormatStyle(7)  =   "frmShowOrdAcabadosPrendas.frx":09CA
      FormatStyle(8)  =   "frmShowOrdAcabadosPrendas.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmShowOrdAcabadosPrendas.frx":12CE
      PrinterProperties=   "frmShowOrdAcabadosPrendas.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   -30
      TabIndex        =   10
      Top             =   6450
      Width           =   10965
      _ExtentX        =   19341
      _ExtentY        =   1111
      Custom          =   $"frmShowOrdAcabadosPrendas.frx":17F8
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1343
      ControlHeigth   =   600
      ControlSeparator=   25
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10080
      Top             =   7200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmOAPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sCod_Fabrica As String
Dim strSQL As String
Dim sOpcion As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Private EsOpen As Integer
Private Sub cmdImprimir_Click()
If GridEX1.RowCount > 0 Then

    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
      Call Reporte
      Else
      Call ReporteOO
    End If

End If

End Sub
Private Sub ReporteOO()

On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Logo As String
Dim oConexOo As String
Dim UsuOo As String
Dim PswOo As String

    Dim strSQL As String
    Logo = ""
    strSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    oConexOo = DevuelveCampo(strSQL, cSEGURIDAD)
    
    strSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    UsuOo = DevuelveCampo(strSQL, cSEGURIDAD)
    
    strSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
    PswOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
    Ruta = vRuta & "\rptOrdenConfeccionPrendas.ots"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run sOpcion, txtCod_OrdPro, oConexOo, Logo, UsuOo, PswOo
    
    Set oo = Nothing
    
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
   
End Sub


Private Sub Reporte()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim strSQL As String
    Screen.MousePointer = 11
    Ruta = vRuta & "\rptOrdenConfeccionPrendas.xlt"
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.run "Reporte", GridEX1.ADORecordset
       Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    
    sOpcion = "1"
    VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = sSeguridad
    
    strSQL = "SELECT TIPO_ORDEN FROM TG_CONTROL"
    Option1.Caption = "POR " & DevuelveCampo(strSQL, cCONNECT)
End Sub


Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    BUSCAR
End Select
End Sub
Public Sub BUSCAR()
On Error GoTo Err_Buscar
Dim vBookmark As Variant

strSQL = "EXEC CF_SM_OrdPro_Prendas '" & sOpcion & "','" & sCod_Fabrica & "','" & Me.txtCod_OrdPro & "'"

vBookmark = GridEX1.Row

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Row = vBookmark

GridEX1.Columns("Cod_Fabrica").Visible = False
GridEX1.Columns("cod_ordpro").Width = 645
GridEX1.Columns("Cod_Present").Width = 900
GridEX1.Columns("Des_Present").Width = 2070
GridEX1.Columns("Num_Prendas").Width = 840
GridEX1.Columns("Num_Prendas_Paqueteadas").Width = 960
GridEX1.Columns("Num_Prendas_Terminadas").Width = 945
GridEX1.Columns("En_Estanteria").Width = 1155
GridEX1.Columns("En_Proceso").Width = 1065
GridEX1.Columns("Num_Mermas").Visible = False
GridEX1.Columns("Flg_Status").Visible = False
GridEX1.Columns("Cod_Tarifado").Width = 615
GridEX1.Columns("Cod_Variante_Tarifado").Width = 270
GridEX1.Columns("Des_Tarifado").Width = 1500
GridEX1.Columns("Fec_Creacion").Width = 1500

GridEX1.Columns("cod_ordpro").Caption = "N/P"
GridEX1.Columns("Cod_Present").Caption = "Present Prenda"
GridEX1.Columns("Des_Present").Caption = "Color"
GridEX1.Columns("Num_Prendas").Caption = "Prendas Recibidas"
GridEX1.Columns("Num_Prendas_Paqueteadas").Caption = "Prendas Paqueteadas"
GridEX1.Columns("Num_Prendas_Terminadas").Caption = "Prendas Terminadas"
GridEX1.Columns("En_Estanteria").Caption = "Prendas En Estantería"
GridEX1.Columns("En_Proceso").Caption = "Prendas En Proceso"
GridEX1.Columns("Num_Mermas").Caption = "Mermas"
GridEX1.Columns("Flg_Status").Caption = "Status"
GridEX1.Columns("Cod_Tarifado").Caption = "Tarifado"
GridEX1.Columns("Cod_Variante_Tarifado").Caption = "Variante Tarifado"
GridEX1.Columns("Des_Tarifado").Caption = "Descrip.Variante Tarif"
GridEX1.Columns("Fec_Creacion").Caption = "F/Creacion"

GridEX1.ColumnHeaderHeight = 500
GridEX1.FrozenColumns = 4
  
  
Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub Option1_Click()
    sOpcion = "2"
    Me.txtCod_OrdPro.SetFocus
End Sub

Private Sub optPendientes_Click()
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
                Me.FunctBuscar.SetFocus
            Else
                'MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
            End If
        End If
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERARPAQ"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmOCPrendas_GenerarPaquetes
            frmOCPrendas_GenerarPaquetes.sCod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_GenerarPaquetes.codOrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_GenerarPaquetes.codPresentacion = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_GenerarPaquetes.codTarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_GenerarPaquetes.codVarianteTarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            
            Set frmOCPrendas_GenerarPaquetes.oParent = Me
            frmOCPrendas_GenerarPaquetes.Cargar
            frmOCPrendas_GenerarPaquetes.Show vbModal
            Set frmOCPrendas_GenerarPaquetes = Nothing
        Case "VERPAQUETES"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmOCPrendas_Paquetes
            Set frmOCPrendas_Paquetes.oParent = Me
            frmOCPrendas_Paquetes.cod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_Paquetes.cod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_Paquetes.cod_Present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_Paquetes.cod_Tarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_Paquetes.cod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            frmOCPrendas_Paquetes.Cargar
            
            
            frmOCPrendas_Paquetes.Show vbModal
            Set frmOCPrendas_Paquetes = Nothing
        Case "GENERARTICKETS"
            If GridEX1.RowCount > 0 Then
                GenerarTicketsTotal
            End If
        Case "GENERATICKETSPARCIAL"
'            Load frmOCPrendas_GenTickets
'            frmOCPrendas_GenTickets.Show vbModal
'            Set frmOCPrendas_GenTickets = Nothing
            
            If GridEX1.RowCount > 0 Then
            Load frmOCPrendas_GenTickets
            
            frmOCPrendas_GenTickets.sCod_Fabrica = txtAbr_Fabrica.Text
            frmOCPrendas_GenTickets.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_GenTickets.sCod_Present = GridEX1.Value(GridEX1.Columns("Cod_Present").Index)
            frmOCPrendas_GenTickets.sDes_Present = GridEX1.Value(GridEX1.Columns("Des_Present").Index)
            frmOCPrendas_GenTickets.sCod_Tarifado = GridEX1.Value(GridEX1.Columns("Cod_Tarifado").Index)
            frmOCPrendas_GenTickets.sCod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("Cod_Variante_Tarifado").Index)
            frmOCPrendas_GenTickets.CargarOperaciones
            frmOCPrendas_GenTickets.CargarPaquetes
            frmOCPrendas_GenTickets.Show vbModal
            Set frmOCPrendas_GenTickets = Nothing
        End If
                        
        Case "CAMBIODELINEA"
            Load frmOCPrendas_CambioLinea
            frmOCPrendas_CambioLinea.cod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_CambioLinea.txtCod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_CambioLinea.txtNom_Fabrica = DevuelveCampo("SELECT Nom_Fabrica FROM TG_Fabrica where cod_fabrica='" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "'", cCONNECT)
            frmOCPrendas_CambioLinea.cod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_CambioLinea.txtCod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_CambioLinea.cod_Present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_CambioLinea.txtPresent = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_CambioLinea.cod_Tarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_CambioLinea.txtCodTarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_CambioLinea.cod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            frmOCPrendas_CambioLinea.txtCodVarianteTarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            Set frmOCPrendas_CambioLinea.oParent = Me
            frmOCPrendas_CambioLinea.Show vbModal
            Set frmOCPrendas_CambioLinea = Nothing
        Case "OPERACIONES"
            If GridEX1.RowCount = 0 Then Exit Sub
            frmOCPrendas_Operaciones.varCod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_Operaciones.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_Operaciones.varcodTarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_Operaciones.varcodVarianteTarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            frmOCPrendas_Operaciones.varCod_present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_Operaciones.CargarOperaciones
            frmOCPrendas_Operaciones.Show vbModal
            Set frmOCPrendas_Operaciones = Nothing
           
        Case "STOCKSPORLINEA"

            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmOCPrendas_StocksporLinea
            Set frmOCPrendas_StocksporLinea.oParent = Me
            frmOCPrendas_StocksporLinea.cod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmOCPrendas_StocksporLinea.cod_OrdPro = GridEX1.Value(GridEX1.Columns("cod_ordPro").Index)
            frmOCPrendas_StocksporLinea.cod_Present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
            frmOCPrendas_StocksporLinea.cod_Tarifado = GridEX1.Value(GridEX1.Columns("cod_tarifado").Index)
            frmOCPrendas_StocksporLinea.cod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("cod_variante_Tarifado").Index)
            frmOCPrendas_StocksporLinea.Cargar
            
            
            frmOCPrendas_StocksporLinea.Show vbModal
            Set frmOCPrendas_StocksporLinea = Nothing
        Case "SALIR"
            Unload Me
    End Select
        
End Sub

Private Sub GenerarTicketsTotal()
On Error GoTo errores
Dim ssql As String

ssql = "CS_GENERA_ARCHIVO_TICKETS_TOTAL_PRENDAS '$','$','$','$','$','$','$'"
ssql = VBsprintf(ssql, txtAbr_Fabrica.Text, GridEX1.Value(GridEX1.Columns("cod_ordpro").Index), GridEX1.Value(GridEX1.Columns("Cod_Present").Index), GridEX1.Value(GridEX1.Columns("Cod_Tarifado").Index), GridEX1.Value(GridEX1.Columns("Cod_Variante_Tarifado").Index), "", "")
ExecuteCommandSQL cCONNECT, ssql
    

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Exit Sub

errores:
    errores err.Number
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

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub
