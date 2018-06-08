VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmOCPrendas_Paquetes 
   Caption         =   "Paquetes O/Confec Prendas"
   ClientHeight    =   7395
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12330
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   12330
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraLista 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6705
      Left            =   45
      TabIndex        =   1
      Top             =   0
      Width           =   12210
      Begin VB.Frame frModificaNroPrendas 
         Caption         =   "Modificar Numero de Prendas"
         Height          =   1455
         Left            =   4080
         TabIndex        =   4
         Top             =   2880
         Width           =   3975
         Begin VB.TextBox txtNumeroPrendas 
            Height          =   285
            Left            =   1950
            TabIndex        =   0
            Top             =   420
            Width           =   1575
         End
         Begin FunctionsButtons.FunctButt FunctButt1 
            Height          =   510
            Left            =   840
            TabIndex        =   6
            Top             =   840
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"frmOCPrendas_Paquetes.frx":0000
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label1 
            Caption         =   "Numero de Prendas : "
            Height          =   255
            Left            =   300
            TabIndex        =   5
            Top             =   450
            Width           =   1695
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   6510
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   11970
         _ExtentX        =   21114
         _ExtentY        =   11483
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmOCPrendas_Paquetes.frx":0096
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmOCPrendas_Paquetes.frx":03B0
         Column(2)       =   "frmOCPrendas_Paquetes.frx":0478
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmOCPrendas_Paquetes.frx":051C
         FormatStyle(2)  =   "frmOCPrendas_Paquetes.frx":0654
         FormatStyle(3)  =   "frmOCPrendas_Paquetes.frx":0704
         FormatStyle(4)  =   "frmOCPrendas_Paquetes.frx":07B8
         FormatStyle(5)  =   "frmOCPrendas_Paquetes.frx":0890
         FormatStyle(6)  =   "frmOCPrendas_Paquetes.frx":0948
         ImageCount      =   1
         ImagePicture(1) =   "frmOCPrendas_Paquetes.frx":0A28
         PrinterProperties=   "frmOCPrendas_Paquetes.frx":0D42
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   510
      Left            =   7200
      TabIndex        =   3
      Top             =   6720
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmOCPrendas_Paquetes.frx":0F1A
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmOCPrendas_Paquetes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public cod_Fabrica As String
Public cod_OrdPro As String
Public cod_Tarifado As String
Public cod_Variante_Tarifado As String
Public cod_Present As String
Public oParent As Object
Dim strSQL As String
Dim sOpcion As String
Dim numPrendas As Double

Public Sub Cargar()
On Error GoTo Err_Buscar
    
strSQL = "EXEC CF_SM_Cf_OrdPro_Paquetes_Prendas '" & _
           cod_Fabrica & "','" & _
           cod_OrdPro & "','" & _
           cod_Tarifado & "','" & _
           cod_Variante_Tarifado & "','" & _
           cod_Present & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 8
  
GridEX1.ColumnHeaderHeight = 500
GridEX1.Columns("Cod_Fabrica").Width = 0
GridEX1.Columns("Cod_OrdPro").Width = 0
GridEX1.Columns("Cod_Tarifado").Width = 0
GridEX1.Columns("Cod_Variante_Tarifado").Width = 0
GridEX1.Columns("Cod_Present").Width = 0
GridEX1.Columns("Fec_Habilitado").Width = 0

GridEX1.Columns("Num_Paquete_Origen").Width = 0
GridEX1.Columns("Num_Paquete_Destino").Width = 0
GridEX1.Columns("Cod_EstPro").Width = 0
GridEX1.Columns("Num_a_saldos").Width = 0
GridEX1.Columns("Num_Ajuste_Terceros").Width = 0
GridEX1.Columns("Cod_Usuario_A_Saldos").Width = 0
GridEX1.Columns("Fec_Registro_A_Saldos").Width = 0
GridEX1.Columns("PC_Registro_A_Saldos").Width = 0
GridEX1.Columns("Cod_Usuario_Ajuste_Terceros").Width = 0
GridEX1.Columns("Fec_Registro_Ajuste_Terceros").Width = 0
GridEX1.Columns("PC_Registro_Ajuste_Terceros").Width = 0
GridEX1.Columns("CorrelativoTicket").Width = 0
GridEX1.Columns("FLG_DESPACHO_DIRECTO_ACABADO").Width = 0
GridEX1.Columns("key").Width = 0

GridEX1.Columns("Num_Paquete").Caption = "Num.Paq"
GridEX1.Columns("Num_Paquete").Width = 800
  
    
  
GridEX1.Columns("Cod_Talla").Caption = "Cod.Talla"
GridEX1.Columns("Cod_Talla").Width = 800

GridEX1.Columns("Num_Prendas").Caption = "Num.Prendas"
GridEX1.Columns("Num_Prendas").EditType = jgexEditNone
GridEX1.Columns("Num_Prendas").Width = 1100

GridEX1.Columns("Num_Mermas").Caption = "Num.Mermas"
GridEX1.Columns("Num_Mermas").Width = 1000

GridEX1.Columns("Fec_Despacho_Acabado").Caption = "Fec.Despacho Acabado"
GridEX1.Columns("Fec_Despacho_Acabado").Width = 1150

GridEX1.Columns("Cod_SectorConfec").Caption = "Cod.Sector Confecc."
GridEX1.Columns("Cod_SectorConfec").Width = 950


GridEX1.Columns("Cod_LinProConfec").Caption = "Cod.LinPro Confecc."
GridEX1.Columns("Cod_LinProConfec").Width = 950


GridEX1.Columns("Cod_ProveedorConfec").Caption = "Cod.Prov Confecc."
GridEX1.Columns("Cod_ProveedorConfec").Width = 850


GridEX1.Columns("Flg_Status_Ubic_Actual").Caption = "Status Ubi.Actual"
GridEX1.Columns("Flg_Status_Ubic_Actual").Width = 900



GridEX1.Columns("Fec_Registro_A_Saldos").Caption = "Fec.Registro A Saldos"
GridEX1.Columns("Fec_Registro_A_Saldos").Width = 1000


GridEX1.Columns("Fec_Ingr_Linea").Caption = "Fec.Ingreso Linea"
GridEX1.Columns("Fec_Ingr_Linea").Width = 1000

GridEX1.Columns("Fec_Asig_LineaConfec").Caption = "Fec.Asig LineaConfec"
GridEX1.Columns("Fec_Asig_LineaConfec").Width = 1000


Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub


Private Sub Form_Load()
frModificaNroPrendas.Visible = False
'Gridex1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
            If Me.txtNumeroPrendas < 0 Then
                MsgBox ("Numero de Prendas debe ser > 0 ")
            Else
                sOpcion = "U"
                SalvarDatos
                Cargar
                
                frModificaNroPrendas.Visible = False
                
            End If
    Case "CANCELAR"
            Me.frModificaNroPrendas.Visible = False
End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "MODIFICAR"

            frModificaNroPrendas.Visible = True
            Me.txtNumeroPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
            Me.txtNumeroPrendas.SetFocus
            SelectionText Me.txtNumeroPrendas
            sOpcion = "U"
'            SalvarDatos
'            Cargar
    Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Esta usted seguro de Eliminar Este Paquete?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                sOpcion = "D"
                SalvarDatos
            End If
            Cargar
    Case "IMPRIMIR"
            Call Reporte
            
    Case "SALIR"
    
            Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sRutaLogo As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptPaquetesOCPrendas.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim adoRs As New ADODB.Recordset
    strSQL = "EXEC CF_SM_Cf_OrdPro_Paquetes_Prendas '" & _
           cod_Fabrica & "','" & _
           cod_OrdPro & "','" & _
           cod_Tarifado & "','" & _
           cod_Variante_Tarifado & "','" & _
           cod_Present & "'"

    Set adoRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Dim strEmpresa As String
    
    strEmpresa = DevuelveCampo("select Des_Empresa from seguridad..seg_empresas where cod_empresa = '" & vemp & "'", cCONNECT)
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, adoRs, strEmpresa
    Set oo = Nothing
    
   
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
    Set adoRs = Nothing
End Sub


Sub SalvarDatos()
On Error GoTo errorx

If sOpcion = "U" Then
   numPrendas = CDbl(txtNumeroPrendas.Text)
End If

If sOpcion = "D" Then
   numPrendas = CDbl(GridEX1.Value(GridEX1.Columns("Num_Prendas").Index))
End If



            strSQL = "CF_MAN_CF_ORDPRO_PAQ_PRENDAS '$','$','$','$','$','$','$','$','$','$'"
            
            strSQL = VBsprintf(strSQL, sOpcion, cod_Fabrica, cod_OrdPro, _
            cod_Tarifado, _
            cod_Variante_Tarifado, _
            GridEX1.Value(GridEX1.Columns("Num_Paquete").Index), _
            GridEX1.Value(GridEX1.Columns("Cod_Present").Index), _
            GridEX1.Value(GridEX1.Columns("Cod_Talla").Index), _
            numPrendas, "S")
            
            
            ExecuteCommandSQL cCONNECT, strSQL
            Mensaje kMESSAGE_INF_DATA_SAVE
            oParent.BUSCAR
            
            
Exit Sub
errorx:
    MsgBox err.Description, vbCritical + vbOKOnly, "Salvar_Datos"
            
End Sub
