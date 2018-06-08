VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmResumenActualizacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resumen de Actualización"
   ClientHeight    =   5025
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5025
   ScaleWidth      =   8820
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      Caption         =   "Filtro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   990
      Left            =   75
      TabIndex        =   0
      Top             =   -15
      Width           =   8670
      Begin VB.OptionButton Option2 
         Caption         =   "Operarios Errados"
         Height          =   195
         Left            =   1920
         TabIndex        =   5
         Top             =   660
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Todos Operarios"
         Height          =   195
         Left            =   210
         TabIndex        =   4
         Top             =   660
         Width           =   1470
      End
      Begin VB.CommandButton cmdBuscaNumAct 
         Caption         =   "..."
         Height          =   330
         Left            =   3195
         TabIndex        =   3
         Top             =   240
         Width           =   330
      End
      Begin VB.TextBox txtNUM_ACTUALIZACION_GENERAL 
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   255
         Width           =   1035
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   510
         Left            =   5700
         TabIndex        =   6
         Top             =   285
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Actualización General:"
         Height          =   195
         Left            =   150
         TabIndex        =   1
         Top             =   345
         Width           =   1935
      End
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   480
      Left            =   7455
      TabIndex        =   10
      Top             =   4455
      Width           =   1155
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   690
      TabIndex        =   9
      Top             =   4440
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmResumenActualizacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   60
      TabIndex        =   7
      Top             =   990
      Width           =   8685
      Begin GridEX20.GridEX gexLista 
         Height          =   3015
         Left            =   90
         TabIndex        =   8
         Top             =   210
         Width           =   8490
         _ExtentX        =   14975
         _ExtentY        =   5318
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmResumenActualizacion.frx":01CC
         Column(2)       =   "frmResumenActualizacion.frx":0294
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmResumenActualizacion.frx":0338
         FormatStyle(2)  =   "frmResumenActualizacion.frx":0470
         FormatStyle(3)  =   "frmResumenActualizacion.frx":0520
         FormatStyle(4)  =   "frmResumenActualizacion.frx":05D4
         FormatStyle(5)  =   "frmResumenActualizacion.frx":06AC
         FormatStyle(6)  =   "frmResumenActualizacion.frx":0764
         ImageCount      =   0
         PrinterProperties=   "frmResumenActualizacion.frx":0844
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3855
      Top             =   4515
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmResumenActualizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Public Codigo As String, Descripcion As String

Public Sub BUSCA_NUMACTUALIZACION(Tipo As Integer)
    Select Case Tipo
        Case 1:
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.SQuery = "EXEC UP_SEL_CF_LECTURA_TICKETS"
                    Else
                        oTipo.SQuery = "EXEC UP_SEL_CF_LECTURA_TICKETS"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtNUM_ACTUALIZACION_GENERAL.Text = Trim(Codigo)
'                        txtDes_FamMaq_Costura.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        'txtCod_TemCli.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
End Sub

Sub CARGA_GRID()
   
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CF_LECTURA_OPERARIO '" & Trim(Me.txtNUM_ACTUALIZACION_GENERAL.Text) & "','" & IIf(Me.Option1.Value, "", "*") & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        'HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/NUEVAOPERACION"
    Else
        gexLista.Enabled = False
        'HabilitaMant Me.FunctButt1, "NUEVAOPERACION"
    End If

End Sub


Private Sub cmdBuscaNumAct_Click()
    Call Me.BUSCA_NUMACTUALIZACION(3)
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
   iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
End Sub

Private Sub Form_Unload(Cancel As Integer)

If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call Me.CARGA_GRID
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    
        Select Case ActionName
            Case "TICKETS_ERRADOS"
                If Me.gexLista.RowCount > 0 Then
                            Load frmVerTicketsErrados
                            frmVerTicketsErrados.varFECHA_LECTURA = gexLista.Value(gexLista.Columns("FECHA_LECTURA").Index)
                            frmVerTicketsErrados.varTIP_TRABAJADOR = gexLista.Value(gexLista.Columns("TIP_TRABAJADOR").Index)
                            frmVerTicketsErrados.varCOD_TRABAJADOR = gexLista.Value(gexLista.Columns("COD_TRABAJADOR").Index)
                            frmVerTicketsErrados.varNUM_LECTURA_TRABAJADOR = gexLista.Value(gexLista.Columns("NUM_LECTURA_TRABAJADOR").Index)
                            
                            frmVerTicketsErrados.varHora_Lectura = gexLista.Value(gexLista.Columns("Hora_Lectura").Index)
                            frmVerTicketsErrados.varCod_Maquina_Confec = gexLista.Value(gexLista.Columns("Cod_Maquina_Confec").Index)
                            
                            frmVerTicketsErrados.CARGA_GRID
                            frmVerTicketsErrados.Show 1
            
                            Set frmVerTicketsErrados = Nothing
                End If
            Case "TICKETSSINHABILITADO"
                Load frmTicketsSinHabilitado
                frmTicketsSinHabilitado.Show vbModal
                Set frmTicketsSinHabilitado = Nothing
            Case "IMPRIMIR"
                Imprimir
            Case "HABILITADOCOSTURA"
                FrmHabilitadoCosturaDiario.Show vbModal
            Case "HABILITADOCORTE"
                
                FrmHabilitadoCorteDiario.Show vbModal
        End Select
    
End Sub


Private Sub txtNUM_ACTUALIZACION_GENERAL_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtNUM_ACTUALIZACION_GENERAL.Text) = "" Then
            Call Me.BUSCA_NUMACTUALIZACION(3)
        Else
            Strsql = "SELECT COUNT(*) FROM CF_LECTURA_TICKETS WHERE Num_Actualizacion_General = '" & Me.txtNUM_ACTUALIZACION_GENERAL.Text & "'"
            If DevuelveCampo(Strsql, cCONNECT) = 0 Then
                MsgBox "El Nro. Actualizacion ingresada no existe. Sirvase verificar", vbInformation, "Mensaje"
                txtNUM_ACTUALIZACION_GENERAL.SetFocus
            Else
                Me.FunctBuscar.SetFocus
            End If
        End If
    Else
        Call SoloNumeros(Me.txtNUM_ACTUALIZACION_GENERAL, KeyAscii, False, 0, 5)
    End If
End Sub

Public Sub CONFIGURAR_GRID()

    Me.gexLista.Columns("HORA_LECTURA").Visible = False
    Me.gexLista.Columns("Cod_Maquina_Confec").Visible = False

    Me.gexLista.Columns("TIP_TRABAJADOR").Caption = "Tip. Trabajador"
    Me.gexLista.Columns("TIP_TRABAJADOR").Width = 1000
    Me.gexLista.Columns("COD_TRABAJADOR").Caption = "Cod. Trabajador"
    Me.gexLista.Columns("COD_TRABAJADOR").Width = 1000
    Me.gexLista.Columns("NOMBRE").Caption = "Nombre"
    Me.gexLista.Columns("NOMBRE").Width = 2000
    Me.gexLista.Columns("Fecha_Lectura").Caption = "Fecha Lectura"
    Me.gexLista.Columns("Fecha_Lectura").Width = 1000
    Me.gexLista.Columns("NUM_TICKETS_PROCESADOS").Caption = "Tickets Proc."
    Me.gexLista.Columns("NUM_TICKETS_PROCESADOS").Width = 1000
    Me.gexLista.Columns("NUM_TICKETS_CORRECTOS").Caption = "Tickets Corr."
    Me.gexLista.Columns("NUM_TICKETS_CORRECTOS").Width = 1000
    
    Me.gexLista.Columns("NUM_LECTURA_TRABAJADOR").Caption = "Num. Lectura"
    Me.gexLista.Columns("NUM_LECTURA_TRABAJADOR").Width = 1000
    
End Sub


Private Sub Imprimir()
Dim oo As Object
Dim Ruta As String
Dim sNombreEmpresa As String

Ruta = vRuta & "\TICKETSERRADOS.xlt"

sNombreEmpresa = DevuelveCampo("select Des_Empresa from seguridad..seg_empresas where cod_empresa = '" & vemp & "'", cCONNECT)

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
        

oo.Run "Reporte", txtNUM_ACTUALIZACION_GENERAL, sNombreEmpresa, cCONNECT
Set oo = Nothing

End Sub
