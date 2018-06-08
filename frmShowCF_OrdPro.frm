VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowCF_OrdPro 
   Caption         =   "Ordenes de Confección"
   ClientHeight    =   10485
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12045
   Icon            =   "frmShowCF_OrdPro.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10485
   ScaleWidth      =   12045
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   8685
      Left            =   30
      TabIndex        =   21
      Top             =   1785
      Width           =   11880
      Begin VB.Frame fraFecProgDesACostura 
         Caption         =   "Fecha Programada Despacho  as Costura"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1812
         Left            =   1680
         TabIndex        =   34
         Top             =   2280
         Width           =   5652
         Begin VB.Frame Frame3 
            Height          =   852
            Left            =   120
            TabIndex        =   35
            Top             =   240
            Width           =   5412
            Begin MSComCtl2.DTPicker dtpFecProgDesACostura 
               Height          =   272
               Left            =   3840
               TabIndex        =   38
               Top             =   360
               Width           =   1452
               _ExtentX        =   2566
               _ExtentY        =   476
               _Version        =   393216
               CheckBox        =   -1  'True
               Format          =   84738049
               CurrentDate     =   39491
            End
            Begin VB.Label Label1 
               Caption         =   "Fecha Programada Despacho a Costura"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   252
               Left            =   240
               TabIndex        =   37
               Top             =   360
               Width           =   3492
            End
         End
         Begin FunctionsButtons.FunctButt acbForm 
            Height          =   516
            Left            =   1680
            TabIndex        =   36
            Top             =   1200
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"frmShowCF_OrdPro.frx":014A
            Orientacion     =   0
            Style           =   1
            Language        =   1
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   210
         TabIndex        =   32
         Top             =   7920
         Width           =   3060
         _ExtentX        =   5398
         _ExtentY        =   900
         Custom          =   $"frmShowCF_OrdPro.frx":01E3
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1455
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   7515
         Left            =   75
         TabIndex        =   22
         Top             =   135
         Width           =   10245
         _ExtentX        =   18071
         _ExtentY        =   13256
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmShowCF_OrdPro.frx":02CD
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmShowCF_OrdPro.frx":061F
         Column(2)       =   "frmShowCF_OrdPro.frx":06E7
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmShowCF_OrdPro.frx":078B
         FormatStyle(2)  =   "frmShowCF_OrdPro.frx":08C3
         FormatStyle(3)  =   "frmShowCF_OrdPro.frx":0973
         FormatStyle(4)  =   "frmShowCF_OrdPro.frx":0A27
         FormatStyle(5)  =   "frmShowCF_OrdPro.frx":0AFF
         FormatStyle(6)  =   "frmShowCF_OrdPro.frx":0BB7
         FormatStyle(7)  =   "frmShowCF_OrdPro.frx":0C97
         FormatStyle(8)  =   "frmShowCF_OrdPro.frx":114F
         ImageCount      =   1
         ImagePicture(1) =   "frmShowCF_OrdPro.frx":159B
         PrinterProperties=   "frmShowCF_OrdPro.frx":18ED
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   8460
         Left            =   10320
         TabIndex        =   23
         Top             =   120
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   14923
         Custom          =   $"frmShowCF_OrdPro.frx":1AC5
         Orientacion     =   1
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   420
         ControlSeparator=   25
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   3660
         TabIndex        =   33
         Top             =   7920
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   900
         Custom          =   $"frmShowCF_OrdPro.frx":21AD
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1855
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame fraBusqueda 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1820
      Left            =   45
      TabIndex        =   0
      Top             =   -30
      Width           =   11880
      Begin VB.OptionButton optNumerado 
         Caption         =   "Numerado"
         Height          =   255
         Left            =   2655
         TabIndex        =   31
         Top             =   1530
         Width           =   1455
      End
      Begin VB.TextBox txtNumerado 
         Height          =   285
         Left            =   4125
         TabIndex        =   30
         Top             =   1500
         Visible         =   0   'False
         Width           =   930
      End
      Begin VB.OptionButton optPartida 
         Caption         =   "Partida de Tela"
         Height          =   255
         Left            =   5445
         TabIndex        =   29
         Top             =   1530
         Width           =   1455
      End
      Begin VB.TextBox txtPartida 
         Height          =   285
         Left            =   6915
         TabIndex        =   28
         Top             =   1500
         Visible         =   0   'False
         Width           =   930
      End
      Begin VB.OptionButton optOrdenCorte 
         Caption         =   "Orden de Corte"
         Height          =   255
         Left            =   150
         TabIndex        =   27
         Top             =   1485
         Width           =   1455
      End
      Begin VB.TextBox txtOrdenCorte 
         Height          =   285
         Left            =   1620
         TabIndex        =   26
         Top             =   1455
         Visible         =   0   'False
         Width           =   930
      End
      Begin VB.TextBox txtDes_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2325
         TabIndex        =   25
         Top             =   510
         Width           =   2925
      End
      Begin VB.TextBox txtDes_EstPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2715
         TabIndex        =   24
         Top             =   825
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.Frame fraOP 
         Caption         =   "Buscar adicionalmente cuando"
         Height          =   1140
         Left            =   5310
         TabIndex        =   10
         Top             =   345
         Width           =   4995
         Begin VB.TextBox txtFlg_Status_Avios 
            Height          =   285
            Left            =   1740
            TabIndex        =   15
            Top             =   795
            Visible         =   0   'False
            Width           =   630
         End
         Begin VB.TextBox txtFlg_Status_Ticket 
            Height          =   285
            Left            =   1740
            TabIndex        =   17
            Top             =   495
            Visible         =   0   'False
            Width           =   645
         End
         Begin VB.OptionButton optFlg_Status_Ticket 
            Caption         =   "Estado de Tickets"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   525
            Width           =   1695
         End
         Begin VB.OptionButton optFlg_Status_Avios 
            Caption         =   "Estado de Avíos"
            Height          =   255
            Left            =   135
            TabIndex        =   19
            Top             =   795
            Width           =   1695
         End
         Begin VB.OptionButton optCod_Present 
            Caption         =   "Presentación"
            Height          =   255
            Left            =   120
            TabIndex        =   18
            Top             =   255
            Value           =   -1  'True
            Width           =   1530
         End
         Begin VB.TextBox txtDes_Status_Ticket 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2445
            TabIndex        =   16
            Top             =   495
            Visible         =   0   'False
            Width           =   2490
         End
         Begin VB.TextBox txtDes_Status_Avios 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2445
            TabIndex        =   13
            Top             =   795
            Visible         =   0   'False
            Width           =   2490
         End
         Begin VB.TextBox txtCod_Present 
            Height          =   285
            Left            =   1740
            TabIndex        =   12
            Top             =   180
            Width           =   645
         End
         Begin VB.TextBox txtDes_Present 
            Height          =   285
            Left            =   2445
            TabIndex        =   11
            Top             =   180
            Width           =   2490
         End
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   10410
         TabIndex        =   14
         Top             =   315
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox txtCod_EstCliente 
         Height          =   285
         Left            =   1620
         TabIndex        =   9
         Top             =   1140
         Visible         =   0   'False
         Width           =   2025
      End
      Begin VB.TextBox txtCod_EstPro 
         Height          =   285
         Left            =   1620
         TabIndex        =   8
         Top             =   825
         Visible         =   0   'False
         Width           =   1035
      End
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   285
         Left            =   1620
         TabIndex        =   7
         Top             =   510
         Width           =   645
      End
      Begin VB.OptionButton optEstCliente 
         Caption         =   "Estilo de Cliente"
         Height          =   255
         Left            =   150
         TabIndex        =   6
         Top             =   1170
         Width           =   1455
      End
      Begin VB.OptionButton optEstPropio 
         Caption         =   "Estilo Propio"
         Height          =   195
         Left            =   150
         TabIndex        =   5
         Top             =   885
         Width           =   1380
      End
      Begin VB.OptionButton optOP 
         Caption         =   "O/P"
         Height          =   255
         Left            =   150
         TabIndex        =   4
         Top             =   585
         Value           =   -1  'True
         Width           =   2310
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Top             =   195
         Width           =   2490
      End
      Begin VB.TextBox txtCod_Fabrica 
         Height          =   285
         Left            =   1620
         TabIndex        =   2
         Top             =   195
         Width           =   480
      End
      Begin VB.Label lblFabrica 
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   420
         TabIndex        =   1
         Top             =   270
         Width           =   1110
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11790
      Top             =   8535
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowCF_OrdPro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sTituliAbrOP As String
Public Codigo As String
Public Descripcion As String
Dim hlp As Boolean

Private Sub acbForm_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        SALVAR_DATOS
        BUSCAR
        Me.fraFecProgDesACostura.Visible = False
    Case "CANCELAR"
        Me.fraFecProgDesACostura.Visible = False
End Select

End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    'Me.FunctBuscar.FunctionsUser = sSeguridad
    Me.FunctButt1.FunctionsUser = sSeguridad
    
    VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
    sTituliAbrOP = DevuelveCampo("select Titulo_Abr_Orden from TG_Control", cCONNECT)
    optOP.Caption = sTituliAbrOP
    
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    'Me.FunctBuscar.FunctionsUser = sSeguridad
    Me.FunctButt3.FunctionsUser = sSeguridad
    
    'dtpFecProgDesACostura = Date
    dtpFecProgDesACostura.Value = Date
    dtpFecProgDesACostura.CheckBox = True
    fraFecProgDesACostura.Visible = False
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call BUSCAR
    GridEX1.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo SALTO_ERROR
Dim sCod_LinProProgramada As String, ipaq    As Long
Dim flg_corte_adicional_habilitado As String

    Select Case ActionName
    Case "ADICIONAR"
        Load frmCF_OrdPro
        Set frmCF_OrdPro.oParent = Me
        frmCF_OrdPro.lblOrdPro.Caption = sTituliAbrOP
        frmCF_OrdPro.sCod_Fabrica = txtCod_Fabrica.Text
        
        If optOP.Value Then
            frmCF_OrdPro.txtCod_OrdPro.Text = txtCod_OrdPro.Text
            frmCF_OrdPro.txtCod_Present.Text = txtCod_Present.Text
            frmCF_OrdPro.txtDes_Presentacion.Text = txtDes_Present.Text
            sCod_LinProProgramada = DevuelveCampo("SM_LINEA_PROGRAMADA_CONFEC '" & txtCod_OrdPro.Text & "'", cCONNECT)
            frmCF_OrdPro.txtCod_LinProConfec.Text = sCod_LinProProgramada
            
        Else
            frmCF_OrdPro.txtCod_OrdPro.Text = ""
        End If
        frmCF_OrdPro.txtCod_Tarifado.Text = DevuelveCampo("select Cod_EstPro FROM ES_OrdPro WHERE Cod_OrdPro ='" & txtCod_OrdPro.Text & "'", cCONNECT)
        'frmCF_OrdPro.txtCod_Variante_Tarifado.Text = DevuelveCampo("select ISNULL(min(Cod_Variante_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & frmCF_OrdPro.txtCod_Tarifado.Text & "'", cCONNECT)
        frmCF_OrdPro.sAccion = "I"
        
        
        'frmCF_OrdPro.txtCod_Variante_Tarifado.Enabled = True
        frmCF_OrdPro.txtCod_Variante_Tarifado.Enabled = False
        
        frmCF_OrdPro.txtDes_Tarifado.Enabled = True
        frmCF_OrdPro.Command1.Enabled = True
        
        
        frmCF_OrdPro.Show vbModal
        
        If frmCF_OrdPro.bOk Then
            Set frmCF_OrdPro = Nothing
            hlp = True
            GridEX1.Row = GridEX1.RowCount
            FunctButt1_ActionClick 5, 0, "ADDTENDIDO"
        End If
        Set frmCF_OrdPro = Nothing
    Case "MODIFICAR"
        If GridEX1.RowCount > 0 Then
        
            Load frmCF_OrdPro
            
            If GridEX1.Value(GridEX1.Columns("Estado Tick").Index) = "E" Then
                Aviso "Orden Explosionada.No se puede modificar. Datos presentados sólo para Consulta", 1
                frmCF_OrdPro.FunctButt1.ChangeProperty "ENABLED", 0, False
            End If
            
            Set frmCF_OrdPro.oParent = Me
            frmCF_OrdPro.lblOrdPro.Caption = sTituliAbrOP
            frmCF_OrdPro.sAccion = "U"
            frmCF_OrdPro.sCod_Fabrica = txtCod_Fabrica.Text
            frmCF_OrdPro.txtCod_OrdPro.Text = GridEX1.Value(GridEX1.Columns("ORDEN").Index)
            frmCF_OrdPro.txtNum_Ord.Text = GridEX1.Value(GridEX1.Columns("SEC").Index)
                       
            If GridEX1.Value(GridEX1.Columns("Tiene O/C").Index) = "S" Then
                frmCF_OrdPro.chkOrdenCorte.Value = "1"
            Else
                frmCF_OrdPro.chkOrdenCorte.Value = "0"
            End If
            frmCF_OrdPro.txtCod_OrdCorte.Text = GridEX1.Value(GridEX1.Columns("O/Corte").Index)
            frmCF_OrdPro.txtCod_Present.Text = GridEX1.Value(GridEX1.Columns("Presentac.").Index)
            frmCF_OrdPro.txtDes_Presentacion = GridEX1.Value(GridEX1.Columns("Descrip.Presentac.").Index)
            
            ipaq = DevuelveCampo("SELECT COUNT(*) FROM CF_ORDPRO_PAQ WHERE COD_FABRICA = '" & frmCF_OrdPro.sCod_Fabrica & "' AND COD_ORDPRO = '" & frmCF_OrdPro.txtCod_OrdPro.Text & "' AND NUM_SECORD = '" & frmCF_OrdPro.txtNum_Ord.Text & "'", cCONNECT)
            If DevuelveCampo("SELECT ISNULL(COUNT(*),0) FROM CF_ORDPRO_SEG_CORTE_ADICIONAL_MODIFICA  WHERE cod_usuario= '" & vusu & "'", cCONNECT) <= 0 Then
                frmCF_OrdPro.ChkCorteAdicional.Enabled = False
            End If
            
            
            If ipaq = 0 Then
                frmCF_OrdPro.txtCod_Present.Enabled = True
                frmCF_OrdPro.txtDes_Presentacion.Enabled = True
            Else
                frmCF_OrdPro.txtCod_Present.Enabled = False
                frmCF_OrdPro.txtDes_Presentacion.Enabled = False
            End If
            
            frmCF_OrdPro.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Prendas").Index)
            frmCF_OrdPro.numNumeradoCorte.Text = GridEX1.Value(GridEX1.Columns("Numerado").Index)
            frmCF_OrdPro.txtCod_Tarifado = GridEX1.Value(GridEX1.Columns("Tarifado").Index)
            frmCF_OrdPro.txtCod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("Var. Tarifado").Index)
            frmCF_OrdPro.txtDes_Tarifado = DevuelveCampo("select ISNULL(min(Des_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & frmCF_OrdPro.txtCod_Tarifado.Text & "' AND Cod_Variante_Tarifado = '" & frmCF_OrdPro.txtCod_Variante_Tarifado.Text & "'", cCONNECT)
            frmCF_OrdPro.txtObservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
            frmCF_OrdPro.txtCod_LinProCorte = GridEX1.Value(GridEX1.Columns("Cod_LinProCorte").Index)
            frmCF_OrdPro.txtDes_LinProCorte = GridEX1.Value(GridEX1.Columns("Des_LinProCorte").Index)
            frmCF_OrdPro.txtCod_LinProConfec = GridEX1.Value(GridEX1.Columns("Cod_LinProConfec").Index)
            frmCF_OrdPro.txtDes_LinProConfec = GridEX1.Value(GridEX1.Columns("Des_LinProConfec").Index)
            
            With frmCF_OrdPro
                .txtCodModulo = GridEX1.Value(GridEX1.Columns("Cod_Modulo_Corte").Index)
                .txtDesModulo = GridEX1.Value(GridEX1.Columns("Des_Modulo_Corte").Index)
                
                Dim sTurno As String
                sTurno = GridEX1.Value(GridEX1.Columns("turno").Index)
                If Len(Trim(sTurno)) = 0 Then .cbTurno.ListIndex = 0 _
                Else .cbTurno.ListIndex = Val(GridEX1.Value(GridEX1.Columns("turno").Index)) - 1
            End With
            
            
            If RTrim(FixNulos(GridEX1.Value(GridEX1.Columns("Fec_Corte").Index), vbString)) <> "" Then
                frmCF_OrdPro.dtpFec_Corte.CheckBox = True
                frmCF_OrdPro.dtpFec_Corte.Value = RTrim(FixNulos(GridEX1.Value(GridEX1.Columns("Fec_Corte").Index), vbString))
            End If
            
            frmCF_OrdPro.txtCod_OrdPro.Enabled = False
            If GridEX1.Value(GridEX1.Columns("Tiene O/C").Index) = "S" Then
                frmCF_OrdPro.fraGrillas.Enabled = True
                frmCF_OrdPro.CargaTendidosORdenCorte
                frmCF_OrdPro.CargaTendidosOrdenConfec
            Else
                frmCF_OrdPro.fraGrillas.Enabled = False
            End If
            
            '
            If GridEX1.Value(GridEX1.Columns("FLG_CORTE_ADICIONAL").Index) = "S" Then
                frmCF_OrdPro.ChkCorteAdicional.Value = "1"
            Else
                frmCF_OrdPro.ChkCorteAdicional.Value = "0"
            End If
            
            If Val(GridEX1.Value(GridEX1.Columns("Num_UltPaq").Index)) > 0 Then
                frmCF_OrdPro.txtCod_OrdCorte.Enabled = False
                frmCF_OrdPro.chkOrdenCorte.Enabled = False
            End If
            
            frmCF_OrdPro.Show vbModal
            Set frmCF_OrdPro = Nothing
            
        End If
    Case "ELIMINAR"
        If GridEX1.RowCount > 0 Then
            Load frmCF_OrdPro
            Set frmCF_OrdPro.oParent = Me
            frmCF_OrdPro.sAccion = "D"
            frmCF_OrdPro.lblOrdPro.Caption = sTituliAbrOP
            frmCF_OrdPro.sCod_Fabrica = txtCod_Fabrica.Text
            frmCF_OrdPro.txtCod_OrdPro.Text = GridEX1.Value(GridEX1.Columns("ORDEN").Index)
            frmCF_OrdPro.txtNum_Ord.Text = GridEX1.Value(GridEX1.Columns("SEC").Index)
            If GridEX1.Value(GridEX1.Columns("Tiene O/C").Index) = "S" Then
                frmCF_OrdPro.chkOrdenCorte.Value = "1"
            Else
                frmCF_OrdPro.chkOrdenCorte.Value = "0"
            End If
            frmCF_OrdPro.txtCod_OrdCorte.Text = GridEX1.Value(GridEX1.Columns("O/Corte").Index)
            frmCF_OrdPro.txtCod_Present.Text = GridEX1.Value(GridEX1.Columns("Presentac.").Index)
            frmCF_OrdPro.txtDes_Presentacion = GridEX1.Value(GridEX1.Columns("Descrip.Presentac.").Index)
            frmCF_OrdPro.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Prendas").Index)
            frmCF_OrdPro.numNumeradoCorte.Text = GridEX1.Value(GridEX1.Columns("Numerado").Index)
            frmCF_OrdPro.txtCod_Tarifado = GridEX1.Value(GridEX1.Columns("Tarifado").Index)
            frmCF_OrdPro.txtCod_Variante_Tarifado = GridEX1.Value(GridEX1.Columns("Var. Tarifado").Index)
            frmCF_OrdPro.txtObservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
            frmCF_OrdPro.txtCod_OrdPro.Enabled = False
            frmCF_OrdPro.txtCod_LinProCorte = GridEX1.Value(GridEX1.Columns("Cod_LinProCorte").Index)
            frmCF_OrdPro.txtDes_LinProCorte = GridEX1.Value(GridEX1.Columns("Des_LinProCorte").Index)
            frmCF_OrdPro.txtCod_LinProConfec = GridEX1.Value(GridEX1.Columns("Cod_LinProConfec").Index)
            frmCF_OrdPro.txtDes_LinProConfec = GridEX1.Value(GridEX1.Columns("Des_LinProConfec").Index)
            If RTrim(FixNulos(GridEX1.Value(GridEX1.Columns("Fec_Corte").Index), vbString)) <> "" Then
                frmCF_OrdPro.dtpFec_Corte.CheckBox = True
                frmCF_OrdPro.dtpFec_Corte.Value = RTrim(FixNulos(GridEX1.Value(GridEX1.Columns("Fec_Corte").Index), vbString))
            End If
            
            If GridEX1.Value(GridEX1.Columns("Tiene O/C").Index) = "S" Then
                frmCF_OrdPro.fraGrillas.Enabled = True
                frmCF_OrdPro.CargaTendidosORdenCorte
                frmCF_OrdPro.CargaTendidosOrdenConfec
            Else
                frmCF_OrdPro.fraGrillas.Enabled = False
            End If
            frmCF_OrdPro.fraDatos.Enabled = False
            frmCF_OrdPro.Show vbModal
            Set frmCF_OrdPro = Nothing
        End If
    Case "ADDTENDIDO"
        
        Load FrmAddTendidosAsociados
        FrmAddTendidosAsociados.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("ORDEN").Index)
        FrmAddTendidosAsociados.sCod_Fabrica = Trim(txtCod_Fabrica.Text)
        FrmAddTendidosAsociados.sNUm_SecOrd = GridEX1.Value(GridEX1.Columns("SEC").Index)
        'FrmAddTendidosAsociados.sCo_CodOrdPro = GridEX1.Value(GridEX1.Columns("o/corte").Index)
        FrmAddTendidosAsociados.CARGA_GRID
        FrmAddTendidosAsociados.Show vbModal
        If hlp = True Then
            Set FrmAddTendidosAsociados = Nothing
            GridEX1.Row = GridEX1.RowCount
            FunctButt1_ActionClick 5, 0, "PAQUETES"
            hlp = False
        End If
    Case "ELITENDIDO"
        Load FrmTendidosAsociados
        FrmTendidosAsociados.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("ORDEN").Index)
        FrmTendidosAsociados.sFabrica = Trim(txtCod_Fabrica.Text)
        FrmTendidosAsociados.sNUm_SecOrd = GridEX1.Value(GridEX1.Columns("SEC").Index)
        FrmTendidosAsociados.sCo_Cod_OrdPro = GridEX1.Value(GridEX1.Columns("O/CORTE").Index)
        FrmTendidosAsociados.CARGA_GRID
        FrmTendidosAsociados.Show vbModal
        Set FrmTendidosAsociados = Nothing
        
    Case "GENERARTICKETS"
        If GridEX1.RowCount > 0 Then
            GenerarTicketsTotal
        End If
    Case "PAQUETES"
        If GridEX1.RowCount > 0 Then
            Load frmPaquetes
            Set frmPaquetes.oParent = Me
            frmPaquetes.sCod_Fabrica = txtCod_Fabrica.Text
            frmPaquetes.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmPaquetes.sNUm_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmPaquetes.sFlg_Corte = GridEX1.Value(GridEX1.Columns("Tiene O/C").Index)
            frmPaquetes.sCod_PresentDefault = GridEX1.Value(GridEX1.Columns("Presentac.").Index)
            frmPaquetes.sDes_PresentDefault = GridEX1.Value(GridEX1.Columns("Descrip.Presentac.").Index)
            frmPaquetes.sFlg_Status_Ticketss = GridEX1.Value(GridEX1.Columns("Estado Tick").Index)
            frmPaquetes.sCo_CodOrdPro = RTrim(GridEX1.Value(GridEX1.Columns("O/Corte").Index))
            frmPaquetes.BUSCAR
            frmPaquetes.Show vbModal
            Set frmPaquetes = Nothing
        End If
    Case "OPERACIONES"
        If GridEX1.RowCount > 0 Then
        
            If GridEX1.Value(GridEX1.Columns("Estado Tick").Index) <> "E" Then
                Aviso "Orden no se Encuentra Explosionada", 2
                Exit Sub
            End If
            
            Load frmCF_OrdPro_Operaciones
            frmCF_OrdPro_Operaciones.varCod_Fabrica = txtCod_Fabrica.Text
            frmCF_OrdPro_Operaciones.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmCF_OrdPro_Operaciones.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            
            frmCF_OrdPro_Operaciones.txtCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmCF_OrdPro_Operaciones.txtNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmCF_OrdPro_Operaciones.txtCo_CodOrdPro = GridEX1.Value(GridEX1.Columns("O/Corte").Index)
            frmCF_OrdPro_Operaciones.txtNum_Numerado = GridEX1.Value(GridEX1.Columns("Numerado").Index)
            
            
            frmCF_OrdPro_Operaciones.CargarOperaciones
            frmCF_OrdPro_Operaciones.Show 1
        End If
    Case "GENERARREVERTIR"
        If GridEX1.RowCount > 0 Then
            GenerarRevertir
        End If
    Case "AVIOS"
        If GridEX1.RowCount > 0 Then
            Load frmShowAvios
            frmShowAvios.varCod_Fabrica = txtCod_Fabrica.Text
            frmShowAvios.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmShowAvios.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmShowAvios.varObservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
            
            frmShowAvios.txtCod_OrdPro.Text = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmShowAvios.txtNum_SecOrd.Text = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmShowAvios.varCodPresent = GridEX1.Value(GridEX1.Columns("Presentac.").Index)
            frmShowAvios.CARGA_OTROSDATOS
            frmShowAvios.CARGA_GRID
            
            Set frmShowAvios.oParent = Me
            
            frmShowAvios.Show vbModal
            Set frmShowAvios = Nothing
        End If
    Case "GENERATICKETSPARCIAL"
        If GridEX1.RowCount > 0 Then
            Load frmGeneraTicketsParcial
            
            frmGeneraTicketsParcial.sCod_Fabrica = txtCod_Fabrica.Text
            frmGeneraTicketsParcial.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmGeneraTicketsParcial.sNUm_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmGeneraTicketsParcial.CargarOperaciones
            frmGeneraTicketsParcial.CargarPaquetes
            frmGeneraTicketsParcial.Show vbModal
            Set frmGeneraTicketsParcial = Nothing
        End If
    Case "IMPPLANPAQ"
        'Call REPORTE
        If GridEX1.RowCount = 0 Then Exit Sub
        Load frmRepOrdProAvios
        frmRepOrdProAvios.varCod_Fabrica = txtCod_Fabrica.Text
        frmRepOrdProAvios.varOrden = GridEX1.Value(GridEX1.Columns("Orden").Index)
        frmRepOrdProAvios.varSec = GridEX1.Value(GridEX1.Columns("Sec").Index)
        frmRepOrdProAvios.sFlg_Status_Ticket = GridEX1.Value(GridEX1.Columns("Estado Tick").Index)
        frmRepOrdProAvios.Show 1
        Set frmRepOrdProAvios = Nothing
        
    Case "PROEXTERNOS"
        If GridEX1.RowCount > 0 Then
            Load frmProcesosExternos
            frmProcesosExternos.varCod_Fabrica = txtCod_Fabrica.Text
            frmProcesosExternos.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmProcesosExternos.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmProcesosExternos.CARGA_GRID
            frmProcesosExternos.Caption = "Nro de Orden de Produccion : " & GridEX1.Value(GridEX1.Columns("Orden").Index) & " - " & GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmProcesosExternos.Show 1
            Set frmProcesosExternos = Nothing
        End If
    Case "CAMBIODELINEA"
        Load frmCambiodeLinea
        frmCambiodeLinea.sCod_Fabrica = txtCod_Fabrica.Text
        frmCambiodeLinea.sCod_OrdPro = GridEX1.Value(GridEX1.Columns("orden").Index)
        frmCambiodeLinea.txtCod_OrdPro = frmCambiodeLinea.sCod_OrdPro
        frmCambiodeLinea.txtNum_Ord.Text = GridEX1.Value(GridEX1.Columns("Sec").Index)
        Set frmCambiodeLinea.oParent = Me
        frmCambiodeLinea.Show vbModal
        Set frmCambiodeLinea = Nothing
    Case "BORRARFECHAIMPRESION"
        If GridEX1.RowCount > 0 Then
            BorrarFechadeImpresion
        End If
    Case "IMPRIMIRREP"
        If GridEX1.RowCount = 0 Then Exit Sub
        Call IMPRIME_REP
    Case "HABILTELA"
        If GridEX1.RowCount = 0 Then Exit Sub
        Load frmHabilitadoTela
        frmHabilitadoTela.sCod_Fabrica = txtCod_Fabrica
        frmHabilitadoTela.txtCod_Fabrica = txtCod_Fabrica
        frmHabilitadoTela.txtNom_Fabrica = txtNom_Fabrica
        frmHabilitadoTela.txtCod_OrdPro = GridEX1.Value(GridEX1.Columns("orden").Index)
        frmHabilitadoTela.txtNum_Ord = GridEX1.Value(GridEX1.Columns("Sec").Index)
        frmHabilitadoTela.txtNum_Numerado = GridEX1.Value(GridEX1.Columns("Numerado").Index)
        frmHabilitadoTela.BUSCAR
        frmHabilitadoTela.Show vbModal
        Set frmHabilitadoTela = Nothing
        
    Case "ETIQUETA"
        If GridEX1.RowCount = 0 Then Exit Sub
        Call GenerarArchivo
     
    Case "FinDepuracion"
           If GridEX1.RowCount = 0 Then Exit Sub
            FrmFechaDepuracion.txtNom_Fabrica = txtNom_Fabrica
            FrmFechaDepuracion.txtCod_OrdPro = GridEX1.Value(GridEX1.Columns("orden").Index)
            FrmFechaDepuracion.txtNum_Ord = GridEX1.Value(GridEX1.Columns("Sec").Index)
            FrmFechaDepuracion.dtpFecha = GridEX1.Value(GridEX1.Columns("FinDepuracion").Index)
            FrmFechaDepuracion.Show vbModal
            
            Call BUSCAR
            GridEX1.SetFocus
    
    End Select
    
        Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    

End Sub


Sub GenerarArchivo()
On Error GoTo errx
            
            If ExecuteSQL(cCONNECT, "CF_GENERA_CF_ORDPRO_PRODUCTOS '" & Trim(txtCod_Fabrica.Text) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Orden").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Sec").Index)) & "'") = -1 Then
            
                    
                    Dim mRS As ADODB.Recordset
                    Set mRS = CargarRecordSetDesconectado("CF_MUESTRA_CF_ORDPRO_PRODUCTOS '" & Trim(txtCod_Fabrica.Text) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Orden").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Sec").Index)) & "'", cCONNECT)
                    
                    Dim nom1  As String
                    Dim nom2  As String
                    nom1 = Trim(GridEX1.Value(GridEX1.Columns("Orden").Index))
                    nom2 = Trim(GridEX1.Value(GridEX1.Columns("Sec").Index))
                    If mRS.EOF Then
                        Aviso "No se ha encontrado información", 2
                        Exit Sub
                    End If
                    
                    Close #1
                    
                    'Open "\\HIALPESA3\Barras PAXAR\ " & nom1 & "-" & nom2 & " .CSV" For Output As #1
                    Open "\\HIALPESA3\Barras PAXAR\ " & nom1 & "-" & nom2 & " .GUE" For Output As #1
                   
                    
                    mRS.MoveFirst
                    Do While Not mRS.EOF
                        
                        Plin Trim(mRS!cod_OrdPro) & "," & Trim(mRS!Des_Present) & "," & Trim(mRS!Cod_Talla) & "," & Trim(mRS!NUM_NUMERADO) & "," & Trim(mRS!Num_Prendas) & "," & Trim(mRS!COD_BARRA)
                        mRS.MoveNext
                    Loop
                    mRS.Close
                    Set mRS = Nothing
                    
                    Close #1
                    
                    MsgBox "El archivo generado con exito", vbInformation
           End If

Exit Sub
errx:
    errores err.Number

End Sub

Public Sub Reporte()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    'oo.Workbooks.Open App.Path & "\RptPlanPaquetes.xlt"
    oo.Workbooks.Open vRuta & "\RptPlanPaquetes.xlt"
    oo.DisplayAlerts = False
    'oo.Visible = True
    oo.Run "REPORTE", txtCod_Fabrica.Text, GridEX1.Value(GridEX1.Columns("Orden").Index), GridEX1.Value(GridEX1.Columns("Sec").Index), vemp, cCONNECT
    Screen.MousePointer = vbNormal
    'oo.Visible = True
    oo.Workbooks.Close
    Set oo = Nothing
    Exit Sub
errreporte:
    errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
         Case "IMPRIMIRPAQORD"
            If GridEX1.RowCount = 0 Then Exit Sub
            ReportePaqueteOrden
         Case "CAMBIARVARTARIF"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim frCamVarTar As New frmCambiarVarianteTarifado

            With frCamVarTar
                .cod_Fabrica = Me.txtCod_Fabrica
                .cod_OrdPro = Me.txtCod_OrdPro
                Set .oParent = Me
                .Cargar
                .Show 1
            End With
            Set frCamVarTar = Nothing
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
         Case "DESFECPROGACOST"
            If GridEX1.RowCount = 0 Then Exit Sub
            Me.dtpFecProgDesACostura = GridEX1.Value(GridEX1.Columns("FEC_PROGRAMADA_DESPACHO_A_COSTURA").Index)
            fraFecProgDesACostura.Visible = True
        Case "PESOXCOMP"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmMantPesosXComponentes
            frmMantPesosXComponentes.varCod_Fabrica = txtCod_Fabrica.Text
            frmMantPesosXComponentes.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmMantPesosXComponentes.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmMantPesosXComponentes.txtOrd.Text = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmMantPesosXComponentes.txtSecuencia = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmMantPesosXComponentes.CARGA_GRID
            frmMantPesosXComponentes.Show vbModal
        Case "GRUPOHABILI"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmGrupoHabilitado
            frmGrupoHabilitado.varCod_Fabrica = txtCod_Fabrica.Text
            frmGrupoHabilitado.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
            frmGrupoHabilitado.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
            frmGrupoHabilitado.VARORDCORTE = GridEX1.Value(GridEX1.Columns("Numerado").Index)
            frmGrupoHabilitado.CARGA_GRID
            frmGrupoHabilitado.Show vbModal
            
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim fmtCon  As JSFmtCondition
    
If RowBuffer.Value(GridEX1.Columns("Estado Tick").Index) = "P" Then
    RowBuffer.CellStyle(GridEX1.Columns("Estado Tick").Index) = "PENDIENTE"
End If

If RowBuffer.Value(GridEX1.Columns("Estado Tick").Index) = "E" Then
    RowBuffer.CellStyle(GridEX1.Columns("Estado Tick").Index) = "EXPLOSIONADO"
End If


If RowBuffer.Value(GridEX1.Columns("Estado Avios").Index) = "P" Then
    RowBuffer.CellStyle(GridEX1.Columns("Estado Avios").Index) = "PENDIENTE"
End If

If RowBuffer.Value(GridEX1.Columns("Estado Avios").Index) = "E" Then
    RowBuffer.CellStyle(GridEX1.Columns("Estado Avios").Index) = "EXPLOSIONADO"
End If

End Sub

Private Sub optCod_Present_Click()
    txtFlg_Status_Ticket.Visible = False
    txtFlg_Status_Avios.Visible = False
    
    txtDes_Status_Ticket.Visible = False
    txtDes_Status_Avios.Visible = False
    
    txtCod_Present.Visible = True
    txtDes_Present.Visible = True
    If txtCod_Present.Visible Then
        txtCod_Present.SetFocus
    End If

End Sub

Private Sub optEstCliente_Click()
    txtCod_OrdPro.Visible = False
    txtDes_OrdPro.Visible = False
    
    fraOP.Visible = False
    txtCod_EstPro.Visible = False
    txtDes_EstPro.Visible = False
    
    txtCod_EstCliente.Visible = True
    txtCod_EstCliente.SetFocus
End Sub

Private Sub optEstPropio_Click()
    txtCod_OrdPro.Visible = False
    txtDes_OrdPro.Visible = False
    
    fraOP.Visible = False
    txtCod_EstPro.Visible = True
    txtDes_EstPro.Visible = True
    
    txtCod_EstCliente.Visible = False
    txtCod_EstPro.SetFocus
End Sub

Private Sub optFlg_Status_Ticket_Click()
    txtFlg_Status_Ticket.Visible = True
    txtDes_Status_Ticket.Visible = True
    
    txtFlg_Status_Avios.Visible = False
    txtDes_Status_Avios.Visible = False
    
    txtCod_Present.Visible = False
    txtDes_Present.Visible = False
    txtFlg_Status_Ticket.SetFocus
End Sub

Private Sub optNumerado_Click()
    txtCod_OrdPro.Visible = False
    txtDes_OrdPro.Visible = False
    
    txtCod_EstPro.Visible = False
    txtDes_EstPro.Visible = False
    
    txtCod_EstCliente.Visible = False
    txtDes_EstPro.Visible = False
    fraOP.Visible = False
    
    txtOrdenCorte.Visible = False
    txtNumerado.Visible = True
    txtPartida.Visible = False
    txtNumerado.SetFocus
End Sub

Private Sub optOP_Click()
    txtCod_OrdPro.Visible = True
    txtDes_OrdPro.Visible = True
    
    txtCod_EstPro.Visible = False
    txtDes_EstPro.Visible = False
    
    txtCod_EstCliente.Visible = False
    txtDes_EstPro.Visible = False
    fraOP.Visible = True
    txtCod_OrdPro.SetFocus
    txtOrdenCorte.Visible = False
    txtNumerado.Visible = False
    txtPartida.Visible = False
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
    End If
End Sub

Private Sub optOP_GotFocus()
    If txtCod_OrdPro.Visible Then
        txtCod_OrdPro.SetFocus
    End If
End Sub

Private Sub optOrdenCorte_Click()
    txtCod_OrdPro.Visible = False
    txtDes_OrdPro.Visible = False
    
    txtCod_EstPro.Visible = False
    txtDes_EstPro.Visible = False
    
    txtCod_EstCliente.Visible = False
    txtDes_EstPro.Visible = False
    fraOP.Visible = False
    
    txtOrdenCorte.Visible = True
    txtNumerado.Visible = False
    txtPartida.Visible = False
    txtOrdenCorte.SetFocus
End Sub

Private Sub optPartida_Click()
    txtCod_OrdPro.Visible = False
    txtDes_OrdPro.Visible = False
    
    txtCod_EstPro.Visible = False
    txtDes_EstPro.Visible = False
    
    txtCod_EstCliente.Visible = False
    txtDes_EstPro.Visible = False
    fraOP.Visible = False
    
    txtOrdenCorte.Visible = False
    txtNumerado.Visible = False
    txtPartida.Visible = True
    txtPartida.SetFocus
End Sub

Private Sub txtCod_EstCliente_GotFocus()
    SelectionText txtCod_EstCliente
End Sub

Private Sub txtCod_EstCliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_EstCliente.Text) <> "" Then
            If Not BuscaEstiloCliente(txtCod_EstCliente) Then
                Aviso "Estilo de Cliente Inexistente", 1
                txtCod_EstCliente.SetFocus
                Exit Sub
            Else
                FunctBuscar.SetFocus
            End If
        Else
            BuscaEstiloCliente txtCod_EstCliente
        End If
    End If
End Sub

Private Sub txtCod_EstPro_GotFocus()
    SelectionText txtCod_EstPro
End Sub

Private Sub txtdes_EstPro_GotFocus()
    SelectionText txtDes_EstPro
End Sub

Private Sub txtCod_EstPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim ssql As String

    If KeyAscii = vbKeyReturn Then
           
        If RTrim(txtCod_EstPro.Text) <> "" Then
            
            txtCod_EstPro = LPad(txtCod_EstPro, 5, "0")
        
            BuscaEstiloPropio txtCod_EstPro.Text
            FunctBuscar.SetFocus
        Else
            optEstCliente_Click
        End If
    End If
End Sub



Private Sub txtCod_OrdPro_GotFocus()
    SelectionText txtCod_OrdPro
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim ssql As String
    
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            
            txtCod_OrdPro.Text = LPad(txtCod_OrdPro, 5, "0")
        
            If BuscaPedido(txtCod_OrdPro.Text) Then
                txtCod_Present.SetFocus
            End If
        Else
            optEstPropio_Click
        End If
    End If
    
End Sub

Private Sub txtCod_Present_GotFocus()
    SelectionText txtCod_Present
End Sub

Private Sub txtCod_Present_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_Present.Text) <> "" Then
            If Not Buscapresentaciones(txtCod_EstPro, txtCod_Present.Text, 1) Then
                Aviso "Presentacion Inexistente", 1
                txtCod_Present.SetFocus
                Exit Sub
            Else
                FunctBuscar.SetFocus
            End If
        Else
            Buscapresentaciones txtCod_EstPro, "", 2
        End If
    End If
End Sub


Private Sub optFlg_Status_Avios_Click()
    txtFlg_Status_Ticket.Visible = False
    txtFlg_Status_Avios.Visible = True
    
    txtDes_Status_Ticket.Visible = False
    txtDes_Status_Avios.Visible = True
    
    txtCod_Present.Visible = False
    txtDes_Present.Visible = False

    txtFlg_Status_Avios.SetFocus

End Sub

Private Function BuscaPedido(ByVal sCod_Pedido As String) As Boolean
    Dim ssql As String
    Dim mRS As ADODB.Recordset
    
    ssql = "SM_MUESTRA_Cod_OrdPro '" & txtCod_Fabrica.Text & "', '" & sCod_Pedido & "'"
    Set mRS = GetDataSet(cCONNECT, ssql)
    
    If mRS.EOF Then
        Aviso RTrim(sTituliAbrOP) & " NO EXISTE", 1
        txtCod_OrdPro.SetFocus
        mRS.Close
        Set mRS = Nothing
        Exit Function
    Else
        txtCod_OrdPro.Text = mRS!cod_OrdPro
        txtDes_OrdPro.Text = mRS!Des_EstPro
    End If
    mRS.Close
    Set mRS = Nothing
    BuscaPedido = True
End Function

Private Sub BuscaEstiloPropio(ByVal sCod_EstPro As String)
    Dim ssql As String
    Dim sRet As String
    Dim mRS As ADODB.Recordset
    
    ssql = "Select Cod_EstPro , Des_EstPro from ES_EstPro where Cod_EstPro ='" & sCod_EstPro & "'"
    Set mRS = GetDataSet(cCONNECT, ssql)
    
    If mRS.EOF Then
        Aviso "Estilo Propio NO EXISTE", 1
        txtCod_EstPro.SetFocus
        mRS.Close
        Set mRS = Nothing
        Exit Sub
    Else
        txtCod_EstPro.Text = mRS!Cod_EstPro
        txtDes_EstPro.Text = mRS!Des_EstPro
    End If
    mRS.Close
    Set mRS = Nothing
End Sub


Private Function BuscaEstiloCliente(ByVal sCod_EstCli As String) As Boolean
    Dim ssql As String
    Dim iRet As Integer
    Dim sRet As String
    
    ssql = "Select Cod_EStCli from ES_OrdPro where Cod_FAbrica ='" & txtCod_Fabrica.Text & "' AND  cod_estcli  = '" & sCod_EstCli & "'"
    sRet = DevuelveCampo(ssql, cCONNECT)
    
    If sRet = "" Then
        Exit Function
    End If
    BuscaEstiloCliente = True
End Function


Private Function Buscapresentaciones(ByVal sCod_EstPro As String, ByVal sCod_Present As String, iModo As Integer)
    Dim ssql As String
    Dim sRet As String
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    
    Select Case iModo
        Case 1
            ssql = "SM_Presentaciones_OrdPro '" & txtCod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "','" & txtCod_Present & "'"
            Set rs = GetDataSet(cCONNECT, ssql)
            
            If Not rs.EOF Then
                txtCod_Present.Text = rs!cod_Present
                txtDes_Present.Text = rs!Des_Present
                FunctBuscar.SetFocus
                Buscapresentaciones = True
            Else
                Exit Function
            End If
            
        Case 2
            ssql = "SM_Presentaciones_OrdPro '" & txtCod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "',''"
            
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                txtCod_Present.Text = Trim(Codigo)
                txtDes_Present.Text = Trim(Descripcion)
                FunctBuscar.SetFocus
                Buscapresentaciones = True
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
    End Select
    
End Function

Private Function BuscaStatusTicket(ByVal sEStado As String, iModo As Integer)
    Dim ssql As String
    Dim sRet As String
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    
    Select Case iModo
        Case 1
            ssql = "SELECT Flg_Status, Des_STatus FROM CF_OrdPro_Status WHERE Flg_Status = '" & txtFlg_Status_Ticket.Text & "'"
            Set rs = GetDataSet(cCONNECT, ssql)
            
            If Not rs.EOF Then
                txtFlg_Status_Ticket.Text = rs!Flg_Status
                txtDes_Status_Ticket.Text = rs!Des_Status
                FunctBuscar.SetFocus
                BuscaStatusTicket = True
            Else
                Exit Function
            End If
            
        Case 2
            ssql = "SELECT Flg_Status as Código, Des_STatus as Descripción FROM CF_OrdPro_Status "
            
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                txtFlg_Status_Ticket.Text = Trim(Codigo)
                txtDes_Status_Ticket.Text = Trim(Descripcion)
                FunctBuscar.SetFocus
                BuscaStatusTicket = True
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
    End Select
    
End Function


Private Function BuscaStatusAvios(ByVal sEStado As String, iModo As Integer)
    Dim ssql As String
    Dim sRet As String
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    
    Select Case iModo
        Case 1
            ssql = "SELECT Flg_Status, Des_STatus FROM CF_OrdPro_Status_Avios WHERE Flg_Status = '" & txtFlg_Status_Ticket.Text & "'"
            Set rs = GetDataSet(cCONNECT, ssql)
            
            If Not rs.EOF Then
                txtFlg_Status_Avios.Text = rs!Flg_Status
                txtDes_Status_Avios.Text = rs!Des_Status
                FunctBuscar.SetFocus
                BuscaStatusAvios = True
            Else
                Exit Function
            End If
            
        Case 2
            ssql = "SELECT Flg_Status as Código, Des_STatus as Descripción FROM CF_OrdPro_Status_Avios "
            
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                txtFlg_Status_Avios.Text = Trim(Codigo)
                txtDes_Status_Avios.Text = Trim(Descripcion)
                FunctBuscar.SetFocus
                BuscaStatusAvios = True
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
    End Select
    
End Function

Public Function BUSCAR() As Boolean
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant
Dim sCod_OrdPro As String
Dim sCod_EstPro As String
Dim sCod_EstCli As String
Dim sCod_Present As String
Dim sFlg_Status_Ticket As String
Dim sFlg_Status_Avios As String
Dim sOrdenCorte  As String
Dim Numerado As Long
Dim sPartida  As String

If optOP Then
    sCod_OrdPro = txtCod_OrdPro.Text
    
    If optCod_Present Then
        sCod_Present = txtCod_Present.Text
    End If
    
    If optFlg_Status_Ticket Then
        sFlg_Status_Ticket = txtFlg_Status_Ticket.Text
    End If
    
    If optFlg_Status_Avios Then
        sFlg_Status_Avios = txtFlg_Status_Avios.Text
    End If
End If

If optEstPropio Then
    sCod_EstPro = txtCod_EstPro.Text
End If

If optEstCliente Then
    sCod_EstCli = txtCod_EstCliente.Text
End If

If optOrdenCorte Then
    sOrdenCorte = StrZero(Val(txtOrdenCorte.Text), 5)
End If

If optNumerado Then
    Numerado = txtNumerado.Text
End If

If optPartida Then
    sPartida = txtPartida.Text
End If


ssql = "SM_MUESTRA_ORDENES_CONFECCION '$','$','$','$','$','$','$' , '$' , $ , '$'"
ssql = VBsprintf(ssql, txtCod_Fabrica.Text, sCod_OrdPro, sCod_EstPro, sCod_EstCli, sCod_Present, sFlg_Status_Ticket, sFlg_Status_Avios, sOrdenCorte, Numerado, sPartida)

vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.ContinuousScroll = True

GridEX1.Columns("Orden").Width = 840
GridEX1.Columns("Sec").Width = 645
GridEX1.Columns("Numerado").Width = 645
GridEX1.Columns("Estilo").Width = 700
GridEX1.Columns("Presentac.").Width = 415
GridEX1.Columns("Descrip.Presentac.").Width = 1740
GridEX1.Columns("Estilo Cli").Width = 1350
GridEX1.Columns("Prendas").Width = 1170
GridEX1.Columns("Mermas").Width = 700
GridEX1.Columns("Estado Tick").Width = 1110
GridEX1.Columns("Estado Avios").Width = 1365
GridEX1.Columns("Tarifado").Width = 1500
GridEX1.Columns("Var. Tarifado").Width = 1500
GridEX1.Columns("O/Corte").Width = 1500
GridEX1.Columns("Descr. Estilo").Width = 1500
GridEX1.Columns("F/Creacion").Width = 1500
GridEX1.Columns("Fec_1ra_Expl_Tickets").Width = 1500
GridEX1.Columns("Fec_Ult_Expl_Tickets").Width = 1500
GridEX1.Columns("Usu_Ult_Expl_Tickets").Width = 1500
GridEX1.Columns("Fec_1ra_Expl_Avios").Width = 1500
GridEX1.Columns("Fec_Ult_Expl_Avios").Width = 1500
GridEX1.Columns("Usu_Ult_Expl_Avios").Width = 1500
GridEX1.Columns("Tiene O/C").Width = 1500
GridEX1.Columns("Num_UltPaq").Width = 1500
GridEX1.Columns("Num_UltOpeGen").Width = 1500
GridEX1.Columns("Fec_1ra_Rev_Tickets").Width = 1500
GridEX1.Columns("Fec_Ult_Rev_Tickets").Width = 1500
GridEX1.Columns("Fec_1ra_Rev_Avios").Width = 1500
GridEX1.Columns("Fec_Ult_Rev_Avios").Width = 1500
GridEX1.Columns("Observacion").Width = 1500

'GridEX2.Columns("").Visible = False
'GridEX2.Columns("").Width = 2500
'GridEX2.Columns("").CellStyle = ""

GridEX1.Columns("Orden").ColumnType = jgexIconAndText
GridEX1.Columns("Orden").HeaderIcon = 1
GridEX1.Columns("Orden").DefaultIcon = 1


GridEX1.Columns("Estado Tick").ColumnType = jgexIconAndText
GridEX1.Columns("Estado avios").ColumnType = jgexIconAndText
GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function


Private Sub txtDes_Present_GotFocus()
    SelectionText txtDes_Present
End Sub

Private Sub txtFlg_Status_Avios_GotFocus()
    SelectionText txtFlg_Status_Avios
End Sub

Private Sub txtFlg_Status_Ticket_GotFocus()
    SelectionText txtFlg_Status_Ticket
End Sub

Private Sub txtFlg_Status_Ticket_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtFlg_Status_Ticket.Text) <> "" Then
            If Not BuscaStatusTicket(txtFlg_Status_Ticket.Text, 1) Then
                Aviso "Estado de Ticket Inexistente", 1
                txtFlg_Status_Ticket.SetFocus
                Exit Sub
            End If
        Else
            BuscaStatusTicket txtFlg_Status_Ticket, 2
        End If
    End If
End Sub

Private Sub txtFlg_Status_Avios_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtFlg_Status_Avios.Text) <> "" Then
            If Not BuscaStatusAvios(txtFlg_Status_Avios.Text, 1) Then
                Aviso "Estado de avios Inexistente", 1
                txtFlg_Status_Avios.SetFocus
                Exit Sub
            End If
        Else
            BuscaStatusAvios txtFlg_Status_Avios, 2
        End If
    End If
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub GenerarRevertir()
On Error GoTo errores
Dim ssql As String
Dim Con As New ADODB.Connection

Con.Open cCONNECT
Con.CommandTimeout = 1800
    
Con.BeginTrans

If GridEX1.Value(GridEX1.Columns("Estado Tick").Index) = "P" Then
    ssql = "UP_EXPLOSIONA_ORDENES_CONFEC '$','$','$' , '$'"
    ssql = VBsprintf(ssql, txtCod_Fabrica.Text, _
                            GridEX1.Value(GridEX1.Columns("Orden").Index), _
                            GridEX1.Value(GridEX1.Columns("Sec").Index), vusu)
    'ExecuteCommandSQL cCONNECT, ssql
Else
    ssql = "UP_REVIERTE_ORDENES_CONFEC '$','$','$'"
    ssql = VBsprintf(ssql, txtCod_Fabrica.Text, _
                            GridEX1.Value(GridEX1.Columns("Orden").Index), _
                            GridEX1.Value(GridEX1.Columns("Sec").Index))
    
End If

Con.Execute ssql
    
Con.CommitTrans
    
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
BUSCAR

Exit Sub

errores:
    errores err.Number
End Sub

Private Sub GenerarTicketsTotal()
On Error GoTo errores
Dim ssql As String

ssql = "UP_GENERA_ARCHIVO_TICKETS_TOTAL '$','$','$','$','$'"
ssql = VBsprintf(ssql, txtCod_Fabrica.Text, _
                        GridEX1.Value(GridEX1.Columns("Orden").Index), _
                        GridEX1.Value(GridEX1.Columns("Sec").Index), "", "")
ExecuteCommandSQL cCONNECT, ssql
    

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Exit Sub

errores:
    errores err.Number
End Sub



Private Sub BorrarFechadeImpresion()
On Error GoTo errores
Dim ssql As String

ssql = "UP_CF_ORDPRO_BORRAFEC_IMPRESION '$','$','$'"
ssql = VBsprintf(ssql, txtCod_Fabrica.Text, _
                        GridEX1.Value(GridEX1.Columns("Orden").Index), _
                        GridEX1.Value(GridEX1.Columns("Sec").Index))
ExecuteCommandSQL cCONNECT, ssql

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
BUSCAR

Exit Sub

errores:
    errores err.Number
End Sub

Sub IMPRIME_REP()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPiezasEntregadas.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", txtCod_Fabrica, GridEX1.Value(GridEX1.Columns("Orden").Index), GridEX1.Value(GridEX1.Columns("Sec").Index), cCONNECT
    Screen.MousePointer = vbNormal
    
    Set oo = Nothing
    Exit Sub
errreporte:
    errores err.Number
End Sub

Private Sub txtNumerado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctBuscar.SetFocus
End If
End Sub


Sub ReportePaqueteOrden()
Dim sEmpresa As String
Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPaquetesOrden.XLT"
        
    oo.Visible = True
    oo.Run "REPORTE", txtCod_Fabrica.Text, GridEX1.Value(GridEX1.Columns("Orden").Index), GridEX1.Value(GridEX1.Columns("Sec").Index), cCONNECT, sEmpresa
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

Sub SALVAR_DATOS()
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    
    Screen.MousePointer = vbHourglass
''''''''''''''''''''

        strSQL = "EXEC CF_ACTUALIZA_FEC_PROGRAMADA_DESPACHO_A_COSTURA '" & _
        txtCod_Fabrica.Text & "','" & _
        GridEX1.Value(GridEX1.Columns("Orden").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Sec").Index) & "'," & _
        IIf(IsNull(Me.dtpFecProgDesACostura.Value), "NULL", "'" & dtpFecProgDesACostura.Value & "'")

        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub

