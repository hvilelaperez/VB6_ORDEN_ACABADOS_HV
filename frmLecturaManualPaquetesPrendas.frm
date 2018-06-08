VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmLecturaManualPaquetesPrendas 
   Caption         =   "Lectura Manual Paquetes Prendas"
   ClientHeight    =   6180
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10260
   LinkTopic       =   "Form1"
   ScaleHeight     =   6180
   ScaleWidth      =   10260
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1635
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   10200
      Begin VB.ComboBox cmbSector 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   810
         Width           =   5025
      End
      Begin VB.TextBox txtNum_Ord 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   285
         Left            =   4005
         MaxLength       =   3
         TabIndex        =   4
         Top             =   495
         Width           =   780
      End
      Begin VB.TextBox txtCod_OrdPro 
         BackColor       =   &H8000000E&
         Height          =   285
         Left            =   1560
         MaxLength       =   5
         TabIndex        =   3
         Top             =   510
         Width           =   975
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2055
         TabIndex        =   2
         Top             =   210
         Width           =   2760
      End
      Begin VB.TextBox txtCod_Fabrica 
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   210
         Width           =   480
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   8880
         TabIndex        =   5
         Top             =   240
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
      Begin MSComCtl2.DTPicker dtpFec_Lectura 
         Height          =   315
         Left            =   1560
         TabIndex        =   6
         Top             =   1140
         Width           =   3195
         _ExtentX        =   5636
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   89587713
         CurrentDate     =   37565
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Sector"
         Height          =   195
         Left            =   120
         TabIndex        =   24
         Top             =   870
         Width           =   465
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Número Orden"
         Height          =   195
         Left            =   2880
         TabIndex        =   10
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "Orden Confección"
         Height          =   195
         Left            =   105
         TabIndex        =   9
         Top             =   555
         Width           =   1290
      End
      Begin VB.Label lblFabrica 
         AutoSize        =   -1  'True
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   105
         TabIndex        =   8
         Top             =   255
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Lectura"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   1200
         Width           =   900
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   4500
      Left            =   30
      TabIndex        =   11
      Top             =   1620
      Width           =   10200
      Begin VB.Frame fraParticion 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Partición de Paquete Nro: "
         Height          =   1545
         Left            =   3383
         TabIndex        =   27
         Top             =   1170
         Visible         =   0   'False
         Width           =   3285
         Begin VB.TextBox txtNum_PrendasPaq 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   1980
            TabIndex        =   28
            Text            =   "0"
            Top             =   367
            Width           =   945
         End
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   420
            Left            =   300
            TabIndex        =   29
            Top             =   915
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   741
            Custom          =   $"frmLecturaManualPaquetesPrendas.frx":0000
            Orientacion     =   0
            Style           =   1
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1300
            ControlHeigth   =   400
            ControlSeparator=   10
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H80000018&
            BorderWidth     =   2
            Height          =   1515
            Left            =   30
            Top             =   30
            Width           =   3255
         End
         Begin VB.Label Label8 
            BackStyle       =   0  'Transparent
            Caption         =   "Reingrese Prendas Para este Paquete"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   525
            Left            =   180
            TabIndex        =   30
            Top             =   270
            Width           =   1695
         End
      End
      Begin VB.CommandButton cmdParticion 
         Caption         =   "Partir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   26
         Top             =   2880
         Width           =   600
      End
      Begin VB.CommandButton cmdAllPaqLineaSel 
         Caption         =   "=>>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   17
         Top             =   2355
         Width           =   600
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   16
         Top             =   960
         Width           =   600
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   15
         Top             =   1425
         Width           =   600
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   14
         Top             =   1875
         Width           =   600
      End
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4770
         TabIndex        =   13
         Top             =   495
         Width           =   600
      End
      Begin VB.TextBox txtTotalPrendas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8880
         TabIndex        =   12
         Top             =   3968
         Width           =   1200
      End
      Begin GridEX20.GridEX GridEXDispon 
         Height          =   3360
         Left            =   90
         TabIndex        =   18
         Top             =   495
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   5927
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HideSelection   =   2
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmLecturaManualPaquetesPrendas.frx":0097
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmLecturaManualPaquetesPrendas.frx":03B1
         Column(2)       =   "frmLecturaManualPaquetesPrendas.frx":0479
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmLecturaManualPaquetesPrendas.frx":051D
         FormatStyle(2)  =   "frmLecturaManualPaquetesPrendas.frx":0655
         FormatStyle(3)  =   "frmLecturaManualPaquetesPrendas.frx":0705
         FormatStyle(4)  =   "frmLecturaManualPaquetesPrendas.frx":07B9
         FormatStyle(5)  =   "frmLecturaManualPaquetesPrendas.frx":0891
         FormatStyle(6)  =   "frmLecturaManualPaquetesPrendas.frx":0949
         ImageCount      =   1
         ImagePicture(1) =   "frmLecturaManualPaquetesPrendas.frx":0A29
         PrinterProperties=   "frmLecturaManualPaquetesPrendas.frx":0D43
      End
      Begin GridEX20.GridEX GridEXSelec 
         Height          =   3360
         Left            =   5460
         TabIndex        =   19
         Top             =   495
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   5927
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         OLEDropMode     =   1
         HideSelection   =   2
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowDelete     =   -1  'True
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmLecturaManualPaquetesPrendas.frx":0F1B
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmLecturaManualPaquetesPrendas.frx":1235
         Column(2)       =   "frmLecturaManualPaquetesPrendas.frx":12FD
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmLecturaManualPaquetesPrendas.frx":13A1
         FormatStyle(2)  =   "frmLecturaManualPaquetesPrendas.frx":14D9
         FormatStyle(3)  =   "frmLecturaManualPaquetesPrendas.frx":1589
         FormatStyle(4)  =   "frmLecturaManualPaquetesPrendas.frx":163D
         FormatStyle(5)  =   "frmLecturaManualPaquetesPrendas.frx":1715
         FormatStyle(6)  =   "frmLecturaManualPaquetesPrendas.frx":17CD
         ImageCount      =   1
         ImagePicture(1) =   "frmLecturaManualPaquetesPrendas.frx":18AD
         PrinterProperties=   "frmLecturaManualPaquetesPrendas.frx":1BC7
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   30
         TabIndex        =   20
         Top             =   3870
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   900
         Custom          =   $"frmLecturaManualPaquetesPrendas.frx":1D9F
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   490
         ControlSeparator=   10
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Disponibles:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   23
         Top             =   255
         Width           =   1890
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Seleccionados para Lectura:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5460
         TabIndex        =   22
         Top             =   255
         Width           =   3270
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Total Prendas Seleccionadas "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6390
         TabIndex        =   21
         Top             =   4035
         Width           =   2505
      End
   End
End
Attribute VB_Name = "frmLecturaManualPaquetesPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Dim rsGridDisponibles As ADODB.Recordset
Dim rsGridSeleccionados As ADODB.Recordset
Public dTotalPrendas As Double

Public sNum_Lote  As Long

Dim strSQL As String
Public cod_Tarifado As String
Public cod_Variante_Tarifado As String
Public cod_Present As String

Dim StrsqlCombo  As String
Private iNum_PrendasPAqOLD As Integer


Private Sub Form_Load()
FillSector
VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
dtpFec_Lectura.Value = Date
End Sub
Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
On Error GoTo errorx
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
Exit Sub
errorx:
    errores err.Number
    
End Sub


Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
End Sub
Public Function BUSCAR()
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant

If cmbSector.ListIndex = -1 Then
    Exit Function
End If


ssql = "CF_SM_Cf_OrdPro_Paquetes_Prendas '$', '$' , '$' , '$','$' "
ssql = VBsprintf(ssql, txtCod_Fabrica, txtCod_OrdPro, cod_Tarifado, cod_Variante_Tarifado, cod_Present)
Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridDisponibles = GridEXDispon.ADORecordset
RefrescaGrid GridEXDispon, rsGridDisponibles

Exit Function
errores:
    errores err.Number
End Function








Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errorx
Dim ssql As String
Dim iReg As Integer
    Select Case ActionName
    Case "ACEPTAR"
        
        If FixNulos(dtpFec_Lectura.Value, vbString) = "" Then
            Aviso "Fecha es Obligatoria", 2
            Exit Sub
        End If
    
        For iReg = 1 To GridEXSelec.RowCount
        
            GridEXSelec.Row = iReg
            ssql = "UP_ACTUALIZA_LECTURA_TICKETS_MOVIM_CONFEC  '$','$','$','$','$','$' ,$ ,'$','$'"
            
            ssql = VBsprintf(ssql, txtCod_Fabrica.Text, txtCod_OrdPro.Text, _
            Me.txtNum_Ord, _
            GridEXSelec.Value(GridEXSelec.Columns("Num_Paquete").Index), _
            Mid(cmbSector.Text, 1, 6), dtpFec_Lectura.Value, sNum_Lote, vusu, ComputerName)
            
            ExecuteCommandSQL cCONNECT, ssql
            

        Next
        'oParent.BUSCAR
        Unload Me
        
    Case "CANCELAR"
        Unload Me
    End Select
    
Exit Sub
errorx:
    errores err.Number
    GridEXSelec.Redraw = True
    'Buscar
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            txtCod_OrdPro.Text = LPad(txtCod_OrdPro, 5, "0")
            Me.txtNum_Ord.SetFocus
        End If
    End If

End Sub

Private Sub txtNum_Ord_Change()
    LIMPIAGRILLAS
End Sub
Private Sub txtNum_Ord_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            
            If RTrim(txtNum_Ord.Text) <> "" Then
                txtNum_Ord.Text = LPad(txtNum_Ord, 3, "0")
            End If
        
            BuscaOrdConfec txtCod_OrdPro.Text, txtNum_Ord.Text
            
        End If
    End If
End Sub
Private Function BuscaOrdConfec(ByVal sCod_Pedido As String, ByVal sNum_Ord As String) As Boolean
On Error GoTo errorx
    Dim mRS As ADODB.Recordset
    Dim ssql As String
    
    ssql = "SM_MUESTRA_CF_ORDPRO_PRENDAS '" & txtCod_Fabrica.Text & "', '" & sCod_Pedido & "' , '" & sNum_Ord & "'"
    If RTrim(sNum_Ord) <> "" Then
        ssql = "SM_MUESTRA_CF_ORDPRO_PRENDAS '" & txtCod_Fabrica.Text & "', '" & sCod_Pedido & "' , '" & sNum_Ord & "'"
        Set mRS = GetDataSet(cCONNECT, ssql)
        
        If mRS.EOF Then
            Aviso "Orden de Confección NO EXISTE", 1
            txtNum_Ord.SetFocus
            mRS.Close
            Set mRS = Nothing
            Exit Function
        Else
            txtNum_Ord.Text = mRS!secuencia

        End If
        mRS.Close
        Set mRS = Nothing
        BuscaOrdConfec = True
    Else
        Set frmBusquedaGeneralPPre.oParent = Me
        Codigo = ""
        Descripcion = ""

        frmBusquedaGeneralPPre.sQuery = ssql
        frmBusquedaGeneralPPre.Cargar_Datos
        frmBusquedaGeneralPPre.Show 1

        If RTrim(Codigo) <> "" Then
            txtNum_Ord.Text = Codigo
            
            'Cod_Tarifado=DevuelveCampo( "select Cod_Tarifado CF_ORDPRO_PRENDAS)
        End If
    End If
Exit Function
errorx:
    Set frmBusquedaGeneralPPre = Nothing
    errores err.Number
End Function




Public Sub LIMPIAGRILLAS()
    Dim ssql As String
    ssql = "CF_SM_Cf_OrdPro_Paquetes_Prendas '', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
    dTotalPrendas = 0
End Sub
Private Sub FillSector()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_SecConf, Des_SecConf FROM Cf_Sectores_Confeccion " & _
             "WHERE  Cod_SecConf = 'CS'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cmbSector.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cmbSector.AddItem !Cod_SecConf & " " & !Des_SecConf
            .MoveNext
        Loop
        .Close
    End With
    If cmbSector.ListCount > 0 Then cmbSector.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub RefrescaGrid(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    Set GridEx.ADORecordset = rsGrid
    GridEx.Refresh
        
    GridEx.ColumnHeaderHeight = 500
    GridEx.Columns("Cod_Fabrica").Width = 0
    GridEx.Columns("Cod_OrdPro").Width = 0
    GridEx.Columns("Cod_Tarifado").Width = 0
    GridEx.Columns("Cod_Variante_Tarifado").Width = 0
    GridEx.Columns("Cod_Present").Width = 0
    GridEx.Columns("Fec_Habilitado").Width = 0
    
    GridEx.Columns("Num_Paquete_Origen").Width = 0
    GridEx.Columns("Num_Paquete_Destino").Width = 0
    GridEx.Columns("Cod_EstPro").Width = 0
    GridEx.Columns("Num_a_saldos").Width = 0
    GridEx.Columns("Num_Ajuste_Terceros").Width = 0
    GridEx.Columns("Cod_Usuario_A_Saldos").Width = 0
    GridEx.Columns("Fec_Registro_A_Saldos").Width = 0
    GridEx.Columns("PC_Registro_A_Saldos").Width = 0
    GridEx.Columns("Cod_Usuario_Ajuste_Terceros").Width = 0
    GridEx.Columns("Fec_Registro_Ajuste_Terceros").Width = 0
    GridEx.Columns("PC_Registro_Ajuste_Terceros").Width = 0
    GridEx.Columns("CorrelativoTicket").Width = 0
    GridEx.Columns("FLG_DESPACHO_DIRECTO_ACABADO").Width = 0
    
    GridEx.Columns("Num_Paquete").Caption = "Num.Paq"
    GridEx.Columns("Num_Paquete").Width = 800
      
        
      
    GridEx.Columns("Cod_Talla").Caption = "Cod.Talla"
    GridEx.Columns("Cod_Talla").Width = 800
    
    GridEx.Columns("Num_Prendas").Caption = "Num.Prendas"
    GridEx.Columns("Num_Prendas").Width = 1100
    
    GridEx.Columns("Num_Mermas").Caption = "Num.Mermas"
    GridEx.Columns("Num_Mermas").Width = 1000
    
    GridEx.Columns("Fec_Despacho_Acabado").Caption = "Fec.Despacho Acabado"
    GridEx.Columns("Fec_Despacho_Acabado").Width = 1150
    
    GridEx.Columns("Cod_SectorConfec").Caption = "Cod.Sector Confecc."
    GridEx.Columns("Cod_SectorConfec").Width = 950
    
    
    GridEx.Columns("Cod_LinProConfec").Caption = "Cod.LinPro Confecc."
    GridEx.Columns("Cod_LinProConfec").Width = 950
    
    
    GridEx.Columns("Cod_ProveedorConfec").Caption = "Cod.Prov Confecc."
    GridEx.Columns("Cod_ProveedorConfec").Width = 850
    
    
    GridEx.Columns("Flg_Status_Ubic_Actual").Caption = "Status Ubi.Actual"
    GridEx.Columns("Flg_Status_Ubic_Actual").Width = 900
    
    
    
    GridEx.Columns("Fec_Registro_A_Saldos").Caption = "Fec.Registro A Saldos"
    GridEx.Columns("Fec_Registro_A_Saldos").Width = 1000
    
    
    GridEx.Columns("Fec_Ingr_Linea").Caption = "Fec.Ingreso Linea"
    GridEx.Columns("Fec_Ingr_Linea").Width = 1000
    
    GridEx.Columns("Fec_Asig_LineaConfec").Caption = "Fec.Asig LineaConfec"
    GridEx.Columns("Fec_Asig_LineaConfec").Width = 1000
    
    GridEx.ContinuousScroll = True
    GridEx.FrozenColumns = 3
        
    GridEx.Refresh
End Sub

Private Sub cmdAddAllPaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String

    iRowSave = GridEXDispon.Row

    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row

    Do While True
        GridEXDispon.Row = 1
        cmdAddpaq_Click
        If GridEXDispon.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEXDispon.Row = iRowSave
End Sub
Private Sub cmdAddpaq_Click()
    GridEX_To_GridEX GridEXDispon, GridEXSelec, rsGridDisponibles, rsGridSeleccionados
End Sub

Private Sub cmdAllPaqLineaSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sLinPro As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinProConfec").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinProConfec").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

End Sub

Private Sub cmdAllPaqTallaSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sTalla As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sTalla = GridEXDispon.Value(GridEXDispon.Columns("Cod_Talla").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sTalla = GridEXDispon.Value(GridEXDispon.Columns("Cod_Talla").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

End Sub

Private Sub cmdDelAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTend As String

iRowSave = GridEXSelec.Row
sTend = GridEXSelec.Value(GridEXSelec.Columns("key").Index)

If GridEXSelec.RowCount > 0 Then
    GridEXSelec.Row = 1
End If

iRowactual = GridEXSelec.Row

Do While True
    GridEXSelec.Row = 1
    cmdDelpaq_Click
    If GridEXSelec.RowCount > 0 Then
        GridEXSelec.Row = 1
        iRowactual = GridEXSelec.Row
    End If

    If GridEXSelec.RowCount = 0 Then
        GridEXSelec.Row = iRowSave
        Exit Sub
    End If
Loop
GridEXSelec.Row = iRowSave

End Sub
Private Sub GridEX_To_GridEX(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, ByRef rsGridOrg As ADODB.Recordset, ByRef rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    On Error GoTo errorx
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("Key").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("Key").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
                'rsGridOrg.Find "Key = " & "0001", , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                           
            rsGridDst("Cod_Fabrica").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Fabrica").Index)
            rsGridDst("Cod_OrdPro").Value = GridexOrg.Value(GridexOrg.Columns("Cod_OrdPro").Index)

            rsGridDst("Num_Paquete").Value = GridexOrg.Value(GridexOrg.Columns("Num_Paquete").Index)
            rsGridDst("Cod_Talla").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Talla").Index)
            rsGridDst("Num_Prendas").Value = GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            rsGridDst("Num_Mermas").Value = GridexOrg.Value(GridexOrg.Columns("Num_Mermas").Index)
            rsGridDst("Fec_Despacho_Acabado").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Despacho_Acabado").Index)
            rsGridDst("Cod_SectorConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_SectorConfec").Index)
            rsGridDst("Cod_LinProConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_LinProConfec").Index)
            rsGridDst("Cod_ProveedorConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_ProveedorConfec").Index)
            rsGridDst("Flg_Status_Ubic_Actual").Value = GridexOrg.Value(GridexOrg.Columns("Flg_Status_Ubic_Actual").Index)
            rsGridDst("Fec_Registro_A_Saldos").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Registro_A_Saldos").Index)
            rsGridDst("Fec_Ingr_Linea").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Ingr_Linea").Index)
            rsGridDst("Fec_Asig_LineaConfec").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Asig_LineaConfec").Index)



'
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
'            rsGridDst("Cod_CAlidad").Value = GridexOrg.Value(GridexOrg.Columns("Cod_CAlidad").Index)
'
            If GridexDst.Name = "GridEXSelec" Then
                dTotalPrendas = dTotalPrendas + GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            End If
            
            If GridexDst.Name = "GridEXDispon" Then
                dTotalPrendas = dTotalPrendas - GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            End If
            
            txtTotalPrendas.Text = dTotalPrendas
            
            Set GridexDst.ADORecordset = rsGridDst
            
            RefrescaGrid GridexDst, rsGridDst
            
            If GridexOrg.RowCount > 0 Then
                
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGrid GridexOrg, rsGridOrg
            End If
            

        Else
            If GridexOrg.RowCount > 0 Then
                If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                    rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
                End If
            
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGrid GridexOrg, rsGridOrg
            End If
        
        End If
    End If
    
    Exit Sub
errorx:
    errores err.Number
    
End Sub
Private Sub cmdDelpaq_Click()
    GridEX_To_GridEX GridEXSelec, GridEXDispon, GridEXSelec.ADORecordset, GridEXDispon.ADORecordset
End Sub



Private Sub CargaOperaciones()
    StrsqlCombo = "SM_MUESTRA_OPERACIONES_ESPECIALES '$' ,'$','$' "
    StrsqlCombo = VBsprintf(StrsqlCombo, txtCod_Fabrica.Text, txtCod_OrdPro.Text, txtNum_Ord.Text)
    Call LlenaCombo(Me.cmbSector, StrsqlCombo, cCONNECT)
        cmbSector.SetFocus

End Sub

Public Sub CargaOperaciones_Lote()
    StrsqlCombo = "SM_MUESTRA_OPERACIONES_TICKETS_ESPECIALES "
    Call LlenaCombo(Me.cmbSector, StrsqlCombo, cCONNECT)
End Sub


'**************************************************************************************************************************************************************************
'==> PARTICION DE PAQUETE
'**************************************************************************************************************************************************************************
Private Sub cmdParticion_Click()
    If GridEXDispon.RowCount > 0 Then
        iNum_PrendasPAqOLD = GridEXDispon.Value(GridEXDispon.Columns("NUM_PRENDAS").Index)
        txtNum_PrendasPaq.Text = iNum_PrendasPAqOLD
        txtNum_PrendasPaq.Text = GridEXDispon.Value(GridEXDispon.Columns("NUM_PRENDAS").Index)
        fraParticion.Visible = True
    End If
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR": ParticiondePaquete
        Case "CANCELAR": fraParticion.Visible = False
    End Select
End Sub

Private Sub ParticiondePaquete()
    Dim oMessa As clsMessages
    Dim ssql As String
    Dim iRet As Integer
    Dim sSiNO As String
    Dim sNum_Paquete As String
    
    Dim sCod_Fabrica As String
    Dim sCod_OrdPro As String
    Dim sNUm_SecOrd As String
    
    On Error GoTo Errox
    
    sCod_Fabrica = GridEXDispon.Value(GridEXDispon.Columns("cod_fabrica").Index)
    sCod_OrdPro = GridEXDispon.Value(GridEXDispon.Columns("cod_ordpro").Index)
    'sNUm_SecOrd = GridEXDispon.Value(GridEXDispon.Columns("num_secord").Index)
    sNUm_SecOrd = txtNum_Ord.Text
    sNum_Paquete = GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index)
    
    
    If Val(txtNum_PrendasPaq.Text) <= 0 Then
        Mensaje kMESSAGE_ERR_NOTEMPTY
        txtNum_PrendasPaq.SetFocus
        Exit Sub
    End If
    If Val(txtNum_PrendasPaq.Text) >= iNum_PrendasPAqOLD Then
        Aviso "Número de Prendas deben ser menor que la cantidad original", 2
        txtNum_PrendasPaq.SetFocus
        Exit Sub
    End If
    Set oMessa = New clsMessages
    oMessa.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
    oMessa.OptionalText = "PARTICION DE PAQUETE"
    If Not oMessa.ShowMesage(iLanguage) Then Exit Sub
    
    ssql = "EXEC UP_PARTICION_PAQUETES_ORDCONFEC_PRENDAS '$' , '$' , '$' , '$' , $"
    ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sNum_Paquete, Val(txtNum_PrendasPaq.Text), vusu)
    ExecuteCommandSQL cCONNECT, ssql
    Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
    FunctButt1.Visible = True
    fraParticion.Visible = False
    BUSCAR
    fraParticion.Visible = False
    Exit Sub
Errox:
        errores err.Number
        fraParticion.Visible = False
End Sub

