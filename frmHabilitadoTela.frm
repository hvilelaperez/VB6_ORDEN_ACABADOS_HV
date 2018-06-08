VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmHabilitadoTela 
   Caption         =   "Lectura de Habilitado de Tela"
   ClientHeight    =   6390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10305
   LinkTopic       =   "Form1"
   ScaleHeight     =   6390
   ScaleWidth      =   10305
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   4680
      Left            =   30
      TabIndex        =   17
      Top             =   1620
      Width           =   10200
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   4830
         TabIndex        =   22
         Top             =   960
         Width           =   480
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   4830
         TabIndex        =   21
         Top             =   1425
         Width           =   480
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   4830
         TabIndex        =   20
         Top             =   1875
         Width           =   480
      End
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   4830
         TabIndex        =   19
         Top             =   495
         Width           =   480
      End
      Begin VB.TextBox txtTotalPrendas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8880
         TabIndex        =   18
         Top             =   3660
         Width           =   1200
      End
      Begin GridEX20.GridEX GridEXDispon 
         Height          =   3150
         Left            =   90
         TabIndex        =   7
         Top             =   375
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   5556
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HideSelection   =   2
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmHabilitadoTela.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmHabilitadoTela.frx":031A
         Column(2)       =   "frmHabilitadoTela.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmHabilitadoTela.frx":0486
         FormatStyle(2)  =   "frmHabilitadoTela.frx":05BE
         FormatStyle(3)  =   "frmHabilitadoTela.frx":066E
         FormatStyle(4)  =   "frmHabilitadoTela.frx":0722
         FormatStyle(5)  =   "frmHabilitadoTela.frx":07FA
         FormatStyle(6)  =   "frmHabilitadoTela.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "frmHabilitadoTela.frx":0992
         PrinterProperties=   "frmHabilitadoTela.frx":0CAC
      End
      Begin GridEX20.GridEX GridEXSelec 
         Height          =   3150
         Left            =   5460
         TabIndex        =   8
         Top             =   375
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   5556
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
         ImagePicture1   =   "frmHabilitadoTela.frx":0E84
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmHabilitadoTela.frx":119E
         Column(2)       =   "frmHabilitadoTela.frx":1266
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmHabilitadoTela.frx":130A
         FormatStyle(2)  =   "frmHabilitadoTela.frx":1442
         FormatStyle(3)  =   "frmHabilitadoTela.frx":14F2
         FormatStyle(4)  =   "frmHabilitadoTela.frx":15A6
         FormatStyle(5)  =   "frmHabilitadoTela.frx":167E
         FormatStyle(6)  =   "frmHabilitadoTela.frx":1736
         ImageCount      =   1
         ImagePicture(1) =   "frmHabilitadoTela.frx":1816
         PrinterProperties=   "frmHabilitadoTela.frx":1B30
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   5430
         TabIndex        =   23
         Top             =   3960
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~SALIR~True~True~&Salir~0~0~4~~0~True~False~&Salir~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Disponibles:"
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   135
         Width           =   1575
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Seleccionados para Lectura:"
         Height          =   195
         Left            =   5505
         TabIndex        =   25
         Top             =   135
         Width           =   2760
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Total Prendas Seleccionadas :"
         Height          =   195
         Left            =   5490
         TabIndex        =   24
         Top             =   3690
         Width           =   2175
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1635
      Left            =   30
      TabIndex        =   9
      Top             =   -15
      Width           =   10200
      Begin VB.TextBox txtNum_Ord 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   285
         Left            =   3825
         MaxLength       =   3
         TabIndex        =   2
         Top             =   465
         Width           =   780
      End
      Begin VB.TextBox txtCod_OrdPro 
         BackColor       =   &H8000000E&
         Height          =   285
         Left            =   1575
         MaxLength       =   5
         TabIndex        =   1
         Top             =   480
         Width           =   915
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2115
         TabIndex        =   10
         Top             =   150
         Width           =   2490
      End
      Begin VB.TextBox txtCod_Fabrica 
         Height          =   285
         Left            =   1575
         TabIndex        =   0
         Top             =   150
         Width           =   480
      End
      Begin VB.ComboBox cmbSector 
         Height          =   315
         Left            =   1575
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   810
         Width           =   5025
      End
      Begin VB.TextBox txtNum_Numerado 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   5730
         TabIndex        =   3
         Top             =   465
         Width           =   825
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   8910
         TabIndex        =   6
         Top             =   180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~4~~0~True~False~&Buscar~"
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
         Left            =   1575
         TabIndex        =   5
         Top             =   1185
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   23986177
         CurrentDate     =   37565
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Número Orden :"
         Height          =   195
         Left            =   2610
         TabIndex        =   16
         Top             =   510
         Width           =   1185
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "Orden Confección:"
         Height          =   195
         Left            =   105
         TabIndex        =   15
         Top             =   525
         Width           =   1335
      End
      Begin VB.Label lblFabrica 
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   105
         TabIndex        =   14
         Top             =   195
         Width           =   1110
      End
      Begin VB.Label Label1 
         Caption         =   "Movimiento"
         Height          =   225
         Left            =   105
         TabIndex        =   13
         Top             =   885
         Width           =   1290
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Lectura:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1230
         Width           =   945
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Numerado:"
         Height          =   195
         Left            =   4740
         TabIndex        =   11
         Top             =   510
         Width           =   780
      End
   End
End
Attribute VB_Name = "frmHabilitadoTela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public oParent As Object
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sNum_Lote  As Long

Dim sTituliAbrOP As String
Dim rsGridDisponibles As ADODB.Recordset
Dim rsGridSeleccionados As ADODB.Recordset
Dim StrsqlCombo As String
Public dTotalPrendas As Double
Public iNum_PrendasPAqOLD As Double
Dim Num_Lectura_Trabajador As Long
Dim Strsql  As String
Dim sErrores As String
Dim sErroresDel As String

Private Sub CARGA_COMBOS()
    On Error GoTo errx
    
    StrsqlCombo = "SM_MUESTRA_OPERACIONES_ESPECIALES '$' ,'$','$' "
    
    
    Exit Sub
errx:
    errores err.Number
End Sub


Private Sub cmbSector_Change()
    LIMPIAGRILLAS
    
End Sub

Private Sub cmbSector_DropDown()
    LIMPIAGRILLAS
End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdAllPaqLineaSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sLinPro As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinPro").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinPro").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

End Sub

Private Sub Form_Load()
    Dim sSql As String
    

    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    
    VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
    sTituliAbrOP = DevuelveCampo("select Titulo_Abr_Orden from TG_Control", cCONNECT)
    lblOrdPro.Caption = sTituliAbrOP
    

    CargaOperaciones
    
    sSql = "SM_MUESTRA_PAQUETES_PARA_LECTURA_TICKETS_MOVIM_CONFEC  '', '' , '' , '' "

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
    
    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
    CARGA_COMBOS
    
    dtpFec_Lectura.Value = Date
    dtpFec_Lectura.CheckBox = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
    sErrores = ""
    sErroresDel = ""
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
        Unload Me
Exit Sub
errorx:
    errores err.Number
    GridEXSelec.Redraw = True
    'BUSCAR
End Sub

 
Public Sub AddRecordsToGridex(ByRef mRsSourceDesconectado As ADODB.Recordset, ByRef mRsDestino As ADODB.Recordset, ByRef GridEX1 As GridEX20.GridEx)
    mRsSourceDesconectado.MoveFirst
    
    Do While Not mRsSourceDesconectado.EOF
            If (Not GridEX1.Find(GridEX1.Columns("Key").Index, jgexEqual, mRsSourceDesconectado!Key)) Then
                Set GridEX1.ADORecordset = Nothing
                mRsDestino.AddNew
                mRsDestino("Cod_Fabrica").Value = mRsSourceDesconectado!Cod_FAbrica
                mRsDestino("Cod_OrdPro").Value = mRsSourceDesconectado!cod_OrdPro
                mRsDestino("Num_SecOrd").Value = mRsSourceDesconectado!Num_SecOrd
                mRsDestino("Num_Paquete").Value = mRsSourceDesconectado!Num_PAquete
                mRsDestino("Cod_Present").Value = mRsSourceDesconectado!Cod_PResent
                mRsDestino("Des_Present").Value = mRsSourceDesconectado!Des_Present
                mRsDestino("COD_TALLA").Value = mRsSourceDesconectado!Cod_Talla
                mRsDestino("Num_Prendas").Value = mRsSourceDesconectado!Num_Prendas
                mRsDestino("Cod_LinPro").Value = mRsSourceDesconectado!cod_LinPro
                mRsDestino("Des_LinPro").Value = mRsSourceDesconectado!Des_LinPro
                
                mRsDestino("Key").Value = mRsSourceDesconectado!Key
                mRsDestino("Cod_Calidad").Value = mRsSourceDesconectado!Cod_Calidad
                mRsDestino.Update
                Set GridEX1.ADORecordset = mRsDestino
            End If
        mRsSourceDesconectado.MoveNext
    Loop
    
    
    GridEX1.Columns("Cod_Fabrica").Width = 0
    GridEX1.Columns("Cod_OrdPro").Visible = False
    GridEX1.Columns("Num_SecOrd").Width = 0
    GridEX1.Columns("Num_Paquete").Width = 420
    GridEX1.Columns("Cod_Present").Width = 0
    GridEX1.Columns("Des_Present").Width = 1515
    GridEX1.Columns("COD_TALLA").Width = 630
    GridEX1.Columns("Num_Prendas").Width = 840
    GridEX1.Columns("Cod_LinPro").Width = 0
    GridEX1.Columns("Des_LinPro").Width = 1840
    GridEX1.Columns("Key").Width = 0
    GridEX1.Columns("Cod_Calidad").Width = 0

    GridEX1.Columns("Cod_Fabrica").Caption = "Fab"
    GridEX1.Columns("Cod_OrdPro").Caption = sTituliAbrOP
    GridEX1.Columns("Num_SecOrd").Caption = "Sec"
    GridEX1.Columns("Num_Paquete").Caption = "Paq"
    GridEX1.Columns("Cod_Present").Caption = "Presentac"
    GridEX1.Columns("Des_Present").Caption = "Presentac"
    GridEX1.Columns("COD_TALLA").Caption = "Talla"
    GridEX1.Columns("Num_Prendas").Caption = "Prendas"
    GridEX1.Columns("Cod_LinPro").Caption = "Linea"
    GridEX1.Columns("Des_LinPro").Caption = "Linea"
    
    GridEX1.RefreshGroups
    GridEX1.Refresh
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

End Sub

Private Sub GridEXDispon_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub GridEXSelec_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub txtCod_LinProDst_Change()
    LIMPIAGRILLAS
End Sub

Private Sub txtCod_LinProOrg_Change()
    LIMPIAGRILLAS
End Sub

Private Sub txtCod_OrdPro_Change()
    LIMPIAGRILLAS
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim sSql As String
    
    If sNum_Lote = 0 Then
       cmbSector.Clear
    End If
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            
            txtCod_OrdPro.Text = LPad(txtCod_OrdPro, 5, "0")
            
            If BuscaPedido(txtCod_OrdPro.Text) Then
                If txtNum_Ord.Enabled Then
                    txtNum_Ord.SetFocus
                End If
            End If
        End If
    End If

End Sub

Private Function BuscaPedido(ByVal sCod_Pedido As String) As Boolean
On Error GoTo errorx
    Dim sSql As String
    Dim mrs As ADODB.Recordset
    
    sSql = "SM_MUESTRA_Cod_OrdPro '" & txtCod_Fabrica.Text & "', '" & txtCod_OrdPro.Text & "'"
    Set mrs = GetDataSet(cCONNECT, sSql)
    
    If mrs.EOF Then
        Aviso RTrim(lblOrdPro.Caption) & " NO EXISTE", 1
        txtCod_OrdPro.SetFocus
        mrs.Close
        Set mrs = Nothing
        Exit Function
    Else
        If sNum_Lote = 0 Then
            cmbSector.Clear
        End If
        txtCod_OrdPro.Text = mrs!cod_OrdPro
        BUSCAR
    End If
    mrs.Close
    Set mrs = Nothing
    BuscaPedido = True
    
Exit Function
errorx:
    errores err.Number
End Function

Public Function BUSCAR()
On Error GoTo errores
Dim sSql As String
Dim vBookmark As Variant

If cmbSector.ListIndex = -1 Then
    Exit Function
End If


sSql = "CF_SM_MUESTRA_PAQUETES_PARA_LECTURA_TICKET_HABIL_TELA '$', '$' , '$' "
sSql = VBsprintf(sSql, txtCod_Fabrica, txtCod_OrdPro, txtNum_Ord.Text)
Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
Set rsGridDisponibles = GridEXDispon.ADORecordset
RefrescaGrid GridEXDispon, rsGridDisponibles

sSql = "CF_SM_MUESTRA_PAQUETES_LEIDOS_TICKET_HABIL_TELA '$', '$' , '$' "
sSql = VBsprintf(sSql, txtCod_Fabrica, txtCod_OrdPro, txtNum_Ord.Text)
Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
Set rsGridSeleccionados = GridEXSelec.ADORecordset
RefrescaGrid GridEXSelec, rsGridSeleccionados

Exit Function
errores:
    errores err.Number
End Function


Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
On Error GoTo errorx
    Dim sSql As String
    Dim iRet As String
    
    sSql = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(sSql, cCONNECT)
    If iRet = 1 Then
        sSql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(sSql, cCONNECT)
        
        sSql = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(sSql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
    End If
Exit Sub
errorx:
    errores err.Number
    
End Sub


Private Sub GridEXSelec_DblClick()
    Dim i As Integer
    For i = 1 To GridEXSelec.Columns.Count
        Debug.Print GridEXSelec.Name & ".Columns(" & Chr(34) & GridEXSelec.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEXSelec.Columns(i).Width)
    Next
End Sub


Private Sub RefrescaGrid(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
End Sub



Private Sub cmdAddAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim i As Long
    iRowSave = GridEXDispon.Row

    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row

    i = 1
    Do While True
        GridEXDispon.Row = i
        If InStr(sErrores, GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index)) = 0 Then
            cmdAddpaq_Click
        Else
            i = i + 1
        End If
        If i > GridEXDispon.RowCount Then Exit Sub
        
        If GridEXDispon.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEXDispon.Row = iRowSave
End Sub

Private Sub cmdAddpaq_Click()
    AddPaq
    'GridEX_To_GridEX GridEXDispon, GridEXSelec, rsGridDisponibles, rsGridSeleccionados
End Sub

Private Sub GridEX_To_GridEX(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, ByRef rsGridOrg As ADODB.Recordset, ByRef rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("Key").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("Key").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                           
            rsGridDst("Cod_Fabrica").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Fabrica").Index)
            rsGridDst("Cod_OrdPro").Value = GridexOrg.Value(GridexOrg.Columns("Cod_OrdPro").Index)
            rsGridDst("Num_SecOrd").Value = GridexOrg.Value(GridexOrg.Columns("Num_SecOrd").Index)
            rsGridDst("Num_Paquete").Value = GridexOrg.Value(GridexOrg.Columns("Num_Paquete").Index)
            rsGridDst("Cod_Present").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Present").Index)
            rsGridDst("Des_Present").Value = GridexOrg.Value(GridexOrg.Columns("Des_Present").Index)
            rsGridDst("COD_TALLA").Value = GridexOrg.Value(GridexOrg.Columns("COD_TALLA").Index)
            rsGridDst("Num_Prendas").Value = GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            rsGridDst("Cod_LinPro").Value = GridexOrg.Value(GridexOrg.Columns("Cod_LinPro").Index)
            rsGridDst("Des_LinPro").Value = GridexOrg.Value(GridexOrg.Columns("Des_LinPro").Index)
            
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
            rsGridDst("Cod_CAlidad").Value = GridexOrg.Value(GridexOrg.Columns("Cod_CAlidad").Index)
    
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
End Sub

Private Sub cmdDelAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTend As String
Dim i As Long

iRowSave = GridEXSelec.Row

If GridEXSelec.RowCount > 0 Then
    GridEXSelec.Row = 1
End If

iRowactual = GridEXSelec.Row

i = 1
Do While True
    GridEXSelec.Row = i
        If InStr(sErroresDel, GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index)) = 0 Then
            cmdDelpaq_Click
        Else
            i = i + 1
        End If
        If i > GridEXDispon.RowCount Then Exit Sub
        
        If GridEXSelec.RowCount > 0 Then
            GridEXSelec.Row = 1
            iRowactual = GridEXSelec.Row
        Else
            Exit Sub
        End If
Loop
End Sub

Private Sub cmdDelpaq_Click()
    DelPaq
    'GridEX_To_GridEX GridEXSelec, GridEXDispon, GridEXSelec.ADORecordset, GridEXDispon.ADORecordset
End Sub



Public Sub LIMPIAGRILLAS()
    Dim sSql As String
    sSql = "SM_MUESTRA_PAQUETES_PARA_CAMBIO_DE_LINEA '', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
    dTotalPrendas = 0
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
    Dim mrs As ADODB.Recordset
    Dim sSql As String
    
    sSql = "SM_MUESTRA_CF_ORDPRO_NUMERADO '" & txtCod_Fabrica.Text & "', '" & sCod_Pedido & "' , '" & sNum_Ord & "'"
    
    If RTrim(sNum_Ord) <> "" Then
        sSql = "SM_MUESTRA_CF_ORDPRO_NUMERADO '" & txtCod_Fabrica.Text & "', '" & sCod_Pedido & "' , '" & sNum_Ord & "'"
        Set mrs = GetDataSet(cCONNECT, sSql)
        
        If mrs.EOF Then
            Aviso "Orden de Confección NO EXISTE", 1
            txtNum_Ord.SetFocus
            mrs.Close
            Set mrs = Nothing
            Exit Function
        Else
            txtNum_Ord.Text = mrs!secuencia
            txtNum_Numerado.Text = mrs!Numerado
                

        End If
        mrs.Close
        Set mrs = Nothing
        BuscaOrdConfec = True
    Else
        Set frmBusqGeneral.oParent = Me
        Codigo = ""
        Descripcion = ""
        
        frmBusqGeneral.SQuery = sSql
        frmBusqGeneral.CARGAR_DATOS
        frmBusqGeneral.Show 1
        
        If RTrim(Codigo) <> "" Then
            txtNum_Ord.Text = Codigo
            txtNum_Numerado.Text = Descripcion
        End If
    End If
Exit Function
errorx:
    errores err.Number
End Function


Private Sub CargaOperaciones()
    StrsqlCombo = "SM_MUESTRA_OPERACION_HABILTELA "
    Call LlenaCombo(Me.cmbSector, StrsqlCombo, cCONNECT)
    If cmbSector.ListCount > 0 Then cmbSector.ListIndex = 0
End Sub

Private Function AddPaq() As Boolean
On Error GoTo errx
Dim sSql As String

Num_Lectura_Trabajador = DevuelveCampo("CF_GENERA_LECTURA_OERARIO 'O' , '9999' , '" & dtpFec_Lectura.Value & "'", cCONNECT)

If VALIDA_DATOS Then
    If SALVAR_DATOS Then
        BUSCAR
    End If
End If


Exit Function
errx:
    Aviso err.Description, 1
End Function


Private Function DelPaq() As Boolean
On Error GoTo errx
Dim sSql As String

If VALIDA_DATOS_ELIMINAR Then
    If BAJAR_DATOS Then
        BUSCAR
    End If
End If
Exit Function
errx:
    Aviso err.Description, 1
End Function

Public Function VALIDA_DATOS() As Boolean
On Error GoTo errx
Dim varCod_Motivo_Ticket  As String
    VALIDA_DATOS = True

    Strsql = "CF_CREA_OPERACION_HABILITADO_TELA" & "'" & _
    Me.txtCod_Fabrica & "','" & _
    Me.txtCod_OrdPro & "','" & _
    Me.txtNum_Ord & "'"
    
    ExecuteCommandSQL cCONNECT, Strsql

    Strsql = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC '" & _
    "O" & "','" & _
    "9999" & "','" & _
    Me.dtpFec_Lectura.Value & "','" & _
    Num_Lectura_Trabajador & "','" & _
    Me.txtCod_Fabrica & "','" & _
    Me.txtCod_OrdPro & "','" & _
    Me.txtNum_Ord & "','" & _
    GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index) & "','" & _
    "MOVS" & "','" & _
    "006" & "','0','','N'"

    varCod_Motivo_Ticket = DevuelveCampo(Strsql, cCONNECT)
       
    If Trim(varCod_Motivo_Ticket) <> "" Then
        VALIDA_DATOS = False
        Strsql = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
        MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(Strsql, cCONNECT)), vbCritical, "Mensaje"
        sErrores = sErrores & "," & GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index) & ","
        Exit Function
    End If
    VALIDA_DATOS = True
    
Exit Function
errx:
    Aviso err.Number, 1
End Function

Function SALVAR_DATOS() As Boolean
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
        
        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_ALTA '" & _
        "O" & "','" & _
        "9999" & "','" & _
        Me.dtpFec_Lectura.Value & "','" & _
        Num_Lectura_Trabajador & "','" & _
        Me.txtCod_Fabrica & "','" & _
        Me.txtCod_OrdPro & "','" & _
        Me.txtNum_Ord & "','" & _
        GridEXDispon.Value(GridEXDispon.Columns("NUM_PAQUETE").Index) & "','" & _
        "MOVS" & "','" & _
        "006" & "','S' ,'" & vusu & "','" & ComputerName & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        
    SALVAR_DATOS = True
    Exit Function
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Function



Function BAJAR_DATOS() As Boolean
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
        
        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_BAJA '" & _
        GridEXSelec.Value(GridEXSelec.Columns("Tip_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Cod_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Fec_Lectura").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_FABRICA").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_ORDPRO").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("NUM_SECORD").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Num_Paquete").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_BLQPRE").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("SECUENCIA").Index) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        
    BAJAR_DATOS = True
    
    Exit Function
    
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Function


Public Function VALIDA_DATOS_ELIMINAR() As Boolean
On Error GoTo errx
Dim varCod_Motivo_Ticket  As String
    VALIDA_DATOS_ELIMINAR = True

    Strsql = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC '" & _
        GridEXSelec.Value(GridEXSelec.Columns("Tip_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Cod_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Fec_Lectura").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_FABRICA").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_ORDPRO").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("NUM_SECORD").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("Num_Paquete").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("COD_BLQPRE").Index) & "','" & _
        GridEXSelec.Value(GridEXSelec.Columns("SECUENCIA").Index) & "','0',''"

    varCod_Motivo_Ticket = DevuelveCampo(Strsql, cCONNECT)
       
    If Trim(varCod_Motivo_Ticket) <> "" Then
        VALIDA_DATOS_ELIMINAR = False
        Strsql = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
        MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(Strsql, cCONNECT)), vbCritical, "Mensaje"
        Exit Function
    End If
Exit Function
errx:
    Aviso err.Description, 1
End Function



