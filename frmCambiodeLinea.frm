VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCambiodeLinea 
   Caption         =   "Cambio de Linea"
   ClientHeight    =   6555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10290
   LinkTopic       =   "Form1"
   ScaleHeight     =   6555
   ScaleWidth      =   10290
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   4950
      Left            =   45
      TabIndex        =   9
      Top             =   1560
      Width           =   10200
      Begin VB.CommandButton cmdAllPaqTallaSel 
         Caption         =   "=>> Talla"
         Height          =   480
         Left            =   4830
         TabIndex        =   28
         Top             =   3270
         Width           =   510
      End
      Begin VB.CommandButton cmdAllPaqColorSel 
         Caption         =   "=>> Color"
         Height          =   480
         Left            =   4830
         TabIndex        =   27
         Top             =   2745
         Width           =   510
      End
      Begin VB.TextBox txtTotalPrendas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8880
         TabIndex        =   25
         Top             =   3630
         Width           =   1200
      End
      Begin VB.CommandButton cmdAllPaqLineaSel 
         Caption         =   "=>> Linea"
         Height          =   480
         Left            =   4830
         TabIndex        =   24
         Top             =   2235
         Width           =   510
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   4830
         TabIndex        =   13
         Top             =   840
         Width           =   510
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   4830
         TabIndex        =   12
         Top             =   1305
         Width           =   510
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   4830
         TabIndex        =   11
         Top             =   1755
         Width           =   510
      End
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   4830
         TabIndex        =   10
         Top             =   375
         Width           =   510
      End
      Begin GridEX20.GridEX GridEXDispon 
         Height          =   3150
         Left            =   90
         TabIndex        =   4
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
         ImagePicture1   =   "frmCambiodeLinea.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCambiodeLinea.frx":031A
         Column(2)       =   "frmCambiodeLinea.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCambiodeLinea.frx":0486
         FormatStyle(2)  =   "frmCambiodeLinea.frx":05BE
         FormatStyle(3)  =   "frmCambiodeLinea.frx":066E
         FormatStyle(4)  =   "frmCambiodeLinea.frx":0722
         FormatStyle(5)  =   "frmCambiodeLinea.frx":07FA
         FormatStyle(6)  =   "frmCambiodeLinea.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "frmCambiodeLinea.frx":0992
         PrinterProperties=   "frmCambiodeLinea.frx":0CAC
      End
      Begin GridEX20.GridEX GridEXSelec 
         Height          =   3150
         Left            =   5460
         TabIndex        =   5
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
         ImagePicture1   =   "frmCambiodeLinea.frx":0E84
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCambiodeLinea.frx":119E
         Column(2)       =   "frmCambiodeLinea.frx":1266
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCambiodeLinea.frx":130A
         FormatStyle(2)  =   "frmCambiodeLinea.frx":1442
         FormatStyle(3)  =   "frmCambiodeLinea.frx":14F2
         FormatStyle(4)  =   "frmCambiodeLinea.frx":15A6
         FormatStyle(5)  =   "frmCambiodeLinea.frx":167E
         FormatStyle(6)  =   "frmCambiodeLinea.frx":1736
         ImageCount      =   1
         ImagePicture(1) =   "frmCambiodeLinea.frx":1816
         PrinterProperties=   "frmCambiodeLinea.frx":1B30
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   5430
         TabIndex        =   6
         Top             =   4320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCambiodeLinea.frx":1D08
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Total Prendas Seleccionadas :"
         Height          =   195
         Left            =   5490
         TabIndex        =   26
         Top             =   3660
         Width           =   2175
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Disponibles en Linea Actual:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   135
         Width           =   2730
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Seleccionados para Cambiar de Línea:"
         Height          =   195
         Left            =   5505
         TabIndex        =   14
         Top             =   135
         Width           =   3480
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1635
      Left            =   45
      TabIndex        =   7
      Top             =   -75
      Width           =   10200
      Begin VB.TextBox txtNum_Ord 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3825
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   22
         Top             =   465
         Width           =   780
      End
      Begin VB.TextBox txtCod_OrdPro 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1575
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   19
         Top             =   480
         Width           =   915
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2115
         TabIndex        =   18
         Top             =   150
         Width           =   2490
      End
      Begin VB.TextBox txtCod_Fabrica 
         Height          =   285
         Left            =   1575
         TabIndex        =   17
         Top             =   150
         Width           =   480
      End
      Begin VB.ComboBox cmbSector 
         Height          =   315
         Left            =   1575
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   810
         Width           =   5025
      End
      Begin VB.TextBox txtCod_LinProDst 
         Height          =   315
         Left            =   1575
         MaxLength       =   3
         TabIndex        =   1
         Top             =   1185
         Width           =   855
      End
      Begin VB.TextBox txtDes_LinProDst 
         Height          =   315
         Left            =   2550
         TabIndex        =   2
         Top             =   1185
         Width           =   4035
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   8910
         TabIndex        =   3
         Top             =   195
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
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Número Orden :"
         Height          =   195
         Left            =   2610
         TabIndex        =   23
         Top             =   510
         Width           =   1185
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "Orden Confección:"
         Height          =   195
         Left            =   105
         TabIndex        =   21
         Top             =   525
         Width           =   1335
      End
      Begin VB.Label lblFabrica 
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   105
         TabIndex        =   20
         Top             =   195
         Width           =   1110
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nueva Linea:"
         Height          =   195
         Left            =   105
         TabIndex        =   16
         Top             =   1215
         Width           =   960
      End
      Begin VB.Label Label1 
         Caption         =   "Sector"
         Height          =   225
         Left            =   105
         TabIndex        =   8
         Top             =   885
         Width           =   1290
      End
   End
End
Attribute VB_Name = "frmCambiodeLinea"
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
Dim sTituliAbrOP As String
Dim rsGridDisponibles As ADODB.Recordset
Dim rsGridSeleccionados As ADODB.Recordset
Public dTotalPrendas As Double

Private Sub CARGA_COMBOS()
    On Error GoTo errx
    Dim Strsql As String
    Strsql = "SELECT Cod_SecConf , Des_SecConf FROM Cf_Sectores_Confeccion WHERE FLG_PAQUETE = '*'"
    Call LlenaCombo(Me.cmbSector, Strsql, cCONNECT)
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

Private Sub cmdAllPaqColorSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sColor As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sColor = GridEXDispon.Value(GridEXDispon.Columns("Cod_Present").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sColor = GridEXDispon.Value(GridEXDispon.Columns("Cod_Present").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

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

Private Sub Form_Load()
    Dim ssql As String
    VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
    sTituliAbrOP = DevuelveCampo("select Titulo_Abr_Orden from TG_Control", cCONNECT)
    lblOrdPro.Caption = sTituliAbrOP
    
    ssql = "SM_MUESTRA_PAQUETES_PARA_CAMBIO_DE_LINEA '', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
    
    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
    GridEXSelec.Columns("Cod_Fabrica").Caption = "Fab"
    GridEXSelec.Columns("Cod_OrdPro").Caption = sTituliAbrOP
    GridEXSelec.Columns("Num_SecOrd").Caption = "Sec"
    GridEXSelec.Columns("Num_Paquete").Caption = "Paq"
    GridEXSelec.Columns("Cod_Present").Caption = "Presentac"
    GridEXSelec.Columns("Des_Present").Caption = "Presentac"
    GridEXSelec.Columns("COD_TALLA").Caption = "Talla"
    GridEXSelec.Columns("Num_Prendas").Caption = "Prendas"
    GridEXSelec.Columns("Cod_LinPro").Caption = "Linea"
    GridEXSelec.Columns("Des_LinPro").Caption = "Linea"
    GridEXSelec.Columns("KEY").Caption = "KEY"
    
    GridEXDispon.Columns("Cod_Fabrica").Caption = "Fab"
    GridEXDispon.Columns("Cod_OrdPro").Caption = sTituliAbrOP
    GridEXDispon.Columns("Num_SecOrd").Caption = "Sec"
    GridEXDispon.Columns("Num_Paquete").Caption = "Paq"
    GridEXDispon.Columns("Cod_Present").Caption = "Presentac"
    GridEXDispon.Columns("Des_Present").Caption = "Presentac"
    GridEXDispon.Columns("COD_TALLA").Caption = "Talla"
    GridEXDispon.Columns("Num_Prendas").Caption = "Prendas"
    GridEXDispon.Columns("Cod_LinPro").Caption = "Linea"
    GridEXDispon.Columns("Des_LinPro").Caption = "Linea"
    GridEXDispon.Columns("KEY").Caption = "KEY"
    CARGA_COMBOS
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errorx
Dim ssql As String
Dim iReg As Integer
    Select Case ActionName
    Case "ACEPTAR"
    
        For iReg = 1 To GridEXSelec.RowCount
            GridEXSelec.Row = iReg
            ssql = "UP_CF_ORDPROPAQ_CAMBIAR_DE_LINEA '$','$','$','$','$','$' "
            
            ssql = VBsprintf(ssql, txtCod_Fabrica.Text, txtCod_OrdPro.Text, _
            GridEXSelec.Value(GridEXSelec.Columns("Num_SecOrd").Index), _
            GridEXSelec.Value(GridEXSelec.Columns("Num_Paquete").Index), _
            txtCod_LinProDst.Text, Mid(cmbSector.Text, 1, 2))
            
            ExecuteCommandSQL cCONNECT, ssql
        Next
        oParent.BUSCAR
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

 
Public Sub AddRecordsToGridex(ByRef mRsSourceDesconectado As ADODB.Recordset, ByRef mRsDestino As ADODB.Recordset, ByRef GridEX1 As GridEX20.GridEx)
    mRsSourceDesconectado.MoveFirst
    
    Do While Not mRsSourceDesconectado.EOF
            If (Not GridEX1.Find(GridEX1.Columns("Key").Index, jgexEqual, mRsSourceDesconectado!Key)) Then
                Set GridEX1.ADORecordset = Nothing
                mRsDestino.AddNew
                mRsDestino("Cod_Fabrica").Value = mRsSourceDesconectado!cod_Fabrica
                mRsDestino("Cod_OrdPro").Value = mRsSourceDesconectado!cod_OrdPro
                mRsDestino("Num_SecOrd").Value = mRsSourceDesconectado!Num_SecOrd
                mRsDestino("Num_Paquete").Value = mRsSourceDesconectado!Num_PAquete
                mRsDestino("Cod_Present").Value = mRsSourceDesconectado!cod_Present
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
    Dim ssql As String
    
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            
            txtCod_OrdPro.Text = LPad(txtCod_OrdPro, 5, "0")
        
            If BuscaPedido(txtCod_OrdPro.Text) Then
                If cmbSector.Enabled Then
                    cmbSector.SetFocus
                End If
            End If
        End If
    End If

End Sub

Private Function BuscaPedido(ByVal sCod_Pedido As String) As Boolean
On Error GoTo errorx
    Dim ssql As String
    Dim mRS As ADODB.Recordset
    
    ssql = "SM_MUESTRA_Cod_OrdPro '" & txtCod_Fabrica.Text & "', '" & txtCod_OrdPro.Text & "'"
    Set mRS = GetDataSet(cCONNECT, ssql)
    
    If mRS.EOF Then
        Aviso RTrim(lblOrdPro.Caption) & " NO EXISTE", 1
        txtCod_OrdPro.SetFocus
        mRS.Close
        Set mRS = Nothing
        Exit Function
    Else
        txtCod_OrdPro.Text = mRS!cod_OrdPro
        BUSCAR
    End If
    mRS.Close
    Set mRS = Nothing
    BuscaPedido = True
    
Exit Function
errorx:
    errores err.Number
End Function

Public Function BUSCAR()
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant

If cmbSector.ListIndex = -1 Then
    Exit Function
End If

ssql = "SM_MUESTRA_PAQUETES_PARA_CAMBIO_DE_LINEA '$', '$' , '$' , '$' ,'$'"
ssql = VBsprintf(ssql, txtCod_Fabrica, txtCod_OrdPro, txtNum_Ord.Text, txtCod_LinProDst, Mid(cmbSector.Text, 1, 2))
Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridDisponibles = GridEXDispon.ADORecordset
RefrescaGrid GridEXDispon, rsGridDisponibles

Exit Function
errores:
    errores err.Number
End Function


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


Private Sub GridEXSelec_DblClick()
    Dim i As Integer
    For i = 1 To GridEXSelec.Columns.Count
        Debug.Print GridEXSelec.Name & ".Columns(" & Chr(34) & GridEXSelec.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEXSelec.Columns(i).Width)
    Next
End Sub


Private Sub RefrescaGrid(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    Set GridEx.ADORecordset = rsGrid
    GridEx.Refresh
    
    GridEx.Columns("Cod_Fabrica").Width = 0
    GridEx.Columns("Cod_OrdPro").Visible = False
    GridEx.Columns("Num_SecOrd").Width = 0
    GridEx.Columns("Num_Paquete").Width = 420
    GridEx.Columns("Cod_Present").Width = 0
    GridEx.Columns("Des_Present").Width = 1515
    GridEx.Columns("COD_TALLA").Width = 630
    GridEx.Columns("Num_Prendas").Width = 840
    GridEx.Columns("Cod_LinPro").Width = 0
    GridEx.Columns("Des_LinPro").Width = 1840
    GridEx.Columns("Key").Width = 0
    GridEx.Columns("Cod_CAlidad").Width = 0

    GridEx.Columns("Cod_Fabrica").Caption = "Fab"
    GridEx.Columns("Cod_OrdPro").Caption = sTituliAbrOP
    GridEx.Columns("Num_SecOrd").Caption = "Sec"
    GridEx.Columns("Num_Paquete").Caption = "Paq"
    GridEx.Columns("Cod_Present").Caption = "Presentac"
    GridEx.Columns("Des_Present").Caption = "Presentac"
    GridEx.Columns("Cod_LinPro").Caption = "Linea"
    GridEx.Columns("Des_LinPro").Caption = "Linea"
    
    GridEx.Columns("COD_TALLA").Caption = "Talla"
    GridEx.Columns("Num_Prendas").Caption = "Prendas"
    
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

Private Sub cmdDelpaq_Click()
    GridEX_To_GridEX GridEXSelec, GridEXDispon, GridEXSelec.ADORecordset, GridEXDispon.ADORecordset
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
                Set mRS = GetDataSet(cCONNECT, "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR '" & _
                     Mid(cmbSector.Text, 1, 2) & "' ,'" & txtCod_LinProDst & "', '', '', '" & _
                     txtDes_LinProDst.Text & "'")
                If Not mRS.EOF Then
                     txtCod_LinProDst.Text = mRS!cod_LinPro
                     txtDes_LinProDst.Text = mRS!Descripcion
                End If
                mRS.Close
                Set mRS = Nothing
                FunctBuscar.SetFocus
          Else
              ssql = "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR '" & Mid(cmbSector.Text, 1, 2) & _
                     "'" & ", '', '', '', '" & txtDes_LinProDst.Text & "'"
              Set oTipo.oParent = Me
              oTipo.sQuery = ssql
              
              oTipo.Cargar_Datos
              oTipo.Show vbModal
              If Codigo <> "" Then
                  txtCod_LinProDst.Text = Trim(Codigo)
                  txtDes_LinProDst.Text = Trim(Descripcion)
                  FunctBuscar.SetFocus
              End If
              Set oTipo = Nothing
              Set rs = Nothing
              
          End If
    End If
    Exit Sub
Errox:
    errores err.Number
End Sub




Public Sub LIMPIAGRILLAS()
    Dim ssql As String
    ssql = "SM_MUESTRA_PAQUETES_PARA_CAMBIO_DE_LINEA '', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset

    dTotalPrendas = 0
End Sub

Private Sub txtDes_LinProDst_KeyPress(KeyAscii As Integer)
    txtCod_LinProDst_KeyPress KeyAscii
End Sub
