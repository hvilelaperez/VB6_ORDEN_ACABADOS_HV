VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmShowPrendasPreInspeccion 
   Caption         =   "Prendas en Pre Inspección"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   10590
   StartUpPosition =   3  'Windows Default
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
      Left            =   120
      TabIndex        =   4
      Top             =   30
      Width           =   10365
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   6360
         TabIndex        =   9
         Top             =   480
         Width           =   480
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6840
         TabIndex        =   8
         Top             =   480
         Width           =   1965
      End
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   480
         Width           =   645
      End
      Begin VB.TextBox txtDes_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2520
         TabIndex        =   7
         Top             =   480
         Width           =   2925
      End
      Begin VB.OptionButton optPorAsignar 
         Caption         =   "Por Asignar"
         Height          =   210
         Left            =   165
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1440
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   9000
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
      Begin VB.OptionButton optNP 
         Caption         =   "Por N/P"
         Height          =   210
         Left            =   165
         TabIndex        =   6
         Top             =   555
         Width           =   960
      End
      Begin VB.Label Label1 
         Caption         =   "NP"
         Height          =   195
         Left            =   1320
         TabIndex        =   11
         Top             =   480
         Width           =   495
      End
      Begin VB.Label lblFabrica 
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   5640
         TabIndex        =   10
         Top             =   480
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4635
      Left            =   90
      TabIndex        =   2
      Top             =   1095
      Width           =   10395
      _ExtentX        =   18336
      _ExtentY        =   8176
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowPrendasPreInspeccion.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowPrendasPreInspeccion.frx":0352
      Column(2)       =   "frmShowPrendasPreInspeccion.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowPrendasPreInspeccion.frx":04BE
      FormatStyle(2)  =   "frmShowPrendasPreInspeccion.frx":05F6
      FormatStyle(3)  =   "frmShowPrendasPreInspeccion.frx":06A6
      FormatStyle(4)  =   "frmShowPrendasPreInspeccion.frx":075A
      FormatStyle(5)  =   "frmShowPrendasPreInspeccion.frx":0832
      FormatStyle(6)  =   "frmShowPrendasPreInspeccion.frx":08EA
      FormatStyle(7)  =   "frmShowPrendasPreInspeccion.frx":09CA
      FormatStyle(8)  =   "frmShowPrendasPreInspeccion.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmShowPrendasPreInspeccion.frx":12CE
      PrinterProperties=   "frmShowPrendasPreInspeccion.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   3465
      TabIndex        =   3
      Top             =   5760
      Width           =   3660
      _ExtentX        =   6456
      _ExtentY        =   847
      Custom          =   $"frmShowPrendasPreInspeccion.frx":17F8
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   450
      ControlSeparator=   75
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6810
      Top             =   5745
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowPrendasPreInspeccion"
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

Me.optPorAsignar = True
sOpcion = "1"
VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica

sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
Me.FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ASIGNARVARIANTE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim frmAsigTar As New frmAsignaTarifado
            frmAsigTar.Correlativo = GridEX1.Value(GridEX1.Columns("Correlativo").Index)
            frmAsigTar.sCod_Tarifado = GridEX1.Value(GridEX1.Columns("Cod_Tarifado").Index)
            frmAsigTar.txtCod_Tarifado = GridEX1.Value(GridEX1.Columns("Cod_Tarifado").Index)
            Set frmAsigTar.oParent = Me
            frmAsigTar.Show 1
            Set frmAsigTar = Nothing
        
        Case "DESASIGNAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Esta usted seguro de desasignar dicha opción?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                strSQL = "CF_DesAsigna_Tarifado_Prendas_Enviadas_a_Costura $,'$'"
                strSQL = VBsprintf(strSQL, GridEX1.Value(GridEX1.Columns("Correlativo").Index), vusu)
                ExecuteCommandSQL cCONNECT, strSQL
                BUSCAR
            Else
                Exit Sub
            End If
                
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub optNP_Click()
    sOpcion = "2"
    Me.txtCod_OrdPro.SetFocus
End Sub

Private Sub optPorAsignar_Click()
    sOpcion = "1"
End Sub

Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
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

Private Function BuscaPedido(ByVal sCod_Pedido As String) As Boolean
    Dim ssql As String
    Dim MRS As ADODB.Recordset
    
    ssql = "SM_MUESTRA_Cod_OrdPro '" & sCod_Fabrica & "', '" & sCod_Pedido & "'"
    Set MRS = GetDataSet(cCONNECT, ssql)
    
    If MRS.EOF Then
        'Aviso RTrim(sTituliAbrOP) & " NO EXISTE", 1
        txtCod_OrdPro.SetFocus
        MRS.Close
        Set MRS = Nothing
        Exit Function
    Else
        txtCod_OrdPro.Text = MRS!cod_OrdPro
        txtDes_OrdPro.Text = MRS!Des_EstPro
    End If
    MRS.Close
    Set MRS = Nothing
    BuscaPedido = True
End Function

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            BUSCAR
    End Select
End Sub

Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC CF_SM_Prendas_En_PreTransito '" & sOpcion & "','" & sCod_Fabrica & "','" & Me.txtCod_OrdPro & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 4
    
GridEX1.Columns("Correlativo").Caption = "Correlativo"
GridEX1.Columns("Cod_Almacen").Caption = "Almacén"
GridEX1.Columns("nom_almacen").Caption = "Nombre Almacén"
GridEX1.Columns("Num_MovStk").Caption = "Num Movim."
GridEX1.Columns("FEC_MOVSTK").Caption = "Fecha Movim"
GridEX1.Columns("Cod_Fabrica").Caption = "Fabrica"
GridEX1.Columns("cod_ordpro").Caption = "N/P"
GridEX1.Columns("Num_Prendas").Caption = "Prendas"
GridEX1.Columns("Cod_Tarifado").Caption = "Tarifado"
GridEX1.Columns("Cod_Variante_Tarifado").Caption = "Variante Tarifado"
GridEX1.Columns("DES_TARIFADO").Caption = "Nombre Variante"
GridEX1.Columns("Fec_Asignacion_Variante").Caption = "Fecha Asig.Variante"
GridEX1.Columns("Cod_Usuario_Asigno_Variante").Caption = "Usuario Asig.Variante"

GridEX1.Columns("Correlativo").Width = 1500
GridEX1.Columns("Cod_Almacen").Width = 1500
GridEX1.Columns("nom_almacen").Width = 1500
GridEX1.Columns("Num_MovStk").Width = 1500
GridEX1.Columns("FEC_MOVSTK").Width = 1500
GridEX1.Columns("Cod_Fabrica").Width = 1500
GridEX1.Columns("cod_ordpro").Width = 1500
GridEX1.Columns("Num_Prendas").Width = 1500
GridEX1.Columns("Cod_Tarifado").Width = 1500
GridEX1.Columns("Cod_Variante_Tarifado").Width = 1500
GridEX1.Columns("DES_TARIFADO").Width = 1500
GridEX1.Columns("Fec_Asignacion_Variante").Width = 1500
GridEX1.Columns("Cod_Usuario_Asigno_Variante").Width = 1500

GridEX1.ColumnHeaderHeight = 500
  
Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Public Sub BUSCA_FABRICA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(sCod_Fabrica) & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtAbr_Fabrica.Text = Trim(codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    codigo = "": Descripcion = ""
    Me.txtCod_OrdPro.SetFocus
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC CF_Asigna_Tarifado_Prendas_Enviadas_a_Costura '" & _
        GridEX1.Value(GridEX1.Columns("Correlativo").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("COD_tarifado").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("COD_VARiante_TARIFADO").Index) & "'"
        Con.Execute strSQL
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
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
