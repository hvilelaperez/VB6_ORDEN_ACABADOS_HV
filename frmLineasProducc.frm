VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmLineasProducc 
   Caption         =   "Mantenimiento de Lineas de Producción"
   ClientHeight    =   6165
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6465
   LinkTopic       =   "Form2"
   ScaleHeight     =   6165
   ScaleWidth      =   6465
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDiasMultiEstilo 
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   735
      Left            =   4320
      TabIndex        =   25
      Top             =   5360
      Width           =   1575
      Begin FunctionsButtons.FunctButt fbtnDiasMultiEstilo 
         Height          =   510
         Left            =   10
         TabIndex        =   26
         Top             =   120
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   900
         Custom          =   "0~0~MULTIESTILO~Verdadero~Verdadero~&Dias Multiestilo~0~0~1~~0~Falso~Falso~&Dias Multiestilo~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1400
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   652
      TabIndex        =   19
      Top             =   5460
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmLineasProducc.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1905
      Left            =   45
      TabIndex        =   8
      Top             =   3435
      Width           =   6360
      Begin VB.Frame famCentroDeCosto 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   120
         TabIndex        =   20
         Top             =   1320
         Visible         =   0   'False
         Width           =   6180
         Begin VB.CommandButton cmdBuscarCargo 
            Caption         =   "..."
            Height          =   285
            Left            =   2140
            TabIndex        =   23
            Tag             =   "..."
            Top             =   120
            Width           =   330
         End
         Begin VB.TextBox Txt_centro 
            Height          =   285
            Left            =   1530
            TabIndex        =   22
            Top             =   120
            Width           =   600
         End
         Begin VB.TextBox Txt_Descosto 
            Height          =   285
            Left            =   2510
            TabIndex        =   21
            Top             =   120
            Width           =   3615
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Centro Costo"
            Height          =   195
            Left            =   60
            TabIndex        =   24
            Top             =   120
            Width           =   915
         End
      End
      Begin VB.OptionButton Option2 
         Caption         =   "No"
         Height          =   195
         Left            =   2580
         TabIndex        =   14
         Top             =   735
         Value           =   -1  'True
         Width           =   570
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Si"
         Height          =   195
         Left            =   1650
         TabIndex        =   13
         Top             =   720
         Width           =   450
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   2640
         TabIndex        =   11
         Top             =   300
         Width           =   3615
      End
      Begin VB.TextBox txtCod_LinPro 
         Height          =   285
         Left            =   1650
         TabIndex        =   10
         Top             =   300
         Width           =   945
      End
      Begin VB.CommandButton cmdBuscaProveedor 
         Caption         =   "..."
         Height          =   330
         Left            =   2265
         TabIndex        =   17
         Top             =   1020
         Width           =   330
      End
      Begin VB.TextBox txtDes_Proveedor 
         Height          =   285
         Left            =   2640
         TabIndex        =   18
         Top             =   1050
         Width           =   3615
      End
      Begin VB.TextBox txtCod_Proveedor 
         Height          =   285
         Left            =   1650
         MaxLength       =   12
         TabIndex        =   16
         Top             =   1050
         Width           =   600
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Sector Externo:"
         Height          =   195
         Left            =   195
         TabIndex        =   12
         Top             =   765
         Width           =   1095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor:"
         Height          =   195
         Left            =   195
         TabIndex        =   15
         Top             =   1125
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Linea Producción:"
         Height          =   195
         Left            =   195
         TabIndex        =   9
         Top             =   390
         Width           =   1290
      End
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
      Height          =   2730
      Left            =   45
      TabIndex        =   6
      Top             =   690
      Width           =   6360
      Begin GridEX20.GridEX gexLista 
         Height          =   2325
         Left            =   90
         TabIndex        =   7
         Top             =   270
         Width           =   6180
         _ExtentX        =   10901
         _ExtentY        =   4101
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
         Column(1)       =   "frmLineasProducc.frx":01A6
         Column(2)       =   "frmLineasProducc.frx":026E
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmLineasProducc.frx":0312
         FormatStyle(2)  =   "frmLineasProducc.frx":044A
         FormatStyle(3)  =   "frmLineasProducc.frx":04FA
         FormatStyle(4)  =   "frmLineasProducc.frx":05AE
         FormatStyle(5)  =   "frmLineasProducc.frx":0686
         FormatStyle(6)  =   "frmLineasProducc.frx":073E
         ImageCount      =   0
         PrinterProperties=   "frmLineasProducc.frx":081E
      End
   End
   Begin VB.Frame fraBuscar 
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   60
      TabIndex        =   0
      Top             =   15
      Width           =   6345
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   5025
         TabIndex        =   5
         Top             =   120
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
      Begin VB.TextBox txtDes_SecConf 
         Height          =   285
         Left            =   2625
         TabIndex        =   4
         Top             =   255
         Width           =   2370
      End
      Begin VB.CommandButton cmdBuscaSectores 
         Caption         =   "..."
         Height          =   330
         Left            =   2295
         TabIndex        =   3
         Top             =   240
         Width           =   330
      End
      Begin VB.TextBox txtCod_SecConf 
         Height          =   285
         Left            =   1575
         TabIndex        =   2
         Top             =   255
         Width           =   705
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Sect. Cofección :"
         Height          =   195
         Left            =   300
         TabIndex        =   1
         Top             =   315
         Width           =   1230
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   5520
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmLineasProducc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String
Dim varBusqueda As String
Dim SID As String
Private blSW_ActivarDiasMultiEstilo As Boolean
Public Codigo As String, Descripcion As String

Public Sub BUSCA_SECTORES(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_SecConf as 'Descripción' FROM Cf_SECTORES_CONFECCION WHERE Cod_SecConf = '" & Trim(Me.txtCod_SecConf.Text) & "'"
                    Me.txtDes_SecConf.Text = Trim(DevuelveCampo(Strsql, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_SecConf AS 'Código', Des_SecConf as 'Descripción' FROM Cf_SECTORES_CONFECCION WHERE Des_SecConf LIKE '%" & Trim(Me.txtDes_SecConf.Text) & "%'"
                    Else
                        oTipo.sQuery = "SELECT Cod_SecConf AS 'Código', Des_SecConf as 'Descripción' FROM Cf_SECTORES_CONFECCION"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_SecConf.Text = Trim(Codigo)
                        Me.txtDes_SecConf.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    FunctButt1.SetFocus
End Sub


Public Sub BUSCA_PROVEEDOR(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_Proveedor as 'Descripción' FROM LG_PROVEEDOR WHERE Cod_Proveedor = '" & Trim(Me.txtCod_Proveedor.Text) & "'"
                    Me.txtDes_Proveedor.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Proveedor AS 'Código', Des_Proveedor as 'Descripción' FROM LG_PROVEEDOR WHERE Des_Proveedor LIKE '%" & Trim(Me.txtDes_Proveedor.Text) & "%'"
                    Else
                        oTipo.sQuery = "SELECT Cod_Proveedor AS 'Código', Des_Proveedor as 'Descripción' FROM LG_PROVEEDOR "
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_Proveedor.Text = Trim(Codigo)
                        Me.txtDes_Proveedor.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    MantFunc1.SetFocus
End Sub


Sub CARGA_GRID()
   
    If Me.gexLista.RowCount = 0 Then
        varBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CFLINEASPRODUCCION '" & Trim(Me.txtCod_SecConf.Text) & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(2, jgexEqual, varBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
    Else
        gexLista.Enabled = False
        HabilitaMant Me.MantFunc1, "ADICIONAR"
    End If

End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        Me.txtCod_LinPro.Text = gexLista.Value(gexLista.Columns("Cod_LinPro").Index)
        Me.txtDescripcion.Text = gexLista.Value(gexLista.Columns("Descripcion").Index)
        
        famCentroDeCosto.Visible = False
        If Trim(gexLista.Value(gexLista.Columns("Flg_Sector_Externo").Index)) = "*" Then
            Me.Option1.Value = True
        Else
            Me.Option2.Value = True
            famCentroDeCosto.Visible = True
            Txt_centro = Empty: Txt_Descosto = Empty
        End If
        
        
        Me.txtCod_Proveedor.Text = gexLista.Value(gexLista.Columns("Cod_Proveedor").Index)
        Me.txtDes_Proveedor.Text = gexLista.Value(gexLista.Columns("Des_Proveedor").Index)
        Txt_centro = gexLista.Value(gexLista.Columns("COD CC").Index)
        Txt_Descosto = gexLista.Value(gexLista.Columns("DES CC").Index)
        
        blSW_ActivarDiasMultiEstilo = False: famDiasMultiEstilo.Enabled = False
        If Len(Trim(Me.txtCod_Proveedor.Text)) = 0 Then
            blSW_ActivarDiasMultiEstilo = True
            famDiasMultiEstilo.Enabled = True
        End If
        
        Call Me.INHABILITA_DATOS
    End If
End Sub


Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
        
    Strsql = "EXEC UP_MAN_CFLINEASPRODUCCION '$','$','$','$','$','$',$"
    Strsql = VBsprintf(Strsql, sTipo, Me.txtCod_SecConf.Text, Me.txtCod_LinPro, Me.txtDescripcion, IIf(Me.Option1.Value, "*", ""), Me.txtCod_Proveedor, Val(Txt_centro))
    ExecuteCommandSQL cCONNECT, Strsql
            
    Mensaje kMESSAGE_INF_DATA_SAVE
    
    Exit Sub
Salvar_DatosErr:
    'Con.RollbackTrans
    Set rs = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
        Strsql = "EXEC UP_MAN_CFLINEASPRODUCCION '" & _
        sTipo & "','" & _
        Me.txtCod_SecConf & "','" & _
        Me.txtCod_LinPro & "','" & _
        Me.txtDescripcion & "','" & _
        IIf(Me.Option1.Value, "*", "") & "','" & _
        Me.txtCod_Proveedor & "', " & Txt_centro

        
        Con.Execute Strsql
    
    Con.CommitTrans
    
    Mensaje kMESSAGE_INF_DATA_DELETE
    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"

End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If sTipo <> "D" Then
        If sTipo = "I" Then
            
            If Trim(Me.txtCod_LinPro.Text) = "" Then
                VALIDA_DATOS = False
                MsgBox "El código para la linea de producción no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje"
                txtCod_LinPro.SetFocus
                Exit Function
            End If
            
            Strsql = "SELECT COUNT(*) FROM CF_LINEAS_PRODUCCION WHERE Cod_SecConf = '" & Trim(Me.txtCod_SecConf.Text) & "' AND Cod_LinPro = '" & Trim(Me.txtCod_LinPro.Text) & "'"
            If DevuelveCampo(Strsql, cCONNECT) > 0 Then
                VALIDA_DATOS = False
                MsgBox "El código para la linea de producción ingresada ya existe. Sirvase verificar", vbInformation, "Mensaje"
                txtCod_LinPro.SetFocus
                Exit Function
            End If
            
            'Si es sector Externo
            If Me.Option1.Value = True Then
            
                If Trim(Me.txtCod_Proveedor.Text) = "" Then
                    VALIDA_DATOS = False
                    MsgBox "El código de Proveedor no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
                    txtCod_Proveedor.SetFocus
                    Exit Function
                End If
                
                Strsql = "SELECT COUNT(*) FROM LG_PROVEEDOR WHERE Cod_Proveedor = '" & Trim(Me.txtCod_Proveedor.Text) & "'"
                If DevuelveCampo(Strsql, cCONNECT) = 0 Then
                    VALIDA_DATOS = False
                    MsgBox "El código de Proveedor ingresado no existe. Sirvase verificar", vbInformation, "Mensaje"
                    txtCod_Proveedor.SetFocus
                    Exit Function
                End If
            End If
            
        End If
    End If
    
End Function

Public Sub LIMPIA_DATOS()
    Me.txtCod_LinPro.Text = ""
    Me.txtDescripcion.Text = ""
    Me.Option2.Value = True
    Me.txtCod_Proveedor.Text = ""
    Me.txtDes_Proveedor.Text = ""
    Txt_centro = Empty
    Txt_Descosto = Empty
End Sub

Public Sub HABILITA_DATOS()
'    If sTipo <> "U" Then
        Me.txtCod_LinPro.Enabled = True
        Me.Option1.Enabled = True
        Me.Option2.Enabled = True
        Me.txtCod_Proveedor.Enabled = True
        Me.cmdBuscaProveedor.Enabled = True
        Me.txtDes_Proveedor.Enabled = True
        famCentroDeCosto.Enabled = True
'    End If
    Me.txtDescripcion.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCod_LinPro.Enabled = False
    Me.txtDescripcion.Enabled = False
    Me.Option1.Enabled = False
    Me.Option2.Enabled = False
    Me.txtCod_Proveedor.Enabled = False
    Me.txtDes_Proveedor.Enabled = False
    Me.cmdBuscaProveedor.Enabled = False
    famCentroDeCosto.Enabled = False
End Sub


Private Sub cmdBuscaProveedor_Click()
    Call Me.BUSCA_PROVEEDOR(3)
End Sub



Private Sub cmdBuscarCargo_Click()
    Call BuscaCosto(1)
End Sub

Private Sub cmdBuscaSectores_Click()
    Call Me.BUSCA_SECTORES(3)
End Sub


Private Sub Form_Load()
    Call INHABILITA_DATOS
    
    blSW_ActivarDiasMultiEstilo = False
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    Me.MantFunc1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call CARGA_GRID
End Sub

Private Sub fbtnDiasMultiEstilo_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "MULTIESTILO"
            If blSW_ActivarDiasMultiEstilo = True Then
                With frmDiasMultiEstilo
                    .sCOD_SECTOR = txtCod_SecConf.Text: .sDES_SECTOR = txtDes_SecConf
                    .sCOD_LINEA = txtCod_LinPro.Text: .sDES_LINEA = txtDescripcion
                    .strSQL_Listado = "EXEC cf_muestra_lineas_dia_multiestilo '" & txtCod_SecConf.Text & "', '" & txtCod_LinPro.Text & "'"
                    .Show 1
                End With
            End If
    End Select
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If gexLista.RowCount > 0 Then
        Call CARGA_DATOS
    End If
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCod_Proveedor.Text = ""
            Me.txtDes_Proveedor.Text = ""
            Me.txtCod_Proveedor.Enabled = False
            Me.txtDes_Proveedor.Enabled = False
            Me.cmdBuscaProveedor.Enabled = False
            
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            
            Me.fraBuscar.Enabled = False
            Me.fraLista.Enabled = False
            
        Case "MODIFICAR"
        
            sTipo = "U"
            Call HABILITA_DATOS
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            
            Me.fraBuscar.Enabled = False
            Me.fraLista.Enabled = False
            
        Case "ELIMINAR"
        
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Combinación-Detalle")
            If ELIMINAR = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                SID = Me.gexLista.Value(Me.gexLista.Columns("Cod_LinPro").Index)
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call Me.gexLista.Find(Me.gexLista.Columns("Cod_LinPro").Index, jgexEqual, SID)
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
                
                Me.fraBuscar.Enabled = True
                Me.fraLista.Enabled = True
                
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
            
            Me.fraBuscar.Enabled = True
            Me.fraLista.Enabled = True
            
         Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Option1_Click()
    Me.txtCod_Proveedor.Text = ""
    Me.txtDes_Proveedor.Text = ""
    Me.txtCod_Proveedor.Enabled = True
    Me.txtDes_Proveedor.Enabled = True
    Me.cmdBuscaProveedor.Enabled = True
    famCentroDeCosto.Visible = False
End Sub

Private Sub Option2_Click()
    Me.txtCod_Proveedor.Text = ""
    Me.txtDes_Proveedor.Text = ""
    Me.txtCod_Proveedor.Enabled = False
    Me.txtDes_Proveedor.Enabled = False
    Me.cmdBuscaProveedor.Enabled = False
    If Option2.Value = True Then
        famCentroDeCosto.Visible = True
        Txt_centro = Empty: Txt_Descosto = Empty
    End If
End Sub



Private Sub txtCod_Proveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCod_Proveedor = Right("00000000000" & Trim(txtCod_Proveedor.Text), 12)
        Call Me.BUSCA_PROVEEDOR(1)
    End If
End Sub

Private Sub txtCod_SecConf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_SecConf.Text) = "" Then
            Call Me.BUSCA_SECTORES(3)
        Else
            Call Me.BUSCA_SECTORES(1)
        End If
    End If
End Sub

Private Sub txtDes_Proveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_PROVEEDOR(2)
    End If
End Sub

Private Sub txtDes_SecConf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_SECTORES(2)
    End If
End Sub

Public Sub CONFIGURAR_GRID()

    Me.gexLista.Columns("Cod_SecConf").Visible = False
    Me.gexLista.Columns("Cod_Proveedor").Visible = False

    Me.gexLista.Columns("Cod_LinPro").Caption = "Codigo"
    Me.gexLista.Columns("Cod_LinPro").Width = 1000
    Me.gexLista.Columns("Descripcion").Caption = "Descripción"
    Me.gexLista.Columns("Descripcion").Width = 2500
    Me.gexLista.Columns("Flg_Sector_Externo").Caption = "Sec. Ext."
    Me.gexLista.Columns("Flg_Sector_Externo").Width = 1000
    Me.gexLista.Columns("PROVEEDOR").Caption = "Proveedor"
    Me.gexLista.Columns("PROVEEDOR").Width = 2500
    Me.gexLista.Columns("COD CC").Width = 0
    Me.gexLista.Columns("DES CC").Width = 0
End Sub

'--+------------------------------------------------------------------------
'==> Centro de Costos
'--+------------------------------------------------------------------------
Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BuscaCosto 2
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaCosto(1)
End Sub

Public Sub BuscaCosto(Tipo As String)
    Dim oTipo As New frmBusqGeneral3
    Dim rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where  cod_fabrica='001' and Cod_CenCost like '%" & Trim(Txt_centro.Text) & "%' order by Cod_CenCost"
    Else
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where cod_fabrica='001' and Descripcion like '%" & Trim(Txt_Descosto.Text) & "%' order by Cod_CenCost"
    End If
    
    oTipo.Caption = "Buscar Centro de Costo"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Txt_centro.Text = Codigo
        Txt_Descosto.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        'vCod_costo = DevuelveCampo("select Cod_CenCost from Rh_Centros_Costos where Cod_CenCost ='" & Trim(Txt_centro.Text) & "' order by Cod_CenCost", cCONNECT)
        'Txt_Codcargo.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set rs = Nothing
End Sub
'--+------------------------------------------------------------------------

