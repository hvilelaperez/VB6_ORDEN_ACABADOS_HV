VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmManMermas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Mermas"
   ClientHeight    =   7050
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7080
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   7080
   StartUpPosition =   2  'CenterScreen
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1695
      TabIndex        =   4
      Top             =   6360
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmManMermas.frx":0000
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
      Height          =   1800
      Left            =   60
      TabIndex        =   3
      Top             =   4395
      Width           =   6945
      Begin VB.ComboBox cboCod_Sector 
         Height          =   315
         Left            =   1395
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   225
         Width           =   3105
      End
      Begin VB.TextBox txtNum_Merma 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1395
         TabIndex        =   11
         Top             =   1455
         Width           =   1470
      End
      Begin VB.CommandButton cmdNuevoMotivo 
         Caption         =   "&Nuevo Motivo"
         Height          =   345
         Left            =   4875
         TabIndex        =   8
         Top             =   585
         Width           =   1305
      End
      Begin VB.CommandButton cmdBuscaMotivo 
         Caption         =   "..."
         Height          =   270
         Left            =   2115
         TabIndex        =   7
         Top             =   615
         Width           =   270
      End
      Begin VB.TextBox txtDes_MotMerm 
         Height          =   285
         Left            =   2385
         MaxLength       =   50
         TabIndex        =   6
         Top             =   615
         Width           =   2100
      End
      Begin VB.TextBox txtCod_MotMerma 
         Height          =   285
         Left            =   1395
         MaxLength       =   3
         TabIndex        =   5
         Top             =   615
         Width           =   705
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   270
         Left            =   1440
         TabIndex        =   16
         Top             =   1020
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   476
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   63569921
         CurrentDate     =   39491
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Fecha :"
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   1080
         Width           =   540
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Sector :"
         Height          =   195
         Left            =   195
         TabIndex        =   14
         Top             =   315
         Width           =   555
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Merma :"
         Height          =   195
         Left            =   195
         TabIndex        =   10
         Top             =   1470
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Motivo Atrazo :"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   675
         Width           =   1065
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
      Height          =   3525
      Left            =   60
      TabIndex        =   1
      Top             =   840
      Width           =   6960
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   90
         TabIndex        =   2
         Top             =   255
         Width           =   6750
         _ExtentX        =   11906
         _ExtentY        =   5530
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
         Column(1)       =   "frmManMermas.frx":01A6
         Column(2)       =   "frmManMermas.frx":026E
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmManMermas.frx":0312
         FormatStyle(2)  =   "frmManMermas.frx":044A
         FormatStyle(3)  =   "frmManMermas.frx":04FA
         FormatStyle(4)  =   "frmManMermas.frx":05AE
         FormatStyle(5)  =   "frmManMermas.frx":0686
         FormatStyle(6)  =   "frmManMermas.frx":073E
         ImageCount      =   0
         PrinterProperties=   "frmManMermas.frx":081E
      End
   End
   Begin VB.Frame fraFiltro 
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
      Height          =   750
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   6975
      Begin VB.TextBox txtPaquete 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1935
         TabIndex        =   13
         Top             =   300
         Width           =   4845
      End
      Begin VB.Label label3 
         AutoSize        =   -1  'True
         Caption         =   "Mermas del Paquete : "
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   345
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmManMermas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String

'Public varCod_FamMaq_Costura As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varNum_Paquete As String

Public Codigo As String, Descripcion As String
Public varBusqueda As String

Public varPermiso As Boolean

Public Sub BUSCA_MOTIVOMERMA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_MotMerm as 'Descripción' FROM CF_MOTMER WHERE Cod_MotMerm <> '' and Cod_MotMerm = '" & Me.txtCod_MotMerma.Text & "'"
                    Me.txtDes_MotMerm = Trim(DevuelveCampo(Strsql, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_MotMerm AS 'Código', Des_MotMerm as 'Descripción' FROM CF_MOTMER WHERE Cod_MotMerm <> '' and  Des_MotMerm LIKE '%" & Trim(Me.txtDes_MotMerm.Text) & "%'"
                    Else
                        oTipo.sQuery = "SELECT Cod_MotMerm AS 'Código', Des_MotMerm as 'Descripción' FROM CF_MOTMER where Cod_MotMerm <> ''"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_MotMerma.Text = Trim(Codigo)
                        Me.txtDes_MotMerm.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    txtNum_Merma.SetFocus
End Sub

Public Sub HABILITA_DATOS()
    If sTipo <> "U" Then
        Me.txtCod_MotMerma.Enabled = True
        Me.txtDes_MotMerm.Enabled = True
        Me.cmdBuscaMotivo.Enabled = True
        Me.cmdNuevoMotivo.Enabled = True
        Me.cboCod_Sector.Enabled = True
    End If
    Me.txtNum_Merma.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCod_MotMerma.Enabled = False
    Me.txtDes_MotMerm.Enabled = False
    Me.cmdBuscaMotivo.Enabled = False
    Me.cmdNuevoMotivo.Enabled = False
    Me.txtNum_Merma.Enabled = False
    Me.cboCod_Sector.Enabled = False
End Sub

Sub CARGA_GRID()
    If Me.gexLista.RowCount = 0 Then
        Me.varBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CF_ORDPRO_MERMA '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "','" & Me.varNum_Paquete & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(5, jgexEqual, varBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        'HabilitaMant Me.FunctButt1, "GENERAR/REVERTIR/IMPRIMIR/SALIR"
    Else
        gexLista.Enabled = False
        'HabilitaMant Me.FunctButt1, "GENERAR/REVERTIR/IMPRIMIR/SALIR"
    End If

'    Strsql = "EXEC UP_VERIFICA_MERMA '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "','" & Me.varNum_Paquete & "'"
'
'    If DevuelveCampo(Strsql, cConnect) = 0 Then
'        Me.varPermiso = False
'    Else
'        Me.varPermiso = True
'    End If

End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        Me.txtCod_MotMerma.Text = gexLista.Value(gexLista.Columns("Cod_MotMerma").Index)
        Me.txtDes_MotMerm.Text = gexLista.Value(gexLista.Columns("Des_MotMerm").Index)
        Me.txtNum_Merma.Text = gexLista.Value(gexLista.Columns("Num_Merma").Index)
        Call BuscaCombo1(gexLista.Value(gexLista.Columns("Cod_Sector").Index), 2, Me.cboCod_Sector)
        If gexLista.Value(gexLista.Columns("Fec_Registro").Index) <> Empty Then
            Me.dtpFecha.Value = gexLista.Value(gexLista.Columns("Fec_Registro").Index)
        End If
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCod_MotMerma.Text = ""
    Me.txtDes_MotMerm.Text = ""
    Me.txtNum_Merma.Text = ""
    cboCod_Sector.ListIndex = -1
    Me.dtpFecha.Value = Date
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Me.txtCod_MotMerma.Text = "011" Then
        MsgBox "Código 011 no se puede modificar, intente en Salidas Centro de Costo", vbInformation
        VALIDA_DATOS = False
        Exit Function
    End If
    If sTipo <> "D" Then
        If sTipo = "I" Then
            If Trim(Me.cboCod_Sector.Text) = "" Then
                VALIDA_DATOS = False
                MsgBox "El Sector no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
                Exit Function
            End If
        End If
    Else
    End If
    
    Strsql = "EXEC UP_VERIFICA_MERMA '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "','" & Me.varNum_Paquete & "','" & Right(Me.cboCod_Sector.Text, 2) & "'"
    If DevuelveCampo(Strsql, cCONNECT) = 0 Then
        Me.varPermiso = False
        VALIDA_DATOS = False
        MsgBox "El estado del paquete no permite registro. Sirvase verificar", vbInformation, "Mensaje"
        Exit Function
    End If

End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_MAN_CF_ORDPRO_MERMA '" & _
        sTipo & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.varNum_Paquete & "','" & _
        Me.txtCod_MotMerma.Text & "'," & _
        Me.txtNum_Merma.Text & ",'" & _
        vusu & "','" & _
        Right(Me.cboCod_Sector.Text, 2) & "','" & CStr(dtpFecha.Value) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
        Strsql = "EXEC UP_MAN_CF_ORDPRO_MERMA '" & _
        sTipo & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.varNum_Paquete & "','" & _
        Me.txtCod_MotMerma.Text & "'," & _
        Me.txtNum_Merma.Text & ",'" & _
        vusu & "','" & _
        Right(Me.cboCod_Sector.Text, 2) & "','" & CStr(dtpFecha.Value) & "'"
        
        Con.Execute Strsql
    
    Con.CommitTrans
    
    Mensaje kMESSAGE_INF_DATA_DELETE
    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"

End Sub

Private Sub cmdBuscaMotivo_Click()
    Call Me.BUSCA_MOTIVOMERMA(3)
End Sub

Private Sub cmdNuevoMotivo_Click()
    Load frmManMotivosMermas
    frmManMotivosMermas.CARGA_GRID
    frmManMotivosMermas.Show 1
    Set frmManMotivosMermas = Nothing
End Sub

Public Sub CARGA_COMBOS()
    Strsql = "SELECT Des_SecConf + SPACE(100) + Cod_SecConf FROM CF_SECTORES_CONFECCION WHERE Flg_Paquete = '*'"
    Call LlenaCombo(Me.cboCod_Sector, Strsql, cCONNECT)
End Sub

Private Sub Form_Load()
    Call INHABILITA_DATOS
    Call CARGA_COMBOS
    dtpFecha.Value = Date
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim eliminar As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCod_MotMerma.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtNum_Merma.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If eliminar = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub txtCod_MotMerma_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_MOTIVOMERMA(1)
    End If
End Sub

Private Sub txtDes_MotMerm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_MOTIVOMERMA(2)
    End If
End Sub

Private Sub txtNum_Merma_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(Me.txtNum_Merma, KeyAscii, False, 0, 5)
End Sub

Public Sub CONFIGURAR_GRID()
    Me.gexLista.Columns("Cod_Fabrica").Visible = False
    Me.gexLista.Columns("Cod_OrdPro").Visible = False
    Me.gexLista.Columns("Num_SecOrd").Visible = False
    Me.gexLista.Columns("Num_Paquete").Visible = False
    Me.gexLista.Columns("Cod_MotMerma").Visible = False
    
    Me.gexLista.Columns("Des_MotMerm").Visible = False
    Me.gexLista.Columns("Cod_Sector").Visible = False
    
    Me.gexLista.Columns("MERMA").Caption = "Motivo"
    Me.gexLista.Columns("MERMA").Width = 2000
    Me.gexLista.Columns("Num_Merma").Caption = "Prendas"
    Me.gexLista.Columns("Num_Merma").Width = 1000
    Me.gexLista.Columns("Fec_Registro").Caption = "Fecha"
    Me.gexLista.Columns("Fec_Registro").Width = 1500
    Me.gexLista.Columns("Cod_Usuario").Caption = "Usuario"
    Me.gexLista.Columns("Cod_Usuario").Width = 1500
End Sub
