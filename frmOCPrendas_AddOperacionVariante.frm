VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmOCPrendas_AddOperacionVariante 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adicion de Variantes de Operacion"
   ClientHeight    =   6855
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   9585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   465
      Left            =   7650
      TabIndex        =   10
      Top             =   6165
      Width           =   1275
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   270
      TabIndex        =   9
      Top             =   6165
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmOCPrendas_AddOperacionVariante.frx":0000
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
      Height          =   5235
      Left            =   45
      TabIndex        =   7
      Top             =   765
      Width           =   9465
      Begin GridEX20.GridEX gexLista 
         Height          =   4875
         Left            =   90
         TabIndex        =   8
         Top             =   225
         Width           =   9285
         _ExtentX        =   16378
         _ExtentY        =   8599
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowDelete     =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmOCPrendas_AddOperacionVariante.frx":00FE
         Column(2)       =   "frmOCPrendas_AddOperacionVariante.frx":01C6
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmOCPrendas_AddOperacionVariante.frx":026A
         FormatStyle(2)  =   "frmOCPrendas_AddOperacionVariante.frx":03A2
         FormatStyle(3)  =   "frmOCPrendas_AddOperacionVariante.frx":0452
         FormatStyle(4)  =   "frmOCPrendas_AddOperacionVariante.frx":0506
         FormatStyle(5)  =   "frmOCPrendas_AddOperacionVariante.frx":05DE
         FormatStyle(6)  =   "frmOCPrendas_AddOperacionVariante.frx":0696
         ImageCount      =   0
         PrinterProperties=   "frmOCPrendas_AddOperacionVariante.frx":0776
      End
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
      Height          =   735
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   9465
      Begin VB.CommandButton cmdAddOpe 
         Caption         =   "Nueva Familia"
         Height          =   375
         Left            =   5895
         TabIndex        =   5
         Top             =   225
         Width           =   1185
      End
      Begin VB.TextBox txtCod_FamOpe_Costura 
         Height          =   285
         Left            =   1530
         TabIndex        =   2
         Top             =   270
         Width           =   915
      End
      Begin VB.TextBox txtDes_FamOpe_Costura 
         Height          =   285
         Left            =   2745
         TabIndex        =   4
         Top             =   270
         Width           =   3165
      End
      Begin VB.CommandButton cmdBuscaFamOpe 
         Caption         =   "..."
         Height          =   315
         Left            =   2430
         TabIndex        =   3
         Top             =   270
         Width           =   315
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   7875
         TabIndex        =   6
         Top             =   135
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fam. Operacion:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   315
         Width           =   1170
      End
   End
End
Attribute VB_Name = "frmOCPrendas_AddOperacionVariante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String
Public varBusqueda As String
Public Codigo As String, Descripcion As String

'Public varCod_Tarifado As String, varCod_Variante_Tarifado As String, varCod_BlqPre As String

'Estas son las nuevas variables
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varcodTarifado As String
Public varcodVarianteTarifado As String
Public varCod_present As Long
Public varParent As Object
Public varCod_BlqPre As String


Public Sub BUSCA_FAMOPE(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_FamOpe_Costura FROM CF_FAMOPE_COSTURA WHERE Cod_FamOpe_Costura = '" & Trim(txtCod_FamOpe_Costura.Text) & "'"
                    txtDes_FamOpe_Costura.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
                    FunctBuscar.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_FamOpe_Costura AS 'Código', Des_FamOpe_Costura AS 'Descripción' FROM CF_FAMOPE_COSTURA WHERE Des_FamOpe_Costura LIKE '%" & Trim(Me.txtDes_FamOpe_Costura.Text) & "%' ORDER BY Des_FamOpe_Costura"
                    Else
                        oTipo.sQuery = "SELECT Cod_FamOpe_Costura AS 'Código', Des_FamOpe_Costura AS 'Descripción' FROM CF_FAMOPE_COSTURA ORDER BY Des_FamOpe_Costura"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_FamOpe_Costura.Text = Trim(Codigo)
                        txtDes_FamOpe_Costura.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        FunctBuscar.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    
    'Aqui hacemos que busque
    Call CARGA_GRID
    If gexLista.Enabled = True Then
        Me.gexLista.SetFocus
    End If
End Sub

Sub CARGA_GRID()
   
    If Me.gexLista.RowCount = 0 Then
        Me.varBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CFORDPRO_VARIANTE_COSTURA_PRENDAS '" & Trim(Me.txtCod_FamOpe_Costura.Text) & "','" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varCod_present & "','" & Me.varcodTarifado & "','" & Me.varcodVarianteTarifado & "','" & Me.varCod_BlqPre & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(7, jgexEqual, varBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/NUEVAOPERACION"
    Else
        gexLista.Enabled = False
        HabilitaMant Me.FunctButt1, "NUEVAOPERACION"
    End If

End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_MAN_CFORDPRO_OPERACIONES_PRENDAS '" & _
        "I" & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_present & "','" & _
        Me.varcodTarifado & "','" & _
        Me.varcodVarianteTarifado & "','" & _
        Me.varCod_BlqPre & "','" & _
        "0" & "','" & _
        gexLista.Value(gexLista.Columns("cod_operacion_costura").Index) & "','" & _
        gexLista.Value(gexLista.Columns("cod_variante_operacion").Index) & "','" & _
        "P" & "','" & _
        "0" & "'," & _
        "0" & ""
        
        Con.Execute Strsql
       
        Con.CommitTrans
        

        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub cmdAddOpe_Click()
    Load frmManFamOpe
    frmManFamOpe.CARGA_GRID
    frmManFamOpe.Show 1
End Sub

Private Sub cmdBuscaFamOpe_Click()
    Call Me.BUSCA_FAMOPE(3)
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call CARGA_GRID
    If gexLista.Enabled = True Then
        Me.gexLista.SetFocus
    End If

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

    Strsql = "SELECT COUNT(*) FROM CF_FAMOPE_COSTURA WHERE Cod_FamOpe_Costura = '" & Me.txtCod_FamOpe_Costura & "'"
    If DevuelveCampo(Strsql, cCONNECT) = 0 Then
        MsgBox "La familia seleccionada no existe. Sirvase verificar", vbCritical, "Mensaje"
        Exit Sub
    End If

    Select Case ActionName
        Case "ADICIONAR"
        
                        Load frmManOperacionVariante
                        frmManOperacionVariante.sTipo = "I"
                        frmManOperacionVariante.varCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmManOperacionVariante.txtCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmManOperacionVariante.txtDes_FamOpe_Costura = Me.txtDes_FamOpe_Costura
                        frmManOperacionVariante.varCod_Operacion_Costura = gexLista.Value(gexLista.Columns("Cod_Operacion_Costura").Index)
                        frmManOperacionVariante.txtCod_Operacion_Costura = gexLista.Value(gexLista.Columns("Cod_Operacion_Costura").Index)
                        frmManOperacionVariante.txtDes_Operacion_Costura = gexLista.Value(gexLista.Columns("Des_Operacion_Costura").Index)
                        Set frmManOperacionVariante.oParent = Me
                        frmManOperacionVariante.Show 1

                        Call CARGA_GRID

                        If gexLista.Enabled = True Then
                            Me.gexLista.SetFocus
                        End If
                        
        Case "MODIFICAR"
        
                        Load frmManOperacionVariante
                        frmManOperacionVariante.sTipo = "U"
                        frmManOperacionVariante.varCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmManOperacionVariante.txtCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmManOperacionVariante.txtDes_FamOpe_Costura = Me.txtDes_FamOpe_Costura
                        frmManOperacionVariante.varCod_Operacion_Costura = gexLista.Value(gexLista.Columns("Cod_Operacion_Costura").Index)
                        frmManOperacionVariante.varCod_Variante_Operacion = gexLista.Value(gexLista.Columns("Cod_Variante_Operacion").Index)
                        frmManOperacionVariante.txtCod_Operacion_Costura = gexLista.Value(gexLista.Columns("Cod_Operacion_Costura").Index)
                        frmManOperacionVariante.txtDes_Operacion_Costura = gexLista.Value(gexLista.Columns("Des_Operacion_Costura").Index)

                        frmManOperacionVariante.txtCod_Operacion_Costura.Enabled = False
                        frmManOperacionVariante.txtDes_Operacion_Costura.Enabled = False
                        frmManOperacionVariante.txtCod_Variante_Operacion.Enabled = False

                        frmManOperacionVariante.CARGA_GRID

                        Set frmManOperacionVariante.oParent = Me
                        frmManOperacionVariante.Show 1

                        Call CARGA_GRID

                        If gexLista.Enabled = True Then
                            Me.gexLista.SetFocus
                        End If
                        
        Case "NUEVAOPERACION"
                        Load frmAddOperacionCostura
                        'frmManOperacionCostura.varCod_FamOpe_Costura = Me.varCod_FamOpe_Costura
                        frmAddOperacionCostura.varCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmAddOperacionCostura.txtCod_FamOpe_Costura = Me.txtCod_FamOpe_Costura
                        frmAddOperacionCostura.txtDes_FamOpe_Costura = Me.txtDes_FamOpe_Costura
                        'frmManOperacionCostura.CARGA_GRID
                        Set frmAddOperacionCostura.oParent = Me
                        frmAddOperacionCostura.Show 1

                        Set frmAddOperacionCostura = Nothing

                        Call CARGA_GRID

                        If gexLista.Enabled = True Then
                            Me.gexLista.SetFocus
                        End If

    End Select
End Sub

Private Sub gexLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call SALVAR_DATOS
        Call Me.CARGA_GRID
    End If
    
End Sub

Private Sub gexLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call SALVAR_DATOS
    End If
End Sub

Private Sub txtCod_FamOpe_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_FamOpe_Costura.Text) = "" Then
            Call Me.BUSCA_FAMOPE(3)
        Else
            Call Me.BUSCA_FAMOPE(1)
        End If
    End If
End Sub

Private Sub txtDes_FamOpe_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_FAMOPE(2)
    End If
End Sub

Public Sub CONFIGURAR_GRID()
    Me.gexLista.Columns("cod_operacion_costura").Visible = False
    Me.gexLista.Columns("OPERACIONVARIANTE").Visible = False
    Me.gexLista.Columns("Des_Operacion_Costura").Visible = False
    Me.gexLista.Columns("cod_variante_operacion").Visible = False
    Me.gexLista.Columns("Des_Variante").Visible = False
    
    Me.gexLista.Columns("Cod_FamMaq_Costura").Visible = False
    Me.gexLista.Columns("Des_FamMaq_Costura").Visible = False
    Me.gexLista.Columns("Cod_GruFamMaq_Costura").Visible = False
    Me.gexLista.Columns("Des_GruFam_Costura").Visible = False
    Me.gexLista.Columns("Cod_Marcada").Visible = False
    Me.gexLista.Columns("Des_Marcada").Visible = False

    Me.gexLista.Columns("OPERACION_COSTURA").Caption = "Ope. Costura"
    Me.gexLista.Columns("OPERACION_COSTURA").Width = 2500
    Me.gexLista.Columns("VARIANTE").Caption = "Variante"
    Me.gexLista.Columns("VARIANTE").Width = 1500
    Me.gexLista.Columns("FAMMAQ").Caption = "Fam. Máquina"
    Me.gexLista.Columns("FAMMAQ").Width = 1500
    Me.gexLista.Columns("GRUFAM").Caption = "Grupo Máquina"
    Me.gexLista.Columns("GRUFAM").Width = 1500
    Me.gexLista.Columns("MARCADA").Caption = "Marcada"
    Me.gexLista.Columns("MARCADA").Width = 1000
    Me.gexLista.Columns("Tie_Estandar_Ope").Caption = "T. Estandar"
    Me.gexLista.Columns("Tie_Estandar_Ope").Width = 900


End Sub
