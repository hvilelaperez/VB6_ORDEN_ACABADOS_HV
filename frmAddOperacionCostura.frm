VERSION 5.00
Begin VB.Form frmAddOperacionCostura 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adicion de Operacion de Costura"
   ClientHeight    =   3645
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7065
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3645
   ScaleWidth      =   7065
   StartUpPosition =   2  'CenterScreen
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
      Height          =   2850
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   6900
      Begin VB.TextBox txtCod_FamOpe_Costura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1395
         TabIndex        =   2
         Top             =   270
         Width           =   915
      End
      Begin VB.TextBox txtDes_FamOpe_Costura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   2295
         TabIndex        =   3
         Top             =   270
         Width           =   4515
      End
      Begin VB.TextBox txtCod_Variante_Operacion 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1395
         TabIndex        =   8
         Text            =   "0"
         Top             =   990
         Width           =   915
      End
      Begin VB.TextBox txtDes_Variante 
         Height          =   285
         Left            =   2295
         TabIndex        =   9
         Top             =   990
         Width           =   4515
      End
      Begin VB.TextBox txtCod_FamMaq_Costura 
         Height          =   285
         Left            =   1395
         TabIndex        =   11
         Top             =   1350
         Width           =   915
      End
      Begin VB.TextBox txtCod_GruFamMaq_Costura 
         Height          =   285
         Left            =   1395
         TabIndex        =   16
         Top             =   1710
         Width           =   915
      End
      Begin VB.CommandButton cmdBuscaFamMaq 
         Caption         =   "..."
         Height          =   330
         Left            =   3120
         TabIndex        =   12
         Top             =   1350
         Visible         =   0   'False
         Width           =   330
      End
      Begin VB.CommandButton cmdBuscaGruMaq 
         Caption         =   "..."
         Height          =   330
         Left            =   3120
         TabIndex        =   17
         Top             =   1710
         Visible         =   0   'False
         Width           =   330
      End
      Begin VB.TextBox txtCod_Marcada 
         Height          =   285
         Left            =   1395
         TabIndex        =   21
         Top             =   2070
         Width           =   915
      End
      Begin VB.CommandButton cmdBusMar 
         Caption         =   "..."
         Height          =   330
         Left            =   3120
         TabIndex        =   22
         Top             =   2070
         Visible         =   0   'False
         Width           =   330
      End
      Begin VB.TextBox txtDes_Marcada 
         Height          =   285
         Left            =   2310
         TabIndex        =   23
         Top             =   2070
         Width           =   2805
      End
      Begin VB.TextBox txtTie_Estandar_Ope 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1395
         TabIndex        =   26
         Text            =   "0"
         Top             =   2430
         Width           =   1275
      End
      Begin VB.TextBox txtCod_Operacion_Costura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1395
         TabIndex        =   5
         Top             =   630
         Width           =   915
      End
      Begin VB.TextBox txtDes_Operacion_Costura 
         Height          =   285
         Left            =   2295
         TabIndex        =   6
         Top             =   630
         Width           =   4515
      End
      Begin VB.CommandButton cmdAddFamMaq 
         Caption         =   "Nueva Fam. Maquina"
         Height          =   285
         Left            =   5130
         TabIndex        =   14
         Top             =   1350
         Width           =   1680
      End
      Begin VB.CommandButton cmdAddGruMaq 
         Caption         =   "Nuevo Gru. Maquina"
         Height          =   285
         Left            =   5130
         TabIndex        =   19
         Top             =   1710
         Width           =   1680
      End
      Begin VB.CommandButton cmdAddMar 
         Caption         =   "Nueva Marcada"
         Height          =   285
         Left            =   5130
         TabIndex        =   24
         Top             =   2070
         Width           =   1680
      End
      Begin VB.TextBox txtDes_FamMaq_Costura 
         Height          =   285
         Left            =   2310
         TabIndex        =   13
         Top             =   1350
         Width           =   2805
      End
      Begin VB.TextBox txtDes_GruFam_Costura 
         Height          =   285
         Left            =   2310
         TabIndex        =   18
         Top             =   1710
         Width           =   2805
      End
      Begin VB.Label Label8 
         Caption         =   "min"
         Height          =   210
         Left            =   2760
         TabIndex        =   29
         Top             =   2505
         Width           =   465
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fam. Operacion"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Variante"
         Height          =   195
         Left            =   180
         TabIndex        =   7
         Top             =   1080
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fam. Maquina"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   1440
         Width           =   1005
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Gru. Maquina"
         Height          =   195
         Left            =   180
         TabIndex        =   15
         Top             =   1800
         Width           =   960
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Marcada"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   2160
         Width           =   630
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Tiempo Stdar"
         Height          =   195
         Left            =   180
         TabIndex        =   25
         Top             =   2520
         Width           =   945
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Operacion"
         Height          =   195
         Left            =   180
         TabIndex        =   4
         Top             =   675
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "&Grabar"
      Height          =   555
      Left            =   1305
      TabIndex        =   27
      Top             =   3015
      Width           =   1410
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   555
      Left            =   4140
      TabIndex        =   28
      Top             =   3015
      Width           =   1410
   End
End
Attribute VB_Name = "frmAddOperacionCostura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public oParent As Object
Public Codigo As String, Descripcion As String
Public varCod_FamOpe_Costura As String
Public varCod_Operacion_Costura As String, varCod_Variante_Operacion As String
Dim Rs_Lista As ADODB.Recordset
Public STIPO As String

Public Sub BUSCA_OPECOS(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Des_Operacion_Costura AS 'Descripción' FROM CF_OPERACION_COSTURA WHERE Cod_EstPro = '" & Trim(Me.txtCod_Operacion_Costura.Text) & "'"
                    txtDes_Operacion_Costura.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    'txtCod_TemCli.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Operacion_Costura AS 'Código', Des_Operacion_Costura AS 'Descripción' FROM CF_OPERACION_COSTURA WHERE Des_Operacion_Costura LIKE '%" & Trim(Me.txtDes_Operacion_Costura.Text) & "%' ORDER BY Des_Operacion_Costura"
                    Else
                        oTipo.sQuery = "SELECT Cod_Operacion_Costura AS 'Código', Des_Operacion_Costura AS 'Descripción' FROM CF_OPERACION_COSTURA ORDER BY Des_Operacion_Costura"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_Operacion_Costura.Text = Trim(Codigo)
                        txtDes_Operacion_Costura.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        'txtCod_TemCli.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
End Sub

Public Sub BUSCA_GRUFAM(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Cod_GruFam_Costura AS 'Código', Des_GruFam_Costura AS 'Descripción' FROM CF_GRUFAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "' AND Cod_GruFamMaq_Costura = '" & Trim(Me.txtCod_GruFamMaq_Costura.Text) & "'"
                    Me.txtDes_GruFam_Costura.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    'txtCod_TemCli.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me

                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_GruFam_Costura AS 'Código', Des_GruFam_Costura AS 'Descripción' FROM CF_GRUFAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "' AND Des_GruFam_Costura LIKE '%" & Trim(Me.txtDes_GruFam_Costura.Text) & "%' ORDER BY Des_GruFam_Costura"
                    Else
                        oTipo.sQuery = "SELECT Cod_GruFam_Costura AS 'Código', Des_GruFam_Costura AS 'Descripción' FROM CF_GRUFAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "' ORDER BY Des_GruFam_Costura"
                    End If

                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_GruFamMaq_Costura.Text = Trim(Codigo)
                        txtDes_GruFam_Costura.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        'txtCod_TemCli.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    txtCod_Marcada.SetFocus
End Sub

Public Sub BUSCA_FAMMAQ(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Des_FamMaq_Costura AS 'Descripción' FROM CF_FAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "'"
                    txtDes_FamMaq_Costura.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    'txtCod_TemCli.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_FamMaq_Costura AS 'Código', Des_FamMaq_Costura AS 'Descripción' FROM CF_FAMMAQ_COSTURA WHERE Des_FamMaq_Costura LIKE '%" & Trim(Me.txtDes_FamMaq_Costura.Text) & "%' ORDER BY Des_FamMaq_Costura"
                    Else
                        oTipo.sQuery = "SELECT Cod_FamMaq_Costura AS 'Código', Des_FamMaq_Costura AS 'Descripción' FROM CF_FAMMAQ_COSTURA ORDER BY Des_FamMaq_Costura"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_FamMaq_Costura.Text = Trim(Codigo)
                        txtDes_FamMaq_Costura.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        'txtCod_TemCli.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    txtCod_GruFamMaq_Costura.SetFocus
End Sub
Public Sub BUSCA_MARCADA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Des_Marcada AS 'Descripción' FROM CF_MARCADA_OPERACION WHERE Cod_Marcada = '" & Trim(Me.txtCod_Marcada.Text) & "'"
                    txtDes_Marcada.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    'txtCod_TemCli.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Marcada AS 'Código', Des_Marcada AS 'Descripción' FROM CF_MARCADA_OPERACION WHERE Des_Marcada LIKE '%" & Trim(Me.txtDes_Marcada.Text) & "%' ORDER BY Cod_Marcada"
                    Else
                        oTipo.sQuery = "SELECT Cod_Marcada AS 'Código', Des_Marcada AS 'Descripción' FROM CF_MARCADA_OPERACION ORDER BY Cod_Marcada"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_Marcada.Text = Trim(Codigo)
                        txtDes_Marcada.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        'txtCod_TemCli.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    txtTie_Estandar_Ope.SetFocus
End Sub

Sub LIMPIAR_DATOS()

End Sub

Sub CARGA_COMBOS()

End Sub

Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    If STIPO <> "D" Then
        If STIPO = "I" Then
'            If Trim(Me.txtCod_Operacion_Costura.Text) = "" Then
'                VALIDA_DATOS = False
'                Call MsgBox("El codigo de operacion de costura no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
'                txtCod_Operacion_Costura.SetFocus
'                Exit Function
'            End If
            If Trim(Me.txtDes_Operacion_Costura.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("La descripcion de operacion de costura no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
                txtDes_Operacion_Costura.SetFocus
                Exit Function
            End If
            If Trim(Me.txtCod_Variante_Operacion.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("El codigo de variante no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje")
                txtCod_Variante_Operacion.SetFocus
                Exit Function
            End If
            If Trim(Me.txtDes_Variante.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("La descripcion de la variante no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
                txtDes_Variante.SetFocus
                Exit Function
            End If
            If Trim(Me.txtCod_FamMaq_Costura.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("La Familia de Maquinas no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
                txtCod_FamMaq_Costura.SetFocus
                Exit Function
            End If
            If Trim(Me.txtCod_GruFamMaq_Costura.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("El Grupo de Maquina no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
                txtCod_GruFamMaq_Costura.SetFocus
                Exit Function
            End If
            If Trim(Me.txtCod_Marcada.Text) = "" Then
                VALIDA_DATOS = False
                Call MsgBox("La Marcada no puede estar vacia. Sirvase verificar", vbInformation, "Mensaje")
                txtCod_Marcada.SetFocus
                Exit Function
            End If
            
            'Aqui vienen las validaciones de los codigos
            strSQL = "SELECT COUNT(*) FROM CF_OPERACION_COSTURA WHERE Cod_Operacion_Costura = '" & Trim(Me.txtCod_Operacion_Costura.Text) & "'"
            If DevuelveCampo(strSQL, cCONNECT) > 0 Then
                VALIDA_DATOS = False
                Call MsgBox("La operacion de costura ingresada ya existe. Sirvase verificar", vbInformation, "Mensaje")
                Me.txtCod_Operacion_Costura.SetFocus
                Exit Function
            End If
            
            strSQL = "SELECT COUNT(*) FROM CF_OPERACION_VARIANTE_COSTURA WHERE Cod_Operacion_Costura ='" & Trim(Me.txtCod_Operacion_Costura.Text) & "' AND Cod_Variante_Operacion = '" & Trim(Me.txtCod_Variante_Operacion) & "'"
            If DevuelveCampo(strSQL, cCONNECT) > 0 Then
                VALIDA_DATOS = False
                Call MsgBox("El codigo ingresado para la variante ya existe. Sirvase verificar", vbInformation, "Mensaje")
                Me.txtCod_Variante_Operacion.SetFocus
                Exit Function
            End If
            
            strSQL = "SELECT COUNT(*) FROM CF_FAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "'"
            If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                VALIDA_DATOS = False
                Call MsgBox("La familia de maquina ingresada no existe. Sirvase verificar", vbInformation, "Mensaje")
                Me.txtCod_FamMaq_Costura.SetFocus
                Exit Function
            End If
            
            strSQL = "SELECT COUNT(*) FROM CF_GRUFAMMAQ_COSTURA WHERE Cod_FamMaq_Costura = '" & Trim(Me.txtCod_FamMaq_Costura.Text) & "' AND Cod_GruFam_Costura = '" & Trim(Me.txtCod_GruFamMaq_Costura.Text) & "'"
            If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                VALIDA_DATOS = False
                Call MsgBox("El Grupo de Maquina ingresada no existe. Sirvase verificar", vbInformation, "Mensaje")
                Me.txtCod_GruFamMaq_Costura.SetFocus
                Exit Function
            End If
            
            strSQL = "SELECT COUNT(*) FROM CF_MARCADA_OPERACION WHERE Cod_Marcada = '" & Trim(Me.txtCod_Marcada.Text) & "'"
            If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                VALIDA_DATOS = False
                Call MsgBox("La Marcada ingresada no existe. Sirvase verificar", vbInformation, "Mensaje")
                Me.txtCod_Marcada.SetFocus
                Exit Function
            End If
            
           
        End If
    Else

    End If
End Function

Sub CARGA_DATOS()

    If Not Rs_Lista.EOF And Not Rs_Lista.BOF Then
        
        Me.txtCod_Operacion_Costura.Text = Rs_Lista("Cod_Operacion_Costura").Value
        'Me.txtDes_Operacion_Costura.Text = Rs_Lista("Des_Operacion_Costura").Value
        Me.txtCod_Variante_Operacion.Text = Rs_Lista("Cod_Variante_Operacion").Value
        Me.txtDes_Variante.Text = Rs_Lista("Des_Variante").Value
        Me.txtCod_FamMaq_Costura.Text = Rs_Lista("Cod_FamMaq_Costura").Value
        Me.txtDes_FamMaq_Costura.Text = Rs_Lista("Des_FamMaq_Costura").Value
        Me.txtCod_GruFamMaq_Costura.Text = Rs_Lista("Cod_GruFamMaq_Costura").Value
        Me.txtDes_GruFam_Costura.Text = Rs_Lista("Des_GruFam_Costura").Value
        Me.txtCod_Marcada.Text = Rs_Lista("Cod_Marcada").Value
        Me.txtDes_Marcada.Text = Rs_Lista("Des_Marcada").Value
        Me.txtTie_Estandar_Ope.Text = Rs_Lista("Tie_Estandar_Ope").Value
        
    End If
End Sub

Sub CARGA_GRID()
    Set Rs_Lista = New ADODB.Recordset
    Rs_Lista.ActiveConnection = cCONNECT
    Rs_Lista.CursorType = adOpenStatic
    Rs_Lista.CursorLocation = adUseClient
    Rs_Lista.LockType = adLockReadOnly

    'Esta cadena es para devolver el Codigo de Cliente
    strSQL = "EXEC UP_SEL_CF_OPERACION_VARIANTE_COSTURA '" & Me.varCod_Operacion_Costura & "','" & Me.varCod_Variante_Operacion & "'"

    Rs_Lista.Open strSQL

    If Rs_Lista.RecordCount > 0 Then
        Call CARGA_DATOS
    Else
        Call LIMPIAR_DATOS
    End If

End Sub

Private Sub CONFIGURAR_GRID()

End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC UP_MAN_CFOPERACION_COSTURA '" & _
        STIPO & "','" & _
        Me.txtCod_Operacion_Costura & "','" & _
        Me.txtDes_Operacion_Costura & "','" & _
        Me.varCod_FamOpe_Costura & "'"

        'Con.Execute Strsql
        
        varCod_Operacion_Costura = DevuelveCampo(strSQL, cCONNECT)
        txtCod_Operacion_Costura.Text = varCod_Operacion_Costura
        
        strSQL = "EXEC UP_MAN_CFOPERACION_VARIANTE_COSTURA '" & _
        STIPO & "','" & _
        Me.txtCod_Operacion_Costura.Text & "','" & _
        Trim(Me.txtCod_Variante_Operacion.Text) & "','" & _
        Trim(Me.txtDes_Variante.Text) & "','" & _
        Trim(Me.txtCod_FamMaq_Costura.Text) & "','" & _
        Trim(Me.txtCod_GruFamMaq_Costura.Text) & "','" & _
        Trim(Me.txtCod_Marcada.Text) & "','" & _
        Trim(Me.txtTie_Estandar_Ope.Text) & "'"
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub cmdAddFamMaq_Click()
    Load frmManFamMaq
    frmManFamMaq.CARGA_GRID
    frmManFamMaq.Show 1
End Sub

Private Sub cmdAddGruMaq_Click()
    Load frmManGruFamMaq
    frmManGruFamMaq.varCod_FamMaq_Costura = Me.txtCod_FamMaq_Costura
    frmManGruFamMaq.txtCod_FamMaq_Costura = Me.txtCod_FamMaq_Costura
    frmManGruFamMaq.txtDes_FamMaq_Costura = Me.txtDes_FamMaq_Costura
    frmManGruFamMaq.CARGA_GRID
    frmManGruFamMaq.Show 1
End Sub

Private Sub cmdAddMar_Click()
    Load frmManMarcada
    frmManMarcada.CARGA_GRID
    frmManMarcada.Show 1
End Sub

Private Sub cmdBuscaFamMaq_Click()
    Call Me.BUSCA_FAMMAQ(3)
End Sub

Private Sub cmdBuscaGruMaq_Click()
    Call Me.BUSCA_GRUFAM(2)
End Sub

Private Sub cmdBuscaOpeCos_Click()
    Call Me.BUSCA_OPECOS(3)
End Sub

Private Sub cmdBusMar_Click()
    Call Me.BUSCA_MARCADA(3)
End Sub

Private Sub cmdGrabar_Click()
    If VALIDA_DATOS Then
        Call SALVAR_DATOS
        oParent.varBusqueda = Me.varCod_Operacion_Costura & Me.txtCod_Variante_Operacion.Text
        Unload Me
    End If
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    STIPO = "I"
End Sub

Private Sub txtCod_FamMaq_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_FamMaq_Costura.Text) = "" Then
            Call Me.BUSCA_FAMMAQ(3)
        Else
            Call Me.BUSCA_FAMMAQ(1)
        End If
    End If
End Sub

Private Sub txtCod_GruFamMaq_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_GruFamMaq_Costura.Text) = "" Then
            Call Me.BUSCA_GRUFAM(3)
        Else
            Call Me.BUSCA_GRUFAM(1)
        End If
    End If
End Sub

Private Sub txtCod_Marcada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Marcada.Text) = "" Then
            Call Me.BUSCA_MARCADA(3)
        Else
            Call Me.BUSCA_MARCADA(1)
        End If
    End If
End Sub

Private Sub txtCod_Operacion_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Me.BUSCA_OPECOS (1)
        txtDes_Operacion_Costura.SetFocus
    End If
End Sub

Private Sub txtDes_FamMaq_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_FAMMAQ(2)
    End If
End Sub

Private Sub txtDes_GruFam_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_GRUFAM(2)
    End If
End Sub

Private Sub txtDes_Marcada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_MARCADA(2)
    End If
End Sub

Private Sub txtDes_Operacion_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Me.BUSCA_OPECOS (3)
        txtDes_Variante.SetFocus
    End If
End Sub

Private Sub txtDes_Variante_GotFocus()
    If Trim(txtDes_Variante.Text) = "" Then
        txtDes_Variante.Text = Trim(txtDes_Operacion_Costura.Text)
    End If
    
End Sub

Private Sub txtDes_Variante_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCod_FamMaq_Costura.SetFocus
    End If
End Sub

Private Sub txtTie_Estandar_Ope_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.cmdGrabar.SetFocus
    Else
        Call SoloNumeros(txtTie_Estandar_Ope, KeyAscii, True, 3, 3)
    End If
End Sub

Private Sub txtTie_Estandar_Ope_LostFocus()
    If Trim(Me.txtTie_Estandar_Ope.Text) = "" Then
        Me.txtTie_Estandar_Ope.Text = "0"
    End If
End Sub
