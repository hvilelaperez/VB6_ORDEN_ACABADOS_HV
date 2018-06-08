VERSION 5.00
Begin VB.Form frmAddProExternos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento Procesos Externos"
   ClientHeight    =   2085
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5175
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2085
   ScaleWidth      =   5175
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   510
      Left            =   3030
      TabIndex        =   2
      Top             =   1455
      Width           =   1275
   End
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "&Grabar"
      Height          =   510
      Left            =   780
      TabIndex        =   1
      Top             =   1440
      Width           =   1275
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
      Height          =   1335
      Left            =   15
      TabIndex        =   0
      Top             =   15
      Width           =   5130
      Begin VB.ComboBox cboUni_MedidaControl 
         Height          =   315
         Left            =   885
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   750
         Width           =   2115
      End
      Begin VB.CommandButton cmdBuscaItem 
         Caption         =   "..."
         Height          =   330
         Left            =   1710
         TabIndex        =   5
         Top             =   315
         Width           =   330
      End
      Begin VB.TextBox txtDes_Item 
         Height          =   285
         Left            =   2040
         TabIndex        =   4
         Top             =   330
         Width           =   2910
      End
      Begin VB.TextBox txtCod_item 
         Height          =   285
         Left            =   900
         TabIndex        =   3
         Top             =   330
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "U.M. :"
         Height          =   195
         Left            =   210
         TabIndex        =   7
         Top             =   870
         Width           =   435
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Item :"
         Height          =   195
         Left            =   195
         TabIndex        =   6
         Top             =   450
         Width           =   390
      End
   End
End
Attribute VB_Name = "frmAddProExternos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String

Public sTipo As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public Codigo As String, Descripcion As String

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_MAN_CFORDPROPROCESOS '" & _
        sTipo & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.txtCod_item & "','" & _
        Right(Me.cboUni_MedidaControl, 3) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    If sTipo = "I" Then
        If Trim(Me.txtCod_item.Text) = "" Then
            VALIDA_DATOS = False
            MsgBox "El código de item no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
            txtCod_item.SetFocus
            Exit Function
        End If
        
        Strsql = "SELECT COUNT(*) FROM LG_ITEM WHERE Cod_Item = '" & Trim(Me.txtCod_item.Text) & "'"
        If DevuelveCampo(Strsql, cCONNECT) = 0 Then
            VALIDA_DATOS = False
            MsgBox "El código de item ingresado no existe. Sirvase verificar", vbInformation, "Mensaje"
            txtCod_item.SetFocus
            Exit Function
        End If
        
        Strsql = "SELECT COUNT(*) FROM CF_ORDPRO_PROCESOS WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "' AND Cod_Item = '" & Trim(Me.txtCod_item.Text) & "'"
        If DevuelveCampo(Strsql, cCONNECT) > 0 Then
            VALIDA_DATOS = False
            MsgBox "El código de item ingresado ya se encuentra registrado. Sirvase verificar", vbInformation, "Mensaje"
            txtCod_item.SetFocus
            Exit Function
        End If
        
    End If

    If Trim(Me.cboUni_MedidaControl.Text) = "" Then
        VALIDA_DATOS = False
        MsgBox "El campo unidad de medida no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
        cboUni_MedidaControl.SetFocus
        Exit Function
    End If

End Function

Public Sub BUSCA_ITEM(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_Item as 'Descripción' FROM LG_ITEM WHERE Cod_Item = '" & Trim(Me.txtCod_item.Text) & "'"
                    txtDes_Item.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.SQuery = "SELECT Cod_Item AS 'Código', Des_Item as 'Descripción' FROM LG_ITEM WHERE Des_Item like '%" & Trim(Me.txtDes_Item.Text) & "%'"
                    Else
                        oTipo.SQuery = "SELECT Cod_Item AS 'Código', Des_Item as 'Descripción' FROM LG_ITEM"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_item.Text = Trim(Codigo)
                        txtDes_Item.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
    'txtCod_GruFamMaq_Costura.SetFocus
    Me.cboUni_MedidaControl.SetFocus
End Sub

Public Sub CARGA_DATOS()
    If sTipo = "I" Then
        Call LIMPIAR_DATOS
    Else
        Me.txtCod_item.Enabled = False
        Me.cmdBuscaItem.Enabled = False
        Me.txtDes_Item.Enabled = False
    End If
End Sub

Public Sub LIMPIAR_DATOS()
    Me.txtCod_item.Text = ""
    Me.txtDes_Item.Text = ""
    Me.cboUni_MedidaControl.ListIndex = -1
End Sub

Public Sub CARGA_COMBOS()
    Strsql = "SELECT Descripcion + SPACE(100) + Cod_UniMedControl  FROM CF_UNIMED_CONTROL"
    Call LlenaCombo(Me.cboUni_MedidaControl, Strsql, cCONNECT)
End Sub

Private Sub cmdBuscaItem_Click()
    Call Me.BUSCA_ITEM(3)
End Sub

Private Sub cmdGrabar_Click()
    If VALIDA_DATOS Then
        Call Me.SALVAR_DATOS
        Unload Me
    End If
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CARGA_COMBOS
End Sub

Private Sub txtCod_item_KeyPress(KeyAscii As Integer)
    Dim varCod_Item As String
    If KeyAscii = 13 Then
        If Len(Trim(txtCod_item.Text)) > 2 Then
            varCod_Item = Mid(Trim(txtCod_item.Text), 1, 2) & Right("000000" & Mid(Trim(txtCod_item.Text), 3, Len(Trim(txtCod_item.Text)) - 2), 6)
        End If
        Call Me.BUSCA_ITEM(1)
    End If
End Sub

Private Sub txtDes_Item_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_ITEM(2)
    End If
End Sub
