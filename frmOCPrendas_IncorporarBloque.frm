VERSION 5.00
Begin VB.Form frmOCPrendas_IncorporarBloque 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "IncorporarBloque"
   ClientHeight    =   1500
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5280
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   5280
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   525
      Left            =   3195
      TabIndex        =   6
      Top             =   855
      Width           =   1455
   End
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "&Grabar"
      Height          =   525
      Left            =   690
      TabIndex        =   5
      Top             =   855
      Width           =   1455
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Incorporar Bloque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   75
      TabIndex        =   0
      Top             =   45
      Width           =   5130
      Begin VB.CommandButton cmdBuscaBloque 
         Caption         =   "..."
         Height          =   330
         Left            =   1665
         TabIndex        =   3
         Top             =   285
         Width           =   330
      End
      Begin VB.TextBox txtCod_BlqPre 
         Height          =   285
         Left            =   855
         MaxLength       =   4
         TabIndex        =   2
         Top             =   300
         Width           =   825
      End
      Begin VB.TextBox txtDes_BlqPre 
         Height          =   285
         Left            =   1995
         TabIndex        =   4
         Top             =   300
         Width           =   3015
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Bloque"
         Height          =   195
         Left            =   165
         TabIndex        =   1
         Top             =   345
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmOCPrendas_IncorporarBloque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Public varCod_BlqPre As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varcodTarifado As String
Public varcodVarianteTarifado As String
Public varCod_present As Long
Public varParent As Object

Public Codigo As String, Descripcion As String

Public Sub BUSCA_BLOQUE(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Des_BlqPre FROM CF_BLQPRE WHERE Cod_BlqPre = '" & Me.txtCod_BlqPre.Text & "'"
                    txtDes_BlqPre.Text = DevuelveCampo(Strsql, cCONNECT)
                    Me.cmdGrabar.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_BlqPre AS 'Código', Des_BlqPre AS 'Descripción' FROM CF_BLQPRE WHERE Des_BlqPre LIKE '" & Trim(Me.txtDes_BlqPre.Text) & "%'"
                    Else
                        oTipo.sQuery = "SELECT Cod_BlqPre AS 'Código', Des_BlqPre AS 'Descripción' FROM CF_BLQPRE"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        txtCod_BlqPre.Text = Codigo
                        txtDes_BlqPre.Text = Descripcion
                        Codigo = "": Descripcion = ""
                        Me.cmdGrabar.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    If Trim(Me.txtCod_BlqPre.Text) = "" Then
        VALIDA_DATOS = False
        MsgBox "El bloque no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
        txtCod_BlqPre.SetFocus
        Exit Function
    End If
    
    Strsql = "SELECT COUNT(*) FROM CF_BLQPRE WHERE Cod_BlqPre = '" & Trim(Me.txtCod_BlqPre.Text) & "'"
    If DevuelveCampo(Strsql, cCONNECT) = 0 Then
        VALIDA_DATOS = False
        MsgBox "El bloque seleccionado no existe. Sirvase verificar", vbInformation, "Mensaje"
        txtCod_BlqPre.SetFocus
        Exit Function
    End If
    
    Strsql = "SELECT COUNT(*) FROM CF_ORDPRO_BLOQUES_PRENDAS WHERE  cod_Fabrica='" & varCod_Fabrica & "'  AND  Cod_OrdPro = '" & Me.varCod_OrdPro & "'  AND Cod_Present='" & Me.varCod_present & "'AND Cod_Tarifado='" & Me.varcodTarifado & "' AND Cod_Variante_Tarifado='" & Me.varcodVarianteTarifado & "' AND Cod_BlqPre = '" & Trim(Me.txtCod_BlqPre.Text) & "'"
    
    


    If DevuelveCampo(Strsql, cCONNECT) > 0 Then
        VALIDA_DATOS = False
        MsgBox "El bloque seleccionado ya se encuentra registrado. Sirvase elegir otro", vbInformation, "Mensaje"
        txtCod_BlqPre.SetFocus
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

        Strsql = "EXEC UP_INCORPORA_CF_ORDPRO_BLOQUES_PRENDAS'" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_present & "','" & _
        Me.varcodTarifado & "','" & _
        Me.varcodVarianteTarifado & "','" & _
        Trim(Me.txtCod_BlqPre.Text) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub cmdBuscaBloque_Click()
    Call Me.BUSCA_BLOQUE(3)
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

Private Sub txtCod_BlqPre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_BlqPre.Text) = "" Then
            Call Me.BUSCA_BLOQUE(3)
        Else
            Call Me.BUSCA_BLOQUE(1)
        End If
    End If
End Sub

Private Sub txtDes_BlqPre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_BLOQUE(2)
    End If
End Sub
