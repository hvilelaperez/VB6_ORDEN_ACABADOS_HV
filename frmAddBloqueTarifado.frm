VERSION 5.00
Begin VB.Form frmAddBloqueTarifado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Selección de Bloques"
   ClientHeight    =   3900
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   5880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   555
      Left            =   3360
      TabIndex        =   12
      Top             =   3225
      Width           =   1410
   End
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "&Grabar"
      Height          =   555
      Left            =   1095
      TabIndex        =   11
      Top             =   3225
      Width           =   1410
   End
   Begin VB.Frame fraLista 
      Caption         =   "Listado Bloques"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3105
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   5790
      Begin VB.ListBox lstBloquesSelec 
         Height          =   2400
         ItemData        =   "frmAddBloqueTarifado.frx":0000
         Left            =   3480
         List            =   "frmAddBloqueTarifado.frx":0002
         TabIndex        =   10
         Top             =   600
         Width           =   2070
      End
      Begin VB.ListBox lstBloques 
         Height          =   2400
         ItemData        =   "frmAddBloqueTarifado.frx":0004
         Left            =   255
         List            =   "frmAddBloqueTarifado.frx":0006
         TabIndex        =   3
         Top             =   600
         Width           =   2070
      End
      Begin VB.CommandButton cmdIzqAll 
         Caption         =   "<<"
         Height          =   480
         Left            =   2655
         TabIndex        =   7
         Top             =   2235
         Width           =   480
      End
      Begin VB.CommandButton cmdIzq 
         Caption         =   "<"
         Height          =   480
         Left            =   2655
         TabIndex        =   6
         Top             =   1770
         Width           =   480
      End
      Begin VB.CommandButton cmdDer 
         Caption         =   ">"
         Height          =   480
         Left            =   2655
         TabIndex        =   5
         Top             =   1305
         Width           =   480
      End
      Begin VB.CommandButton cmdDerAll 
         Caption         =   ">>"
         Height          =   480
         Left            =   2655
         TabIndex        =   4
         Top             =   840
         Width           =   480
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Descripcion"
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   3960
         TabIndex        =   9
         Top             =   345
         Width           =   1575
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cod."
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   3495
         TabIndex        =   8
         Top             =   345
         Width           =   480
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Descripcion"
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   735
         TabIndex        =   2
         Top             =   345
         Width           =   1575
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cod."
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   270
         TabIndex        =   1
         Top             =   345
         Width           =   480
      End
   End
End
Attribute VB_Name = "frmAddBloqueTarifado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String
Public varCod_Tarifado As String
Public varCod_Variante_Tarifado As String

Public Sub LLENA_LISTOX()
    Strsql = "SELECT Cod_BlqPre + ' - '+ Des_BlqPre FROM CF_BLQPRE WHERE Flg_Bloque_Default <> '*'"
    Call LlenaCombo(Me.lstBloques, Strsql, cConnect)
    
    Strsql = "SELECT Cod_BlqPre + ' - '+ Des_BlqPre FROM CF_BLQPRE WHERE Flg_Bloque_Default = '*'"
    Call LlenaCombo(Me.lstBloquesSelec, Strsql, cConnect)
End Sub

Public Sub SALVAR_TARIFADOBLOQUES()
    On Error GoTo ErrorAceptar:

    'Aqui definimos un objeto connection
    Dim CadConn As ADODB.Connection
    Set CadConn = New ADODB.Connection
    
    CadConn.Open cConnect
    Dim j As Integer
    
    For j = 0 To Me.lstBloquesSelec.ListCount - 1
        
        lstBloquesSelec.ListIndex = j
        
        Strsql = "EXEC UP_MAN_CFTARIFADO_BLOQUES '" & _
        sTipo & "','" & _
        Me.varCod_Tarifado & "','" & _
        Me.varCod_Variante_Tarifado & "','" & _
        Mid(Me.lstBloquesSelec.Text, 1, 4) & "'"

        CadConn.Execute Strsql
        
    Next
    Set CadConn = Nothing
    
    Exit Sub
ErrorAceptar:
    Set CadConn = Nothing
    ErrorHandler Err, "Error SALVAR_TARIFADOBLOQUES"

End Sub

Private Sub cmdDerAll_Click()
    Call ComboBoxToComboBox(Me.lstBloques, Me.lstBloquesSelec, 1)
End Sub

Private Sub cmdDer_Click()
    Dim Position As Integer
    If lstBloques.ListIndex = -1 Then
        Exit Sub
    Else
        Position = Me.lstBloques.ListIndex
        
        Call ComboBoxToComboBox(Me.lstBloques, Me.lstBloquesSelec, 0)
        
        If Position > Me.lstBloques.ListIndex Then
            Position = Me.lstBloques.ListIndex
        End If
        Me.lstBloques.ListIndex = Position
    
    End If
End Sub

Private Sub cmdGrabar_Click()
    Call Me.SALVAR_TARIFADOBLOQUES
    Unload Me
End Sub

Private Sub cmdIzq_Click()
    Dim Position As Integer
    If lstBloquesSelec.ListIndex = -1 Then
        Exit Sub
    Else
        Position = Me.lstBloquesSelec.ListIndex
        
        Call ComboBoxToComboBox(lstBloquesSelec, lstBloques, 0)
        
        If Position > Me.lstBloquesSelec.ListIndex Then
            Position = Me.lstBloquesSelec.ListIndex
        End If
        Me.lstBloquesSelec.ListIndex = Position
    End If
End Sub

Private Sub cmdIzqAll_Click()
    Call ComboBoxToComboBox(lstBloquesSelec, lstBloques, 1)
End Sub

Private Sub Form_Load()
    sTipo = "I"
    Call Me.LLENA_LISTOX
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub lstBloques_DblClick()
    cmdDer_Click
End Sub

Private Sub lstBloques_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdDer_Click
    End If
End Sub

Private Sub lstBloquesSelec_DblClick()
    cmdIzq_Click
End Sub

Private Sub lstBloquesSelec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdIzq_Click
    End If
End Sub
