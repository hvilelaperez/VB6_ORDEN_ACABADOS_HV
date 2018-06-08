VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmReposicionClave 
   Caption         =   "Ingrese Contraseña"
   ClientHeight    =   1410
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   4425
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   3
      Top             =   840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4335
      Begin VB.TextBox TxtPass 
         Height          =   350
         Left            =   1680
         TabIndex        =   1
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Contraseña"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   330
         Width           =   975
      End
   End
End
Attribute VB_Name = "FrmReposicionClave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim Pass As String
Public vOk As Boolean

Private Sub Form_Load()
vOk = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    VALIDA_PASS
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub VALIDA_PASS()
On Error GoTo ErrorV
If Trim(TxtPass.Text) = "" Then
    MsgBox "Ingrese Clave proporcionada", vbInformation
    vOk = False
    Exit Sub
End If

Pass = DevuelveCampo("SELECT Pass_Reposicion FROM CF_CONTROL", cCONNECT)
If Trim(UCase(TxtPass.Text)) <> Trim(UCase(Pass)) Then
    MsgBox "Clave Incorrecta", vbCritical
    vOk = False
    Exit Sub
End If

vOk = True
Unload Me
Exit Sub
ErrorV:
    ErrorHandler err, "VALIDA_PASS"
End Sub
