VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmContraseña 
   Caption         =   "Contraseña"
   ClientHeight    =   1380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1380
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   960
      TabIndex        =   1
      Top             =   840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   847
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   450
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4575
      Begin VB.TextBox TxtPass 
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   240
         Width           =   3015
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Contraseña"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   310
         Width           =   810
      End
   End
End
Attribute VB_Name = "FrmContraseña"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vOk As Boolean

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If VALIDA_PASS = False Then
        vOk = False
        Exit Sub
    End If
    vOk = True
Case "SALIR"
    Unload Me
End Select
End Sub


Function VALIDA_PASS() As Boolean
On Error GoTo eRRs

Dim sSQL As String

If Trim(TxtPass.Text) = "" Then
    VALIDA_PASS = False
    MsgBox "Ingrese Contraseña a validar", vbInformation
    Exit Function
End If

sSQL = "VALIDA_PASS 'V','" & Trim(TxtPass.Text) & "'"
ExecuteCommandSQL cCONNECT, sSQL

VALIDA_PASS = True

Unload Me

Exit Function
eRRs:
    VALIDA_PASS = False
    ErrorHandler err, "Valida_Pass"
End Function

Private Sub TxtPass_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub
