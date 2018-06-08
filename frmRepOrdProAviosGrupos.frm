VERSION 5.00
Begin VB.Form frmRepOrdProAviosGrupos 
   Caption         =   "[Reporte]"
   ClientHeight    =   1380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3195
   LinkTopic       =   "Form1"
   ScaleHeight     =   1380
   ScaleWidth      =   3195
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   510
      Left            =   1725
      TabIndex        =   4
      Top             =   780
      Width           =   1365
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   510
      Left            =   30
      TabIndex        =   3
      Top             =   780
      Width           =   1365
   End
   Begin VB.Frame fraNroCopias 
      Caption         =   "Nro Copias"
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
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3150
      Begin VB.TextBox txtNroCopias 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1470
         TabIndex        =   1
         Text            =   "1"
         Top             =   255
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro Copias :"
         Height          =   195
         Left            =   210
         TabIndex        =   2
         Top             =   315
         Width           =   870
      End
   End
End
Attribute VB_Name = "frmRepOrdProAviosGrupos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public varCod_Fabrica As String
Public varOrden As String
Public varSec As String
Public sFlg_Status_Ticket As String
Public sGrupo As Integer
Public sDesGrupo As String, STIPO As Integer
Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdImprimir_Click()
    If Val(Me.txtNroCopias.Text) < 1 Then
        MsgBox "El numero de copias no puede ser menor a 1. Sirvase verificar", vbInformation, "Mensaje"
    Else
        Call Reporte
    End If
End Sub

Private Sub txtNroCopias_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtNroCopias, KeyAscii, False, 0, 2)
End Sub

Public Sub Reporte()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    'oo.Workbooks.Open App.Path & "\RptPlanPaquetes.xlt"
    
    'If DevuelveCampo("select tip_fabrica from tg_control", cCONNECT) = "1" Then
    If STIPO = "1" Then
        oo.Workbooks.Open vRuta & "\RptPlanPaquetesGrupos.xlt"
    Else
        oo.Workbooks.Open vRuta & "\RptPlanPaquetesGrupos1.XLT"
    End If
    'Else
    '    oo.Workbooks.Open vRuta & "\RptPlanPaquetes_BlqPre.xlt"
    'End If
    
     oo.DisplayAlerts = False
    'oo.Visible = True
    oo.Run "REPORTE", Me.varCod_Fabrica, Me.varOrden, Me.varSec, vemp, Val(Me.txtNroCopias.Text), cCONNECT, Me.sFlg_Status_Ticket, sGrupo, sDesGrupo
    Screen.MousePointer = vbNormal
    
    oo.Workbooks.Close
    
    
    Set oo = Nothing
    Exit Sub
errreporte:
    errores err.Number
End Sub


