VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmLecturaTicketsBarra 
   Caption         =   "Captura de Tickets"
   ClientHeight    =   1560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4440
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1560
   ScaleWidth      =   4440
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTicket 
      Height          =   300
      Left            =   1425
      TabIndex        =   0
      Top             =   240
      Width           =   2775
   End
   Begin FunctionsButtons.FunctButt FunctBuscar 
      Height          =   495
      Left            =   1635
      TabIndex        =   2
      Top             =   975
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~4~~0~Verdadero~Falso~&Salir~"
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Ticket "
      Height          =   330
      Left            =   150
      TabIndex        =   1
      Top             =   300
      Width           =   1155
   End
End
Attribute VB_Name = "frmLecturaTicketsBarra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sFec_LoteTicket  As String
Public sNum_Lote As Long
Public oParent As Object
Public sAccion As String


Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub

'Private Sub txtTicket_Change()
'    If Len(RTrim(txtTicket.Text)) = 12 Then
'      txtTicket_KeyPress vbKeyReturn
'    End If
'End Sub

Private Sub txtTicket_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        LeeTicket
    End If
End Sub

Private Function LeeTicket()
On Error GoTo errx
Dim SSQL As String

If sAccion = "I" Then
    SSQL = "UP_ACTUALIZACION_TICKETS_CONFEC_LECTURA_BARRA '$' ,$ ,'$','$','$'"
    SSQL = VBsprintf(SSQL, sFec_LoteTicket, sNum_Lote, txtTicket.Text, vusu, ComputerName())
End If

If sAccion = "D" Then
    SSQL = "UP_ACTUALIZACION_TICKETS_CONFEC_LECTURA_BARRA_ELIMINAR '$' ,$ ,'$','$','$'"
    SSQL = VBsprintf(SSQL, sFec_LoteTicket, sNum_Lote, txtTicket.Text, vusu, ComputerName())
End If

'MsgBox sFec_LoteTicket, sNum_Lote, txtTicket.Text, vusu, ComputerName() 'mp
ExecuteCommandSQL cCONNECT, SSQL
oParent.BUSCAR

txtTicket.Text = ""
txtTicket.SetFocus

Exit Function
errx:
    errores err.Number
End Function
