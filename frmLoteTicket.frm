VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmLoteTicket 
   Caption         =   "Lote Tickets de Movimientos de Confección"
   ClientHeight    =   1335
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1335
   ScaleWidth      =   6735
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbSector 
      Height          =   315
      Left            =   1545
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   75
      Width           =   5025
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2100
      TabIndex        =   2
      Top             =   600
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Movimiento"
      Height          =   225
      Left            =   75
      TabIndex        =   1
      Top             =   150
      Width           =   1290
   End
End
Attribute VB_Name = "frmLoteTicket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public sAccion As String
Public sFec_LoteTicket As String
Public sNum_Lote As Long
Public oParent As Object

Private Sub Form_Load()
    CargaOperaciones
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Function Grabar()
On Error GoTo errx
Dim sSQL As String
  
sSQL = "UP_MAN_CF_LOTETICKET '$' ,'$' ,$,'$','$','$'"
sSQL = VBsprintf(sSQL, sAccion, sFec_LoteTicket, sNum_Lote, Mid(cmbSector.Text, 1, 6), vusu, ComputerName())

ExecuteCommandSQL cCONNECT, sSQL

oParent.BUSCAR
Unload Me
Exit Function
errx:
    errores err.Number
End Function

Private Sub CargaOperaciones()
    strSQL = "SM_MUESTRA_OPERACIONES_TICKETS_ESPECIALES "
    Call LlenaCombo(Me.cmbSector, strSQL, cCONNECT)
End Sub

