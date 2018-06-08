VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmRptStockCosturaAnt 
   Caption         =   "Reporte Posición de Stocks en Costura"
   ClientHeight    =   1875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   LinkTopic       =   "Form2"
   ScaleHeight     =   1875
   ScaleWidth      =   5400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   540
      Left            =   3090
      TabIndex        =   4
      Top             =   1245
      Width           =   1455
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   525
      Left            =   765
      TabIndex        =   3
      Top             =   1260
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ordenado por :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1125
      Left            =   45
      TabIndex        =   0
      Top             =   15
      Width           =   5280
      Begin VB.OptionButton optOPLinea 
         Caption         =   "O/P -Linea"
         Height          =   240
         Left            =   3735
         TabIndex        =   6
         Top             =   315
         Width           =   1320
      End
      Begin VB.CheckBox chkPrintSubT 
         Caption         =   "Imprime Sub Totales"
         Height          =   285
         Left            =   1695
         TabIndex        =   5
         Top             =   660
         Width           =   1995
      End
      Begin VB.OptionButton optLinea 
         Caption         =   "Linea - O/P"
         Height          =   195
         Left            =   450
         TabIndex        =   1
         Top             =   345
         Value           =   -1  'True
         Width           =   1230
      End
      Begin VB.OptionButton optOPCombo 
         Caption         =   "O/P -Combo"
         Height          =   240
         Left            =   1905
         TabIndex        =   2
         Top             =   330
         Width           =   1650
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1860
      Top             =   960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptStockCosturaAnt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varTipo As String

Private Sub cmdImprimir_Click()
    Call REPORTE
End Sub


Public Sub REPORTE()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPosStocksCostura.xlt"
    oo.Visible = True
    oo.Run "REPORTE", varTipo, chkPrintSubT.Value, cCONNECT
    Screen.MousePointer = vbNormal
    'oo.Visible = True
    'oo.Workbooks.Close
    Set oo = Nothing
    Exit Sub
errreporte:
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    varTipo = "1"
End Sub


Private Sub Form_Unload(Cancel As Integer)

If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub optLinea_Click()
    varTipo = "1"
End Sub

Private Sub optOPCombo_Click()
    varTipo = "2"
End Sub

Private Sub optOPLinea_Click()
    varTipo = "3"
End Sub
