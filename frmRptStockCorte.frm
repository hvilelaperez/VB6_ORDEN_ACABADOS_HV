VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmRptStockCorte 
   Caption         =   "Reporte Posición de Stocks en Corte"
   ClientHeight    =   1770
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1770
   ScaleWidth      =   4530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   540
      Left            =   2445
      TabIndex        =   4
      Top             =   1170
      Width           =   1455
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   525
      Left            =   120
      TabIndex        =   3
      Top             =   1170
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
      Height          =   750
      Left            =   30
      TabIndex        =   0
      Top             =   75
      Width           =   4260
      Begin VB.OptionButton optOP 
         Caption         =   "O/P - Linea"
         Height          =   240
         Left            =   2400
         TabIndex        =   2
         Top             =   345
         Width           =   1650
      End
      Begin VB.OptionButton optLinea 
         Caption         =   "Linea - O/P"
         Height          =   195
         Left            =   450
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1230
      End
   End
   Begin VB.CheckBox Chk_Produccion 
      Caption         =   "Solo Produccion"
      Height          =   255
      Left            =   1320
      TabIndex        =   5
      Top             =   840
      Width           =   1695
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1770
      Top             =   1275
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptStockCorte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varTipo As String
Dim Vvalor As String

Private Sub Check1_Click()

End Sub

Private Sub Chk_Produccion_Click()
If Chk_Produccion.Value = 0 Then
    Vvalor = ""
End If
If Chk_Produccion.Value = 1 Then
    Vvalor = "PO"
End If
End Sub

Private Sub cmdImprimir_Click()
    Call REPORTE
End Sub


Public Sub REPORTE()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPosStocksCorte.xlt"
    oo.Visible = True
    oo.Run "REPORTE", varTipo, Vvalor, cCONNECT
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
    Vvalor = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)

If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub optLinea_Click()
    varTipo = "1"
End Sub

Private Sub optOP_Click()
    varTipo = "2"
End Sub
