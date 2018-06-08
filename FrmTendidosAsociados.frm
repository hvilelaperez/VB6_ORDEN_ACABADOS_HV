VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmTendidosAsociados 
   Caption         =   "Tendidos Asociados"
   ClientHeight    =   4995
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5865
   LinkTopic       =   "Form1"
   ScaleHeight     =   4995
   ScaleWidth      =   5865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4395
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   5805
      Begin GridEX20.GridEX gexLista 
         Height          =   3930
         Left            =   120
         TabIndex        =   2
         Top             =   285
         Width           =   5520
         _ExtentX        =   9737
         _ExtentY        =   6932
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmTendidosAsociados.frx":0000
         Column(2)       =   "FrmTendidosAsociados.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmTendidosAsociados.frx":016C
         FormatStyle(2)  =   "FrmTendidosAsociados.frx":02A4
         FormatStyle(3)  =   "FrmTendidosAsociados.frx":0354
         FormatStyle(4)  =   "FrmTendidosAsociados.frx":0408
         FormatStyle(5)  =   "FrmTendidosAsociados.frx":04E0
         FormatStyle(6)  =   "FrmTendidosAsociados.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmTendidosAsociados.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   0
      Top             =   4440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ELIMINAR~True~True~&Eliminar~0~0~1~~0~False~False~&Eliminar~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmTendidosAsociados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sFabrica As String
Public sCod_OrdPro  As String
Public sNum_SecOrd As String
Public sCo_Cod_OrdPro As String
Dim strSQL As String

Sub ELIMINAR()
Dim mensaje  As Variant
On Error GoTo ErrElimina

mensaje = MsgBox("¿Está seguro de eliminar?", vbYesNo)
If mensaje = vbYes Then
   strSQL = "UP_ADD_CF_ORDPRO_TENDIDOS 'D','" & Me.sFabrica & "','" & sCod_OrdPro & "','" & sNum_SecOrd & "','" & gexLista.Value(gexLista.Columns("co_codordpro").Index) & "','" & gexLista.Value(gexLista.Columns("Tend").Index) & "'"
   ExecuteCommandSQL cCONNECT, strSQL
End If
CARGA_GRID

Exit Sub
ErrElimina:
ErrorHandler err, "ELIMINA_TENDIDO"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ELIMINAR"
    If gexLista.RowCount = 0 Then Exit Sub
    Call ELIMINAR
Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
On Error GoTo errox
Dim ssql As String

ssql = "SM_MUESTRA_TENDIDOS_ORDCONFEC_NUEVO '$','$','$'"
ssql = VBsprintf(ssql, sFabrica, sCod_OrdPro, sNum_SecOrd)
gexLista.ClearFields

Set gexLista.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

gexLista.ContinuousScroll = True

gexLista.Columns("Tend").Visible = False
gexLista.Columns("Present").Width = 915
gexLista.Columns("#Capas").Width = 800
gexLista.Columns("Ord").Width = 480
gexLista.Columns("CO_CODORDPRO").Width = 800
gexLista.Columns("CO_CODORDPRO").Caption = "Ord. Corte"
gexLista.Columns("Componente").Width = 2300
gexLista.Columns("Tela").Width = 1000
gexLista.Columns("Cod_Present").Visible = False
gexLista.Columns("Present").Visible = False
gexLista.Columns("Key").Visible = False

'Set rsGrid2 = gexLista.ADORecordset
    Exit Sub
errox:
    errores err.Number
End Sub
