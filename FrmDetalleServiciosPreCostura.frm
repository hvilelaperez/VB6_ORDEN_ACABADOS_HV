VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmDetalleServiciosPreCostura 
   Caption         =   "Detalle Servicios  Pre - Costura"
   ClientHeight    =   5760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5550
   LinkTopic       =   "Form1"
   ScaleHeight     =   5760
   ScaleWidth      =   5550
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1320
      TabIndex        =   2
      Top             =   5160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmDetalleServiciosPreCostura.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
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
      Height          =   5115
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5490
      Begin GridEX20.GridEX gexLista 
         Height          =   4665
         Left            =   180
         TabIndex        =   1
         Top             =   285
         Width           =   5160
         _ExtentX        =   9102
         _ExtentY        =   8229
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmDetalleServiciosPreCostura.frx":0088
         Column(2)       =   "FrmDetalleServiciosPreCostura.frx":0150
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmDetalleServiciosPreCostura.frx":01F4
         FormatStyle(2)  =   "FrmDetalleServiciosPreCostura.frx":032C
         FormatStyle(3)  =   "FrmDetalleServiciosPreCostura.frx":03DC
         FormatStyle(4)  =   "FrmDetalleServiciosPreCostura.frx":0490
         FormatStyle(5)  =   "FrmDetalleServiciosPreCostura.frx":0568
         FormatStyle(6)  =   "FrmDetalleServiciosPreCostura.frx":0620
         ImageCount      =   0
         PrinterProperties=   "FrmDetalleServiciosPreCostura.frx":0700
      End
   End
End
Attribute VB_Name = "FrmDetalleServiciosPreCostura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim sCodAlmacen As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varCod_Comb As String
Public sCodPresent As String

Public varCod_Item As String

Sub CARGA_GRID()
    strSQL = "EXEC SM_MUESTRA_CF_ALMACEN_PIEZAS '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "','" & Me.varCod_Item & "'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    'SetGeneralGridEX gexLista, 0, 1
End Sub

Private Sub Form_Load()
sCodAlmacen = DevuelveCampo("SELECT COD_ALMACEN FROM CF_ALMACEN WHERE FLG_PRECOSTURA='*'", cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "REPOSICIONES"
    Load FrmReposicionClave
    FrmReposicionClave.Show 1
    If FrmReposicionClave.vOk = False Then Exit Sub
    Set FrmReposicionClave = Nothing
    
    Call REPOSICION
Case "SALIR"
    Unload Me
End Select
End Sub

Sub REPOSICION()
Dim Con As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim iReg As Integer
On Error GoTo Salvar_DatosErr
    
Con.ConnectionString = cCONNECT
Con.Open
    
'Con.BeginTrans

For iReg = 1 To gexLista.RowCount
    gexLista.Row = iReg
    If VALIDA = True Then
        If CDbl(gexLista.Value(gexLista.Columns("Num_Reposicion").Index)) > 0 Then
            strSQL = "EXEC UP_MAN_CF_ALMACEN_PIEZAS '" & _
                sCodAlmacen & "','" & _
                varCod_Fabrica & "','" & _
                varCod_OrdPro & "','" & _
                varNum_SecOrd & "','" & _
                sCodPresent & "','" & _
                gexLista.Value(gexLista.Columns("COD_TALLA").Index) & "','" & _
                Me.varCod_Item & "','" & Me.varCod_Comb & "'," & _
                gexLista.Value(gexLista.Columns("Num_Reposicion").Index) & ",0,0,0,0,'',NULL"
            
            Con.Execute strSQL
            'Con.CommitTrans
       End If
    End If
Next
mensaje kMESSAGE_INF_DATA_SAVE
Unload Me
Exit Sub
Salvar_DatosErr:
    'Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "REPOSICION"
End Sub

Private Sub gexLista_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If gexLista.Columns("Num_Reposicion").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub

Function VALIDA() As Boolean
'If CDbl(gexLista.Value(gexLista.Columns("Num_Reposicion").Index)) > CDbl(gexLista.Value(gexLista.Columns("Num_disponibles").Index)) Then
'    MsgBox "Num. Reposicion no puede ser mayor a Num. Disponible", vbInformation
'    VALIDA = False
'    Exit Function
'End If
If CDbl(gexLista.Value(gexLista.Columns("Num_Reposicion").Index)) < 0 Then
    MsgBox "Num. Reposicion no puede ser menor a 0", vbInformation
    VALIDA = False
    Exit Function
End If
VALIDA = True
End Function
