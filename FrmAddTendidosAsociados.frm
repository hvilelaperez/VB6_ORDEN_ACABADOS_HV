VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmAddTendidosAsociados 
   Caption         =   "Adicionar Tendido"
   ClientHeight    =   4995
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   ScaleHeight     =   4995
   ScaleWidth      =   7905
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   2
      Top             =   4440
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
      TabIndex        =   0
      Top             =   0
      Width           =   7845
      Begin GridEX20.GridEX gexLista 
         Height          =   3930
         Left            =   120
         TabIndex        =   1
         Top             =   285
         Width           =   7560
         _ExtentX        =   13335
         _ExtentY        =   6932
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmAddTendidosAsociados.frx":0000
         Column(2)       =   "FrmAddTendidosAsociados.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmAddTendidosAsociados.frx":016C
         FormatStyle(2)  =   "FrmAddTendidosAsociados.frx":02A4
         FormatStyle(3)  =   "FrmAddTendidosAsociados.frx":0354
         FormatStyle(4)  =   "FrmAddTendidosAsociados.frx":0408
         FormatStyle(5)  =   "FrmAddTendidosAsociados.frx":04E0
         FormatStyle(6)  =   "FrmAddTendidosAsociados.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmAddTendidosAsociados.frx":0678
      End
   End
End
Attribute VB_Name = "FrmAddTendidosAsociados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public sCo_CodOrdPro As String
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sNum_SecOrd As String

Public vOK As Boolean

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call SALVAR_DATOS
    'CALL OTRO_SALVAR_DATOS
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub SALVAR_DATOS()
Dim i As Integer
On Error GoTo errSalvarDatos
For i = 1 To gexLista.RowCount
    gexLista.Row = i
    If gexLista.Value(gexLista.Columns("Sel.").Index) = -1 Then
        strSQL = "UP_ADD_CF_ORDPRO_TENDIDOS 'I','" & gexLista.Value(gexLista.Columns("cod_fabrica").Index) & "','" & gexLista.Value(gexLista.Columns("cod_ordpro").Index) & "','" & sNum_SecOrd & "','" & gexLista.Value(gexLista.Columns("co_codordpro").Index) & "','" & gexLista.Value(gexLista.Columns("tendido").Index) & "'"
        ExecuteCommandSQL cCONNECT, strSQL
    End If
Next
Unload Me
Exit Sub
errSalvarDatos:
    ErrorHandler err, "SALVAR_DATOS"
End Sub

Sub CARGA_GRID()
strSQL = "SM_MUESTRA_CO_ORDPRO_TENDIDOS '" & sCod_OrdPro & "'"
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

gexLista.Columns("SEL.").ColumnType = jgexCheckBox
gexLista.Columns("SEL.").EditType = jgexEditCheckBox
gexLista.Columns("SEL.").Width = 500

gexLista.Columns("cod_fabrica").Visible = False
gexLista.Columns("cod_present").Visible = False
gexLista.Columns("cod_calidad").Visible = False
gexLista.Columns("cod_Comb").Visible = False
gexLista.Columns("Num_capas_prog").Visible = False
gexLista.Columns("Num_capas_reales").Visible = False
'gexLista.Columns("cod_Tela").Visible = False
gexLista.Columns("Cod_Color").Visible = False
gexLista.Columns("cod_ordpro").Visible = False

gexLista.Columns("co_codordpro").Width = 830
gexLista.Columns("Tendido").Width = 680
'gexLista.Columns("Num_capas_prog").Width = 1300
'gexLista.Columns("Num_capas_reales").Width = 1300
'gexLista.Columns("cod_present").Width = 800
gexLista.Columns("cod_compest").Width = 900
gexLista.Columns("Cod_Color").Width = 850
'gexLista.Columns("cod_calidad").Width = 850
'gexLista.Columns("cod_Comb").Width = 850
gexLista.Columns("cod_Tela").Width = 1000
'gexLista.Columns("cod_ordpro").Width = 1000
gexLista.Columns("des_tela").Width = 3300

gexLista.Columns("co_codordpro").Caption = "Ord. Corte"
gexLista.Columns("cod_present").Caption = "Present."
gexLista.Columns("cod_compest").Caption = "Componen."
End Sub

Private Sub gexLista_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If gexLista.Columns("Sel.").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub

Private Sub gexLista_Click()
'Dim ColIndex As Long
'    'Dim oRowData As JSRowData
'    'Dim sGrupo As String
'    'Dim irow As Long
'    'Dim i As Long
'    'Dim sCaptionGroup As String
'
'    ColIndex = gexLista.Col
'
'    If gexLista.RowCount > 0 Then
'        If Not gexLista.IsGroupItem(gexLista.Row) Then
'            If UCase(gexLista.Columns(ColIndex).Key) = "SEL." Then
'                If gexLista.Value(ColIndex) = -1 Then
'                    gexLista.Value(gexLista.Columns("flg").Index) = 1
'                Else
'                    gexLista.Value(gexLista.Columns("flg").Index) = 0
'                End If
                SendKeys "{ENTER}"
'            End If
'        End If
'    End If
End Sub

Sub OTRO_SALVAR_DATOS()
On Error GoTo errSalvarDatos

strSQL = "UP_ADD_CF_ORDPRO_TENDIDOS 'I','" & gexLista.Value(gexLista.Columns("cod_fabrica").Index) & "','" & gexLista.Value(gexLista.Columns("cod_ordpro").Index) & "','" & sNum_SecOrd & "','" & gexLista.Value(gexLista.Columns("co_codordpro").Index) & "','" & gexLista.Value(gexLista.Columns("tendido").Index) & "'"
ExecuteCommandSQL cCONNECT, strSQL

Unload Me
Exit Sub
errSalvarDatos:
    ErrorHandler err, "SALVAR_DATOS"
End Sub
