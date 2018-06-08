VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmTicketsSinHabilitado 
   Caption         =   "Tickets sin Habilitado"
   ClientHeight    =   5610
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5205
   LinkTopic       =   "Form1"
   ScaleHeight     =   5610
   ScaleWidth      =   5205
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4815
      Left            =   90
      TabIndex        =   0
      Top             =   30
      Width           =   4980
      _ExtentX        =   8784
      _ExtentY        =   8493
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmTicketsSinHabilitado.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmTicketsSinHabilitado.frx":031A
      Column(2)       =   "frmTicketsSinHabilitado.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmTicketsSinHabilitado.frx":0486
      FormatStyle(2)  =   "frmTicketsSinHabilitado.frx":05BE
      FormatStyle(3)  =   "frmTicketsSinHabilitado.frx":066E
      FormatStyle(4)  =   "frmTicketsSinHabilitado.frx":0722
      FormatStyle(5)  =   "frmTicketsSinHabilitado.frx":07FA
      FormatStyle(6)  =   "frmTicketsSinHabilitado.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmTicketsSinHabilitado.frx":0992
      PrinterProperties=   "frmTicketsSinHabilitado.frx":0CAC
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2085
      TabIndex        =   1
      Top             =   4965
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Aceptar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmTicketsSinHabilitado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    BUSCAR
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            BUSCAR
            GridEX1.SetFocus
        Case "ACEPTAR"
            Unload Me
    End Select

End Sub

Public Function BUSCAR()
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant
Dim lRows As Long
ssql = "SM_MUESTRA_TICKETS_SIN_HABILITADO "

lRows = GridEX1.RowCount
vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cConnect)

If GridEX1.RowCount > lRows Then
    GridEX1.Row = GridEX1.RowCount
Else
    GridEX1.Row = vBookmark
End If


GridEX1.ContinuousScroll = True


Exit Function
errores:
    errores Err.Number
End Function


Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub

