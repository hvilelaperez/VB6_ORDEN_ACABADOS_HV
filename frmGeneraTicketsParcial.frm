VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmGeneraTicketsParcial 
   Caption         =   "Generación Parcial de Tickets"
   ClientHeight    =   8100
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11685
   Icon            =   "frmGeneraTicketsParcial.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   11685
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Paquetes                                                                                 Paquetes a Generar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3540
      Left            =   30
      TabIndex        =   2
      Top             =   4530
      Width           =   10515
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   5040
         TabIndex        =   7
         Top             =   990
         Width           =   480
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   5040
         TabIndex        =   6
         Top             =   1455
         Width           =   480
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   5040
         TabIndex        =   5
         Top             =   1920
         Width           =   480
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   5040
         TabIndex        =   4
         Top             =   2385
         Width           =   480
      End
      Begin GridEX20.GridEX GridEX2 
         Height          =   3240
         Left            =   120
         TabIndex        =   3
         Top             =   195
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   5715
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmGeneraTicketsParcial.frx":0442
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmGeneraTicketsParcial.frx":075C
         Column(2)       =   "frmGeneraTicketsParcial.frx":0824
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmGeneraTicketsParcial.frx":08C8
         FormatStyle(2)  =   "frmGeneraTicketsParcial.frx":0A00
         FormatStyle(3)  =   "frmGeneraTicketsParcial.frx":0AB0
         FormatStyle(4)  =   "frmGeneraTicketsParcial.frx":0B64
         FormatStyle(5)  =   "frmGeneraTicketsParcial.frx":0C3C
         FormatStyle(6)  =   "frmGeneraTicketsParcial.frx":0CF4
         ImageCount      =   1
         ImagePicture(1) =   "frmGeneraTicketsParcial.frx":0DD4
         PrinterProperties=   "frmGeneraTicketsParcial.frx":10EE
      End
      Begin GridEX20.GridEX GridEX4 
         Height          =   3240
         Left            =   5565
         TabIndex        =   14
         Top             =   225
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   5715
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmGeneraTicketsParcial.frx":12C6
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmGeneraTicketsParcial.frx":15E0
         Column(2)       =   "frmGeneraTicketsParcial.frx":16A8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmGeneraTicketsParcial.frx":174C
         FormatStyle(2)  =   "frmGeneraTicketsParcial.frx":1884
         FormatStyle(3)  =   "frmGeneraTicketsParcial.frx":1934
         FormatStyle(4)  =   "frmGeneraTicketsParcial.frx":19E8
         FormatStyle(5)  =   "frmGeneraTicketsParcial.frx":1AC0
         FormatStyle(6)  =   "frmGeneraTicketsParcial.frx":1B78
         ImageCount      =   1
         ImagePicture(1) =   "frmGeneraTicketsParcial.frx":1C58
         PrinterProperties=   "frmGeneraTicketsParcial.frx":1F72
      End
   End
   Begin VB.Frame fraOperaciones 
      Caption         =   "Operaciones                                                                            Operaciones a Generar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4485
      Left            =   30
      TabIndex        =   0
      Top             =   15
      Width           =   10485
      Begin VB.CommandButton cmdAddAllOpe 
         Caption         =   ">>"
         Height          =   480
         Left            =   5040
         TabIndex        =   11
         Top             =   1725
         Width           =   435
      End
      Begin VB.CommandButton cmdAddOpe 
         Caption         =   ">"
         Height          =   480
         Left            =   5040
         TabIndex        =   10
         Top             =   2190
         Width           =   435
      End
      Begin VB.CommandButton cmdDelOpe 
         Caption         =   "<"
         Height          =   480
         Left            =   5055
         TabIndex        =   9
         Top             =   2655
         Width           =   435
      End
      Begin VB.CommandButton cmdDelAllOpe 
         Caption         =   "<<"
         Height          =   480
         Left            =   5040
         TabIndex        =   8
         Top             =   3120
         Width           =   435
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4200
         Left            =   120
         TabIndex        =   1
         Top             =   195
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   7408
         Version         =   "2.0"
         HoldSortSettings=   -1  'True
         DefaultGroupMode=   1
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   2
         ImagePicture1   =   "frmGeneraTicketsParcial.frx":214A
         ImagePicture2   =   "frmGeneraTicketsParcial.frx":2464
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmGeneraTicketsParcial.frx":277E
         Column(2)       =   "frmGeneraTicketsParcial.frx":2846
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmGeneraTicketsParcial.frx":28EA
         FormatStyle(2)  =   "frmGeneraTicketsParcial.frx":2A22
         FormatStyle(3)  =   "frmGeneraTicketsParcial.frx":2AD2
         FormatStyle(4)  =   "frmGeneraTicketsParcial.frx":2B86
         FormatStyle(5)  =   "frmGeneraTicketsParcial.frx":2C5E
         FormatStyle(6)  =   "frmGeneraTicketsParcial.frx":2D16
         FormatStyle(7)  =   "frmGeneraTicketsParcial.frx":2DF6
         FormatStyle(8)  =   "frmGeneraTicketsParcial.frx":2EA2
         ImageCount      =   2
         ImagePicture(1) =   "frmGeneraTicketsParcial.frx":2F52
         ImagePicture(2) =   "frmGeneraTicketsParcial.frx":326C
         PrinterProperties=   "frmGeneraTicketsParcial.frx":3586
      End
      Begin GridEX20.GridEX GridEX3 
         Height          =   4200
         Left            =   5535
         TabIndex        =   13
         Top             =   195
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   7408
         Version         =   "2.0"
         HoldSortSettings=   -1  'True
         DefaultGroupMode=   1
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   2
         ImagePicture1   =   "frmGeneraTicketsParcial.frx":375E
         ImagePicture2   =   "frmGeneraTicketsParcial.frx":3A78
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmGeneraTicketsParcial.frx":3D92
         Column(2)       =   "frmGeneraTicketsParcial.frx":3E5A
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmGeneraTicketsParcial.frx":3EFE
         FormatStyle(2)  =   "frmGeneraTicketsParcial.frx":4036
         FormatStyle(3)  =   "frmGeneraTicketsParcial.frx":40E6
         FormatStyle(4)  =   "frmGeneraTicketsParcial.frx":419A
         FormatStyle(5)  =   "frmGeneraTicketsParcial.frx":4272
         FormatStyle(6)  =   "frmGeneraTicketsParcial.frx":432A
         FormatStyle(7)  =   "frmGeneraTicketsParcial.frx":440A
         FormatStyle(8)  =   "frmGeneraTicketsParcial.frx":44B6
         ImageCount      =   2
         ImagePicture(1) =   "frmGeneraTicketsParcial.frx":4566
         ImagePicture(2) =   "frmGeneraTicketsParcial.frx":4880
         PrinterProperties=   "frmGeneraTicketsParcial.frx":4B9A
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1110
      Left            =   10485
      TabIndex        =   12
      Top             =   90
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"frmGeneraTicketsParcial.frx":4D72
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmGeneraTicketsParcial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sNUm_SecOrd As String
Public rsGridOperaciones As ADODB.Recordset

Dim rsGridDisponiblesPaq As ADODB.Recordset
Dim rsGridSeleccionadosPaq As ADODB.Recordset

Public Sub BUSCAR()

End Sub

Public Sub CargarOperaciones()

Dim ssql As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Dim fmtCon As JSFmtCondition
Dim c As JSColumn
Dim vl As JSValueList
Dim rsGridCopia As ADODB.Recordset
Dim oData As Object

ssql = "SM_MUESTRA_OPERACIONES_A_IMPRIMIR  '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

GridEX1.ClearFields
  
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Columns("BLOQUE").Visible = False
GridEX1.Columns("Bloque").Width = 1500
GridEX1.Columns("Nombre Bloque").Width = 0
GridEX1.Columns("Secuencia").Width = 495
GridEX1.Columns("Cod Operación").Width = 735
GridEX1.Columns("Variante").Width = 195
GridEX1.Columns("Nombre Operación").Width = 3000
GridEX1.Columns("Nombre Variante").Width = 2505
GridEX1.Columns("Tiempo Estandard").Width = 1005
GridEX1.Columns("Key").Visible = False

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("NOMBRE BLOQUE").Index, jgexSortAscending)

GridEX1.SortKeys.Clear
GridEX1.SortKeys.Add GridEX1.Columns("Secuencia").Index, jgexSortAscending


GridEX1.BackColorRowGroup = &H80000005

GridEX1.DefaultGroupMode = jgexDGMCollapsed
GridEX1.CollapseAll

GridEX1.FrozenColumns = 3

GridEX1.ContinuousScroll = True
  
ssql = "SM_MUESTRA_OPERACIONES_A_IMPRIMIR  '$','$','$'"
ssql = VBsprintf(ssql, "", "", "")

GridEX3.ClearFields
  
Set GridEX3.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridOperaciones = GridEX3.ADORecordset
RefrescaGridOperaciones

GridEX3.SortKeys.Clear
GridEX3.SortKeys.Add GridEX3.Columns("Secuencia").Index, jgexSortAscending

End Sub


Public Sub CargarPaquetes()
Dim ssql As String
Dim vBookmark As Variant

ssql = "SM_MUESTRA_PAQUETES_A_IMPRIMIR   '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

vBookmark = GridEX2.Row
GridEX2.ClearFields


Set GridEX2.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridDisponiblesPaq = GridEX2.ADORecordset
RefrescaGridPaq GridEX2, rsGridDisponiblesPaq

GridEX2.Columns("Cod_Present").Visible = False
GridEX2.Columns("Paquete").Width = 405
GridEX2.Columns("Cod_Present").Width = 400
GridEX2.Columns("Presentación").Width = 2000
GridEX2.Columns("Talla").Width = 1310
GridEX2.Columns("Prendas").Width = 795
GridEX2.Columns("Mermas").Width = 795
GridEX2.Columns("Desde").Width = 630
GridEX2.Columns("Hasta").Width = 675
GridEX2.Row = vBookmark
GridEX2.ContinuousScroll = True


ssql = "SM_MUESTRA_PAQUETES_A_IMPRIMIR   '$','$','$'"
ssql = VBsprintf(ssql, "", "", "")

GridEX4.ClearFields
  
Set GridEX4.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridSeleccionadosPaq = GridEX4.ADORecordset
RefrescaGridPaq GridEX4, rsGridSeleccionadosPaq


'Set rsGridDisponiblesPaq = GridEXDispon.ADORecordset
'RefrescaGrid GridEXDispon, rsGridDisponibles

'GridEX2.Columns("Nro Autorización").ColumnType = jgexIconAndText
'GridEX2.Columns("Nro Autorización").HeaderIcon = 2
'GridEX2.Columns("Nro Autorización").DefaultIcon = 2


End Sub


Private Sub cmdAddAllOpe_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sBloque As String

If Not GridEX1.IsGroupItem(GridEX1.Row) Then
    iRowSave = GridEX1.Row
    sBloque = GridEX1.Value(GridEX1.Columns("Bloque").Index)
    
    If GridEX1.RowCount > 0 Then
        GridEX1.Row = 1
    End If
    
    GridEX1.Find GridEX1.Columns("Bloque").Index, jgexEqual, sBloque
    iRowactual = GridEX1.Row
    
    Do While sBloque = GridEX1.Value(GridEX1.Columns("Bloque").Index)
        iRowSave2 = GridEX1.Row
        cmdAddOpe_Click
        GridEX1.Row = iRowSave2
        iRowactual = iRowactual + 1
        If GridEX1.Row = GridEX1.RowCount Then
            Exit Sub
        End If
        GridEX1.Row = iRowactual
    Loop
    GridEX1.Row = iRowSave
End If
End Sub

Private Sub cmdAddOpe_Click()
    
    If Not GridEX1.IsGroupItem(GridEX1.Row) Then
        
        
        If Not GridEX3.Find(GridEX3.Columns("Key").Index, jgexEqual, GridEX1.Value(GridEX1.Columns("Key").Index)) Then
            
            Set GridEX3.ADORecordset = Nothing
            rsGridOperaciones.AddNew
            rsGridOperaciones("Bloque").Value = GridEX1.Value(GridEX1.Columns("Bloque").Index)
            rsGridOperaciones("Nombre Bloque").Value = GridEX1.Value(GridEX1.Columns("Nombre Bloque").Index)
            rsGridOperaciones("Secuencia").Value = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
            rsGridOperaciones("Cod Operación").Value = GridEX1.Value(GridEX1.Columns("Cod Operación").Index)
            rsGridOperaciones("Variante").Value = GridEX1.Value(GridEX1.Columns("Variante").Index)
            rsGridOperaciones("Nombre Operación").Value = GridEX1.Value(GridEX1.Columns("Nombre Operación").Index)
            rsGridOperaciones("Nombre Variante").Value = GridEX1.Value(GridEX1.Columns("Nombre Variante").Index)
            rsGridOperaciones("Tiempo Estandard").Value = GridEX1.Value(GridEX1.Columns("Tiempo Estandard").Index)
            rsGridOperaciones("Key").Value = GridEX1.Value(GridEX1.Columns("Key").Index)
            Set GridEX3.ADORecordset = rsGridOperaciones
                
            RefrescaGridOperaciones
        End If
    End If
End Sub

Private Sub cmdDelAllOpe_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sBloque As String

If Not GridEX3.IsGroupItem(GridEX3.Row) Then
    iRowSave = GridEX3.Row
    sBloque = GridEX3.Value(GridEX3.Columns("Bloque").Index)
    
    If GridEX3.RowCount > 0 Then
        GridEX3.Row = 1
    End If
    GridEX3.Find GridEX3.Columns("Bloque").Index, jgexEqual, sBloque
    iRowactual = GridEX3.Row
    
    Do While sBloque = GridEX3.Value(GridEX3.Columns("Bloque").Index)
        iRowSave2 = GridEX3.Row
        cmdDelOpe_Click
        GridEX3.Row = iRowSave2
        If GridEX3.RowCount > 0 Then
            GridEX3.Row = 1
            GridEX3.Find GridEX3.Columns("Bloque").Index, jgexEqual, sBloque
            iRowactual = GridEX3.Row
        End If
                
        If GridEX3.RowCount = 0 Then
            GridEX3.Row = iRowSave
            Exit Sub
        End If
        GridEX3.Row = iRowactual
    Loop
    GridEX3.Row = iRowSave
End If
End Sub

Private Sub cmdDelOpe_Click()
    If GridEX3.RowCount > 0 Then
        Set GridEX3.ADORecordset = Nothing
        rsGridOperaciones.Delete
        RefrescaGridOperaciones
    End If
End Sub




 

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

    Select Case ActionName
    Case "GENERAR"
        GenerarTicketsPArcial
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub

Private Sub GridEX2_DblClick()
    Dim i As Integer
    For i = 1 To GridEX2.Columns.Count
        Debug.Print GridEX2.Name & ".Columns(" & Chr(34) & GridEX2.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX2.Columns(i).Width)
    Next
End Sub



Private Sub GridEX3_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub gridex3_DblClick()
    Dim i As Integer
    For i = 1 To GridEX3.Columns.Count
        Debug.Print GridEX3.Name & ".Columns(" & Chr(34) & GridEX3.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX3.Columns(i).Width)
    Next
End Sub



Private Sub gridex4_DblClick()
    Dim i As Integer
    For i = 1 To GridEX4.Columns.Count
        Debug.Print GridEX4.Name & ".Columns(" & Chr(34) & GridEX4.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX4.Columns(i).Width)
    Next
End Sub



Private Sub GenerarTicketsPArcial()
On Error GoTo errores
Dim ssql As String
Dim sBloques As String, sOperaciones As String, sPaquetes As String
Dim i As Long

sBloques = ""
sOperaciones = ""
sPaquetes = ""
For i = 1 To GridEX3.RowCount
    GridEX3.Row = i
    If Not GridEX3.IsGroupItem(GridEX3.Row) Then
        sOperaciones = sOperaciones & GridEX3.Value(GridEX3.Columns("BLOQUE").Index) & GridEX3.Value(GridEX3.Columns("Secuencia").Index)
        If i <> GridEX3.RowCount Then
            sOperaciones = sOperaciones & ","
        End If
    End If
Next

For i = 1 To GridEX4.RowCount
    GridEX4.Row = i
    sPaquetes = sPaquetes & GridEX4.Value(GridEX4.Columns("Paquete").Index)
    If i <> GridEX4.RowCount Then
        sPaquetes = sPaquetes & ","
    End If
Next


ssql = "UP_GENERA_ARCHIVO_TICKETS_TOTAL '$' , '$' , '$' ,'$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, _
                        sCod_OrdPro, _
                        sNUm_SecOrd, sOperaciones, sPaquetes)
ExecuteCommandSQL cCONNECT, ssql
    

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Exit Sub

errores:
    errores err.Number

End Sub




Private Sub RefrescaGridOperaciones()
    Dim oGroup As JSGroup
    
    If GridEX3.Groups.Count > 0 Then
        GridEX3.Groups.Remove GridEX3.Groups.Count
        GridEX3.Refresh
    End If
    Set GridEX3.ADORecordset = rsGridOperaciones
    Set oGroup = GridEX3.Groups.Add(GridEX3.Columns("NOMBRE BLOQUE").Index, jgexSortAscending)
    GridEX3.DefaultGroupMode = jgexDGMExpanded
    GridEX3.ExpandAll
    
    GridEX3.Columns("KEY").Visible = False
    GridEX3.Columns("BLOQUE").Visible = False
    GridEX3.Columns("Bloque").Width = 1500
    GridEX3.Columns("Nombre Bloque").Width = 0
    GridEX3.Columns("Secuencia").Width = 495
    GridEX3.Columns("Cod Operación").Width = 735
    GridEX3.Columns("Variante").Width = 195
    GridEX3.Columns("Nombre Operación").Width = 3000
    GridEX3.Columns("Nombre Variante").Width = 2505
    GridEX3.Columns("Tiempo Estandard").Width = 1005
    GridEX3.FrozenColumns = 3
    GridEX3.ContinuousScroll = True
    GridEX3.RefreshGroups
    GridEX3.Refresh
End Sub


Private Sub RefrescaGridPaq(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    Set GridEx.ADORecordset = rsGrid
    GridEx.Refresh
    
    GridEx.Columns("Cod_Present").Visible = False
    GridEx.Columns("Paquete").Width = 405
    GridEx.Columns("Cod_Present").Width = 400
    GridEx.Columns("Presentación").Width = 2000
    GridEx.Columns("Talla").Width = 1310
    GridEx.Columns("Prendas").Width = 795
    GridEx.Columns("Mermas").Width = 795
    GridEx.Columns("Desde").Width = 630
    GridEx.Columns("Hasta").Width = 675
    GridEx.Columns("Key").Width = 0
    
    
    GridEx.ContinuousScroll = True
    GridEx.FrozenColumns = 3
        
    GridEx.Refresh
End Sub



Private Sub cmdAddAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String

    iRowSave = GridEX2.Row

    If GridEX2.RowCount > 0 Then
        GridEX2.Row = 1
    End If

    iRowactual = GridEX2.Row

    Do While True
        GridEX2.Row = 1
        cmdAddpaq_Click
        If GridEX2.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEX2.Row = iRowSave
End Sub

Private Sub cmdAddpaq_Click()
    GridEX_To_GridEXPaq GridEX2, GridEX4, rsGridDisponiblesPaq, rsGridSeleccionadosPaq
End Sub

Private Sub GridEX_To_GridEXPaq(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, ByRef rsGridOrg As ADODB.Recordset, ByRef rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("Key").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("Key").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                                       
            rsGridDst("Cod_Present").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Present").Index)
            rsGridDst("Paquete").Value = GridexOrg.Value(GridexOrg.Columns("Paquete").Index)
            rsGridDst("Cod_Present").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Present").Index)
            rsGridDst("Presentación").Value = GridexOrg.Value(GridexOrg.Columns("Presentación").Index)
            rsGridDst("Talla").Value = GridexOrg.Value(GridexOrg.Columns("Talla").Index)
            rsGridDst("Prendas").Value = GridexOrg.Value(GridexOrg.Columns("Prendas").Index)
            rsGridDst("Mermas").Value = GridexOrg.Value(GridexOrg.Columns("Mermas").Index)
            rsGridDst("Desde").Value = GridexOrg.Value(GridexOrg.Columns("Desde").Index)
            rsGridDst("Hasta").Value = GridexOrg.Value(GridexOrg.Columns("Hasta").Index)
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
 
            Set GridexDst.ADORecordset = rsGridDst
            
            RefrescaGridPaq GridexDst, rsGridDst
            
            If GridexOrg.RowCount > 0 Then
                
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGridPaq GridexOrg, rsGridOrg
            End If
            

        Else
            If GridexOrg.RowCount > 0 Then
                If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                    rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
                End If
            
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGridPaq GridexOrg, rsGridOrg
            End If
        
        End If
    End If
End Sub

Private Sub cmdDelAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTend As String

iRowSave = GridEX4.Row
sTend = GridEX4.Value(GridEX4.Columns("key").Index)

If GridEX4.RowCount > 0 Then
    GridEX4.Row = 1
End If

iRowactual = GridEX4.Row

Do While True
    GridEX4.Row = 1
    cmdDelpaq_Click
    If GridEX4.RowCount > 0 Then
        GridEX4.Row = 1
        iRowactual = GridEX4.Row
    End If

    If GridEX4.RowCount = 0 Then
        GridEX4.Row = iRowSave
        Exit Sub
    End If
Loop
GridEX4.Row = iRowSave

End Sub

Private Sub cmdDelpaq_Click()
    GridEX_To_GridEXPaq GridEX4, GridEX2, GridEX4.ADORecordset, GridEX2.ADORecordset
End Sub

