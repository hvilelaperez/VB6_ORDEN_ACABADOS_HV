VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmTXTTicketsLeidos 
   Caption         =   "Seleccionar Bolsas de Tickets Leidos para Subir al Sistema"
   ClientHeight    =   7020
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7635
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   7635
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSubiralSistema 
      Caption         =   "Subiendo Tickets al Sistema"
      Height          =   615
      Left            =   2640
      TabIndex        =   2
      Top             =   3480
      Visible         =   0   'False
      Width           =   2565
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   7500
      _ExtentX        =   13229
      _ExtentY        =   10901
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HideSelection   =   2
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmTXTTicketsLeidos.frx":0000
      DataMode        =   99
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmTXTTicketsLeidos.frx":031A
      Column(2)       =   "frmTXTTicketsLeidos.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmTXTTicketsLeidos.frx":0486
      FormatStyle(2)  =   "frmTXTTicketsLeidos.frx":05BE
      FormatStyle(3)  =   "frmTXTTicketsLeidos.frx":066E
      FormatStyle(4)  =   "frmTXTTicketsLeidos.frx":0722
      FormatStyle(5)  =   "frmTXTTicketsLeidos.frx":07FA
      FormatStyle(6)  =   "frmTXTTicketsLeidos.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmTXTTicketsLeidos.frx":0992
      PrinterProperties=   "frmTXTTicketsLeidos.frx":0CAC
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5100
      TabIndex        =   1
      Top             =   6330
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTXTTicketsLeidos.frx":0E84
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmTXTTicketsLeidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mavarData() As Variant
Dim mRowCount As Long
Dim sruta As String
Public oParent As Object


Private Sub Form_Load()
Dim colTemp As JSColumn
Dim afiles As Variant

    
    GridEX1.Columns.Clear
    
    Set colTemp = GridEX1.Columns.Add("Fecha", , , "Fecha")
    colTemp.Width = 3000
    colTemp.SortType = jgexSortTypeDateTime
    
    Set colTemp = GridEX1.Columns.Add("Nombre Bolsa", jgexText, jgexEditTextBox, "Nombre")
    colTemp.Width = 3000
    Set colTemp = GridEX1.Columns.Add("Seleccionado", jgexCheckBox, jgexEditCheckBox, "Sel.")
    colTemp.Width = 600
    
    GridEX1.SortKeys.Add 1, jgexSortDescending
    
    'don't worry if the grid is sorted or if the column positions are changed by the user
    
    sruta = RTrim(DevuelveCampo("SELECT Ruta_ticket FROM TG_CONTROL", cConnect))
    sruta = Mid(sruta, 1, Len(sruta) - Len("TICKET.TXT"))
    
    afiles = Dir(RTrim(sruta) & "*.txt")
    
    mRowCount = 0
    Do While afiles > ""
        If UCase(Mid(afiles, 1, 5)) <> "COPIA" Then
            mRowCount = mRowCount + 1
            ReDim Preserve mavarData(1 To 3, 1 To mRowCount)
            
            'set values in the last row in the array
            mavarData(1, mRowCount) = FileDateTime(sruta & afiles)
            mavarData(2, mRowCount) = afiles
            mavarData(3, mRowCount) = 0
            
            'Now adjust the ItemCount
            GridEX1.ItemCount = mRowCount
        End If
        afiles = Dir
    Loop
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SUBIR"
            SubirBolsasLeidas
            
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
    If mRowCount > 0 Then
        Values(1) = mavarData(1, RowIndex)
        Values(2) = mavarData(2, RowIndex)
        Values(3) = mavarData(3, RowIndex)
    End If
End Sub




Private Sub GridEX1_AfterUpdate()

    If GridEX1.Row = -1 Then
        GridEX1.Rebind
    End If
End Sub


Private Sub GridEX1_ColumnHeaderClick(ByVal Column As GridEX20.JSColumn)
Dim grTemp As JSGroup
Dim SortOrder As jgexSortOrderConstants
    'When clicking in a column header
    
    'If column is grouped
    If Column.IsGrouped Then
        'Find the group for this column
        For Each grTemp In GridEX1.Groups
            If grTemp.ColIndex = Column.Index Then
                Exit For
            End If
        Next
    Else
        SortOrder = Column.SortOrder
        'Clear SortKeys
        GridEX1.SortKeys.Clear
        'Add this new sortkey
        If SortOrder = jgexSortAscending Then
            'if the column was sorted in ascending order, sort the column in descending order
            GridEX1.SortKeys.Add Column.Index, jgexSortDescending
        Else
            'if was sorted in descending order or not sorted, sort the column in ascending order
            GridEX1.SortKeys.Add Column.Index, jgexSortAscending
        End If
    End If
    
End Sub



Private Sub GridEX1_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
    If mRowCount > 0 Then
        mavarData(1, RowIndex) = Values(1)
        mavarData(2, RowIndex) = Values(2)
        mavarData(3, RowIndex) = Values(3)
    End If
End Sub



Public Sub SubirBolsasLeidas()
Dim iRow As Long
Dim afiles As Variant
Dim sCommand As String

    If sruta <> "" Then
        afiles = Dir(RTrim(sruta) & "TICKET.txt")
        If afiles <> "" Then
            Aviso "Debe Subir informacion de Ticket.TXT bajado anteriormente", 1
            Exit Sub
        End If
        
        sCommand = "COPY "
        For iRow = 1 To GridEX1.RowCount
            GridEX1.Row = iRow
            If GridEX1.Value(GridEX1.Columns("NOMBRE").Index) <> "" And GridEX1.Value(GridEX1.Columns("Sel.").Index) = -1 Then
                sCommand = sCommand & sruta & GridEX1.Value(GridEX1.Columns("NOMBRE").Index) & " + "
            End If
        Next
        If sCommand <> "COPY " Then
            Me.cmdSubiralSistema.Caption = "Empezando Copia de Archivos"
            
            Me.cmdSubiralSistema.Visible = True
            Me.Refresh
            sCommand = Mid(sCommand, 1, Len(sCommand) - 3)
            sCommand = sCommand & " " & sruta & "TICKET.TXT"
            Me.cmdSubiralSistema.ToolTipText = sCommand
            EsperarShell sCommand
            
            Me.cmdSubiralSistema.Caption = "Copia Concluida...."
            Me.cmdSubiralSistema.Visible = True
            Me.Refresh
            
            Me.cmdSubiralSistema.Caption = "Subiendo Tickets al Sistema"
            Me.cmdSubiralSistema.Visible = True
            Me.Refresh
            
            oParent.SUBIR_TICKETS
            Me.cmdSubiralSistema.Caption = "Subida de Tickets OK al Sistema"
            Me.cmdSubiralSistema.Visible = True
            Me.Refresh
            
            Me.cmdSubiralSistema.Visible = False
            Unload Me
        Else
            Aviso "Información no válida", 1
        End If
    Else
        Aviso "error ", 1
    End If
End Sub

