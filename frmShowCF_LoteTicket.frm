VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowCF_LoteTicket 
   Caption         =   "Lote Tickets de Confección"
   ClientHeight    =   5655
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8280
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   8280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   840
      Left            =   75
      TabIndex        =   1
      Top             =   -15
      Width           =   8115
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   285
         Left            =   1005
         TabIndex        =   3
         Top             =   225
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   503
         _Version        =   393216
         Format          =   41222145
         CurrentDate     =   38230
      End
      Begin VB.OptionButton optFecha 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   150
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   2310
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   6720
         TabIndex        =   4
         Top             =   180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4635
      Left            =   75
      TabIndex        =   0
      Top             =   900
      Width           =   6660
      _ExtentX        =   11748
      _ExtentY        =   8176
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowCF_LoteTicket.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowCF_LoteTicket.frx":0352
      Column(2)       =   "frmShowCF_LoteTicket.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCF_LoteTicket.frx":04BE
      FormatStyle(2)  =   "frmShowCF_LoteTicket.frx":05F6
      FormatStyle(3)  =   "frmShowCF_LoteTicket.frx":06A6
      FormatStyle(4)  =   "frmShowCF_LoteTicket.frx":075A
      FormatStyle(5)  =   "frmShowCF_LoteTicket.frx":0832
      FormatStyle(6)  =   "frmShowCF_LoteTicket.frx":08EA
      FormatStyle(7)  =   "frmShowCF_LoteTicket.frx":09CA
      FormatStyle(8)  =   "frmShowCF_LoteTicket.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmShowCF_LoteTicket.frx":12CE
      PrinterProperties=   "frmShowCF_LoteTicket.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   3105
      Left            =   6795
      TabIndex        =   5
      Top             =   870
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   5477
      Custom          =   $"frmShowCF_LoteTicket.frx":17F8
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   450
      ControlSeparator=   75
   End
End
Attribute VB_Name = "frmShowCF_LoteTicket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sTituliAbrOP As String
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
    
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = sSeguridad
    
    dtpFecha.Value = Date
    
End Sub


Public Function BUSCAR() As Boolean
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant


ssql = "SM_LOTE_TICKET '$'"
ssql = VBsprintf(ssql, dtpFecha.Value)


vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.ContinuousScroll = True

GridEX1.Columns("FEC_LOTETICKET").Width = 1050
GridEX1.Columns("NUM_LOTE").Width = 675
GridEX1.Columns("FEC_CREACION").Width = 2025
GridEX1.Columns("FLG_STATUS").Width = 750
GridEX1.Columns("COD_OPERACION_COSTURA").Width = 795
GridEX1.Columns("COD_USUARIO").Width = 1500

GridEX1.Columns("FEC_LOTETICKET").Caption = "Fecha"
GridEX1.Columns("NUM_LOTE").Caption = "Lote"
GridEX1.Columns("FEC_CREACION").Caption = "F/Creación"
GridEX1.Columns("FLG_STATUS").Caption = "Estatus"
GridEX1.Columns("COD_OPERACION_COSTURA").Caption = "Operación"
GridEX1.Columns("COD_USUARIO").Caption = "Usuario Act"


GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function




Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    
    
    BUSCAR
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmLoteTicket
            Set frmLoteTicket.oParent = Me
            frmLoteTicket.sFec_LoteTicket = dtpFecha.Value
            frmLoteTicket.sNum_Lote = 0
            frmLoteTicket.sAccion = "I"
            frmLoteTicket.Show vbModal
            Set frmLoteTicket = Nothing
            
        Case "MODIFICAR"
            If Me.GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmLoteTicket
            Set frmLoteTicket.oParent = Me
            frmLoteTicket.sFec_LoteTicket = GridEX1.Value(GridEX1.Columns("Fec_LoteTicket").Index)
            frmLoteTicket.sNum_Lote = GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index)
            frmLoteTicket.sAccion = "U"
            frmLoteTicket.Show vbModal
            Set frmLoteTicket = Nothing
            
        Case "ELIMINAR"
            If Me.GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmLoteTicket
            Set frmLoteTicket.oParent = Me
            frmLoteTicket.sFec_LoteTicket = GridEX1.Value(GridEX1.Columns("Fec_LoteTicket").Index)
            frmLoteTicket.sNum_Lote = GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index)
            'BuscaCombo , GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index) , frmLoteTicket.cmbSector
            frmLoteTicket.cmbSector.Enabled = False
            frmLoteTicket.sAccion = "D"
            frmLoteTicket.Show vbModal
            Set frmLoteTicket = Nothing
            
        Case "VERTICKETS"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowCF_TicketsLeidos
            frmShowCF_TicketsLeidos.sFec_LoteTicket = GridEX1.Value(GridEX1.Columns("Fec_LoteTicket").Index)
            frmShowCF_TicketsLeidos.sNum_Lote = GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index)
            frmShowCF_TicketsLeidos.sOperacionCostura = GridEX1.Value(GridEX1.Columns("COD_OPERACION_COSTURA").Index) & " " & GridEX1.Value(GridEX1.Columns("DES_OPERACION_COSTURA").Index)
            frmShowCF_TicketsLeidos.BUSCAR
            frmShowCF_TicketsLeidos.Show vbModal
            
            Set frmShowCF_TicketsLeidos = Nothing
        Case "CAMBIARESTADO"
            If GridEX1.RowCount = 0 Then Exit Sub
            CambioEstado
        Case "IMPRIMIR"
            Imprimir
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub


Private Function CambioEstado()
On Error GoTo errx
Dim ssql As String
  
ssql = "UP_CF_LOTETICKET_CAMBIO_ESTADO '$' ,$ ,'$','$'"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Fec_LoteTicket").Index), _
       GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index), vusu, ComputerName())

ExecuteCommandSQL cCONNECT, ssql

BUSCAR

Exit Function
errx:
    errores err.Number
End Function


Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub

Private Sub Imprimir()
On Error GoTo Fin
    Dim oo As Object, vRutaLogo As Variant, sOpcion As String
    Dim sFec_LoteTicket As String
    Dim lNum_Lote  As Long
    Dim sOperacion  As String
    Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    If GridEX1.Value(GridEX1.Columns("flg_status").Index) <> "C" Then Exit Sub
    
    sFec_LoteTicket = GridEX1.Value(GridEX1.Columns("Fec_LoteTicket").Index)
    lNum_Lote = GridEX1.Value(GridEX1.Columns("NUM_LOTE").Index)

    sOperacion = GridEX1.Value(GridEX1.Columns("COD_OPERACION_COSTURA").Index) & " " & GridEX1.Value(GridEX1.Columns("DES_OPERACION_COSTURA").Index)
    
    
    Dim EsOpen As Integer
    
    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
    
        Set oo = CreateObject("excel.application")
        
        oo.Workbooks.Open vRuta & "\LecturaLoteTickets.XLT"
        
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", sFec_LoteTicket, lNum_Lote, sOperacion, cCONNECT, sEmpresa
    Else
        Set oo = CreateObject("ooBusiness.Calc")
        
        Set oo = PreparaOpenOffice("LecturaLoteTickets.ots", oo)
                
        oo.Run sFec_LoteTicket, lNum_Lote, sOperacion, sEmpresa, oConexOo, UsuOo, PswOo
            
    End If
    Screen.MousePointer = vbNormal
    
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    errores err.Number
End Sub
