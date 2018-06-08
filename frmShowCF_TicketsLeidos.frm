VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmShowCF_TicketsLeidos 
   Caption         =   "Tickets Leidos"
   ClientHeight    =   4665
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10005
   LinkTopic       =   "Form1"
   ScaleHeight     =   4665
   ScaleWidth      =   10005
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4635
      Left            =   15
      TabIndex        =   0
      Top             =   30
      Width           =   8310
      _ExtentX        =   14658
      _ExtentY        =   8176
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      ImageCount      =   1
      ImagePicture1   =   "frmShowCF_TicketsLeidos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowCF_TicketsLeidos.frx":0352
      Column(2)       =   "frmShowCF_TicketsLeidos.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCF_TicketsLeidos.frx":04BE
      FormatStyle(2)  =   "frmShowCF_TicketsLeidos.frx":05F6
      FormatStyle(3)  =   "frmShowCF_TicketsLeidos.frx":06A6
      FormatStyle(4)  =   "frmShowCF_TicketsLeidos.frx":075A
      FormatStyle(5)  =   "frmShowCF_TicketsLeidos.frx":0832
      FormatStyle(6)  =   "frmShowCF_TicketsLeidos.frx":08EA
      FormatStyle(7)  =   "frmShowCF_TicketsLeidos.frx":09CA
      FormatStyle(8)  =   "frmShowCF_TicketsLeidos.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmShowCF_TicketsLeidos.frx":12CE
      PrinterProperties=   "frmShowCF_TicketsLeidos.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   3195
      Left            =   8370
      TabIndex        =   1
      Top             =   60
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   5636
      Custom          =   $"frmShowCF_TicketsLeidos.frx":17F8
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1550
      ControlHeigth   =   520
      ControlSeparator=   10
   End
   Begin VB.Label lblTotPrendas 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   8370
      TabIndex        =   3
      Top             =   4170
      Width           =   1560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "TOTAL PRENDAS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   8370
      TabIndex        =   2
      Top             =   3900
      Width           =   1560
   End
End
Attribute VB_Name = "frmShowCF_TicketsLeidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sFec_LoteTicket  As String
Public sNum_Lote As Long
Public sOperacionCostura As String
Public varCod_Motivo_Ticket As String
Dim SSQL  As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "LEERTICKETS"
            Load frmLecturaTicketsBarra
            frmLecturaTicketsBarra.sFec_LoteTicket = sFec_LoteTicket
            frmLecturaTicketsBarra.sNum_Lote = sNum_Lote
            frmLecturaTicketsBarra.sAccion = "I"
            frmLecturaTicketsBarra.Caption = "Lectura de Tickets"
            Set frmLecturaTicketsBarra.oParent = Me
            frmLecturaTicketsBarra.Show vbModal
            Set frmLecturaTicketsBarra = Nothing
        Case "ELIMINARTICKET"
            Load frmLecturaTicketsBarra
            frmLecturaTicketsBarra.sFec_LoteTicket = sFec_LoteTicket
            frmLecturaTicketsBarra.sNum_Lote = sNum_Lote
            frmLecturaTicketsBarra.sAccion = "D"
            frmLecturaTicketsBarra.Caption = "Reversión de Lectura de Tickets"
            Set frmLecturaTicketsBarra.oParent = Me
            frmLecturaTicketsBarra.Show vbModal
            Set frmLecturaTicketsBarra = Nothing
        Case "LECTURAMANUAL"
            Load frmLeeTicketsEspecMasiva
            frmLeeTicketsEspecMasiva.dtpFec_Lectura.Value = sFec_LoteTicket
            frmLeeTicketsEspecMasiva.sNum_Lote = sNum_Lote
            frmLeeTicketsEspecMasiva.CargaOperaciones_Lote
            BuscaCombo sOperacionCostura, 1, frmLeeTicketsEspecMasiva.cmbSector
            
            frmLeeTicketsEspecMasiva.dtpFec_Lectura.Value = sFec_LoteTicket
            frmLeeTicketsEspecMasiva.cmbSector.Enabled = False
            frmLeeTicketsEspecMasiva.dtpFec_Lectura.Enabled = False
            
            frmLeeTicketsEspecMasiva.Show vbModal
            Set frmLeeTicketsEspecMasiva = Nothing
            BUSCAR
        Case "ELIMINACIONMANUAL"
            If MsgBox("Esta usted seguro de dar de Baja al Ticket seleccionado?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                If VALIDA_DATOS Then
                    Call Me.BAJAR_DATOS
                    BUSCAR
                End If
            End If
        Case "LECMANPAQPRENDAS"
             Dim frmLecManPaq As New frmLecturaManualPaquetesPrendas
             frmLecManPaq.sNum_Lote = sNum_Lote
            frmLecManPaq.CargaOperaciones_Lote
            BuscaCombo sOperacionCostura, 1, frmLecManPaq.cmbSector
             
             frmLecManPaq.Show 1
             Set frmLecManPaq = Nothing
             Call BUSCAR
        Case "SALIR"
            Unload Me
    End Select
End Sub


Public Function BUSCAR() As Boolean
On Error GoTo errores
Dim SSQL As String
Dim vBookmark As Variant
Dim colTemp As JSColumn


SSQL = "SM_CF_LOTETICKETS_MUESTRA_TICKETS '$', '$'"
SSQL = VBsprintf(SSQL, sFec_LoteTicket, sNum_Lote)


vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.ContinuousScroll = True

If GridEX1.RowCount > 0 Then
    lblTotPrendas.Caption = GridEX1.Value(GridEX1.Columns("TOTAL_PRENDAS").Index)
Else
    lblTotPrendas.Caption = "0"
End If
'GridEX1.Columns("Fec_LoteTicket").Width = 840
'GridEX1.Columns("Num_Lote").Width = 840

GridEX1.Columns("Cod_OrdPro").Width = 675
GridEX1.Columns("Num_SecOrd").Width = 435
GridEX1.Columns("Num_Paquete").Width = 420
GridEX1.Columns("Cod_BlqPre").Visible = False
GridEX1.Columns("Secuencia").Visible = False
GridEX1.Columns("Tip_Trabajador").Visible = False
GridEX1.Columns("Cod_Trabajador").Visible = False
GridEX1.Columns("Fec_Lectura").Visible = False
GridEX1.Columns("Num_Lectura_Trabajador").Visible = False
GridEX1.Columns("Flg_Status_Ticket").Visible = False
GridEX1.Columns("Num_Prendas_leidas").Width = 800
GridEX1.Columns("Num_Mermas").Width = 600
GridEX1.Columns("Usu_Alta").Width = 915
GridEX1.Columns("PC_Alta").Width = 1275
GridEX1.Columns("Fec_Alta").Width = 1500
GridEX1.Columns("systemuser").Width = 1500
GridEX1.Columns("Num_Lote").Visible = False
GridEX1.Columns("TOTAL_PRENDAS").Visible = False
GridEX1.Columns("CO_CODORDPRO").Visible = False
GridEX1.Columns("NUM_NUMERADO").Width = 600

GridEX1.Columns("Cod_OrdPro").Caption = "N/P"
GridEX1.Columns("Num_SecOrd").Caption = "Sec"
GridEX1.Columns("Num_Paquete").Caption = "Paq"
GridEX1.Columns("Cod_BlqPre").Caption = "Blq"
GridEX1.Columns("Secuencia").Caption = "SecBlq"
GridEX1.Columns("Tip_Trabajador").Caption = "Tip Trab"
GridEX1.Columns("Cod_Trabajador").Caption = "Trabajad"
GridEX1.Columns("Fec_Lectura").Caption = "Fecha"
GridEX1.Columns("Num_Lectura_Trabajador").Caption = "Lectura"
GridEX1.Columns("Flg_Status_Ticket").Caption = "Status"
GridEX1.Columns("Num_Prendas_leidas").Caption = "Prendas"
GridEX1.Columns("Num_Mermas").Caption = "Mermas"
GridEX1.Columns("Usu_Alta").Caption = "Usua Alta"
GridEX1.Columns("PC_Alta").Caption = "PC Alta"
GridEX1.Columns("Fec_Alta").Caption = "Fecha Alta"
GridEX1.Columns("systemuser").Caption = "Usuario Red"
GridEX1.Columns("Num_Lote").Caption = "Lote"
GridEX1.Columns("TOTAL_PRENDAS").Caption = "Tot Prendas"
GridEX1.Columns("CO_CODORDPRO").Caption = "O/Corte"
GridEX1.Columns("NUM_NUMERADO").Caption = "Numerado"

GridEX1.FrozenColumns = 2

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("NUM_PRENDAS_LEIDAS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("NUM_MERMAS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

Exit Function

errores:
    errores err.Number
End Function

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Cancel = True
End Sub


Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub


Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    Dim sFLAG As String
    
    
    sFLAG = Trim(GridEX1.Value(GridEX1.Columns("Num_SecOrd").Index))
    If Len(sFLAG) > 0 Then
        SSQL = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC '" & _
        GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Fec_Lectura").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_ordpro").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("num_secord").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Num_Paquete").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_blqpre").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("secuencia").Index) & "','0',''," & CStr(sNum_Lote)
    Else
        SSQL = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC_PRENDAS '" & _
        GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Fec_Lectura").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_ordpro").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_tarifado").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_variante_tarifado").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_present").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Num_Paquete").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_blqpre").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("secuencia").Index) & "','0',''," & CStr(sNum_Lote)
    End If
    varCod_Motivo_Ticket = DevuelveCampo(SSQL, cCONNECT)
       
    If Trim(varCod_Motivo_Ticket) <> "" Then
        VALIDA_DATOS = False
        SSQL = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
        MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(SSQL, cCONNECT)), vbCritical, "Mensaje"
        Exit Function
    End If

End Function


Sub BAJAR_DATOS()
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    Dim sFLAG As String
    
    
    sFLAG = Trim(GridEX1.Value(GridEX1.Columns("Num_SecOrd").Index))
    If Len(sFLAG) > 0 Then
        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_BAJA '" & _
                    GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Fec_Lectura").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Num_Lectura_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_ordpro").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("num_secord").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Num_Paquete").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_blqpre").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("secuencia").Index) & "'"
    Else
        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_BAJA_PRENDAS '" & _
                    GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Fec_Lectura").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Num_Lectura_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_ordpro").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_tarifado").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_variante_tarifado").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_present").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Num_Paquete").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_blqpre").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("secuencia").Index) & "'"
    End If
            
            
            
            
    
    
    ExecuteCommandSQL cCONNECT, Strsql
       
              
    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:

    ErrorHandler err, "Salvar_Datos"
End Sub


