VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmVerTicketsPrendas 
   Caption         =   "Listado de Tickets"
   ClientHeight    =   4995
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11895
   LinkTopic       =   "Form1"
   ScaleHeight     =   4995
   ScaleWidth      =   11895
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Listado de Tickets"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4110
      Left            =   75
      TabIndex        =   1
      Top             =   45
      Width           =   11730
      Begin GridEX20.GridEX gexLista 
         Height          =   3735
         Left            =   90
         TabIndex        =   2
         Top             =   240
         Width           =   11550
         _ExtentX        =   20373
         _ExtentY        =   6588
         Version         =   "2.0"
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
         Column(1)       =   "frmVerTicketsPrendas.frx":0000
         Column(2)       =   "frmVerTicketsPrendas.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmVerTicketsPrendas.frx":016C
         FormatStyle(2)  =   "frmVerTicketsPrendas.frx":02A4
         FormatStyle(3)  =   "frmVerTicketsPrendas.frx":0354
         FormatStyle(4)  =   "frmVerTicketsPrendas.frx":0408
         FormatStyle(5)  =   "frmVerTicketsPrendas.frx":04E0
         FormatStyle(6)  =   "frmVerTicketsPrendas.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmVerTicketsPrendas.frx":0678
      End
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   9090
      TabIndex        =   0
      Top             =   4260
      Width           =   1245
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   705
      TabIndex        =   3
      Top             =   4215
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   926
      Custom          =   $"frmVerTicketsPrendas.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   500
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmVerTicketsPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varCod_Tarifado As String
Public varCod_Variante_Tarifado As String
Public varCod_BlqPre As String
Public varSecuencia As String
Public varOperacion As String
Public varVariante As String
Public varNumerado As String
Dim strBusqueda As String
Public varCod_present As String
Dim varCod_Motivo_Ticket As String
Sub CARGA_GRID()
    
    If Me.gexLista.RowCount > 0 Then
        'strBusqueda = gexListaBloque.Value(gexListaBloque.Columns("Cod_BlqPre").Index)
    Else
        strBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    
 
    
    strSQL = "EXEC UP_SEL_CFORDPRO_TICKETSPAQ_PRENDAS '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varCod_Tarifado & "','" & varCod_Variante_Tarifado & "','" & varCod_present & "','" & Me.varCod_BlqPre & "','" & Me.varSecuencia & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(1, jgexEqual, strBusqueda)
    
    Call CONFIGURAR_GRID
    
'    If gexLista.RowCount > 0 Then
'        gexLista.Enabled = True
'        HabilitaMant Me.FunctButt1, "ANULACION-REVERSION/ALTA/BAJA"
'    Else
'        gexLista.Enabled = False
'        HabilitaMant Me.FunctButt1, "ANULACION-REVERSION"
'    End If

End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Public Sub CONFIGURAR_GRID()
    
    Me.gexLista.Columns("Cod_Trabajador").Visible = False
    Me.gexLista.Columns("Tip_Trabajador").Visible = False
    
    Me.gexLista.Columns("Num_Paquete").Caption = "Num. Paquete"
    Me.gexLista.Columns("Num_Paquete").Width = 1000
    Me.gexLista.Columns("TRABAJADOR").Caption = "Trabajador"
    Me.gexLista.Columns("TRABAJADOR").Width = 2000
    Me.gexLista.Columns("STATUS").Caption = "Status"
    Me.gexLista.Columns("STATUS").Width = 1100
    Me.gexLista.Columns("Fec_Lectura").Caption = "Fec. Lectura"
    Me.gexLista.Columns("Fec_Lectura").Width = 1000
    Me.gexLista.Columns("Num_Prendas_leidas").Caption = "Nro. Prendas"
    Me.gexLista.Columns("Num_Prendas_leidas").Width = 1000
    Me.gexLista.Columns("Num_Lectura_Trabajador").Caption = "Nro. Lectura"
    Me.gexLista.Columns("Num_Lectura_Trabajador").Width = 1000
    
    Me.gexLista.Columns("Num_Paquete_Destino").Width = 1000
    Me.gexLista.Columns("Fec_Habilitado").Width = 1000
    Me.gexLista.Columns("Fec_Despacho_Acabado").Width = 1000
    Me.gexLista.Columns("Num_Paquete_Origen").Width = 1000
    Me.gexLista.Columns("Estado Ubic.Actual").Width = 1000
    Me.gexLista.Columns("Fecha Sistema").Width = 1000
    Me.gexLista.Columns("Usuario Red Sistema").Width = 1000

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If gexLista.RowCount > 0 Then
    
        Dim Eliminar As Integer
        Select Case ActionName
            Case "ANULACION-REVERSION"
                        If MsgBox("Esta usted seguro de acceder a esta opcion?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                            strBusqueda = gexLista.Value(gexLista.Columns("Num_Paquete").Index)
                            Call Me.CAMBIAR_ESTADO
                            Call Me.CARGA_GRID
                        End If
            Case "ALTA"
            
                        strBusqueda = gexLista.Value(gexLista.Columns("Num_Paquete").Index)

                        Load frmOCPrendas_RecuperarTicket
                        frmOCPrendas_RecuperarTicket.varCod_Fabrica = Me.varCod_Fabrica
                        frmOCPrendas_RecuperarTicket.varCod_OrdPro = Me.varCod_OrdPro
                        frmOCPrendas_RecuperarTicket.varNum_Paquete = gexLista.Value(gexLista.Columns("Num_Paquete").Index)
                        frmOCPrendas_RecuperarTicket.varCod_BlqPre = Me.varCod_BlqPre
                        frmOCPrendas_RecuperarTicket.varSecuencia = Me.varSecuencia
                        frmOCPrendas_RecuperarTicket.varCod_present = Me.varCod_present
                        frmOCPrendas_RecuperarTicket.varCod_Tarifado = Me.varCod_Tarifado
                        frmOCPrendas_RecuperarTicket.varCod_Variante_Tarifado = Me.varCod_Variante_Tarifado
                        

                        frmOCPrendas_RecuperarTicket.Show 1

                        Set frmOCPrendas_RecuperarTicket = Nothing

                        Call Me.CARGA_GRID
                        
            Case "BAJA"
                        If MsgBox("Esta usted seguro de dar de Baja al Ticket seleccionado?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                            strBusqueda = gexLista.Value(gexLista.Columns("Num_Paquete").Index)
                            If VALIDA_DATOS Then
                                Call Me.BAJAR_DATOS
                                Call Me.CARGA_GRID
                            End If
                        End If

            Case "IMPRIMIR"
                    Call Reporte
        End Select
    End If
End Sub

Sub CAMBIAR_ESTADO()
    Dim Con As New ADODB.Connection
    On Error GoTo Salvar_DatosErr
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
                       
        strSQL = "EXEC UP_MAN_CAMBIAESTADO_CFORDPROTICKET_PRENDAS '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_present & "','" & _
        Me.varCod_Tarifado & "','" & _
        Me.varCod_Variante_Tarifado & "','" & _
        gexLista.Value(gexLista.Columns("Num_Paquete").Index) & "','" & _
        Me.varCod_BlqPre & "','" & _
        Me.varSecuencia & "','" & _
        "A" & "','" & _
        "A" & "'," & _
        "0" & "," & _
        "0" & ""
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub


Public Function VALIDA_DATOS() As Boolean

    VALIDA_DATOS = True

    strSQL = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC_PRENDAS '" & _
        gexLista.Value(gexLista.Columns("Tip_Trabajador").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Cod_Trabajador").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Fec_Lectura").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_Tarifado & "','" & _
        Me.varCod_Variante_Tarifado & "','" & _
        Me.varCod_present & "','" & _
        gexLista.Value(gexLista.Columns("Num_Paquete").Index) & "','" & _
        Me.varCod_BlqPre & "','" & _
        Me.varSecuencia & "','0',''"
        
 

    varCod_Motivo_Ticket = DevuelveCampo(strSQL, cCONNECT)
       
    If Trim(varCod_Motivo_Ticket) <> "" Then
        VALIDA_DATOS = False
        strSQL = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
        MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(strSQL, cCONNECT)), vbCritical, "Mensaje"
        Exit Function
    End If

End Function

Sub BAJAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
        
        strSQL = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_BAJA_PRENDAS '" & _
        gexLista.Value(gexLista.Columns("Tip_Trabajador").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Cod_Trabajador").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Fec_Lectura").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Num_Lectura_Trabajador").Index) & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_Tarifado & "','" & _
        Me.varCod_Variante_Tarifado & "','" & _
        Me.varCod_present & "','" & _
        gexLista.Value(gexLista.Columns("Num_Paquete").Index) & "','" & _
        Me.varCod_BlqPre & "','" & _
        Me.varSecuencia & "'"
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Sub Reporte()
On Error GoTo errreporte
    Dim oo As Object
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\RptTICKETSOPERACIONCOSTURA1.xlt"
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", Me.varCod_Fabrica, Me.varCod_OrdPro, Me.varCod_Tarifado, Me.varCod_Variante_Tarifado, Me.varCod_BlqPre, Me.varSecuencia, Me.varOperacion, varCod_present, Me.varVariante, Me.varNumerado, cCONNECT
    Screen.MousePointer = vbNormal
    
    Set oo = Nothing
    Exit Sub
errreporte:
    errores err.Number
End Sub
