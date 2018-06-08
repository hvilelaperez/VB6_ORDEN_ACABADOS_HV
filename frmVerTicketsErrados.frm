VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmVerTicketsErrados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tickets Errados"
   ClientHeight    =   3900
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10260
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   10260
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   240
      TabIndex        =   3
      Top             =   3135
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~REASIGNAR~True~True~&Reasignar~0~0~1~~0~False~False~&Reasignar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   480
      Left            =   1695
      TabIndex        =   2
      Top             =   3150
      Width           =   1155
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   10170
      Begin GridEX20.GridEX gexLista 
         Height          =   2625
         Left            =   75
         TabIndex        =   1
         Top             =   240
         Width           =   10005
         _ExtentX        =   17648
         _ExtentY        =   4630
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmVerTicketsErrados.frx":0000
         Column(2)       =   "frmVerTicketsErrados.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmVerTicketsErrados.frx":016C
         FormatStyle(2)  =   "frmVerTicketsErrados.frx":02A4
         FormatStyle(3)  =   "frmVerTicketsErrados.frx":0354
         FormatStyle(4)  =   "frmVerTicketsErrados.frx":0408
         FormatStyle(5)  =   "frmVerTicketsErrados.frx":04E0
         FormatStyle(6)  =   "frmVerTicketsErrados.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmVerTicketsErrados.frx":0678
      End
   End
End
Attribute VB_Name = "frmVerTicketsErrados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public varFECHA_LECTURA As String
Public varHora_Lectura As String
Public varTIP_TRABAJADOR As String
Public varCOD_TRABAJADOR As String
Public varNUM_LECTURA_TRABAJADOR As String
Public varCod_Maquina_Confec As String

Dim Strsql As String
Dim varBusqueda As String

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_REGENERA_TICKETSERRADOS '" & _
        Me.varTIP_TRABAJADOR & "','" & _
        Me.varCOD_TRABAJADOR & "','" & _
        Me.varCod_Maquina_Confec & "','" & _
        Me.varFECHA_LECTURA & "','" & _
        Me.varHora_Lectura & "','" & _
        gexLista.Value(gexLista.Columns("Registro").Index) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub


Sub CARGA_GRID()
   
    'If Me.gexLista.RowCount = 0 Then
    '    Me.varBusqueda = ""
    'End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CF_TICKETS_ERRADOS '" & Me.varFECHA_LECTURA & "','" & Me.varTIP_TRABAJADOR & "','" & Me.varCOD_TRABAJADOR & "','" & Me.varNUM_LECTURA_TRABAJADOR & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    'Call Me.gexLista.Find(7, jgexEqual, varBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        'HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/NUEVAOPERACION"
    Else
        gexLista.Enabled = False
        'HabilitaMant Me.FunctButt1, "NUEVAOPERACION"
    End If

End Sub

Public Sub CONFIGURAR_GRID()

    Me.gexLista.Columns("COD_MOTIVO_TICKET").Visible = False

    Me.gexLista.Columns("REGISTRO").Caption = "Registro"
    Me.gexLista.Columns("REGISTRO").Width = 2000
    Me.gexLista.Columns("MOTIVO").Caption = "Motivo"
    Me.gexLista.Columns("MOTIVO").Width = 4500
    
    gexLista.Columns("REGISTRO").Width = 1995
    
    gexLista.Columns("COD_MOTIVO_TICKET").Width = 1000
    gexLista.Columns("COD_FABRICA").Width = 420
    gexLista.Columns("COD_ORDPRO").Width = 615
    gexLista.Columns("NUM_SECORD").Width = 465
    gexLista.Columns("NUM_NUMERADO").Width = 510
    gexLista.Columns("Flg_Status_Ubic_Actual").Width = 480
    gexLista.Columns("Cod_SectorConfec").Width = 375
    gexLista.Columns("Cod_LinProConfec").Width = 525
    gexLista.Columns("Cod_ProveedorConfec").Width = 1200
    
    gexLista.Columns("COD_FABRICA").Visible = False
    gexLista.Columns("COD_ORDPRO").Caption = "Orden"
    gexLista.Columns("NUM_SECORD").Caption = "Sec"
    gexLista.Columns("NUM_NUMERADO").Caption = "Numerado"
    gexLista.Columns("Flg_Status_Ubic_Actual").Caption = "Ubic."
    gexLista.Columns("Cod_SectorConfec").Caption = "Sect.Conf"
    gexLista.Columns("Cod_LinProConfec").Caption = "Linea Confec"
    gexLista.Columns("Cod_ProveedorConfec").Caption = "Prov Confec"
    
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If Me.gexLista.RowCount > 0 Then
        Select Case ActionName
            Case "REASIGNAR":
                    Call Me.SALVAR_DATOS
        End Select
    End If
End Sub


Private Sub gexLista_DblClick()
    Dim i As Integer
    For i = 1 To gexLista.Columns.Count
        Debug.Print gexLista.Name & ".Columns(" & Chr(34) & gexLista.Columns(i).Key & Chr(34) & ").width = " & CStr(gexLista.Columns(i).Width)
    Next
End Sub
