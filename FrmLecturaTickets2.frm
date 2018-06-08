VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmLecturaTickets2 
   Caption         =   "Lectura de Tickets 2"
   ClientHeight    =   3420
   ClientLeft      =   75
   ClientTop       =   375
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   ScaleHeight     =   3420
   ScaleWidth      =   7770
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   612
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   7692
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   270
         Left            =   2400
         TabIndex        =   10
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   476
         _Version        =   393216
         Format          =   41811969
         CurrentDate     =   39426
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha            :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   252
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   2172
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tickets Trabajador"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   7692
      Begin VB.ComboBox cboArea 
         Height          =   315
         ItemData        =   "FrmLecturaTickets2.frx":0000
         Left            =   2400
         List            =   "FrmLecturaTickets2.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   360
         Width           =   2535
      End
      Begin VB.ComboBox cboTipo 
         Height          =   315
         ItemData        =   "FrmLecturaTickets2.frx":0046
         Left            =   2400
         List            =   "FrmLecturaTickets2.frx":0050
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   720
         Width           =   2535
      End
      Begin VB.TextBox txtNom_Trabajador 
         Height          =   285
         Left            =   3120
         TabIndex        =   3
         Top             =   1080
         Width           =   3732
      End
      Begin VB.TextBox txtCod_Trabajador 
         Height          =   285
         Left            =   2400
         TabIndex        =   0
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox txtTicket 
         Height          =   285
         Left            =   2400
         TabIndex        =   4
         Top             =   1440
         Width           =   2292
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   2520
         TabIndex        =   5
         Top             =   1920
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmLecturaTickets2.frx":0071
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Area             :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   480
         TabIndex        =   14
         Top             =   360
         Width           =   1350
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo              :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   480
         TabIndex        =   12
         Top             =   720
         Width           =   1395
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador  :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   480
         TabIndex        =   8
         Top             =   1080
         Width           =   1365
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ticket           :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   480
         TabIndex        =   7
         Top             =   1440
         Width           =   1380
      End
      Begin VB.Label nroTicket 
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7200
         TabIndex        =   6
         Top             =   1080
         Width           =   375
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1920
      Top             =   3300
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmLecturaTickets2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public codigo As String, Descripcion As String, TipoAdd As String
Dim STIPO As String
Dim ContadorTickets As Integer
Dim IPhost As String

Private Sub cboTipo_Click()
    txtCod_Trabajador.Text = ""
    txtNom_Trabajador.Text = ""
End Sub

Private Sub DTPicker1_GotFocus()
    'Me.txtCod_Trabajador.SetFocus
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = 13 Then Me.txtCod_Trabajador.SetFocus
End Sub

Private Sub DTPicker1_LostFocus()
Dim fecha As String
Dim Dias As Long
    If DateDiff("d", Me.DTPicker1, Date) < 0 Then
        MsgBox "Fecha debe Ser Menor o Igual al Dia de Hoy", vbOKOnly, "Error de Fecha"
        Me.DTPicker1.SetFocus
    End If
    fecha = Date - DevuelveCampo("Select DIASTolerancia_LectTICKET from cf_control", cCONNECT)
    If DateDiff("D", fecha, Me.DTPicker1) < 0 Then
        MsgBox "Fecha debe Ser Mayor o Igual a : " & fecha, vbOKOnly, "Error de Fecha"
        Me.DTPicker1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    DTPicker1 = Date
    IPhost = recuperar_IP(ComputerName)
    cboTipo.ListIndex = 0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CANCELAR"
            Me.txtCod_Trabajador = ""
            Me.txtNom_Trabajador = ""
            Me.txtTicket = ""
            Me.nroTicket = "0"
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub txtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Trabajador.Text) = "" Then
            Call Me.BuscaTrabajador(3)
        Else
            Call Me.BuscaTrabajador(1)
        End If
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtNom_Trabajador.Text) = "" Then
        Call Me.BuscaTrabajador(3)
      Else
         Call Me.BuscaTrabajador(2)
      End If
    End If
End Sub
Public Sub BuscaTrabajador_Orig(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " select  rtrim(cod_trabajador) as Codigo , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as Descripcion  from tg_operario where  cod_fabrica='001' and Tip_trabajador='" & Left(Trim(cboTipo.Text), 1) & "' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "' and "
    
    txtCod_Trabajador = Trim(txtCod_Trabajador)
    txtNom_Trabajador = Trim(txtNom_Trabajador)

    Select Case opcion
        Case 1: strSQL = strSQL & " cod_trabajador   like '%" & Trim(txtCod_Trabajador.Text) & "%'  "
        Case 2: strSQL = strSQL & " rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador)  like '%" & Trim(txtNom_Trabajador.Text) & "%' "
        Case 3: strSQL = " SELECT RTRIM(cod_trabajador) as 'Codigo' , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as 'Descripcion' FROM tg_operario where cod_fabrica='001' and Tip_trabajador='" & Left(Trim(cboTipo.Text), 1) & "' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "'  order by descripcion"
    End Select
    
    
    txtCod_Trabajador = ""
    txtNom_Trabajador = ""
    
    With frmBusqGeneralNew
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns(2).Width = 4500
        
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtCod_Trabajador = RTrim(codigo)
            txtNom_Trabajador = RTrim(Descripcion)
            ContadorTickets = 0
            Me.nroTicket = ContadorTickets
            Me.txtTicket.SetFocus
        End If

    End With
    Unload frmBusqGeneralNew
    Set frmBusqGeneralNew = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
Public Sub BuscaTrabajador(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " select  rtrim(cod_trabajador) as Codigo , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as Descripcion  from tg_operario where  cod_fabrica='001' and Tip_trabajador='" & Left(Trim(cboTipo.Text), 1) & "' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "' and "
    
    txtCod_Trabajador = Trim(txtCod_Trabajador)
    txtNom_Trabajador = Trim(txtNom_Trabajador)

    Select Case opcion
        Case 1: strSQL = strSQL & " cod_trabajador   like '%" & Trim(txtCod_Trabajador.Text) & "%'  "
        Case 2: strSQL = strSQL & " rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador)  like '%" & Trim(txtNom_Trabajador.Text) & "%' "
        Case 3: strSQL = " SELECT RTRIM(cod_trabajador) as 'Codigo' , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as 'Descripcion' FROM tg_operario where cod_fabrica='001' and Tip_trabajador='" & Left(Trim(cboTipo.Text), 1) & "' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "'  order by descripcion"
    End Select
    
   
     
    ''''pch   07/04
    ssql = "EXEC SP_BUSCA_TRABAJADOR '1','" & Trim(Left(cboArea.Text, 4)) & "','" & Trim(txtCod_Trabajador.Text) & "','" & UCase(Trim(txtNom_Trabajador.Text)) & "','" & Trim(Left(cboTipo.Text, 2)) & "'"

        
    txtCod_Trabajador = ""
    txtNom_Trabajador = ""
    
    With frmBusqGeneralNew
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns(2).Width = 4500
        
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtCod_Trabajador = RTrim(codigo)
            txtNom_Trabajador = RTrim(Descripcion)
            ContadorTickets = 0
            Me.nroTicket = ContadorTickets
            Me.txtTicket.SetFocus
        End If

    End With
    Unload frmBusqGeneralNew
    Set frmBusqGeneralNew = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtTicket_KeyPress(KeyAscii As Integer)
  Dim rs As New ADODB.Recordset
  Dim strSQL As String
  Dim FOTOCHECK As String
  Dim fecha As String
  Dim tk As String
  Dim ip As String
  Dim hora As String
  
  'FOTOCHECK = "01O" + Trim(txtCod_Trabajador)
  FOTOCHECK = "01" + Left(Trim(cboTipo.Text), 1) + Trim(txtCod_Trabajador)
  fecha = Format(DTPicker1.Value, "dd/mm/yyyy")
  tk = Trim(txtTicket.Text)
  vusu = vusu
  ip = IPhost
  hora = Mid(Now, 12, 5)
  
  On Error GoTo Salvar_DatosErr
    
    If KeyAscii = 13 Then
        If Trim(txtTicket.Text) <> "" Then
        
            'exec CF_PROCESA_ALTA_TICKET_COSTURA
            '@FOTOCHECK='01o1105'
            ',@FEC_LECTURA='06/06/2013'
            ',@TICKET='471500080036'
            ',@cod_usuario='PRODUCCION'
            ',@IP='192.168.1.235'
            ',@Hora='16:06'
            If Len(Trim(txtTicket.Text)) = 12 Then
                strSQL = "CF_PROCESA_ALTA_TICKET_COSTURA '" & FOTOCHECK & "','" & fecha & "','" & tk & "','" & vusu & "','" & ip & "','" & hora & "'"
                ExecuteCommandSQL cCONNECT, strSQL
                 ContadorTickets = ContadorTickets + 1
                  Me.txtTicket = ""
            Else
                Call MsgBox("Longitud de codigo diferente de 12 caracteres", vbExclamation, "Mensaje")
                 'Me.txtTicket = ""
            End If
         End If
            Me.nroTicket = ContadorTickets
            Me.txtTicket = ""
            Me.txtTicket.SetFocus

    End If
    Exit Sub
Salvar_DatosErr:
'Me.txtTicket = ""
        ErrorHandler err, "Salvar_Datos"
        Me.txtTicket = ""
End Sub
