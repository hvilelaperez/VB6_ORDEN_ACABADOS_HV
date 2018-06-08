VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmLecturaManualTickets 
   Caption         =   "Lectura Manual Tickets"
   ClientHeight    =   2985
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   ScaleHeight     =   2985
   ScaleWidth      =   7905
   StartUpPosition =   3  'Windows Default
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
      Height          =   1932
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   7692
      Begin VB.TextBox txtTicket 
         Height          =   285
         Left            =   2400
         TabIndex        =   8
         Top             =   720
         Width           =   2292
      End
      Begin VB.TextBox txtCod_Trabajador 
         Height          =   285
         Left            =   2400
         TabIndex        =   2
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txtNom_Trabajador 
         Height          =   285
         Left            =   3120
         TabIndex        =   3
         Top             =   360
         Width           =   3732
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   516
         Left            =   2520
         TabIndex        =   7
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmLecturaManualTickets.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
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
         Height          =   252
         Left            =   7200
         TabIndex        =   10
         Top             =   720
         Width           =   372
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ticket          :"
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
         TabIndex        =   9
         Top             =   780
         Width           =   1248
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
         TabIndex        =   6
         Top             =   420
         Width           =   1224
      End
   End
   Begin VB.Frame Frame1 
      Height          =   612
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7692
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   276
         Left            =   2400
         TabIndex        =   1
         Top             =   240
         Width           =   1212
         _ExtentX        =   2143
         _ExtentY        =   476
         _Version        =   393216
         Format          =   103088129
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
         TabIndex        =   4
         Top             =   240
         Width           =   2172
      End
   End
End
Attribute VB_Name = "frmLecturaManualTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String, TipoAdd As String
Dim STIPO As String
Dim ContadorTickets As Integer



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

Public Sub BuscaTrabajador(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " select  rtrim(cod_trabajador) as Codigo , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as Descripcion  from tg_operario where  cod_fabrica='001' and Tip_trabajador='O' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "' and "
    
    txtCod_Trabajador = Trim(txtCod_Trabajador)
    txtNom_Trabajador = Trim(txtNom_Trabajador)

    Select Case Opcion
    Case 1: strSQL = strSQL & " cod_trabajador   like '%" & Trim(txtCod_Trabajador.Text) & "%'  "
    Case 2: strSQL = strSQL & " rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador)  like '%" & Trim(txtNom_Trabajador.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_trabajador) as 'Codigo' , rtrim(apellido_Paterno) + ' ' +  rtrim(Apellido_Materno) + ' '+  rtrim(Nombre_trabajador) as 'Descripcion' FROM tg_operario where  cod_fabrica='001' and Tip_trabajador='O' and fec_cese is null and fec_ingreso<='" & Me.DTPicker1 & "'  order by descripcion"

    End Select
    
    
    txtCod_Trabajador = ""
    txtNom_Trabajador = ""
    With frmBusqGeneralNew
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns(2).Width = 4500
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If Codigo <> "" Then
            txtCod_Trabajador = RTrim(Codigo)
            txtNom_Trabajador = RTrim(Descripcion)
            ContadorTickets = 0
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
  
  On Error GoTo Salvar_DatosErr
    If KeyAscii = 13 Then
        If ContadorTickets = 0 Then
            strSQL = "EXEC UP_MAN_CFBOLSATICKETSLEIDOS '" & _
            "I" & "','1" & _
            Me.txtCod_Trabajador & "    " & "9         " & Me.DTPicker1 & " " & Format(Time, "HH:MM:SS") & "','" & _
            "" & "','" & ComputerName() & "'"
            
            ExecuteCommandSQL cCONNECT, strSQL
                        
            strSQL = "EXEC UP_MAN_CFBOLSATICKETSLEIDOS '" & _
            "I" & "','2" & _
            Me.txtTicket & "','" & _
            "" & "','" & ComputerName() & "'"
            ExecuteCommandSQL cCONNECT, strSQL
            ContadorTickets = ContadorTickets + 1
            
        Else
        
            strSQL = "EXEC UP_MAN_CFBOLSATICKETSLEIDOS '" & _
            "I" & "','2" & _
            Me.txtTicket & "','" & _
            "" & "','" & ComputerName() & "'"
            ExecuteCommandSQL cCONNECT, strSQL
            ContadorTickets = ContadorTickets + 1
         End If
            Me.nroTicket = ContadorTickets
            Me.txtTicket = ""
            Me.txtTicket.SetFocus

    End If
    Exit Sub
Salvar_DatosErr:
        ErrorHandler err, "Salvar_Datos"
End Sub
