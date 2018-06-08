VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRecuperarTicket_Masiva 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Recuperar Ticket"
   ClientHeight    =   3540
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatosEsp 
      Caption         =   "Datos Especificos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3345
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   5400
      Begin VB.Frame fraHora 
         Caption         =   "Complete datos de Nueva Lectura"
         Height          =   1260
         Left            =   720
         TabIndex        =   16
         Top             =   1440
         Visible         =   0   'False
         Width           =   4185
         Begin VB.TextBox txtHora 
            Height          =   285
            Left            =   2370
            TabIndex        =   17
            Top             =   270
            Width           =   780
         End
         Begin FunctionsButtons.FunctButt FunctButt1 
            Height          =   510
            Left            =   825
            TabIndex        =   18
            Top             =   600
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"frmRecuperarTicket_Masiva.frx":0000
            Orientacion     =   0
            Style           =   1
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Hora de Lectura (HH:MM) :"
            Height          =   195
            Left            =   210
            TabIndex        =   19
            Top             =   330
            Width           =   1935
         End
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   555
         Left            =   3188
         TabIndex        =   15
         Top             =   2280
         Width           =   1410
      End
      Begin VB.CommandButton cmdGrabar 
         Caption         =   "&Grabar"
         Height          =   555
         Left            =   923
         TabIndex        =   14
         Top             =   2280
         Width           =   1410
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4200
         TabIndex        =   12
         Top             =   1380
         Width           =   960
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2430
         TabIndex        =   11
         Top             =   1380
         Width           =   945
      End
      Begin VB.TextBox txtCod_Trabajador 
         Height          =   285
         Left            =   2070
         TabIndex        =   0
         Top             =   255
         Width           =   855
      End
      Begin VB.TextBox txtNombre_Trabajador 
         Height          =   285
         Left            =   3270
         TabIndex        =   6
         Top             =   255
         Width           =   1890
      End
      Begin VB.CommandButton cmdBuscaOperario 
         Caption         =   "..."
         Height          =   330
         Left            =   2940
         TabIndex        =   5
         Top             =   240
         Width           =   330
      End
      Begin VB.TextBox txtNum_Lectura_Trabajador 
         Height          =   285
         Left            =   2070
         TabIndex        =   3
         Top             =   1005
         Width           =   1530
      End
      Begin VB.CommandButton cmdBuscaNroLectura 
         Caption         =   "..."
         Height          =   330
         Left            =   3630
         TabIndex        =   2
         Top             =   990
         Width           =   330
      End
      Begin MSComCtl2.DTPicker dtpFec_Lectura 
         Height          =   315
         Left            =   2070
         TabIndex        =   4
         Top             =   615
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   63373313
         CurrentDate     =   37565
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Hasta :"
         Height          =   195
         Left            =   3600
         TabIndex        =   13
         Top             =   1440
         Width           =   510
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Rango de Cajas          Desde:"
         Height          =   195
         Left            =   210
         TabIndex        =   10
         Top             =   1440
         Width           =   2100
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   210
         TabIndex        =   9
         Top             =   360
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Lectura:"
         Height          =   195
         Left            =   210
         TabIndex        =   8
         Top             =   720
         Width           =   945
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Lectura Trabajador:"
         Height          =   195
         Left            =   210
         TabIndex        =   7
         Top             =   1065
         Width           =   1740
      End
   End
End
Attribute VB_Name = "frmRecuperarTicket_Masiva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Estas son variables genericas
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varNum_Paquete As String
Public varCod_BlqPre As String
Public varSecuencia As String
Public a As String, b As String, c As Integer
Public i As Integer
Public Codigo, Descripcion As String
Public TipoAdd As String

Dim Strsql As String
Dim varCod_Motivo_Ticket As String

Public Sub BUSCA_TRABAJADOR(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Tip_Trabajador + Cod_Trabajador = '" & Trim(Me.txtCod_Trabajador.Text) & "'"
                    Me.txtNombre_Trabajador.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.SQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Apellido_Paterno LIKE '%" & Trim(Me.txtNombre_Trabajador.Text) & "%'"
                    Else
                        oTipo.SQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "'"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_Trabajador = Trim(Codigo)
                        Me.txtNombre_Trabajador = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
    End Select
End Sub

Public Sub BUSCA_NUMLECTURA(Tipo As Integer)
Dim SQuery As String
Dim iCount As Integer
Dim omess As clsMessages


    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Num_Lectura_Trabajador as 'Nro. Lect. Trabajador',Num_Tickets_Procesados as 'Tickets Proces.', Num_Tickets_Correctos as 'Tickets Correctos' FROM CF_LECTURA_OPERARIO WHERE Tip_Trabajador = '" & Mid(Me.txtCod_Trabajador, 1, 1) & "' AND Cod_Trabajador = '" & Mid(Me.txtCod_Trabajador, 2, 4) & "' AND Fecha_Lectura = '" & Me.dtpFec_Lectura.Value & "'"
                    'Me.txtNombre_Trabajador.Text = Trim(DevuelveCampo(Strsql, cConnect))
        Case 2, 3:
                    SQuery = "SELECT count(*) FROM CF_LECTURA_OPERARIO WHERE Tip_Trabajador = '" & Mid(Me.txtCod_Trabajador, 1, 1) & "' AND Cod_Trabajador = '" & Mid(Me.txtCod_Trabajador, 2, 4) & "' AND Fecha_Lectura = '" & Me.dtpFec_Lectura.Value & "'"
                    iCount = DevuelveCampo(SQuery, cCONNECT)
                    
                    If iCount = 0 Then
                        Set omess = New clsMessages
                        omess.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
                        omess.OptionalText = "No existe Lectura de Operario para Fecha Solicitada. Desea Crear Nueva Lectura ? "
                        
                        If Not omess.ShowMesage(iLanguage) Then
                            Exit Sub
                        End If
                        fraHora.Visible = True
                        txtHora.SetFocus
                        
                    Else
                        Dim oTipo As New frmBusqGeneral
                        Dim rs As New ADODB.Recordset
                        Set oTipo.oParent = Me
                        
                        If Tipo = 2 Then
                            oTipo.SQuery = "SELECT Num_Lectura_Trabajador as 'Nro. Lect. Trabajador',Hora_Lectura AS 'Hora Lectura',Num_Tickets_Procesados as 'Tickets Proces.', Num_Tickets_Correctos as 'Tickets Correctos' FROM CF_LECTURA_OPERARIO WHERE Tip_Trabajador = '" & Mid(Me.txtCod_Trabajador, 1, 1) & "' AND Cod_Trabajador = '" & Mid(Me.txtCod_Trabajador, 2, 4) & "' AND Fecha_Lectura = '" & Me.dtpFec_Lectura.Value & "'"
                        Else
                            oTipo.SQuery = "SELECT Num_Lectura_Trabajador as 'Nro. Lect. Trabajador',Hora_Lectura AS 'Hora Lectura',Num_Tickets_Procesados as 'Tickets Proces.', Num_Tickets_Correctos as 'Tickets Correctos' FROM CF_LECTURA_OPERARIO WHERE Tip_Trabajador = '" & Mid(Me.txtCod_Trabajador, 1, 1) & "' AND Cod_Trabajador = '" & Mid(Me.txtCod_Trabajador, 2, 4) & "' AND Fecha_Lectura = '" & Me.dtpFec_Lectura.Value & "'"
                        End If
                        
                        oTipo.CARGAR_DATOS
                        oTipo.Show 1
                        If Codigo <> "" Then
                            Me.txtNum_Lectura_Trabajador.Text = Trim(Codigo)
                            'Me.txtNombre_Trabajador = Trim(Descripcion)
                            Codigo = "": Descripcion = ""
                        End If
                        Set oTipo = Nothing
                        Set rs = Nothing
                    End If
                    
    End Select
End Sub

Public Function VALIDA_DATOS() As Boolean

    VALIDA_DATOS = True

        
            Strsql = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC '" & _
            Mid(Me.txtCod_Trabajador.Text, 1, 1) & "','" & _
            Mid(Me.txtCod_Trabajador.Text, 2, 4) & "','" & _
            Me.dtpFec_Lectura.Value & "','" & _
            Me.txtNum_Lectura_Trabajador & "','" & _
            Me.varCod_Fabrica & "','" & _
            Me.varCod_OrdPro & "','" & _
            Me.varNum_SecOrd & "','" & _
            a & "','" & _
            Me.varCod_BlqPre & "','" & _
            Me.varSecuencia & "','0','','N'"
        
        

            varCod_Motivo_Ticket = DevuelveCampo(Strsql, cCONNECT)
            
            
               
            If Trim(varCod_Motivo_Ticket) <> "" Then
                VALIDA_DATOS = False
                Strsql = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
                MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(Strsql, cCONNECT)), vbCritical, "Mensaje"
                c = 1
                Exit Function
                
            End If
                    
   
        
    

        
'            Strsql = "EXEC SM_CONSISTENCIA_TICKETS_CONFEC '" & _
'            Mid(Me.txtCod_Trabajador.Text, 1, 1) & "','" & _
'            Mid(Me.txtCod_Trabajador.Text, 2, 4) & "','" & _
'            Me.dtpFec_Lectura.Value & "','" & _
'            Me.txtNum_Lectura_Trabajador & "','" & _
'            Me.varCod_Fabrica & "','" & _
'            Me.varCod_OrdPro & "','" & _
'            Me.varNum_SecOrd & "','" & _
'            Me.varNum_Paquete & "','" & _
'            Me.varCod_BlqPre & "','" & _
'            Me.varSecuencia & "','0','','N'"
        
        

'            varCod_Motivo_Ticket = DevuelveCampo(Strsql, cCONNECT)
            
            
            

        
'
'
'    If Trim(varCod_Motivo_Ticket) <> "" Then
'        VALIDA_DATOS = False
'        Strsql = "SELECT Des_Motivo_Ticket FROM CF_MOTIVO_TICKET WHERE Cod_Motivo_Ticket = '" & varCod_Motivo_Ticket & "'"
'        MsgBox "Ocurrio el sgte error: " & Trim(DevuelveCampo(Strsql, cCONNECT)), vbCritical, "Mensaje"
'        Exit Function
'    End If

End Function


Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
        
'        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_ALTA '" & _
'        Mid(Me.txtCod_Trabajador.Text, 1, 1) & "','" & _
'        Mid(Me.txtCod_Trabajador.Text, 2, 4) & "','" & _
'        Me.dtpFec_Lectura.Value & "','" & _
'        Me.txtNum_Lectura_Trabajador & "','" & _
'        Me.varCod_Fabrica & "','" & _
'        Me.varCod_OrdPro & "','" & _
'        Me.varNum_SecOrd & "','" & _
'        Me.varNum_Paquete & "','" & _
'        Me.varCod_BlqPre & "','" & _
'        Me.varSecuencia & "','S' ,'" & vusu & "','" & ComputerName & "'"
        
        Strsql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC_ALTA '" & _
        Mid(Me.txtCod_Trabajador.Text, 1, 1) & "','" & _
        Mid(Me.txtCod_Trabajador.Text, 2, 4) & "','" & _
        Me.dtpFec_Lectura.Value & "','" & _
        Me.txtNum_Lectura_Trabajador & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        a & "','" & _
        Me.varCod_BlqPre & "','" & _
        Me.varSecuencia & "','S' ,'" & vusu & "','" & ComputerName & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
      
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub cmdBuscaNroLectura_Click()
    Call Me.BUSCA_NUMLECTURA(3)
    Text1.SetFocus
End Sub

Private Sub cmdBuscaOperario_Click()
    Call Me.BUSCA_TRABAJADOR(3)
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdGrabar_Click()
    a = Text1.Text
    b = Text2.Text
    
    
        For i = a To b
        
            If VALIDA_DATOS Then
                Call Me.SALVAR_DATOS
              
            End If
            If c = 1 Then
                Exit Sub
            End If
            a = LPad(a + 1, 3, "0")
        Next
       
       If a = LPad(b + 1, 3, "0") Then
       
        Mensaje kMESSAGE_INF_DATA_SAVE
       End If
       Unload Me
End Sub

Private Sub Form_Load()
    Me.dtpFec_Lectura = Date
    c = 0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CreaLecturaOperario
        Case "CANCELAR"
            fraHora.Visible = False
    End Select
End Sub

Private Sub Text1_GotFocus()
    SelectionText Text1
End Sub

Private Sub Text2_GotFocus()
    SelectionText Text2
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

            Text1.Text = LPad(Text1, 3, "0")
            
Text2.SetFocus
End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

            Text2.Text = LPad(Text2, 3, "0")
            
cmdGrabar.SetFocus
End If
End Sub

Private Sub txtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Trabajador.Text) = "" Then
            Call Me.BUSCA_TRABAJADOR(3)
        Else
            Call Me.BUSCA_TRABAJADOR(1)
        End If
    End If
End Sub

Private Sub txtNombre_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_TRABAJADOR(2)
    End If
End Sub

Private Sub txtNum_Lectura_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtNum_Lectura_Trabajador.Text) = "" Then
            Call Me.BUSCA_NUMLECTURA(3)
        End If
        Text1.SetFocus
    End If
End Sub

Private Sub CreaLecturaOperario()
On Error GoTo Salvar_DatosLecturaErr
Dim ssql As String
Dim sTipo As String, sCod_Trabajador As String
Dim iCount As Integer
Dim mRS As ADODB.Recordset

If Len(RTrim(txtHora.Text)) <> 5 Then
    Aviso "Hora inválida ingrese la hora en formato 00:00 HASTA LAS 23:59", 1
    Exit Sub
End If

If Mid(txtHora, 3, 1) <> ":" Then
    Aviso "Hora inválida ingrese la hora en formato 00:00 HASTA LAS 23:59", 1
    Exit Sub
End If


sTipo = Mid(txtCod_Trabajador.Text, 1, 1)
sCod_Trabajador = Mid(txtCod_Trabajador, 2, 4)

ssql = "UP_MAN_LECTURA_OPERARIO '$','$','$','$'"
ssql = VBsprintf(ssql, sTipo, sCod_Trabajador, dtpFec_Lectura.Value, txtHora.Text)

Set mRS = GetDataSet(cCONNECT, ssql)

If Not mRS.EOF Then
    txtNum_Lectura_Trabajador.Text = mRS!Num_Lectura
End If
fraHora.Visible = False
cmdGrabar.SetFocus

Exit Sub
Salvar_DatosLecturaErr:
    ErrorHandler err, "Salvar_DatosLecturaOperario"

End Sub

Private Sub frmetiquetas_DragDrop(Source As Control, X As Single, Y As Single)

End Sub
