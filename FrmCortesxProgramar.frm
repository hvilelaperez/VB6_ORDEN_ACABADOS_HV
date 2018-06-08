VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmCortesxProgramar 
   Caption         =   "Cortes a Programar x Planeamiento Confec."
   ClientHeight    =   5970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10920
   LinkTopic       =   "Form1"
   ScaleHeight     =   5970
   ScaleWidth      =   10920
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraCambioClave 
      Caption         =   "Cambio Clave"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   3240
      TabIndex        =   3
      Top             =   4200
      Visible         =   0   'False
      Width           =   4575
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   960
         TabIndex        =   6
         Top             =   1080
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtAnterior 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1800
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   240
         Width           =   2655
      End
      Begin VB.TextBox TxtNuevo 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1800
         PasswordChar    =   "*"
         TabIndex        =   5
         Top             =   600
         Width           =   2655
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Contraseña Anterior : "
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   1530
      End
      Begin VB.Label Label2 
         Caption         =   "Contraseña Nueva"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   680
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4080
      TabIndex        =   2
      Top             =   5280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~CLAVE~True~True~&Cambiar Clave~0~0~1~~0~False~False~&Cambiar Clave~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraLista 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5160
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10905
      Begin GridEX20.GridEX GridEX1 
         Height          =   4605
         Left            =   90
         TabIndex        =   1
         Top             =   195
         Width           =   10650
         _ExtentX        =   18785
         _ExtentY        =   8123
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "FrmCortesxProgramar.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "FrmCortesxProgramar.frx":031A
         Column(2)       =   "FrmCortesxProgramar.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmCortesxProgramar.frx":0486
         FormatStyle(2)  =   "FrmCortesxProgramar.frx":05BE
         FormatStyle(3)  =   "FrmCortesxProgramar.frx":066E
         FormatStyle(4)  =   "FrmCortesxProgramar.frx":0722
         FormatStyle(5)  =   "FrmCortesxProgramar.frx":07FA
         FormatStyle(6)  =   "FrmCortesxProgramar.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "FrmCortesxProgramar.frx":0992
         PrinterProperties=   "FrmCortesxProgramar.frx":0CAC
      End
   End
End
Attribute VB_Name = "FrmCortesxProgramar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sSQL As String

Private Sub Form_Load()
CARGA_GRID
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "CLAVE"
    FraCambioClave.Visible = True
    TxtAnterior.SetFocus
Case "SALIR"
    Unload Me
End Select
End Sub

Function CAMBIO_CLAVE() As Boolean
On Error GoTo Errores

If Trim(TxtAnterior.Text) = "" Then
    CAMBIO_CLAVE = False
    MsgBox "Ingrese Clave Anterior", vbInformation
    Exit Function
End If

If Trim(TxtNuevo.Text) = "" Then
    CAMBIO_CLAVE = False
    MsgBox "Ingrese Nueva clave", vbInformation
    Exit Function
End If

sSQL = "UP_Cambio_clave_CF_ORDPRO  '" & Trim(TxtAnterior.Text) & "','" & Trim(TxtNuevo.Text) & "'"
ExecuteCommandSQL cCONNECT, sSQL

CAMBIO_CLAVE = True
Exit Function
Errores:
    CAMBIO_CLAVE = False
    ErrorHandler err, "Cambio_clave"
End Function


Sub CARGA_GRID()
sSQL = "SM_MUESTRA_Cortes_a_Programar_x_Planeamiento"
sSQL = VBsprintf(sSQL)

GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("fabrica").Visible = False
GridEX1.Columns("Flg_Programado").Visible = False

GridEX1.Columns("pedido").Width = 680
GridEX1.Columns("sec.").Width = 480
GridEX1.Columns("Estilo").Width = 680
GridEX1.Columns("Present").Width = 600
GridEX1.Columns("des_present").Width = 1800
GridEX1.Columns("Prendas").Width = 700
GridEX1.Columns("Mermas").Width = 700
GridEX1.Columns("Estado_Ticket").Width = 900
GridEX1.Columns("Estado_Avios").Width = 900
GridEX1.Columns("Tarifado").Width = 750
GridEX1.Columns("Var_Tarifado").Width = 900
GridEX1.Columns("O/Corte").Width = 680
GridEX1.Columns("Des_EstPro").Width = 2000
GridEX1.Columns("Fec_Creacion").Width = 1100
GridEX1.Columns("Fec_1ra_Expl_Tickets").Width = 1100
GridEX1.Columns("Fec_Ult_Expl_Tickets").Width = 1100
GridEX1.Columns("Usu_Ult_Expl_Tickets").Width = 1100
GridEX1.Columns("Fec_1ra_Expl_Avios").Width = 1100
GridEX1.Columns("Fec_Ult_Expl_Avios").Width = 1100
GridEX1.Columns("Usu_Ult_Expl_Avios").Width = 1100
GridEX1.Columns("Num_UltPaq").Width = 900
GridEX1.Columns("Num_UltOpeGen").Width = 900
GridEX1.Columns("Observacion").Width = 2000

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If CAMBIO_CLAVE = True Then
        MsgBox "Cambio Realizado con exito", vbInformation
        TxtAnterior.Text = ""
        TxtNuevo.Text = ""
        FraCambioClave.Visible = False
    End If
Case "CANCELAR"
    TxtAnterior.Text = ""
    TxtNuevo.Text = ""
    FraCambioClave.Visible = False
End Select
End Sub

Private Sub TxtAnterior_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtNuevo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub
