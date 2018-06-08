VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmAviosProv 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DETALLE AVIOS PROV."
   ClientHeight    =   6390
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6390
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6390
   ScaleWidth      =   6390
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Detalle Avios / Prov"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1380
      Left            =   105
      TabIndex        =   3
      Top             =   0
      Width           =   6210
      Begin VB.TextBox TxtMedida 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   4935
         TabIndex        =   19
         Top             =   600
         Width           =   1110
      End
      Begin VB.TextBox TxtNumSec 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3045
         TabIndex        =   17
         Top             =   285
         Width           =   1155
      End
      Begin VB.TextBox TxtDestino 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   4935
         TabIndex        =   15
         Top             =   915
         Width           =   1110
      End
      Begin VB.TextBox TxtEstilo 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3045
         TabIndex        =   14
         Top             =   915
         Width           =   1140
      End
      Begin VB.TextBox TxtColor 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   735
         TabIndex        =   10
         Top             =   915
         Width           =   1455
      End
      Begin VB.TextBox TxtComb 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3045
         TabIndex        =   9
         Top             =   600
         Width           =   1140
      End
      Begin VB.TextBox TxtCodItem 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   735
         TabIndex        =   8
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtCod_Fabrica 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   735
         TabIndex        =   5
         Top             =   285
         Width           =   480
      End
      Begin VB.TextBox txtCod_OrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         TabIndex        =   4
         Top             =   285
         Width           =   945
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Medida"
         Height          =   195
         Left            =   4305
         TabIndex        =   20
         Top             =   705
         Width           =   525
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Num. Sec."
         Height          =   195
         Left            =   2310
         TabIndex        =   18
         Top             =   390
         Width           =   750
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Destino"
         Height          =   195
         Left            =   4305
         TabIndex        =   16
         Top             =   1020
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Estilo"
         Height          =   195
         Left            =   2310
         TabIndex        =   13
         Top             =   1020
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Color"
         Height          =   195
         Left            =   105
         TabIndex        =   12
         Top             =   1020
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Comb"
         Height          =   195
         Left            =   2310
         TabIndex        =   11
         Top             =   705
         Width           =   405
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   105
         TabIndex        =   7
         Top             =   360
         Width           =   225
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Item"
         Height          =   195
         Left            =   105
         TabIndex        =   6
         Top             =   675
         Width           =   300
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   5145
      TabIndex        =   2
      Top             =   5775
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4320
      Left            =   105
      TabIndex        =   0
      Top             =   1365
      Width           =   6210
      Begin GridEX20.GridEX GridEXAviosProv 
         Height          =   3885
         Left            =   105
         TabIndex        =   1
         Top             =   315
         Width           =   5985
         _ExtentX        =   10557
         _ExtentY        =   6853
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HideSelection   =   2
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "FrmAviosProv.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "FrmAviosProv.frx":031A
         Column(2)       =   "FrmAviosProv.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmAviosProv.frx":0486
         FormatStyle(2)  =   "FrmAviosProv.frx":05BE
         FormatStyle(3)  =   "FrmAviosProv.frx":066E
         FormatStyle(4)  =   "FrmAviosProv.frx":0722
         FormatStyle(5)  =   "FrmAviosProv.frx":07FA
         FormatStyle(6)  =   "FrmAviosProv.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "FrmAviosProv.frx":0992
         PrinterProperties=   "FrmAviosProv.frx":0CAC
      End
   End
End
Attribute VB_Name = "FrmAviosProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public var_Item As String
Public var_Comb As String
Public var_Color As String
Public var_Medida As String
Public var_EstCli As String
Public var_Destino As String
Public varObservacion As String

Public oParent As Object

Private Sub Command1_Click()
Unload Me
End Sub

Public Sub CARGA_GRID()
    'Esta cadena es para devolver el Codigo de Cliente
    Me.txtCod_Fabrica = Me.varCod_Fabrica
    Me.txtCod_OrdPro = Me.varCod_OrdPro
    Me.TxtNumSec = Me.varNum_SecOrd
    Me.TxtCodItem = Me.var_Item
    Me.TxtComb = Me.var_Comb
    Me.TxtColor = Me.var_Color
    Me.TxtEstilo = Me.var_EstCli
    Me.TxtDestino = Me.var_Destino
    Me.TxtMedida = Me.var_Medida
    
    Strsql = "EXEC UP_SEL_MUESTRA_AVIOS_PROV '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "','" & _
              Me.var_Item & "','" & Me.var_Comb & "','" & Me.var_Color & "','" & Me.var_Medida & "','" & Me.var_EstCli & "','" & Me.var_Destino & "'"
    
    Set GridEXAviosProv.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    SetGeneralGridEX GridEXAviosProv, 0, 1
    
    Call Me.GridEXAviosProv.Find(2, jgexEqual, "")
    
    Call CONFIGURAR_GRID
End Sub

Public Sub CONFIGURAR_GRID()
    Me.GridEXAviosProv.Columns("Cod_Prov").Caption = "Cod. Prov."
    Me.GridEXAviosProv.Columns("Cod_Prov").Width = 2200
    Me.GridEXAviosProv.Columns("can_entregada").Caption = "Cantidad Entregada"
    Me.GridEXAviosProv.Columns("can_entregada").Width = 2200
End Sub


Private Sub Text2_Change()

End Sub

Private Sub Text3_Change()

End Sub

Private Sub GridEXAviosProv_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

