VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmHabilitadoCosturaDiario 
   Caption         =   "Reporte Habilitado Costura Diario"
   ClientHeight    =   1950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3825
   LinkTopic       =   "Form1"
   ScaleHeight     =   1950
   ScaleWidth      =   3825
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1905
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3795
      Begin VB.CommandButton Command1 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   1890
         TabIndex        =   4
         Top             =   1155
         Width           =   1275
      End
      Begin VB.CommandButton CmdGeneraReporte 
         Caption         =   "Generar Reporte"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   420
         TabIndex        =   2
         Top             =   1155
         Width           =   1275
      End
      Begin MSMask.MaskEdBox txtFecha 
         Height          =   435
         Left            =   735
         TabIndex        =   1
         Top             =   525
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   767
         _Version        =   393216
         MaxLength       =   16
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy hh:mm"
         Mask            =   "99/99/9999 ##:##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Ingrese fecha y hora (dd/mm/yyyy hh:mm):"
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
         Left            =   105
         TabIndex        =   3
         Top             =   210
         Width           =   3630
      End
   End
End
Attribute VB_Name = "FrmHabilitadoCosturaDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public fecha1 As Date
Public fecha2 As Date
Public bloqueo As String
Public secuencia As String
Public Habilitado As String

Private Sub CmdGeneraReporte_Click()
    Dim sEmpresa As String
    
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    fecha1 = CDate(txtFecha.Text)
    fecha2 = fecha1 + 1
    
    Ruta = vRuta & "\RptHabilitadoCosturaDiario.xlt"
    bloqueo = "MOVS"
    secuencia = "002"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.Run "reporte", txtFecha.Text, Format(fecha2, "DD/MM/YYYY"), bloqueo, secuencia, cCONNECT, sEmpresa
    oo.DisplayAlerts = False
    Screen.MousePointer = vbNormal
    oo.Visible = True
    
    Set oo = Nothing
End Sub

Private Sub Command1_Click()
Unload Me
End Sub


Private Sub txtFecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CmdGeneraReporte.SetFocus
End If
End Sub
