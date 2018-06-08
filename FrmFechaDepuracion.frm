VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmFechaDepuracion 
   Caption         =   "Define Fecha Fin de Depuracion"
   ClientHeight    =   2415
   ClientLeft      =   75
   ClientTop       =   375
   ClientWidth     =   3930
   LinkTopic       =   "Form1"
   ScaleHeight     =   2415
   ScaleWidth      =   3930
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame famFecha 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1755
      Left            =   0
      TabIndex        =   2
      Top             =   30
      Width           =   3915
      Begin VB.TextBox txtNum_Ord 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1380
         TabIndex        =   10
         Top             =   750
         Width           =   2355
      End
      Begin VB.TextBox txtCod_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1380
         TabIndex        =   9
         Top             =   480
         Width           =   2355
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1380
         TabIndex        =   8
         Top             =   180
         Width           =   2355
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   330
         Left            =   1380
         TabIndex        =   3
         Top             =   1080
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   582
         _Version        =   393216
         Format          =   91422721
         CurrentDate     =   41224
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia: "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   90
         TabIndex        =   7
         Top             =   870
         Width           =   1110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Orden Prod : "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   6
         Top             =   570
         Width           =   1275
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Empresa : "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   5
         Top             =   270
         Width           =   1035
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha : "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   90
         TabIndex        =   4
         Top             =   1170
         Width           =   765
      End
   End
   Begin VB.CommandButton CmdRevertir 
      Caption         =   "Revertir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   2100
      TabIndex        =   1
      Top             =   1950
      Width           =   1515
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   450
      TabIndex        =   0
      Top             =   1950
      Width           =   1515
   End
End
Attribute VB_Name = "FrmFechaDepuracion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public empresa As String
Public ordenprod As String
Public secuencia As String

Private Sub cmdAceptar_Click()
Call SalvarDatos("001", txtCod_OrdPro.Text, txtNum_Ord, Format(dtpFecha, "dd/mm/yyyy"))
Unload Me
End Sub

Private Sub CmdRevertir_Click()
Call SalvarDatos("001", txtCod_OrdPro.Text, txtNum_Ord, "")
Unload Me
End Sub

Private Sub SalvarDatos(empresa As String, ordenprod As String, secuencia As String, fecha As String)
    On Error GoTo SALTO_ERROR
    Dim strSQL  As String
            
    strSQL = "CF_UP_CF_ORDPRO_FECHADEPURACION  '" & empresa & "', '" & ordenprod & "'  , '" & secuencia & "'  ,'" & fecha & "'"
            
    Call ExecuteSQL(cCONNECT, strSQL)
    
    Call MsgBox("Cambio realizado con exito", vbInformation, "Mensaje")
    
    Exit Sub
SALTO_ERROR:
    ErrorHandler err, "Dias Multi Estilo"
End Sub
