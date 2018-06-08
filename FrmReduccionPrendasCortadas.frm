VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmReduccionPrendasCortadas 
   Caption         =   "Reducción Prendas Cortadas"
   ClientHeight    =   3105
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6195
   LinkTopic       =   "Form1"
   ScaleHeight     =   3105
   ScaleWidth      =   6195
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   10
      Top             =   2520
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~SALIR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Reducción Prendas Cortadas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2430
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6105
      Begin VB.TextBox TxtNum_Paquete 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4515
         TabIndex        =   7
         Top             =   1100
         Width           =   1170
      End
      Begin VB.TextBox TxtNum_SecOrd 
         Enabled         =   0   'False
         Height          =   310
         Left            =   1365
         TabIndex        =   6
         Top             =   1100
         Width           =   1170
      End
      Begin VB.TextBox Txtcod_OrdPro 
         Enabled         =   0   'False
         Height          =   310
         Left            =   1365
         TabIndex        =   5
         Top             =   700
         Width           =   1170
      End
      Begin VB.TextBox TxtDesFabrica 
         Enabled         =   0   'False
         Height          =   310
         Left            =   2520
         TabIndex        =   3
         Top             =   315
         Width           =   3165
      End
      Begin VB.TextBox TxtCodFabrica 
         Enabled         =   0   'False
         Height          =   310
         Left            =   1365
         TabIndex        =   2
         Top             =   315
         Width           =   1170
      End
      Begin VB.TextBox TxtPrendas 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   3885
         TabIndex        =   0
         Top             =   1890
         Width           =   960
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   6090
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Reingrese Nro. Prendas del Paquete"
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
         Left            =   420
         TabIndex        =   12
         Top             =   1995
         Width           =   3120
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Num. Paquete"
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
         Left            =   2940
         TabIndex        =   11
         Top             =   1155
         Width           =   1470
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Num. SecOrd"
         Height          =   195
         Left            =   210
         TabIndex        =   9
         Top             =   1220
         Width           =   960
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "N/P"
         Height          =   195
         Left            =   210
         TabIndex        =   8
         Top             =   820
         Width           =   300
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   210
         TabIndex        =   4
         Top             =   420
         Width           =   525
      End
   End
End
Attribute VB_Name = "FrmReduccionPrendasCortadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ssql As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If VALIDA = False Then Exit Sub
    Call REDUCE_PRENDAS
Case "SALIR"
    Unload Me
End Select
End Sub

Sub REDUCE_PRENDAS()
Dim MENSAJE As Variant

On Error GoTo err
MENSAJE = MsgBox("¿Está seguro de realizar los cambios?", vbYesNo)

If MENSAJE = vbNo Then Exit Sub

ssql = "UP_REDUCE_PRENDAS_PAQUETE '$','$','$','$',$"
             ssql = VBsprintf(ssql, TxtCodFabrica, txtCod_OrdPro, txtNum_SecOrd, txtNum_Paquete, txtPrendas.Text)
             
             ExecuteCommandSQL cCONNECT, ssql
Unload Me
Exit Sub
err:
    ErrorHandler err, "REDUCE_PRENDAS"
End Sub

Function VALIDA() As Boolean
If Trim(txtPrendas.Text) = "" Then
    MsgBox "Ingrese Nro. de Prendas", vbInformation
    VALIDA = False
    txtPrendas.SetFocus
    Exit Function
End If
If Val(Trim(txtPrendas.Text)) < 0 Then
    MsgBox "Nro. de Prendas debe ser diferente de 0", vbInformation
    VALIDA = False
    txtPrendas.SetFocus
    Exit Function
End If
VALIDA = True
End Function

Private Sub TxtPrendas_GotFocus()
SelectionText txtPrendas
End Sub

Private Sub TxtPrendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub
