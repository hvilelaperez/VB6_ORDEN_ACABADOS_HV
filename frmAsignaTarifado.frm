VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmAsignaTarifado 
   Caption         =   "Asignar Tarifado"
   ClientHeight    =   1725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6720
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   6720
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1680
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6645
      Begin VB.TextBox txtCod_Tarifado 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1830
         MaxLength       =   5
         TabIndex        =   4
         Top             =   240
         Width           =   1275
      End
      Begin VB.TextBox txtCod_Variante_Tarifado 
         Height          =   315
         Left            =   1830
         MaxLength       =   1
         TabIndex        =   0
         Top             =   600
         Width           =   855
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   330
         Left            =   2790
         TabIndex        =   1
         Top             =   630
         Width           =   330
      End
      Begin VB.TextBox txtDes_Tarifado 
         Height          =   315
         Left            =   3195
         MaxLength       =   8
         TabIndex        =   2
         Top             =   630
         Width           =   3255
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   2085
         TabIndex        =   3
         Top             =   1080
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAsignaTarifado.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Variante Tarifado :"
         Height          =   195
         Left            =   75
         TabIndex        =   7
         Top             =   660
         Width           =   1305
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Tarifado :"
         Height          =   195
         Left            =   75
         TabIndex        =   6
         Top             =   330
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmAsignaTarifado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sCod_Tarifado As String
Public codigo As String
Public Descripcion As String
Public Correlativo As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errorx
Dim sCod_VarTArifado As String
Dim sRet As String
Dim SSQL As String

    Select Case ActionName
        Case "ACEPTAR"
            sCod_VarTArifado = txtCod_Variante_Tarifado.Text
            sRet = DevuelveCampo("select Cod_Variante_Tarifado from Cf_Tarifado_Variantes where Cod_Tarifado ='" & txtCod_Tarifado.Text & "' and Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
            If sRet = "" Then
                Aviso "Variante de Tarifado NO EXISTE !!", 2
                txtCod_Variante_Tarifado.SetFocus
                Exit Sub
            End If
            If MsgBox("Esta usted seguro de asignar dicha opción?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                SSQL = "CF_Asigna_Tarifado_Prendas_Enviadas_a_Costura '$','$' , '$'"
                SSQL = VBsprintf(SSQL, Correlativo, sCod_Tarifado, txtCod_Variante_Tarifado.Text)
                ExecuteCommandSQL cCONNECT, SSQL
                oParent.BUSCAR
            Else
                Exit Sub
            End If
            Unload Me
        Case "CANCELAR"
            Unload Me
    End Select
    Exit Sub
errorx:
    errores err.Number
End Sub
Private Sub txtCod_Variante_Tarifado_GotFocus()
    SelectionText txtCod_Variante_Tarifado
End Sub

Private Sub txtCod_Variante_Tarifado_KeyPress(KeyAscii As Integer)
Dim sRet As String
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset
Dim SSQL As String

    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_Variante_Tarifado.Text) = "" Then
            SSQL = " SELECT Cod_Variante_Tarifado as Código, Des_Tarifado as Descripción FROM Cf_Tarifado_Variantes where Cod_Tarifado = '" & txtCod_Tarifado.Text & "'"
            Set oTipo.oParent = Me
            oTipo.sQuery = SSQL
            
            oTipo.Cargar_Datos
            oTipo.Show vbModal
            If codigo <> "" Then
                txtCod_Variante_Tarifado.Text = Trim(codigo)
                txtDes_Tarifado = Trim(Descripcion)
                FunctButt1.SetFocus
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
        Else
            sRet = DevuelveCampo("select ISNULL(min(Des_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & txtCod_Tarifado.Text & "' AND Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
            If sRet = "" Then
                Aviso "Variante de Tarifado Inexistente", 2
                Exit Sub
                txtCod_Variante_Tarifado.SetFocus
            Else
               txtDes_Tarifado.Text = sRet
               FunctButt1.SetFocus
            End If
        End If
        
    End If
End Sub


Public Sub Aviso(Mensaje As String, Tipo As Integer)
    Select Case Tipo
        Case 1
            MsgBox Mensaje, vbExclamation, "Aviso"
        Case 2
            MsgBox Mensaje, vbInformation + vbMsgBoxRight, "Mensaje"
        Case 3
            MsgBox Mensaje, vbCritical, "Error Grave"
    End Select
End Sub


