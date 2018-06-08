VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmStocksEnPreInspeccion 
   Caption         =   "Stocks En Pre Inspección"
   ClientHeight    =   1830
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   ScaleHeight     =   1830
   ScaleWidth      =   7770
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   7545
      Begin VB.OptionButton Option1 
         Caption         =   "Por N/P"
         Height          =   210
         Left            =   165
         TabIndex        =   6
         Top             =   555
         Width           =   960
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   4845
         TabIndex        =   5
         Top             =   495
         Width           =   480
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5385
         TabIndex        =   4
         Top             =   495
         Width           =   1965
      End
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   495
         Width           =   645
      End
      Begin VB.TextBox txtDes_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2025
         TabIndex        =   2
         Top             =   495
         Width           =   2085
      End
      Begin VB.OptionButton opttotal 
         Caption         =   "Total"
         Height          =   210
         Left            =   165
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1440
      End
      Begin VB.Label lblFabrica 
         Caption         =   "Fábrica"
         Height          =   195
         Left            =   4140
         TabIndex        =   7
         Top             =   570
         Width           =   630
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   2400
      TabIndex        =   8
      Top             =   1080
      Width           =   2670
      _ExtentX        =   4710
      _ExtentY        =   1111
      Custom          =   $"frmStocksEnPreInspeccion.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   600
      ControlSeparator=   25
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   630
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStocksEnPreInspeccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sCod_Fabrica As String
Dim strSQL As String
Dim sOpcion As String

Public codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub Form_Load()
Dim sSeguridad  As String

    sOpcion = "1"
    
    VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica
'
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'
'Me.FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub Option1_Click()
    sOpcion = "2"
    Me.txtCod_OrdPro.SetFocus
End Sub

Private Sub opttotal_Click()
    sOpcion = "1"
End Sub

Private Sub txtCod_OrdPro_GotFocus()
    SelectionText txtCod_OrdPro
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim ssql As String
    
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            Me.txtCod_OrdPro.Text = Format(Trim(Me.txtCod_OrdPro.Text), "00000")
            If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & sCod_Fabrica & "' AND cod_ordpro = '" & Me.txtCod_OrdPro.Text & "'", cCONNECT) > 0 Then
                'strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtCod_Fabrica.Text) & "'"
                Me.txtDes_OrdPro.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & sCod_Fabrica & "' AND a.Cod_OrdPro = '" & Me.txtCod_OrdPro.Text & "'", cCONNECT)
                Me.FunctButt1.SetFocus
            Else
                'MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
            End If
        End If
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
        
End Sub

Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStocksEnPreTransito.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", sOpcion, txtAbr_Fabrica.Text, Me.txtNom_Fabrica, txtCod_OrdPro.Text, txtDes_OrdPro.Text, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT ABr_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        sCod_Fabrica = DevuelveCampo(ssql, cCONNECT)

        'Desopt "A"
        'optOrdProd.Value = True
        
    End If
End Sub
