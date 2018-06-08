VERSION 5.00
Begin VB.Form frmRepOrdProAvios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Reporte"
   ClientHeight    =   1500
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3315
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   3315
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraNroCopias 
      Caption         =   "Nro Copias"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   60
      TabIndex        =   2
      Top             =   90
      Width           =   3150
      Begin VB.TextBox txtNroCopias 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1470
         TabIndex        =   4
         Text            =   "1"
         Top             =   255
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro Copias :"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   315
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   510
      Left            =   90
      TabIndex        =   1
      Top             =   870
      Width           =   1365
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   510
      Left            =   1785
      TabIndex        =   0
      Top             =   870
      Width           =   1365
   End
End
Attribute VB_Name = "frmRepOrdProAvios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public varCod_Fabrica As String
Public varOrden As String
Public varSec As String
Public sFlg_Status_Ticket As String

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdImprimir_Click()
    If Val(Me.txtNroCopias.Text) < 1 Then
        MsgBox "El numero de copias no puede ser menor a 1. Sirvase verificar", vbInformation, "Mensaje"
    Else
        Call Reporte
    End If
End Sub

Private Sub txtNroCopias_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtNroCopias, KeyAscii, False, 0, 2)
End Sub

Public Sub Reporte()
On Error GoTo errreporte
    Dim oo As Object
    
    Dim EsOpen As Integer
    
    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
    
        Set oo = CreateObject("excel.application")
        'oo.Workbooks.Open App.Path & "\RptPlanPaquetes.xlt"
        
        'If DevuelveCampo("select tip_fabrica from tg_control", cCONNECT) = "1" Then
            oo.Workbooks.Open vRuta & "\RptPlanPaquetes.xlt"
        'Else
        '    oo.Workbooks.Open vRuta & "\RptPlanPaquetes_BlqPre.xlt"
        'End If
        
         oo.DisplayAlerts = False
        oo.Visible = True
        oo.Run "REPORTE", Me.varCod_Fabrica, Me.varOrden, Me.varSec, vemp, Val(Me.txtNroCopias.Text), cCONNECT, Me.sFlg_Status_Ticket
        Screen.MousePointer = vbNormal
        
        'oo.Workbooks.Close
    Else
        Dim Ruta As String
        
        Dim oConexOo As String
        Dim UsuOo As String
        Dim PswOo As String
        Dim strSQL As String
        
        strSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        oConexOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        UsuOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        PswOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        
        Ruta = vRuta & "\RptPlanPaquetes.ots"
        
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run Me.varCod_Fabrica, Me.varOrden, Me.varSec, vemp, Val(Me.txtNroCopias.Text), Me.sFlg_Status_Ticket, oConexOo, UsuOo, PswOo
    End If
    
    Set oo = Nothing
    Exit Sub
errreporte:
    errores err.Number
End Sub

