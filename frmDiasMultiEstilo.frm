VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmDiasMultiEstilo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Días MultiEstilo"
   ClientHeight    =   6270
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   5985
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1425
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   5760
      Begin VB.TextBox txtSec_Cod 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   130
         TabIndex        =   10
         Top             =   1000
         Width           =   500
      End
      Begin VB.TextBox txtSec_Des 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   680
         TabIndex        =   9
         Top             =   1000
         Width           =   4995
      End
      Begin VB.TextBox txtLin_Cod 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   130
         TabIndex        =   7
         Top             =   400
         Width           =   500
      End
      Begin VB.TextBox txtLin_Des 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   680
         TabIndex        =   6
         Top             =   400
         Width           =   4995
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Sector de Confección"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   780
         Width           =   1830
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Linea de Producción"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   180
         Width           =   1710
      End
   End
   Begin VB.Frame famFecha 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   5520
      Width           =   2655
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   330
         Left            =   990
         TabIndex        =   3
         Top             =   200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   582
         _Version        =   393216
         Format          =   54263809
         CurrentDate     =   39570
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
         Height          =   195
         Left            =   150
         TabIndex        =   2
         Top             =   280
         Width           =   765
      End
   End
   Begin GridEX20.GridEX grxListado 
      Height          =   4005
      Left            =   120
      TabIndex        =   0
      Top             =   1500
      Width           =   5745
      _ExtentX        =   10134
      _ExtentY        =   7064
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   -1
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDiasMultiEstilo.frx":0000
      Column(2)       =   "frmDiasMultiEstilo.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDiasMultiEstilo.frx":016C
      FormatStyle(2)  =   "frmDiasMultiEstilo.frx":02A4
      FormatStyle(3)  =   "frmDiasMultiEstilo.frx":0354
      FormatStyle(4)  =   "frmDiasMultiEstilo.frx":0408
      FormatStyle(5)  =   "frmDiasMultiEstilo.frx":04E0
      FormatStyle(6)  =   "frmDiasMultiEstilo.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmDiasMultiEstilo.frx":0678
   End
   Begin Mantenimientos.MantFunc fncManDiasMultiEstilo 
      Height          =   540
      Left            =   2880
      TabIndex        =   4
      Top             =   5595
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   953
      Custom          =   $"frmDiasMultiEstilo.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "frmDiasMultiEstilo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public strSQL_Listado As String
Public sCOD_SECTOR As String, sDES_SECTOR As String
Public sCOD_LINEA As String, sDES_LINEA As String
 
Private Sub Form_Load()
    On Error Resume Next
    txtLin_Cod = sCOD_LINEA: txtLin_Des = sDES_LINEA
    txtSec_Cod = sCOD_SECTOR: txtSec_Des = sDES_SECTOR
    Set grxListado.ADORecordset = CargarRecordSetDesconectado(strSQL_Listado, cCONNECT)
    SetGeneralGridEX grxListado, 0, 1
    If grxListado.RowCount = 0 Then
        Call HabilitaMant(Me.fncManDiasMultiEstilo, "NUEVO/SALIR")
    Else
        Call HabilitaMant(Me.fncManDiasMultiEstilo, "NUEVO/ELIMINAR/SALIR")
        grxListado.Row = 0
        grxListado.SetFocus
    End If
    famFecha.Enabled = False
End Sub

Private Sub grxListado_DblClick()
    Call PasarDatos
End Sub

Private Sub grxListado_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call PasarDatos
End Sub


Private Sub fncManDiasMultiEstilo_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    On Error Resume Next
    Select Case ActionName
        Case "NUEVO"
            Call HabilitaMant(Me.fncManDiasMultiEstilo, "GRABAR/DESHACER/SALIR")
            famFecha.Enabled = True
                        
        Case "GRABAR"
            EjecutarTransaccion ("I")
            
        Case "ELIMINAR"
            If grxListado.RowCount = 0 Then Exit Sub
            Dim sFecha As String
            
            sFecha = grxListado.Value(grxListado.Columns("Fecha").Index)
            If MsgBox("Desea eliminar la fecha seleccionada [" & sFecha & "]", vbQuestion + vbYesNo, "Dias Multi Estilo") = vbNo Then Exit Sub
            EjecutarTransaccion ("D")
            
        Case "DESHACER"
            Call Form_Load
            
        Case "SALIR"
            Call Form_Load
            Unload Me
    End Select
End Sub


'****************************************************************************************************************************************
'==> Metodos de Usuario
'****************************************************************************************************************************************

Public Sub HabilitaMant(oCtrl As Object, BOTONES As String)
    oCtrl.FunctionsUser = BOTONES
End Sub

Private Sub PasarDatos()
    On Error Resume Next
    famFecha.Enabled = False
    dtpFecha.Value = grxListado.Value(grxListado.Columns("Fecha").Index)
    Call HabilitaMant(Me.fncManDiasMultiEstilo, "NUEVO/ELIMINAR/SALIR")
End Sub


Private Sub EjecutarTransaccion(ByVal sOpcion As String)
    On Error GoTo SALTO_ERROR
            
    Dim oCn As New Connection
    Dim oCmd As New Command
        
    oCn.CursorLocation = adUseClient
    oCn.ConnectionString = cCONNECT
    oCn.Open
    With oCmd
        .ActiveConnection = oCn
        .CommandType = adCmdStoredProc
        .CommandText = "CF_MAN_LINEAS_DIA_MULTIESTILO"
        .Parameters.Append .CreateParameter("@OPCION", adChar, adParamInput, 1, sOpcion)
        .Parameters.Append .CreateParameter("@COD_SECTOR", adChar, adParamInput, 2, sCOD_SECTOR)
        .Parameters.Append .CreateParameter("@COD_LINPRO", adChar, adParamInput, 3, sCOD_LINEA)
        .Parameters.Append .CreateParameter("@FECHA", adDate, adParamInput, , dtpFecha.Value)
        .Execute
    End With
    oCn.Close
    famFecha.Enabled = False
    Call Form_Load
    
    Exit Sub
SALTO_ERROR:
    ErrorHandler err, "Dias Multi Estilo"
    Set oCn = Nothing
    Set oCmd = Nothing
    Call Form_Load
End Sub
