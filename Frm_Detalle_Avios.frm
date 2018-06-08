VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Detalle_Avios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mov Detallado De Avios"
   ClientHeight    =   6990
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   11670
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   9120
      TabIndex        =   2
      Top             =   6480
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_Avios.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin GridEX20.GridEX GridEX1 
         Height          =   6135
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10821
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ContScroll      =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Avios.frx":0090
         Column(2)       =   "Frm_Detalle_Avios.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Avios.frx":01FC
         FormatStyle(2)  =   "Frm_Detalle_Avios.frx":0334
         FormatStyle(3)  =   "Frm_Detalle_Avios.frx":03E4
         FormatStyle(4)  =   "Frm_Detalle_Avios.frx":0498
         FormatStyle(5)  =   "Frm_Detalle_Avios.frx":0570
         FormatStyle(6)  =   "Frm_Detalle_Avios.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Avios.frx":0708
      End
   End
End
Attribute VB_Name = "Frm_Detalle_Avios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte
Case "SALIR"
    Unload Me
End Select
End Sub
Public Sub CARGA_GRID()
   
    
    
    strSQL = "EXEC cf_muestra_movimiento_detallado_avios_por_oc '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX GridEX1, 0, 1
    
    
    GridEX1.Columns("Cod_Almacen").Width = 800
    GridEX1.Columns("Cod_Almacen").Caption = "Almacen"
    GridEX1.Columns("Cod_Almacen").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("num_movstk").Width = 800
    GridEX1.Columns("num_movstk").Caption = "Mov"
    GridEX1.Columns("num_movstk").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("fec_movstk").Width = 1200
    GridEX1.Columns("fec_movstk").Caption = "Fec movstk"
    GridEX1.Columns("fec_movstk").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Tipo_Mov").Width = 1800
    GridEX1.Columns("Tipo_Mov").Caption = "Tipo Movimiento"
    GridEX1.Columns("Tipo_Mov").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Proveedor").Width = 1200
    GridEX1.Columns("Proveedor").Caption = "Proveedor"
    GridEX1.Columns("Proveedor").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Observaciones").Width = 1000
    GridEX1.Columns("Observaciones").Caption = "Observaciones"
    GridEX1.Columns("Observaciones").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Num_Guia").Width = 1000
    GridEX1.Columns("Num_Guia").Caption = "Guia"
    GridEX1.Columns("Num_Guia").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Avio").Width = 5000
    GridEX1.Columns("Avio").Caption = "Avio"
    GridEX1.Columns("Avio").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("cod_comb").Width = 800
    GridEX1.Columns("cod_comb").Caption = "Cod comb"
    GridEX1.Columns("cod_comb").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("cod_color").Width = 800
    GridEX1.Columns("cod_color").Caption = "Cod Color"
    GridEX1.Columns("cod_color").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Est_Client").Width = 1000
    GridEX1.Columns("Est_Client").Caption = "Est Client"
    GridEX1.Columns("Est_Client").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cantidad").Width = 1200
    GridEX1.Columns("Cantidad").Caption = "Cantidad"
    GridEX1.Columns("Cantidad").HeaderAlignment = jgexAlignCenter

    
    
End Sub

Private Sub Reporte()

On Error GoTo Fin

Dim oo As Object, vRutaLogo As Variant
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\Rpt_Detalle_Avios.XLT"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, varCod_OrdPro, varNum_SecOrd
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Number
End Sub


